#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""脱敏小盾 · 在把表格/文档发给 AI 之前，先把敏感信息换成占位符。

用法：
  python3 desensitize.py mask <文件或目录...> -o <输出目录> [--dry-run] [--no-map]
  python3 desensitize.py restore <脱敏文件或目录...> --map <映射表.json> -o <输出目录>

特点：纯本地处理；标准库 + openpyxl（仅 xlsx 需要）。不会把原文打印到 stdout。
"""
from __future__ import annotations

import argparse
import csv
import html
import io
import json
import os
import re
import shutil
import sys
import tempfile
import zipfile
from datetime import datetime
from pathlib import Path

SUPPORTED = {".csv", ".tsv", ".txt", ".md", ".log", ".xlsx", ".docx", ".pptx"}
OFFICE = {".xlsx", ".docx", ".pptx"}

KIND_LABEL = {
    "phone": "手机号",
    "id": "身份证号",
    "bank": "银行卡号",
    "email": "邮箱",
    "name": "姓名",
    "address": "地址",
    "wechat": "微信",
    "qq": "QQ号",
    "passport": "证件号",
    "custom": "敏感项",
}

# ---------- 识别规则 ----------

CN_ID_RE = re.compile(
    r"(?<![0-9A-Za-z])([1-9]\d{5}(?:18|19|20)\d{2}(?:0[1-9]|1[0-2])(?:0[1-9]|[12]\d|3[01])\d{3}[0-9Xx])(?![0-9A-Za-z])"
)
PHONE_RE = re.compile(r"(?<![0-9])(?:(?:\+?86)[ -]?)?(1[3-9]\d{9})(?![0-9])")
EMAIL_RE = re.compile(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}")
BANK_RE = re.compile(r"(?<![0-9])(?:\d[ -]?){15,18}\d(?![0-9])")

# 文本里“联系人：张三”这类带标签的中文名（姓名列由表头处理）。
NAME_CONTEXT_RE = re.compile(
    r"(?P<label>姓名|联系人|收件人|收货人|负责人|法人|申请人|户名)(?P<sep>\s*[:：]\s*)(?P<name>[\u4e00-\u9fff·]{2,4})(?![\u4e00-\u9fff])"
)

_ID_WEIGHTS = (7, 9, 10, 5, 8, 4, 2, 1, 6, 3, 7, 9, 10, 5, 8, 4, 2)
_ID_CHECK = "10X98765432"


def valid_cn_id(value: str) -> bool:
    value = value.strip().upper()
    if len(value) != 18 or not value[:17].isdigit() or value[17] not in "0123456789X":
        return False
    total = sum(int(d) * w for d, w in zip(value[:17], _ID_WEIGHTS))
    return _ID_CHECK[total % 11] == value[17]


def luhn_digits(digits: str) -> bool:
    if not digits.isdigit() or not (16 <= len(digits) <= 19):
        return False
    total = 0
    parity = len(digits) % 2
    for i, ch in enumerate(digits):
        n = int(ch)
        if i % 2 == parity:
            n *= 2
            if n > 9:
                n -= 9
        total += n
    return total % 10 == 0


# Header -> kind. Earlier entries win.
HEADER_PATTERNS = [
    ("id", re.compile(r"身份证|证件号码|证件号")),
    ("phone", re.compile(r"手机|电话|联系方式")),
    ("email", re.compile(r"邮箱|e-?mail|邮件地址", re.I)),
    ("bank", re.compile(r"银行卡|银行账号|卡号|收款账号")),
    ("wechat", re.compile(r"微信|wechat|weixin", re.I)),
    ("qq", re.compile(r"^qq|qq号|qq号码|扣扣", re.I)),
    ("passport", re.compile(r"护照|台胞证|军官证|驾驶证")),
    ("address", re.compile(r"地址|住址|住所")),
    ("name", re.compile(r"姓名|名字|联系人|客户名|员工名|收货人|收件人|负责人|法人|申请人")),
]


def header_kind(header: str):
    if not isinstance(header, str):
        return None
    h = header.strip()
    if not h:
        return None
    for kind, pat in HEADER_PATTERNS:
        if pat.search(h):
            return kind
    return None


class Masker:
    """统一的 token 分配器 + 文本掩码器。"""

    def __init__(self):
        self.token_to_raw = {}
        self._by_key = {}
        self._seq = {}
        self.occurrences = {}

    @staticmethod
    def canonical(kind, raw):
        if kind == "phone":
            d = re.sub(r"\D", "", raw)
            return d[-11:]
        if kind == "id":
            return raw.strip().upper()
        if kind == "bank":
            return re.sub(r"\D", "", raw)
        if kind == "email":
            return raw.strip().lower()
        return raw.strip()

    def token_for(self, kind, raw):
        canon = self.canonical(kind, raw)
        key = (kind, canon)
        token = self._by_key.get(key)
        if token is None:
            n = self._seq.get(kind, 0) + 1
            self._seq[kind] = n
            label = KIND_LABEL.get(kind, "敏感项")
            token = "[%s%d]" % (label, n)
            self._by_key[key] = token
            self.token_to_raw[token] = raw
        self.occurrences[kind] = self.occurrences.get(kind, 0) + 1
        return token

    def mask_whole(self, value, kind):
        if value is None:
            return None
        text = str(value)
        if text.strip() == "":
            return value
        return self.token_for(kind, text)

    def mask_text(self, text: str) -> str:
        if not text:
            return text
        candidates = []
        for kind, rx, validator in (
            ("id", CN_ID_RE, valid_cn_id),
            ("phone", PHONE_RE, None),
            ("email", EMAIL_RE, None),
            ("bank", BANK_RE, None),
        ):
            for m in rx.finditer(text):
                raw = m.group(0)
                if kind == "bank" and not luhn_digits(re.sub(r"\D", "", raw)):
                    continue
                if validator is not None and not validator(raw):
                    continue
                candidates.append((m.start(), m.end(), kind, raw))
        if not candidates:
            return text

        candidates.sort(key=lambda x: (x[0], -(x[1] - x[0])))
        chosen = []
        last_end = -1
        for start, end, kind, raw in candidates:
            if start < last_end:
                continue
            chosen.append((start, end, kind, raw))
            last_end = end

        for start, end, kind, raw in reversed(chosen):
            token = self.token_for(kind, raw)
            text = text[:start] + token + text[end:]

        def _name(m):
            return m.group("label") + m.group("sep") + self.token_for("name", m.group("name"))

        return NAME_CONTEXT_RE.sub(_name, text)

    def snapshot(self):
        return dict(self.occurrences)


# ---------- 读文件 ----------

def decode_bytes(data: bytes) -> tuple[str, str]:
    for enc in ("utf-8-sig", "gb18030", "utf-16"):
        try:
            return data.decode(enc), enc
        except UnicodeDecodeError:
            continue
    return data.decode("utf-8", errors="replace"), "utf-8"


def read_text(path: Path) -> str:
    return decode_bytes(path.read_bytes())[0]


# ---------- 各格式处理 ----------

def mask_csv(src: Path, dst: Path, masker: Masker, extra_columns: set[str], tsv: bool = False):
    text = read_text(src)
    if tsv:
        delim = "\t"
    else:
        try:
            delim = csv.Sniffer().sniff(text[:4096]).delimiter
        except Exception:
            delim = ","

    rows = list(csv.reader(io.StringIO(text), delimiter=delim))
    kinds = {}
    if rows:
        for i, h in enumerate(rows[0]):
            k = header_kind(h)
            if k is None and h.strip() in extra_columns:
                k = "custom"
            if k:
                kinds[i] = k

    out_rows = []
    for rno, row in enumerate(rows):
        new = []
        for i, cell in enumerate(row):
            if rno > 0 and i in kinds:
                new.append(masker.mask_whole(cell, kinds[i]))
            else:
                new.append(masker.mask_text(cell))
        out_rows.append(new)

    buf = io.StringIO(newline="")
    w = csv.writer(buf, delimiter=delim, lineterminator="\n")
    w.writerows(out_rows)
    dst.write_text(buf.getvalue(), encoding="utf-8")


def mask_xlsx(src: Path, dst: Path, masker: Masker, extra_columns: set[str]):
    try:
        from openpyxl import load_workbook
    except ImportError:
        raise RuntimeError("处理 xlsx 需要 openpyxl：请先执行 python3 -m pip install openpyxl，或把表另存为 CSV 再试。")

    wb = load_workbook(src, data_only=False)
    try:
        for ws in wb.worksheets:
            kinds_by_col = {}
            header_row = 0
            best = {}
            for rr in range(1, min(ws.max_row or 1, 6) + 1):
                m = {}
                for c in range(1, (ws.max_column or 1) + 1):
                    v = ws.cell(rr, c).value
                    if isinstance(v, str):
                        k = header_kind(v)
                        if k is None and v.strip() in extra_columns:
                            k = "custom"
                        if k:
                            m[c] = k
                if len(m) > len(best):
                    best, header_row = m, rr
            kinds_by_col = best

            for rr in range(header_row + 1, (ws.max_row or 0) + 1):
                for c in range(1, (ws.max_column or 0) + 1):
                    cell = ws.cell(rr, c)
                    v = cell.value
                    if v is None or isinstance(v, (bool,)):
                        continue
                    if isinstance(v, str):
                        if v.startswith("="):
                            continue
                        if c in kinds_by_col:
                            cell.value = masker.mask_whole(v, kinds_by_col[c])
                        else:
                            cell.value = masker.mask_text(v)
                    elif isinstance(v, (int, float)):
                        s = str(v)
                        if len(s) >= 11:
                            m2 = masker.mask_text(s)
                            if m2 != s:
                                cell.value = m2
        wb.save(dst)
    finally:
        wb.close()


def _mask_office_xml(data: bytes, tag: str, masker: Masker) -> bytes:
    """改写 docx 的 <w:t> 或 pptx 的 <a:t> 文本节点。"""
    s = data.decode("utf-8", errors="replace")
    pat = re.compile(r"(<w:t(?:\s[^>]*)?>)(.*?)(</w:t>)", re.S) if tag == "docx" else re.compile(r"(<a:t(?:\s[^>]*)?>)(.*?)(</a:t>)", re.S)

    def repl(m):
        inner = m.group(2)
        text = html.unescape(inner)
        new = masker.mask_text(text)
        if new == text:
            return m.group(0)
        return m.group(1) + html.escape(new, quote=False) + m.group(3)

    s = pat.sub(repl, s)
    return s.encode("utf-8")


def mask_office_zip(src: Path, dst: Path, masker: Masker, tag: str):
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            low = item.filename.lower()
            if tag == "docx" and low.startswith("word/") and low.endswith(".xml"):
                data = _mask_office_xml(data, "docx", masker)
            elif tag == "pptx" and low.startswith("ppt/") and low.endswith(".xml"):
                data = _mask_office_xml(data, "pptx", masker)
            zout.writestr(item, data)


def mask_plain(src: Path, dst: Path, masker: Masker):
    text = read_text(src)
    new = masker.mask_text(text)
    dst.write_text(new, encoding="utf-8")


# ---------- 遍历 / 调度 ----------

def collect_files(inputs: list[str]):
    out = []
    for raw in inputs:
        p = Path(raw).expanduser()
        if p.is_dir():
            for f in sorted(p.rglob("*")):
                if f.is_file() and not any(part.startswith(".") for part in f.relative_to(p).parts):
                    if f.name.startswith("~$"):
                        continue
                    if f.suffix.lower() in SUPPORTED:
                        out.append((f, p))
        elif p.is_file():
            out.append((p, p.parent))
        else:
            print(f"找不到：{p}", file=sys.stderr)
    return out


def process_one(src: Path, dst: Path, masker: Masker, extra_columns: set[str]) -> bool:
    ext = src.suffix.lower()
    dst.parent.mkdir(parents=True, exist_ok=True)
    if ext in (".csv", ".tsv"):
        mask_csv(src, dst, masker, extra_columns, tsv=(ext == ".tsv"))
    elif ext == ".xlsx":
        mask_xlsx(src, dst, masker, extra_columns)
    elif ext == ".docx":
        mask_office_zip(src, dst, masker, "docx")
    elif ext == ".pptx":
        mask_office_zip(src, dst, masker, "pptx")
    elif ext in (".txt", ".md", ".log"):
        mask_plain(src, dst, masker)
    else:
        print(f"跳过（不支持的格式）：{src}", file=sys.stderr)
        return False
    return True


def write_report(path: Path, per_file: dict, start: str, output_dir: Path, total: dict):
    lines = ["# 脱敏报告", "", f"- 时间：{start}", f"- 输出目录：`{output_dir}`", ""]
    lines.append("## 各类敏感信息被替换的次数")
    lines.append("")
    if total:
        for k, v in sorted(total.items(), key=lambda x: -x[1]):
            lines.append(f"- {KIND_LABEL.get(k, k)}：{v} 处")
    else:
        lines.append("- 没有发现规则可识别的敏感信息（不代表原文一定安全）")
    lines += ["", "## 按文件", ""]
    for f, counts in per_file.items():
        small = "、".join(f"{KIND_LABEL.get(k, k)} {v}" for k, v in counts.items()) or "未命中规则"
        lines.append(f"- `{f}` — {small}")
    lines += [
        "",
        "## 请检查",
        "",
        "- 自动识别只能降低风险，不能保证 100%——请打开脱敏副本抽查。",
        "- `映射表`（如果生成了）含原文，**不要**发给 AI、不要上传；只留本地。",
        "- 截图中、图片里的文字不处理；PDF、旧版 .xls/.doc 不直接处理（先转成 xlsx/docx）。",
        "- 姓名、地址按表头识别；表头不标准的，用 `--extra-columns 列名1,列名2` 补。",
    ]
    path.write_text("\n".join(lines) + "\n", encoding="utf-8")


def do_mask(args) -> int:
    outdir = Path(args.output).expanduser()
    extra = {x.strip() for x in (args.extra_columns or "").split(",") if x.strip()}
    files = collect_files(args.inputs)
    if not files:
        print("没有找到可处理的文件。", file=sys.stderr)
        return 2

    masker = Masker()
    per_file = {}
    processed = 0
    start = datetime.now().astimezone().strftime("%Y-%m-%d %H:%M:%S %Z")

    if args.dry_run:
        for f, _base in files:
            before = masker.snapshot()
            try:
                # dry-run 也会走 mask 逻辑，只是不写文件
                tmp = Path(tempfile.gettempdir()) / (".pii-shield-dry-" + f.name)
                if f.suffix.lower() in (".csv", ".tsv"):
                    mask_csv(f, Path(os.devnull) if False else tmp, masker, extra, tsv=(f.suffix.lower() == ".tsv"))
                elif f.suffix.lower() == ".xlsx":
                    mask_xlsx(f, tmp, masker, extra)
                elif f.suffix.lower() == ".docx":
                    mask_office_zip(f, tmp, masker, "docx")
                elif f.suffix.lower() == ".pptx":
                    mask_office_zip(f, tmp, masker, "pptx")
                else:
                    mask_plain(f, tmp, masker)
                try:
                    tmp.unlink(missing_ok=True)
                except TypeError:
                    if tmp.exists():
                        tmp.unlink()
                after = masker.snapshot()
                per_file[str(f)] = {k: after.get(k, 0) - before.get(k, 0) for k in after if after.get(k, 0) > before.get(k, 0)}
            except Exception as e:
                print(f"处理失败 {f}: {e}", file=sys.stderr)
        total = masker.snapshot()
        print("（dry-run，没有写文件）")
        print_report(total)
        return 0

    outdir.mkdir(parents=True, exist_ok=True)
    for f, base in files:
        rel = f.relative_to(base)
        dst = outdir / rel
        before = masker.snapshot()
        try:
            ok = process_one(f, dst, masker, extra)
            if not ok:
                continue
            processed += 1
            after = masker.snapshot()
            per_file[str(rel)] = {k: after.get(k, 0) - before.get(k, 0) for k in after if after.get(k, 0) > before.get(k, 0)}
        except Exception as e:
            print(f"处理失败 {f}: {e}", file=sys.stderr)

    total = masker.snapshot()
    report = outdir / "_脱敏报告.md"
    write_report(report, per_file, start, outdir, total)

    mapping_path = None
    if not args.no_map and masker.token_to_raw:
        mapping_path = outdir / "_还原映射_请勿外发.json"
        mapping_path.write_text(json.dumps({
            "tool": "pii-shield",
            "createdAt": start,
            "warning": "含原文，不要发给 AI、不要上传，仅留本地。",
            "tokens": masker.token_to_raw,
        }, ensure_ascii=False, indent=2), encoding="utf-8")

    print_report(total)
    print(f"\n已处理 {processed} 个文件 → {outdir}")
    print(f"报告：{report}")
    if mapping_path is not None:
        print(f"还原映射表（含原文，勿外发）：{mapping_path}")
    if args.no_map:
        print("已按 --no-map 不生成还原映射表（不可还原）。")
    return 0 if processed else 1


def print_report(total: dict):
    print("替换的敏感信息：")
    if not total:
        print("  （没有命中规则；这不代表原文一定安全）")
        return
    for k, v in sorted(total.items(), key=lambda x: -x[1]):
        print(f"  {KIND_LABEL.get(k, k)}: {v} 处")


def do_restore(args) -> int:
    mp = Path(args.map).expanduser()
    if not mp.is_file():
        print(f"找不到映射表：{mp}", file=sys.stderr)
        return 2
    data = json.loads(mp.read_text(encoding="utf-8"))
    tokens = data.get("tokens", {})
    if not tokens:
        print("映射表里没有 tokens。", file=sys.stderr)
        return 2

    outdir = Path(args.output).expanduser()
    files = collect_files(args.inputs)
    if not files:
        print("没有找到可还原的文件。", file=sys.stderr)
        return 2

    def replace_text(s: str) -> str:
        for token, raw in tokens.items():
            s = s.replace(token, raw)
        return s

    processed = 0
    for f, base in files:
        dst = outdir / f.relative_to(base)
        dst.parent.mkdir(parents=True, exist_ok=True)
        ext = f.suffix.lower()
        try:
            if ext == ".xlsx":
                from openpyxl import load_workbook
                wb = load_workbook(f, data_only=False)
                try:
                    for ws in wb.worksheets:
                        for row in ws.iter_rows():
                            for cell in row:
                                if isinstance(cell.value, str):
                                    cell.value = replace_text(cell.value)
                    wb.save(dst)
                finally:
                    wb.close()
                processed += 1
                continue
            if ext in OFFICE:
                with zipfile.ZipFile(f) as zin, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
                    for item in zin.infolist():
                        data_b = zin.read(item.filename)
                        if item.filename.lower().endswith(".xml"):
                            s = data_b.decode("utf-8", errors="replace")
                            data_b = replace_text(s).encode("utf-8")
                        zout.writestr(item, data_b)
            else:
                s = read_text(f)
                dst.write_text(replace_text(s), encoding="utf-8")
            processed += 1
        except Exception as e:
            print(f"还原失败 {f}: {e}", file=sys.stderr)

    print(f"已还原 {processed} 个文件 → {outdir}")
    return 0 if processed else 1


def main(argv=None) -> int:
    argv = list(sys.argv[1:] if argv is None else argv)
    if argv and argv[0] not in ("mask", "restore") and argv[0] not in ("-h", "--help"):
        argv = ["mask"] + argv

    ap = argparse.ArgumentParser(prog="desensitize.py", description="脱敏小盾：给 AI 前先脱敏")
    sub = ap.add_subparsers(dest="cmd", required=True)

    m = sub.add_parser("mask", help="脱敏文件/目录")
    m.add_argument("inputs", nargs="+")
    m.add_argument("-o", "--output", required=True)
    m.add_argument("--dry-run", action="store_true")
    m.add_argument("--no-map", action="store_true")
    m.add_argument("--extra-columns", default="", help="除默认表头外，额外按整列脱敏的表头，用逗号分隔")

    r = sub.add_parser("restore", help="用映射表还原")
    r.add_argument("inputs", nargs="+")
    r.add_argument("--map", required=True)
    r.add_argument("-o", "--output", required=True)

    args = ap.parse_args(argv)
    if args.cmd == "mask":
        return do_mask(args)
    return do_restore(args)


if __name__ == "__main__":
    raise SystemExit(main())
