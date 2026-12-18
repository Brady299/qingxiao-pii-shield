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

ID_RE = re.compile(r"(?<![0-9A-Za-z])(?:\d{17}[0-9Xx]|[1-9]\d{14})(?![0-9A-Za-z])")
PHONE_RE = re.compile(r"(?<![0-9])(?:(?:\+?86)[ -]?)?(1[3-9]\d{9})(?![0-9])")
EMAIL_RE = re.compile(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}")
BANK_RE = re.compile(r"(?<![0-9])(?:\d[ -]?){15,18}\d(?![0-9])")

# 带标签的中文名：“联系人：张三”“姓名 张三”
NAME_CONTEXT_RE = re.compile(
    r"(?P<label>姓名|名字|联系人|收件人|收货人|负责人|法人|申请人|被保险人|投保人|报案人|客户|员工|患者|户名)"
    r"(?P<sep>\s*[:：]\s*|\s+)"
    r"(?P<name>[\u4e00-\u9fff·]{2,4})(?![\u4e00-\u9fff])"
)

# 中文姓名启发式：常见姓 + 常见名字用字。无标签的文本也尽量遮（宁可多遮）。
SURNAMES = set("赵钱孙李周吴郑王冯陈褚卫蒋沈韩杨朱秦尤许何吕施张孔曹严华金魏陶姜戚谢邹喻柏水窦章云苏潘葛奚范彭郎鲁韦昌马苗凤花方俞任袁柳鲍史唐费廉岑薛雷贺倪汤滕殷罗毕郝邬安常乐于时傅皮卞齐康伍余元卜顾孟平黄和穆萧尹姚邵湛汪祁毛禹狄米贝明臧计伏成戴谈宋茅庞熊纪舒屈项祝董梁杜阮蓝闵席季麻强贾路娄危江童颜郭梅盛林刁钟徐邱骆高夏蔡田樊胡凌霍虞万支柯昝管卢莫经房裘缪干解应宗丁宣邓郁单杭洪包诸左石崔吉钮龚程嵇邢滑裴陆荣翁荀羊惠甄曲家封芮羿储靳汲松井段富巫乌焦巴弓牧山谷车侯宓蓬全郗班仰秋仲伊宫宁仇栾暴甘厉戎祖武符刘景詹束龙叶幸司韶郜黎蓟薄印宿白怀蒲邰从鄂索咸籍赖卓蔺屠蒙池乔阴胥能苍双闻莘党翟谭贡劳逄姬申扶堵冉宰郦雍璩桑桂濮牛寿通边扈燕冀郏浦尚农温别庄晏柴瞿阎充慕连茹习宦艾鱼容向古易慎戈廖庾终暨居衡步都耿满弘匡国文寇广禄阙东欧殳沃利蔚越隆师巩聂晁勾敖融冷訾辛阚那简饶空曾毋沙乜养鞠须丰巢关蒯相查后荆红游竺权逯盖益桓公")
COMPOUND_SURNAMES = ("欧阳", "上官", "司马", "诸葛", "东方", "皇甫", "尉迟", "公孙", "慕容", "令狐", "宇文", "司徒", "夏侯", "轩辕", "独孤", "南宫", "闻人")
GIVEN_CHARS = set("伟娜强敏静丽芳军磊洋勇艳杰娟涛明超秀霞平刚桂英玉兰萍红梅燕华建国文志晓小婷婷雪琳峰辉光鹏飞龙鑫宇浩天轩子涵紫萱欣怡梓妍可馨雨桐思远嘉豪俊致远墨博雅琪婉梦诗佳彤若曦晨梓俊熙泽皓宇航欣妍琪一鸣家海春光永德立新生华成荣胜东宁红梅建平丽莉敏鑫婷丹丹丽丽伟伟敏敏建华建新志强志明志刚志勇志伟志恒建军建明新民新华国强国平建国志国志强志远志超玉强国栋国华建文建荣德明德海德胜家栋立新立国永立永明永生永华")
NAME_STOPWORDS = set("时间 方式 方法 方向 方面 公司 服务 相关 客户 资料 问题 需要 可以 这个 那个 已经 进行 开始 通过 通知 说明 情况 内容 电话 地址 手机 身份 银行 邮箱 生日 姓名 本人 我们 他们 她们 大家 上述 如下 以上 以下 其中 其他 因为 所以 但是 如果 或者 并且 及时 到场 前往 办理 提交 材料 证明 说明 申请 理赔 案件 事故 损失 金额 日期 编号 信息 时间 地点 公司 部门 经理 主任 老师 先生 女士 小姐 处理 结果 项目 业务 保险 报案 就医 住院 门诊 医院 医生 病历 诊断 发票 费用 清单 收款 支付 转账 账户 账号".split())

_SURNAME_ALT = "|".join(COMPOUND_SURNAMES) + "|[" + "".join(sorted(SURNAMES)) + "]"
NAME_GUESS_RE = re.compile(r"(?:%s)[%s]{1,2}" % (_SURNAME_ALT, "".join(sorted(GIVEN_CHARS))))
CONTACT_ROLE_RE = re.compile(r"(?:公司|单位)?(?:前台|客服|行政|人事|财务|保安|门卫|司机)")

# 地址：带标签（“住址：望京SOHO”）或含地址关键词的片段
ADDRESS_LABEL_RE = re.compile(
    r"(?P<label>地址|住址|家庭住址|通讯地址|联系地址|收货地址|住所|现住址|居住地)(?P<sep>[：:\s]+)(?P<val>[^\n，,。；;！!？?]{2,120})"
)
ADDRESS_HINT_RE = re.compile(r"[省市区县镇乡村路街巷弄]|大道|小区|大厦|广场|花园|公寓|园区|号楼|号院|单元")
_CLAUSE_RE = re.compile(r"[^\n，。；;、！!？?]+")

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
        for kind, rx in (("id", ID_RE), ("phone", PHONE_RE), ("email", EMAIL_RE), ("bank", BANK_RE)):
            for m in rx.finditer(text):
                candidates.append((m.start(), m.end(), kind, m.group(0)))

        # 地址：整段疑似地址 / “住址：...”后面的值
        for m in _CLAUSE_RE.finditer(text):
            seg = m.group(0)
            if 6 <= len(seg) <= 120 and ADDRESS_HINT_RE.search(seg) and (re.search(r"\d", seg) or len(ADDRESS_HINT_RE.findall(seg)) >= 2):
                candidates.append((m.start(), m.end(), "address", seg))
        for m in ADDRESS_LABEL_RE.finditer(text):
            val = m.group("val").strip()
            if len(val) >= 2:
                candidates.append((m.start("val"), m.end("val"), "address", val))

        # 姓名：启发式（无标签也可命中）+ “公司前台”等联系角色
        for m in NAME_GUESS_RE.finditer(text):
            cand = m.group(0)
            if cand in NAME_STOPWORDS:
                continue
            candidates.append((m.start(), m.end(), "name", cand))
        for m in CONTACT_ROLE_RE.finditer(text):
            candidates.append((m.start(), m.end(), "name", m.group(0)))

        if not candidates:
            return text

        # 最长优先，避免地址里的姓名片段抢先把它切碎
        candidates.sort(key=lambda x: (-(x[1] - x[0]), x[0]))
        chosen = []
        occupied = []
        for c in candidates:
            if all(c[1] <= a or c[0] >= b for a, b in occupied):
                chosen.append(c)
                occupied.append((c[0], c[1]))
        chosen.sort(key=lambda x: x[0])

        for start, end, kind, raw in reversed(chosen):
            token = self.token_for(kind, raw)
            text = text[:start] + token + text[end:]

        # 兜底：上面启发式没抓到的带标签姓名
        def _name(m):
            return m.group("label") + m.group("sep") + self.token_for("name", m.group("name"))

        return NAME_CONTEXT_RE.sub(_name, text)

    def snapshot(self):
        return dict(self.occurrences)


# ---------- 读文件 ----------

def decode_bytes(data: bytes) -> tuple[str, str]:
    if data.startswith(b"\xef\xbb\xbf"):
        return data[3:].decode("utf-8"), "utf-8-sig"
    for enc in ("utf-8", "gb18030", "utf-16"):
        try:
            return data.decode(enc), enc
        except UnicodeDecodeError:
            continue
    return data.decode("utf-8", errors="replace"), "utf-8"


def read_text(path: Path) -> str:
    return decode_bytes(path.read_bytes())[0]


# ---------- 各格式处理 ----------

def mask_csv(src: Path, dst: Path, masker: Masker, extra_columns: set[str], tsv: bool = False):
    text, enc = decode_bytes(src.read_bytes())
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

    nl = "\r\n" if "\r\n" in text else "\n"
    buf = io.StringIO(newline="")
    w = csv.writer(buf, delimiter=delim, lineterminator=nl)
    w.writerows(out_rows)
    dst.write_bytes(buf.getvalue().encode(enc))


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
    text, enc = decode_bytes(src.read_bytes())
    new = masker.mask_text(text)
    dst.write_bytes(new.encode(enc))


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


KIND_ORDER = ["phone", "id", "bank", "email", "name", "address"]


def write_report(path: Path, per_file: dict, start: str, output_dir: Path, total: dict, mapping_path=None):
    lines = ["# 脱敏报告", "", f"- 时间：{start}", f"- 输出目录：`{output_dir}`", ""]
    lines.append("## 各类敏感信息被替换的次数")
    lines.append("")
    missing = []
    for k in KIND_ORDER:
        v = total.get(k, 0)
        lines.append(f"- {KIND_LABEL[k]}：{v} 处")
        if v == 0:
            missing.append(KIND_LABEL[k])
    for k, v in total.items():
        if k not in KIND_ORDER:
            lines.append(f"- {KIND_LABEL.get(k, k)}：{v} 处")
    if missing:
        lines.append("")
        lines.append(f"> **注意：{'、'.join(missing)} 命中 0 处。0 只表示规则没认出来，不代表原文里没有。请对这几类做人工抽查，或补充规则 / 列名后重跑。**")
    lines += ["", "## 按文件", ""]
    for f, counts in per_file.items():
        small = "、".join(f"{KIND_LABEL.get(k, k)} {v}" for k, v in counts.items() if v) or "未命中规则"
        lines.append(f"- `{f}` — {small}")
    lines += [
        "",
        "## 请检查",
        "",
        "- **身份证号和银行卡号不要求校验位有效**：15/18 位身份证号样式、16–19 位银行卡号样式的数字串都会遮掉（宁可多遮）。",
        "- 姓名无标签时是启发式猜测，可能漏也可能过度遮盖；表格里可用 `--extra-columns 列名1,列名2` 指定整列。",
        "- 地址：带「地址/住址」标签的值、或含省市区路号等关键词的片段会整段遮；其他可能漏。",
        "- 自动识别只能降低风险，不能保证 100%——请打开脱敏副本，对照原文抽查未命中的类别。",
        "- 截图中、图片里的文字不处理；PDF、旧版 .xls/.doc 不直接处理（先转 xlsx/docx）。",
        "- 映射表含原文，**不要**发给 AI、不要上传；只留本地。",
    ]
    if mapping_path is not None:
        lines.append(f"- 本次映射表（在副本目录外）：`{mapping_path}`")
    path.write_text("\n".join(lines) + "\n", encoding="utf-8")


def print_report(total: dict):
    print("替换的敏感信息：")
    missing = []
    for k in KIND_ORDER:
        v = total.get(k, 0)
        print(f"  {KIND_LABEL[k]}: {v} 处")
        if v == 0:
            missing.append(KIND_LABEL[k])
    for k, v in total.items():
        if k not in KIND_ORDER:
            print(f"  {KIND_LABEL.get(k, k)}: {v} 处")
    if missing:
        print("  未命中（0 不代表原文没有）：" + "、".join(missing))


def do_mask(args) -> int:
    outdir = Path(args.output).expanduser() if getattr(args, "output", None) else None
    if not args.dry_run and outdir is None:
        print("mask 需要 -o/--output（除非使用 --dry-run）。", file=sys.stderr)
        return 2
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

    mapping_path = None
    if not args.no_map and masker.token_to_raw:
        if getattr(args, "map_out", None):
            mapping_path = Path(args.map_out).expanduser()
        else:
            # 关键：不放在"要外发的副本目录"里，避免和脱敏件一起被发出去
            mapping_path = outdir.resolve().with_name(outdir.name + ".还原映射.json")
        mapping_path.parent.mkdir(parents=True, exist_ok=True)
        mapping_path.write_text(json.dumps({
            "tool": "pii-shield",
            "createdAt": start,
            "warning": "含原文，不要发给 AI、不要上传，仅留本地。",
            "tokens": masker.token_to_raw,
        }, ensure_ascii=False, indent=2), encoding="utf-8")

    report = outdir / "_脱敏报告.md"
    write_report(report, per_file, start, outdir, total, mapping_path)

    print_report(total)
    print(f"\n已处理 {processed} 个文件 → {outdir}")
    print(f"报告：{report}")
    if mapping_path is not None:
        print(f"还原映射表（含原文，勿外发；在副本目录外）：{mapping_path}")
    if args.no_map:
        print("已按 --no-map 不生成还原映射表（不可还原）。")
    return 0 if processed else 1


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
                raw = f.read_bytes()
                text, enc = decode_bytes(raw)
                dst.write_bytes(replace_text(text).encode(enc))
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
    m.add_argument("-o", "--output", help="输出目录（--dry-run 时可省略）")
    m.add_argument("--dry-run", action="store_true")
    m.add_argument("--no-map", action="store_true")
    m.add_argument("--map-out", help="还原映射表的路径（默认写到输出目录旁边的 <输出目录>.还原映射.json，不放进外发副本目录）")
    m.add_argument("--extra-columns", default="", help="除默认表头外，额外按整列脱敏的表头，用逗号分隔")

    r = sub.add_parser("restore", help="用映射表还原")
    r.add_argument("inputs", nargs="+")
    r.add_argument("--map", required=True)
    r.add_argument("-o", "--output", required=True)

    args = ap.parse_args(argv)
    if args.cmd == "mask":
        if not args.dry_run and not args.output:
            ap.error("mask 需要 -o/--output（除非使用 --dry-run）")
        return do_mask(args)
    return do_restore(args)


if __name__ == "__main__":
    raise SystemExit(main())
