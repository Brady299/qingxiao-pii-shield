#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""A small smoke test for 脱敏小盾. Run: python3 tests/test_smoke.py"""
import csv
import json
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path

HERE = Path(__file__).resolve().parent
SCRIPT = HERE.parent / "scripts" / "desensitize.py"


def main():
    tmp = Path(tempfile.mkdtemp(prefix="pii-shield-test-"))
    indir = tmp / "in"
    indir.mkdir()

    # 故意用“校验位不对”的身份证号 / 银行卡号 + 无标签的姓名 + 带地址关键词的地址
    text = (
        "理赔资料：张伟，李娜，王强，公司前台。"
        "身份证号 110105194912310021，银行卡 6222020200112233。"
        "住址 北京市朝阳区建国路88号SOHO现代城A座1001室。"
        "电话 13800138000，邮箱 a@b.com。\r\n"
    )
    (indir / "case.txt").write_bytes(text.encode("utf-8"))

    with open(indir / "list.csv", "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["姓名", "手机号", "邮箱"])
        w.writerow(["李四", "13912345678", "lisi@test.com"])

    with zipfile.ZipFile(indir / "note.docx", "w") as z:
        z.writestr("[Content_Types].xml", '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>')
        z.writestr("word/document.xml", '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>电话 13800138000</w:t></w:r></w:p></w:body></w:document>')

    # 1) dry-run must work WITHOUT -o
    r = subprocess.run([sys.executable, str(SCRIPT), "mask", str(indir), "--dry-run"], capture_output=True, text=True)
    assert r.returncode == 0, (r.stdout, r.stderr)
    assert "身份证号" in r.stdout and "身份证号: 0" not in r.stdout, r.stdout

    # 2) mask
    out = tmp / "out"
    r = subprocess.run([sys.executable, str(SCRIPT), "mask", str(indir), "-o", str(out)], capture_output=True, text=True)
    assert r.returncode == 0, (r.stdout, r.stderr)
    masked = (out / "case.txt").read_bytes().decode("utf-8")
    for secret in ["110105194912310021", "6222020200112233", "张伟", "李娜", "王强", "公司前台", "建国路88号", "13800138000", "a@b.com"]:
        assert secret not in masked, (secret, masked)
    assert "身份证号" in masked or "身份证" in masked  # token exists
    assert "\r\n" in masked  # newline preserved

    # 3) mapping must NOT be inside output dir (avoid sending it with the sanitized copy)
    map_path = tmp / "out.还原映射.json"
    assert map_path.exists(), list(tmp.glob("*"))
    assert not list(out.glob("*映射*")), list(out.glob("*"))
    tokens = json.loads(map_path.read_text(encoding="utf-8"))["tokens"]
    assert any(v == "13800138000" for v in tokens.values())

    # 4) report should list all six categories, including zeros
    report = (out / "_脱敏报告.md").read_text(encoding="utf-8")
    for k in ["手机号", "身份证号", "银行卡号", "邮箱", "姓名", "地址"]:
        assert k in report, k

    # 5) restore must preserve CRLF byte-for-byte for text files
    restored = tmp / "restored"
    r = subprocess.run([sys.executable, str(SCRIPT), "restore", str(out), "--map", str(map_path), "-o", str(restored)], capture_output=True, text=True)
    assert r.returncode == 0, (r.stdout, r.stderr)
    assert (restored / "case.txt").read_bytes() == (indir / "case.txt").read_bytes()

    # 6) docx mask works
    with zipfile.ZipFile(out / "note.docx") as z:
        assert "13800138000" not in z.read("word/document.xml").decode()

    print("OK", tmp)


if __name__ == "__main__":
    main()
