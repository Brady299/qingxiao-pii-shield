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
    (indir / "notes.txt").write_text("联系人：张三，电话：13800138000，邮箱 a@b.com\n", encoding="utf-8")
    with open(indir / "list.csv", "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["姓名", "手机号", "邮箱"])
        w.writerow(["李四", "13912345678", "lisi@test.com"])
    # tiny docx
    with zipfile.ZipFile(indir / "note.docx", "w") as z:
        z.writestr("[Content_Types].xml", '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>')
        z.writestr("word/document.xml", '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>电话 13800138000</w:t></w:r></w:p></w:body></w:document>')

    out = tmp / "out"
    r = subprocess.run([sys.executable, str(SCRIPT), "mask", str(indir), "-o", str(out)], capture_output=True, text=True)
    assert r.returncode == 0, r.stderr
    masked = (out / "notes.txt").read_text(encoding="utf-8")
    assert "13800138000" not in masked and "[手机号" in masked, masked
    assert "张三" not in masked, masked
    m = json.loads((out / "_还原映射_请勿外发.json").read_text(encoding="utf-8"))["tokens"]
    assert any(v == "13800138000" for v in m.values())
    with zipfile.ZipFile(out / "note.docx") as z:
        assert "13800138000" not in z.read("word/document.xml").decode()
    restored = tmp / "restored"
    r = subprocess.run([sys.executable, str(SCRIPT), "restore", str(out), "--map", str(out / "_还原映射_请勿外发.json"), "-o", str(restored)], capture_output=True, text=True)
    assert r.returncode == 0, r.stderr
    assert "13800138000" in (restored / "notes.txt").read_text(encoding="utf-8")
    print("OK", tmp)


if __name__ == "__main__":
    main()
