# -*- coding: utf-8 -*-
"""全库体检：清掉 XML 里的非法控制字符，修复坏文件，输出体检结果。"""
import os
import re
import shutil
import tempfile
import xml.etree.ElementTree as ET
from pathlib import Path

ROOT = Path(os.environ.get("NCPSSD_LIB") or (Path.home() / "文献采集库"))
CTRL = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]")
BACKUP = Path(tempfile.gettempdir()) / "_xml_backup"

bad, cleaned, ok = [], [], 0
for p in sorted(ROOT.rglob("articles.xml")):
    raw = p.read_text(encoding="utf-8", errors="replace")
    try:
        ET.fromstring(raw)
        ok += 1
        continue
    except ET.ParseError:
        pass
    new = CTRL.sub("", raw)
    if new != raw:
        BACKUP.mkdir(parents=True, exist_ok=True)
        shutil.copy2(p, BACKUP / f"{p.parent.parent.name}__{p.parent.name}.xml")
        p.write_text(new, encoding="utf-8")
        cleaned.append(str(p.relative_to(ROOT)))
    try:
        ET.fromstring(p.read_text(encoding="utf-8"))
    except ET.ParseError as e:
        bad.append((str(p.relative_to(ROOT)), str(e)))
        continue
    ok += 1

print(f"文件总数：{ok + len(cleaned) + len(bad)}｜正常 {ok}｜修复 {len(cleaned)}｜仍坏 {len(bad)}")
for c in cleaned:
    print("  修复", c)
for b, e in bad:
    print("  坏", b, e)
