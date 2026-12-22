# -*- coding: utf-8 -*-
"""清库：删除所有没有 DOI 的题录；清理前的原文件先备份到 <落库目录>_备份_清理前。"""
import os
import importlib.util
import shutil
import xml.etree.ElementTree as ET
from pathlib import Path

APP_DIR = Path(__file__).resolve().parent
spec = importlib.util.spec_from_file_location("wx", APP_DIR / "文献采集软件.py")
m = importlib.util.module_from_spec(spec)
spec.loader.exec_module(m)

ROOT = Path(os.environ.get("NCPSSD_LIB") or (Path.home() / "文献采集库"))
BAK = ROOT.parent / (ROOT.name + "_备份_清理前")

before = after = files = kept_files = 0
for p in sorted(ROOT.rglob("articles.xml")):
    raw = p.read_text(encoding="utf-8", errors="replace")
    try:
        root = ET.fromstring(raw)
    except ET.ParseError:
        raw = m.CTRL_CHARS.sub("", raw)
        root = ET.fromstring(raw)
    arts = root.findall("article")
    keep = [a for a in arts if m.has_doi(a)]
    before += len(arts)
    after += len(keep)
    files += 1
    rel = p.relative_to(ROOT)
    dst = BAK / rel
    if not dst.exists():
        dst.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(p, dst)
    if len(keep) == len(arts):
        kept_files += 1
        continue
    new_root = ET.Element("articles")
    for a in keep:
        new_root.append(a)
    tree = ET.ElementTree(new_root)
    try:
        ET.indent(tree, space="  ")
    except Exception:
        pass
    tree.write(p, encoding="utf-8", xml_declaration=True)

print(f"处理文件 {files} 个（其中 {kept_files} 个全部有 DOI，未改动）")
print(f"清理前 {before} 条 → 清理后 {after} 条，删除无 DOI 的 {before - after} 条 "
      f"（保留率 {after / before * 100:.1f}%）")
print(f"原文件备份在：{BAK}")
