# -*- coding: utf-8 -*-
"""把全库每条记录的 <url> 改成 DOI 官方原文地址（doi.org），
原来的官网详情页地址挪到 <url_ncpssd> 作备用。"""
import os
import importlib.util
import re
import xml.etree.ElementTree as ET
from pathlib import Path

APP = Path(__file__).resolve().parent
spec = importlib.util.spec_from_file_location("wx", APP / "文献采集软件.py")
m = importlib.util.module_from_spec(spec)
spec.loader.exec_module(m)

ROOT = Path(os.environ.get("NCPSSD_LIB") or (Path.home() / "文献采集库"))
fixed = no_doi = 0
for p in sorted(ROOT.rglob("articles.xml")):
    try:
        tree = ET.parse(p)
    except Exception:
        continue
    root = tree.getroot()
    changed = False
    for a in root.findall("article"):
        doi = (a.findtext("doi") or "").strip()
        old = (a.findtext("url") or "").strip()
        node = a.find("url")
        if node is None:
            node = ET.SubElement(a, "url")
        if not doi:
            no_doi += 1
            continue
        new = m.doi_url(doi)
        # 老数据：把原来的站内链接存到 url_ncpssd
        if old and "ncpssd.cn" in old and a.find("url_ncpssd") is None:
            n2 = ET.SubElement(a, "url_ncpssd")
            n2.text = old
        if node.text != new:
            node.text = new
            changed = True
        fixed += 1
    if changed:
        try:
            ET.indent(tree, space="  ")
        except Exception:
            pass
        tree.write(p, encoding="utf-8", xml_declaration=True)

print(f"已改写 {fixed} 条记录的原文网址为 doi.org 官方链接（无 DOI {no_doi} 条，按规则本不该存在）")
