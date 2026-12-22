# -*- coding: utf-8 -*-
"""统计整个 <落库目录>，生成「采集完成报告.txt」。"""
import os
import importlib.util
import json
import xml.etree.ElementTree as ET
from collections import Counter
from datetime import datetime
from pathlib import Path

APP_DIR = Path(__file__).resolve().parent
spec = importlib.util.spec_from_file_location("wx", APP_DIR / "文献采集软件.py")
m = importlib.util.module_from_spec(spec)
spec.loader.exec_module(m)

ROOT = Path(os.environ.get("NCPSSD_LIB") or (Path.home() / "文献采集库"))
OUT = ROOT / "采集完成报告.txt"
topics = m.load_json(APP_DIR / "topics.json", [])
progress = m.load_json(APP_DIR / "progress.json", {})


def read_recs(path):
    out = []
    try:
        for a in ET.parse(path).getroot().findall("article"):
            out.append({
                "title": a.findtext("title") or "",
                "journal": a.findtext("journal") or "",
                "year": a.findtext("year") or "",
                "issue": a.findtext("issue") or "",
                "page": f'{a.findtext("page/startpage") or ""}-{a.findtext("page/endpage") or ""}',
                "authors": [x.text for x in a.findall("authors/author") if x.text],
                "kw": [x.text for x in a.findall("keywords/keyword") if x.text],
                "abstract": a.findtext("abstract") or "",
                "doi": a.findtext("doi") or "",
                "url": a.findtext("url") or "",
                "source": a.findtext("source") or "",
            })
    except Exception:
        pass
    return out


def main():
    L = []
    P = L.append
    P("=" * 78)
    P("国家哲学社会科学文献中心（NCPSSD）题录采集完成报告")
    P(f"生成时间：{datetime.now():%Y-%m-%d %H:%M}")
    P("=" * 78)

    per_topic = []
    all_recs = []
    seen = set()
    files = 0
    total_bytes = 0
    no_url = 0
    for t in topics:
        recs_t = []
        done_n = 0
        for term in t["keywords"]:
            path = ROOT / t["folder"] / m.safe_name(term) / "articles.xml"
            if path.exists():
                files += 1
                total_bytes += path.stat().st_size
                rs = read_recs(path)
                recs_t.extend(rs)
            if progress.get(f'{t["idx"]:02d}|{term}', {}).get("done"):
                done_n += 1
        for r in recs_t:
            k = (r["title"], r["journal"], r["year"], r["issue"], r["page"])
            if k in seen:
                continue
            seen.add(k)
            all_recs.append(r)
        per_topic.append((t, len(recs_t), done_n, len(t["keywords"])))

    P(f"已落库文件：{files} 个 articles.xml（{total_bytes/1024/1024:.1f} MB）")
    P(f"题录合计（含词间重复）：{sum(x[1] for x in per_topic)} 条")
    P(f"去重后唯一文献：{len(all_recs)} 条")
    for r in all_recs:
        if not r["url"]:
            no_url += 1
    P(f"带原始网址：{len(all_recs) - no_url} 条（缺网址 {no_url} 条）")
    P(f"已完成衍生词：{sum(1 for k, v in progress.items() if v.get('done'))} / "
      f"{sum(len(t['keywords']) for t in topics)}")
    P("")
    P("【逐题情况】")
    P(f'{"序号":<4}{"题目":<52}{"词数":>4}{"完成":>5}{"题录数":>8}')
    for t, n, d, k in per_topic:
        P(f'{t["idx"]:02d}  {t["title"][:50]:<50}{k:>4}{d:>5}{n:>8}')

    P("")
    P("【年度分布（去重后）】")
    years = Counter(r["year"] for r in all_recs if r["year"])
    for y, c in years.most_common(30):
        P(f"    {c:>6}  {y}")
    P("")
    P("【期刊分布 Top30】")
    for j, c in Counter(r["journal"] for r in all_recs if r["journal"]).most_common(30):
        P(f"    {c:>6}  {j}")
    P("")
    P("【关键词词频 Top40】")
    kw = Counter()
    for r in all_recs:
        for k in r["kw"]:
            kw[k] += 1
    for k, c in kw.most_common(40):
        P(f"    {c:>6}  {k}")
    P("")
    P("【作者产出 Top30】")
    au = Counter()
    for r in all_recs:
        for a in r["authors"]:
            au[a] += 1
    for a, c in au.most_common(30):
        P(f"    {c:>6}  {a}")
    P("")
    P("【存储位置】")
    P(f"    {ROOT}\\<题目文件夹>\\<衍生词>\\articles.xml")
    P("    每条记录含 title/journal/year/issue/page/authors/keywords/abstract/doi/issn/type/institutions/url/source")
    text = "\n".join(L)
    OUT.write_text(text, encoding="utf-8")
    print(text)
    print(f"\n报告已保存：{OUT}")


if __name__ == "__main__":
    main()
