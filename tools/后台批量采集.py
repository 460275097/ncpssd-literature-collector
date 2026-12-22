# -*- coding: utf-8 -*-
"""后台批量采集器：把 39 个题目的全部衍生词采集落库（多线程、断点续传、可随时中断）。

用法（不需要参数，双击或命令行都能跑）：
    py -3 后台批量采集.py [并发数]

特点：
  · 自动读取 topics.json / progress.json，已采完的词直接跳过；
  · 每个词采完立刻写入 <落库目录>\\<题目>\\<词>\\articles.xml 并更新 progress.json；
  · 每个词、每页都有日志：<落库目录>\\_采集日志.txt ；
  · 想在跑的过程中停下来：在 <落库目录> 里新建一个空文件「_停止采集.txt」即可；
  · 失败（官网 504 重试到底）的词会在最后统一再补采一轮。
"""
import os
import importlib.util
import json
import sys
import threading
import time
import traceback
import xml.etree.ElementTree as ET
from datetime import datetime
from pathlib import Path

APP_DIR = Path(__file__).resolve().parent
spec = importlib.util.spec_from_file_location("wx", APP_DIR / "文献采集软件.py")
m = importlib.util.module_from_spec(spec)
spec.loader.exec_module(m)

ROOT = Path(os.environ.get("NCPSSD_LIB") or (Path.home() / "文献采集库"))
LOG = ROOT / "_采集日志.txt"
STOP = ROOT / "_停止采集.txt"
WORKERS = int(sys.argv[1]) if len(sys.argv) > 1 else 5
MAX_PAGES = 100
PAGE_SIZE = 50
RETRIES = 8

lock = threading.Lock()
progress = m.load_json(APP_DIR / "progress.json", {})
topics = m.load_json(APP_DIR / "topics.json", [])
stats = {"done": 0, "added": 0, "failed": 0, "records": 0}


def log(msg):
    line = f'[{datetime.now():%H:%M:%S}] {msg}'
    with lock:
        try:
            print(line, flush=True)
        except Exception:
            pass
        try:
            with open(LOG, "a", encoding="utf-8") as f:
                f.write(line + "\n")
        except Exception:
            pass


def save_progress():
    with lock:
        m.save_json(APP_DIR / "progress.json", progress)


def file_count(path: Path) -> int:
    try:
        return len(ET.parse(path).getroot().findall("article"))
    except Exception:
        return 0


def term_dir(topic, term):
    return ROOT / topic["folder"] / m.safe_name(term)


def collect_one(topic, term):
    key = f'{topic["idx"]:02d}|{term}'
    path = term_dir(topic, term) / "articles.xml"
    if progress.get(key, {}).get("done") and path.exists():
        return "skip"

    c = m.Collector(PAGE_SIZE, 0.5, RETRIES)
    t0 = time.time()

    def on_page(page, n, accum, err, total):
        if err:
            log(f'   × {key} 第{page}页 {err}')

    rows, pages, total, complete = c.collect(term, MAX_PAGES, "题名/关键词", on_page=on_page)
    if not rows and not complete:
        progress[key] = {"done": False, "pages": pages, "count": 0,
                         "at": datetime.now().isoformat(timespec="seconds")}
        save_progress()
        with lock:
            stats["failed"] += 1
        log(f'   ! {key} 失败（官网无响应），稍后补采')
        return "fail"

    added = cnt = 0
    if rows:
        els = [m.row_to_element(r, term, topic["title"]) for r in rows]
        added, cnt = m.merge_into_file(path, els)
    else:
        cnt = file_count(path)
    progress[key] = {"done": bool(complete), "pages": pages, "count": cnt,
                     "at": datetime.now().isoformat(timespec="seconds")}
    save_progress()
    with lock:
        stats["done"] += 1
        stats["added"] += added
        stats["records"] += cnt
    log(f'   √ {key}：官网 {total} 条 / 取到 {len(rows)} 条，新增 {added}，累计 {cnt}，{pages} 页，{time.time()-t0:.0f}s')
    return "ok"


def worker(tasks, name):
    while True:
        with lock:
            if not tasks:
                return
            topic, term = tasks.pop(0)
        if STOP.exists():
            return
        try:
            collect_one(topic, term)
        except Exception:
            log(f'   !! {name} 处理 {term} 异常：\n{traceback.format_exc()}')


def main():
    ROOT.mkdir(parents=True, exist_ok=True)
    if STOP.exists():
        log("检测到「_停止采集.txt」，本次不启动（删掉该文件再运行）")
        return
    tasks = []
    for t in topics:
        for term in t["keywords"]:
            key = f'{t["idx"]:02d}|{term}'
            p = term_dir(t, term) / "articles.xml"
            if progress.get(key, {}).get("done") and p.exists():
                continue
            tasks.append((t, term))
    total_terms = sum(len(t["keywords"]) for t in topics)
    log("=" * 70)
    log(f'开始批量采集：共 {total_terms} 个衍生词，待采 {len(tasks)} 个，并发 {WORKERS}')
    if not tasks:
        log("全部衍生词都已采完，无需运行。")
        return

    t0 = time.time()
    for rnd in range(1, 4):                     # 三轮：后面几轮补采失败的
        if not tasks or STOP.exists():
            break
        if rnd == 2:
            log(f'—— 第二轮：补采上一轮失败的 {len(tasks)} 个词 ——')
        threads = [threading.Thread(target=worker, args=(tasks, f"W{i+1}"), daemon=True)
                   for i in range(WORKERS)]
        for th in threads:
            th.start()
        for th in threads:
            th.join()
        tasks = [(t, term) for t in topics for term in t["keywords"]
                 if not progress.get(f'{t["idx"]:02d}|{term}', {}).get("done")]
        with lock:
            for t, term in tasks:
                progress.setdefault(f'{t["idx"]:02d}|{term}', {})["done"] = False
        save_progress()

    ok = sum(1 for k, v in progress.items() if v.get("done"))
    log(f'本轮结束：已完成 {ok}/{total_terms} 个词，本次新增 {stats["added"]} 条，'
        f'失败 {stats["failed"]} 个，耗时 {(time.time()-t0)/60:.0f} 分钟')
    if tasks:
        log(f'仍有 {len(tasks)} 个词没采全，再次运行本程序会继续（断点续传）。')


if __name__ == "__main__":
    main()
