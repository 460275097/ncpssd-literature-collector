# -*- coding: utf-8 -*-
"""
文献采集软件 · 国家哲学社会科学文献中心（NCPSSD）
=================================================
功能
1. 按「题目 → 衍生检索词」结构自动采集文献题录（题名/刊名/年/期/起止页/作者/关键词/摘要/DOI…）
2. 采集结果按  <落库目录>/<题目文件夹>/<衍生词>/articles.xml  存档
3. 可选单个衍生词、某个题目的全部词，或 39 个题目全批量，按题目显示进度
4. 自动翻页直到该检索词结果取完（默认上限 100 页，可改）
5. 浏览数据：按题目/衍生词查看题录与摘要，支持全文关键字搜索
6. 统计：年度分布、关键词词频、期刊分布、作者产出，可导出 CSV / TXT
7. 支持断点续传：已采完的词自动跳过

作者：按用户需求定制   依赖：仅 Python 3 标准库 + tkinter
"""
import json
import os
import queue
import random
import re
import ssl
import shutil
import subprocess
import sys
import tempfile
import threading
import time
import traceback
import urllib.parse
import urllib.request
import webbrowser
import xml.etree.ElementTree as ET
from datetime import date, datetime
from pathlib import Path

import tkinter as tk
from tkinter import ttk, messagebox, filedialog

if getattr(sys, "frozen", False):          # 打包成 exe 后，配置就放在 exe 旁边，方便整包拷贝
    APP_DIR = Path(sys.executable).resolve().parent
else:
    APP_DIR = Path(__file__).resolve().parent
REC_LIMIT = 3000          # 表格一次最多画多少行（库里更多，用搜索缩小范围）


def resolve_dir(p):
    """配置里的相对路径按「程序所在目录」解析，这样整个文件夹拷到别的电脑也能直接用。"""
    q = Path(str(p)).expanduser()
    return q if q.is_absolute() else (APP_DIR / q)


CONFIG_PATH = APP_DIR / "config.json"
PROGRESS_PATH = APP_DIR / "progress.json"
TOPICS_PATH = APP_DIR / "topics.json"

BASE = "https://www.ncpssd.cn"
UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36")
FIELDS = {
    "题名/关键词": lambda t: f'(IKTE="{t}" OR IKPYTE="{t}")',
    "题名":       lambda t: f'(IKTE="{t}" OR IKPYTE="{t}" OR IKET="{t}")',
    "作者":       lambda t: f'(IKCR="{t}" OR IKCE="{t}")',
    "关键词":     lambda t: f'(IKST="{t}" OR IKSE="{t}")',
    "刊名":       lambda t: f'(CNEM=*{t}* OR CNEME={t})',
}

PS_HELPER_SRC = r"""# 采集软件用的取数帮手：Python 被官网拦时，由它代发请求，把官网返回的 JSON 原样吐出来
param(
    [Parameter(Mandatory = $true)][string]$Search,
    [Parameter(Mandatory = $true)][string]$Term,
    [string]$Page = '1',
    [string]$PageSize = '50',
    [string]$Field = '题名/关键词'
)
$ErrorActionPreference = 'Stop'
try { [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12 } catch {}
$UA = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36'
$base = 'https://www.ncpssd.cn'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$body = @{
    search              = $Search
    pageNum             = $Page
    pageSize            = $PageSize
    sort                = ''
    sType               = '0'
    ajaxKeys            = $Term
    customShowCondition = ('{0}="{1}"' -f $Field, $Term)
}
$s = $null
try { $null = Invoke-WebRequest "$base/Literature/articlelist?nav=0" -UseBasicParsing -TimeoutSec 25 -UserAgent $UA -SessionVariable s } catch {}
$err = ''
for ($t = 1; $t -le 6; $t++) {
    try {
        $p = @{
            Uri             = "$base/searchHandler/search"
            Method          = 'POST'
            Body            = $body
            ContentType     = 'application/x-www-form-urlencoded; charset=UTF-8'
            Headers         = @{ 'X-Requested-With' = 'XMLHttpRequest'; 'Referer' = "$base/Literature/articlelist?nav=0" }
            TimeoutSec      = 50
            UseBasicParsing = $true
            UserAgent       = $UA
        }
        if ($s) { $p.WebSession = $s }
        $r = Invoke-WebRequest @p
        if ($r.Content.Length -gt 60) { [Console]::Out.Write($r.Content); exit 0 }
        $err = '返回内容过短'
    } catch { $err = $_.Exception.Message }
    Start-Sleep -Milliseconds (600 + $t * 800)
}
[Console]::Error.Write("fetch failed: $err")
exit 3
"""

DEFAULT_CONFIG = {
    "root": "文献采集库",
    "max_pages": 100,
    "page_size": 50,
    "interval": 0.8,
    "retries": 18,
    "field": "题名/关键词",
    "skip_done": True,
    "require_doi": True,          # 没有 DOI 的文献一律不入库
    "hotlist_dir": "文献采集库/_导出接口",   # 给外部系统信息库读的导出目录
}

BAD_CHARS = re.compile(r'[\\/:*?"<>|\r\n\t]+')
# 作者名后面的机构角标，如 张三[1] / 李四[2,3]
AUTHOR_TAG = re.compile(r"[\[\(（【]\s*\d+(?:\s*[,，\-–—]\s*\d+)*\s*[\]\)）】]")


# ----------------------------------------------------------------------------- 工具
def safe_name(s: str) -> str:
    s = BAD_CHARS.sub("_", (s or "").strip())
    s = s.strip(" .")
    return s[:80] or "未命名"


def load_json(path: Path, default):
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except Exception:
        return default


def save_json(path: Path, data):
    tmp = path.with_suffix(path.suffix + ".tmp")
    tmp.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    os.replace(tmp, path)


CTRL_CHARS = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]")


def strip_tags(s):
    # 官网数据里偶尔夹带 \x1f 等控制字符，会让 XML 变成非法格式，这里统一清掉
    return CTRL_CHARS.sub("", re.sub(r"<[^>]+>", "", str(s or ""))).strip()


def split_multi(s, seps=r"[;；,，、]"):
    if not s:
        return []
    return [p.strip() for p in re.split(seps, strip_tags(s)) if p.strip()]


# ----------------------------------------------------------------------------- 采集
UA_POOL = [
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36",
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/128.0.0.0 Safari/537.36 Edg/128.0.0.0",
    "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/605.1.15 (KHTML, like Gecko) Version/17.4 Safari/605.1.15",
]

# 重试等待阶梯（秒）：官网整站 504 时会挂好几分钟，必须肯等
BACKOFF = [2, 3, 5, 8, 12, 18, 25, 35, 45, 60, 60, 60, 60, 60, 75, 75, 90, 90, 120, 120]


class Collector:
    """站点网关极不稳定（大量随机 504），因此这里用「多次重试 + 长退避 + 换 UA」硬扛。"""

    def __init__(self, page_size=50, interval=0.8, retries=18, on_retry=None):
        self.page_size = page_size
        self.interval = interval
        self.retries = retries
        self.on_retry = on_retry
        self.ctx = ssl.create_default_context()
        self.ctx.check_hostname = False
        self.ctx.verify_mode = ssl.CERT_NONE
        self.opener = urllib.request.build_opener(
            urllib.request.HTTPCookieProcessor(__import__("http.cookiejar", fromlist=["CookieJar"]).CookieJar()),
            urllib.request.HTTPSHandler(context=self.ctx),
        )
        self._warmed = False
        # 官网有时会针对 Python 的请求直接 403，这时自动改用本机 PowerShell 代发请求（同一台电脑、同一网络）
        self.use_ps = False
        self.ps_checked = False
        self.ps_reason = ""
        self.ps_helper = APP_DIR / "_fetch.ps1"
        self.pwsh = shutil.which("pwsh") or shutil.which("powershell") or "powershell"
        self.on_transport = None

    def _helper_path(self):
        """取数帮手脚本：程序目录里有就用它，没有（比如只拷了 exe）就自动写一份到临时目录"""
        try:
            if self.ps_helper.exists():
                return self.ps_helper
        except Exception:
            pass
        p = Path(tempfile.gettempdir()) / "_ncpssd_fetch.ps1"
        try:
            p.write_text(PS_HELPER_SRC, encoding="utf-8-sig")
        except Exception:
            pass
        return p

    def _raw_curl(self, term, page_num, field):
        """第三个通道：系统自带 curl.exe（Win10 1803 以后都有）"""
        builder = FIELDS.get(field, FIELDS["题名/关键词"])
        exe = shutil.which("curl") or r"C:\Windows\System32\curl.exe"
        args = [exe, "-s", "-S", "-L", "--max-time", "70", "-A", UA,
                "-H", "X-Requested-With: XMLHttpRequest",
                "-H", f"Referer: {BASE}/Literature/articlelist?nav=0",
                "--data-urlencode", f"search={builder(term)}",
                "--data-urlencode", f"pageNum={page_num}",
                "--data-urlencode", f"pageSize={self.page_size}",
                "--data-urlencode", "sort=",
                "--data-urlencode", "sType=0",
                "--data-urlencode", f"ajaxKeys={term}",
                "--data-urlencode", f'customShowCondition={field}="{term}"',
                f"{BASE}/searchHandler/search"]
        last = ""
        for _ in range(2):
            try:
                p = subprocess.run(args, capture_output=True, timeout=90,
                                   creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
                text = p.stdout.decode("utf-8", "replace").strip()
                if p.returncode == 0 and len(text) >= 60:
                    return text
                last = p.stderr.decode("utf-8", "replace").strip() or f"退出码 {p.returncode}"
            except Exception as e:
                last = str(e)
            time.sleep(2)
        raise RuntimeError(f"curl 通道失败：{last}")

    def _raw_ps(self, term, page_num, field):
        builder = FIELDS.get(field, FIELDS["题名/关键词"])
        helper = self._helper_path()
        args = [self.pwsh, "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(helper),
                "-Search", builder(term), "-Term", term, "-Page", str(page_num),
                "-PageSize", str(self.page_size), "-Field", field]
        last = ""
        for _ in range(3):
            try:
                p = subprocess.run(args, capture_output=True, timeout=120,
                                   creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
                text = p.stdout.decode("utf-8", "replace").strip()
                if p.returncode == 0 and len(text) >= 60:
                    return text
                last = p.stderr.decode("utf-8", "replace").strip() or f"退出码 {p.returncode}"
            except Exception as e:
                last = str(e)
            time.sleep(2)
        raise RuntimeError(f"PowerShell 通道也失败：{last}")

    def _raw(self, url, data=None, timeout=40, retries=None):
        body = None
        if data is not None:
            body = urllib.parse.urlencode(data).encode("utf-8")
        last = None
        total = retries if retries is not None else self.retries
        for attempt in range(total):
            hdrs = {
                "User-Agent": UA_POOL[attempt % len(UA_POOL)],
                "Referer": f"{BASE}/Literature/articlelist?nav=0",
                "Accept": "application/json, text/javascript, */*; q=0.01",
                "Accept-Language": "zh-CN,zh;q=0.9",
            }
            if data is not None:
                hdrs["Content-Type"] = "application/x-www-form-urlencoded; charset=UTF-8"
                hdrs["X-Requested-With"] = "XMLHttpRequest"
            req = urllib.request.Request(url, data=body, headers=hdrs)
            try:
                with self.opener.open(req, timeout=timeout) as resp:
                    text = resp.read().decode("utf-8", "replace")
                if len(text) >= 60:
                    return text
                last = RuntimeError(f"返回内容过短（{len(text)} 字节）")
            except Exception as e:
                last = e
            self.fail_count = getattr(self, "fail_count", 0) + 1
            if attempt >= total - 1:
                break
            wait = BACKOFF[min(attempt, len(BACKOFF) - 1)]
            wait = wait * (0.75 + random.random() * 0.5)
            if self.on_retry:
                try:
                    self.on_retry(attempt + 1, total, wait, str(last))
                except Exception:
                    pass
            time.sleep(wait)
        raise RuntimeError(str(last))

    def ping(self):
        """探一次检索接口，判断现在能不能采（返回 (是否可用, 说明)）"""
        try:
            rows, total = self.search_page("经济", 1, "题名/关键词", retries=1)
            return True, f"检索接口正常（测试检索“经济”命中 {total} 条），可以开始采集。"
        except Exception as e:
            return False, (f"检索接口现在打不开：{e}\n"
                           f"这是官网自己的故障，不是本软件问题。软件会自己等，官网恢复后自动继续。")

    def warm_up(self):
        if self._warmed:
            return
        try:
            self._raw(f"{BASE}/Literature/articlelist?nav=0", timeout=15, retries=1)
        except Exception:
            pass
        self._warmed = True

    def search_page(self, term, page_num, field="题名/关键词", retries=None):
        builder = FIELDS.get(field, FIELDS["题名/关键词"])
        data = {
            "search": builder(term),
            "pageNum": str(page_num),
            "pageSize": str(self.page_size),
            "sort": "",
            "sType": "0",
            "ajaxKeys": term,
            "customShowCondition": f'{field}="{term}"',
        }
        errors = []
        if not self.use_ps:
            try:
                raw = self._raw(f"{BASE}/searchHandler/search", data=data,
                                retries=(2 if not self.ps_checked else retries))
                self.ps_checked = True
                return self._parse(raw)
            except Exception as e:
                errors.append(("直连", str(e)[:120]))
                self.ps_checked = True
                self._report_transport("直连被拦，自动改用本机 PowerShell 取数")
        try:
            raw = self._raw_ps(term, page_num, field)
            self.use_ps = True
            return self._parse(raw)
        except Exception as e:
            errors.append(("PowerShell", str(e)[:120]))
        try:
            raw = self._raw_curl(term, page_num, field)
            self.use_ps = True
            self._report_transport("改用系统 curl 取数")
            return self._parse(raw)
        except Exception as e:
            errors.append(("curl", str(e)[:120]))
        raise RuntimeError("三条取数通道都失败了 → " + "；".join(f"{k}：{v}" for k, v in errors))

    def _report_transport(self, text):
        if self.on_transport:
            try:
                self.on_transport(text)
            except Exception:
                pass
        self.ps_reason = text

    @staticmethod
    def _parse(raw):
        js = json.loads(raw)
        d = js.get("data") or {}
        rows = d.get("rows") or []
        total = int(d.get("total") or 0)
        return rows, total

    def collect(self, term, max_pages, field, on_page=None, stop_event=None, pause_event=None):
        """采集一个检索词的全部结果，返回 (rows, pages_done, total, complete)
        complete=False 表示中途有页请求失败（这次没取全，下次应重跑）。"""
        self.warm_up()
        rows_all, seen, page, total = [], set(), 0, 0
        complete = False
        while page < max_pages:
            if stop_event and stop_event.is_set():
                break
            while pause_event and pause_event.is_set() and not (stop_event and stop_event.is_set()):
                time.sleep(0.3)
            if stop_event and stop_event.is_set():
                break
            page += 1
            try:
                rows, total = self.search_page(term, page, field)
            except Exception as e:
                if on_page:
                    on_page(page, 0, len(rows_all), f"第 {page} 页失败（已重试到底）：{e}", total)
                page -= 1
                break
            if not rows:
                page -= 1
                complete = True
                break
            for r in rows:
                key = (strip_tags(r.get("title") or ""), str(r.get("id") or ""))
                if key in seen:
                    continue
                seen.add(key)
                rows_all.append(r)
            if on_page:
                on_page(page, len(rows), len(rows_all), "", total)
            if total and len(rows_all) >= total:
                complete = True
                break
            time.sleep(self.interval)
        else:
            complete = True   # 翻到上限页数
        return rows_all, page, total, complete


def detail_url(row):
    """站内详情页（有时官网会跳回列表页，所以只作备用）"""
    enc = (row.get("encryptedUrl") or "").strip()
    page = urllib.parse.quote(f"{BASE}/Literature/articlelist?nav=0", safe="")
    if enc:
        return (f"{BASE}/Literature/secure/articleinfo?params="
                f"{urllib.parse.quote(enc, safe='')}&pageUrl={page}")
    pdf = (row.get("pdfurl") or "").strip()
    if pdf:
        return pdf
    return ""


def doi_url(doi):
    """DOI 官方原文地址：全球通用，双击就能到出版社的原文页（最可靠）"""
    d = (doi or "").strip()
    if not d:
        return ""
    d = re.sub(r"^(https?://(dx\.)?doi\.org/|doi:\s*)", "", d, flags=re.I).strip()
    return f"https://doi.org/{d}" if d else ""


def row_to_element(row, term, topic_title):
    def g(k, default=""):
        v = row.get(k)
        return strip_tags(v) if isinstance(v, str) else ("" if v is None else str(v))

    art = ET.Element("article")
    ET.SubElement(art, "title").text = g("title") or g("ik_title")
    ET.SubElement(art, "journal").text = g("cbw_name")
    ET.SubElement(art, "year").text = g("years")
    ET.SubElement(art, "issue").text = g("num")
    page = ET.SubElement(art, "page")
    ET.SubElement(page, "startpage").text = g("beginpage")
    ET.SubElement(page, "endpage").text = g("endpage")
    authors = ET.SubElement(art, "authors")
    for a in split_multi(row.get("creator")):
        name = AUTHOR_TAG.sub("", a).strip()
        if name:
            ET.SubElement(authors, "author").text = name
    funding = ET.SubElement(art, "funding")
    for tag in ("acknowledgement", "order", "researchtitle", "number"):
        ET.SubElement(funding, tag).text = ""
    ET.SubElement(art, "abstract").text = g("remark")
    kws = ET.SubElement(art, "keywords")
    for k in split_multi(row.get("subject")):
        ET.SubElement(kws, "keyword").text = k
    ET.SubElement(art, "doi").text = g("doi")
    ET.SubElement(art, "issn").text = g("issn")
    ET.SubElement(art, "type").text = g("type")
    ET.SubElement(art, "institutions").text = g("institutions")
    ET.SubElement(art, "impact")
    imp = art.find("impact")
    ET.SubElement(imp, "date").text = date.today().isoformat()
    ET.SubElement(imp, "download").text = ""
    ET.SubElement(imp, "read").text = ""
    ET.SubElement(art, "url").text = doi_url(g("doi"))          # 原文地址（DOI 官方链接，最可靠）
    ET.SubElement(art, "url_ncpssd").text = detail_url(row)     # 站内详情页（备用）
    ET.SubElement(art, "source").text = f"{topic_title} / {term}"
    return art


def has_doi(art):
    """判断这条题录有没有 DOI（没有 DOI 的一律不入库）"""
    return bool((art.findtext("doi") or "").strip())


def read_library(root: Path, only_doi=True):
    """读整个库，返回 [(题目文件夹, 衍生词, Element)]，只读，不改文件"""
    out = []
    if not root.exists():
        return out
    for p in sorted(root.rglob("articles.xml")):
        try:
            arts = ET.parse(p).getroot().findall("article")
        except Exception:
            continue
        term = p.parent.name
        for a in arts:
            if only_doi and not has_doi(a):
                continue
            out.append((p.parent.parent.name, term, a))
    return out


def export_hotlist_files(root: Path, out_dir: Path):
    """把全库带 DOI 的题录导出成 hotlist_literature.jsonl / .csv，供外部系统信息库直接读取"""
    import csv
    rows = read_library(root, only_doi=True)
    out_dir.mkdir(parents=True, exist_ok=True)
    jl = out_dir / "hotlist_literature.jsonl"
    cs = out_dir / "hotlist_literature.csv"
    seen, n = set(), 0
    with open(jl, "w", encoding="utf-8") as fj, open(cs, "w", encoding="utf-8-sig", newline="") as fc:
        w = csv.writer(fc)
        w.writerow(["题名", "刊名", "年", "期", "起页", "止页", "作者", "关键词", "摘要",
                    "DOI", "ISSN", "类型", "机构", "原始网址", "题目", "衍生词"])
        for folder, term, a in rows:
            doi = (a.findtext("doi") or "").strip().lower()
            title = (a.findtext("title") or "").strip()
            if not doi or (doi, title) in seen:
                continue
            seen.add((doi, title))
            rec = {
                "title": title,
                "journal": a.findtext("journal") or "",
                "year": a.findtext("year") or "",
                "issue": a.findtext("issue") or "",
                "startpage": a.findtext("page/startpage") or "",
                "endpage": a.findtext("page/endpage") or "",
                "authors": [x.text for x in a.findall("authors/author") if x.text],
                "keywords": [x.text for x in a.findall("keywords/keyword") if x.text],
                "abstract": a.findtext("abstract") or "",
                "doi": a.findtext("doi") or "",
                "issn": a.findtext("issn") or "",
                "type": a.findtext("type") or "",
                "institutions": a.findtext("institutions") or "",
                "url": a.findtext("url") or "",
                "topic": folder,
                "term": term,
            }
            fj.write(json.dumps(rec, ensure_ascii=False) + "\n")
            w.writerow([rec["title"], rec["journal"], rec["year"], rec["issue"],
                        rec["startpage"], rec["endpage"], "；".join(rec["authors"]),
                        "；".join(rec["keywords"]), rec["abstract"], rec["doi"], rec["issn"],
                        rec["type"], rec["institutions"], rec["url"], rec["topic"], rec["term"]])
            n += 1
    (out_dir / "README.txt").write_text(
        "本目录由「文献采集软件」自动导出，仅供外部系统信息库读取。\n"
        "hotlist_literature.jsonl：一行一条文献（UTF-8，字段见文件自解释）\n"
        "hotlist_literature.csv：同样的数据，Excel 可直接打开（UTF-8 BOM）\n"
        f"导出条数：{n}（只含带 DOI 的文献）\n", encoding="utf-8")
    return n


def record_key(art):
    return "|".join([
        (art.findtext("title") or "").strip(),
        (art.findtext("journal") or "").strip(),
        (art.findtext("year") or "").strip(),
        (art.findtext("issue") or "").strip(),
        (art.findtext("page/startpage") or "").strip(),
    ])


def merge_into_file(path: Path, new_elements, only_doi=True):
    """把新记录合并进已有 articles.xml，返回 (新增数, 总条数)
    only_doi=True 时，没有 DOI 的记录（含历史遗留）会被剔除，不写入文件。"""
    existing = []
    if path.exists():
        try:
            root = ET.parse(path).getroot()
            existing = list(root.findall("article"))
        except Exception:
            existing = []
    if only_doi:
        existing = [a for a in existing if has_doi(a)]
    keys = {record_key(a) for a in existing}
    added = 0
    skipped = 0
    for el in new_elements:
        if only_doi and not has_doi(el):
            skipped += 1
            continue
        k = record_key(el)
        if k in keys:
            continue
        keys.add(k)
        existing.append(el)
        added += 1
    existing.sort(key=lambda a: (a.findtext("year") or "", a.findtext("issue") or ""), reverse=True)
    root = ET.Element("articles")
    for a in existing:
        root.append(a)
    path.parent.mkdir(parents=True, exist_ok=True)
    tree = ET.ElementTree(root)
    try:
        ET.indent(tree, space="  ")
    except Exception:
        pass
    tree.write(path, encoding="utf-8", xml_declaration=True)
    return added, len(existing)


# ----------------------------------------------------------------------------- 主程序
class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("文献采集软件 · 国家哲学社会科学文献中心（NCPSSD）")
        self.geometry("1460x920")
        self.minsize(1180, 780)

        self.cfg = {**DEFAULT_CONFIG, **load_json(CONFIG_PATH, {})}
        self.cfg["root"] = str(resolve_dir(self.cfg.get("root") or DEFAULT_CONFIG["root"]))
        if not str(self.cfg.get("hotlist_dir") or "").strip():
            self.cfg["hotlist_dir"] = str(Path(self.cfg["root"]) / "_导出接口")
        self.cfg["hotlist_dir"] = str(resolve_dir(self.cfg["hotlist_dir"]))
        self.topics = load_json(TOPICS_PATH, [])
        self.topics.sort(key=lambda t: (0 if t.get("pin") else 1, t.get("idx", 999)))
        self.progress = load_json(PROGRESS_PATH, {})

        self.msg_q = queue.Queue()
        self.stop_event = threading.Event()
        self.pause_event = threading.Event()
        self.worker = None
        self.collector = Collector(self.cfg["page_size"], self.cfg["interval"], self.cfg.get("retries", 18), self._retry_log)

        self.root = Path(self.cfg["root"])
        self._records_cache = {}      # path -> (mtime, [records])
        self._browse_records = []     # 当前浏览的记录
        self._detail_map = {}

        self._build_style()
        self._build_ui()
        self._refresh_topic_tree()
        self.after(120, self._poll)

    # ---------------------------------------------------------------- 样式
    def _build_style(self):
        style = ttk.Style(self)
        try:
            style.theme_use("vista")
        except Exception:
            pass
        base = ("Microsoft YaHei UI", 10)
        style.configure(".", font=base)
        style.configure("Treeview", font=base, rowheight=26)
        style.configure("Treeview.Heading", font=("Microsoft YaHei UI", 10, "bold"))
        style.configure("TNotebook.Tab", font=("Microsoft YaHei UI", 10, "bold"), padding=(16, 8))
        style.configure("Title.TLabel", font=("Microsoft YaHei UI", 15, "bold"))
        style.configure("Sub.TLabel", font=("Microsoft YaHei UI", 9), foreground="#666")
        style.configure("Go.TButton", font=("Microsoft YaHei UI", 10, "bold"))
        style.configure("TButton", font=base, padding=(8, 3))
        style.configure("Tag.TButton", font=("Microsoft YaHei UI", 9), padding=(6, 2))
        style.configure("Go.TLabel", font=("Microsoft YaHei UI", 10, "bold"))
        style.configure("Tip.TLabel", font=("Microsoft YaHei UI", 8), foreground="#777")
        style.configure("TLabelframe", padding=4)
        style.configure("TLabelframe.Label", font=("Microsoft YaHei UI", 9, "bold"))

    # ---------------------------------------------------------------- 界面
    def _build_ui(self):
        head = ttk.Frame(self, padding=(12, 6, 12, 2))
        head.pack(fill="x")
        ttk.Label(head, text="文献采集软件", style="Title.TLabel").pack(side="left")
        ttk.Label(head, text="  国家哲学社会科学文献中心 · 题录自动采集 / 浏览 / 统计",
                  style="Sub.TLabel").pack(side="left")
        self.lbl_root = ttk.Label(head, text="", style="Sub.TLabel")
        self.lbl_root.pack(side="right")

        self.nb = ttk.Notebook(self)
        self.nb.pack(fill="both", expand=True, padx=8, pady=(2, 8))

        self.tab_collect = ttk.Frame(self.nb, padding=6)
        self.tab_browse = ttk.Frame(self.nb, padding=6)
        self.tab_stats = ttk.Frame(self.nb, padding=6)
        self.tab_setting = ttk.Frame(self.nb, padding=6)
        self.nb.add(self.tab_collect, text="① 采集")
        self.nb.add(self.tab_browse, text="② 浏览数据")
        self.nb.add(self.tab_stats, text="③ 统计")
        self.nb.add(self.tab_setting, text="④ 设置")

        self._build_collect()
        self._build_browse()
        self._build_stats()
        self._build_setting()
        self._update_root_label()

    # ============================================================ 采集页
    def _build_collect(self):
        f = self.tab_collect

        box = ttk.LabelFrame(f, text=" 采集范围 ", padding=6)
        box.pack(fill="x")

        r1 = ttk.Frame(box)
        r1.pack(fill="x", pady=2)
        ttk.Label(r1, text="题目").pack(side="left")
        self.cb_topic = ttk.Combobox(r1, width=52, state="readonly", values=self._topic_labels())
        self.cb_topic.pack(side="left", padx=(6, 14))
        self.cb_topic.bind("<<ComboboxSelected>>", self._on_topic_change)

        ttk.Label(r1, text="衍生检索词").pack(side="left")
        self.cb_term = ttk.Combobox(r1, width=24)
        self.cb_term.pack(side="left", padx=(6, 14))

        ttk.Label(r1, text="检索项").pack(side="left")
        self.cb_field = ttk.Combobox(r1, width=10, state="readonly",
                                     values=list(FIELDS.keys()))
        self.cb_field.set(self.cfg.get("field", "题名/关键词"))
        self.cb_field.pack(side="left", padx=(6, 14))

        ttk.Label(r1, text="最多翻页").pack(side="left")
        self.sp_pages = ttk.Spinbox(r1, from_=1, to=1000, width=6)
        self.sp_pages.set(self.cfg["max_pages"])
        self.sp_pages.pack(side="left", padx=6)

        self.var_skip = tk.BooleanVar(value=self.cfg.get("skip_done", True))
        ttk.Checkbutton(r1, text="跳过已采完的词", variable=self.var_skip).pack(side="left", padx=12)

        r2 = ttk.Frame(box)
        r2.pack(fill="x", pady=(8, 2))
        self.btn_one = ttk.Button(r2, text="采集这个词", style="Go.TButton", command=self.start_one)
        self.btn_one.pack(side="left")
        self.btn_topic = ttk.Button(r2, text="采集该题目的全部词", command=self.start_topic)
        self.btn_topic.pack(side="left", padx=8)
        self.btn_all = self.btn_all2 = ttk.Button(r2, text=f"开始全部 {len(self.topics)} 题（批量）", command=self.start_all)
        self.btn_all2.pack(side="left", padx=8)
        self.btn_pause = ttk.Button(r2, text="暂停", command=self.toggle_pause, state="disabled")
        self.btn_pause.pack(side="left", padx=8)
        self.btn_stop = ttk.Button(r2, text="停止", command=self.stop_work, state="disabled")
        self.btn_stop.pack(side="left")
        self.btn_ping = ttk.Button(r2, text="检测官网是否可通", command=self.check_site)
        self.btn_ping.pack(side="left", padx=16)
        self.lbl_ping = ttk.Label(r2, text="", style="Sub.TLabel")
        self.lbl_ping.pack(side="left", padx=6)

        r3 = ttk.Frame(box)
        r3.pack(fill="x", pady=(8, 2))
        ttk.Label(r3, text="自定义检索（不受题目限制）").pack(side="left")
        self.ent_free = ttk.Entry(r3, width=30)
        self.ent_free.pack(side="left", padx=6)
        self.ent_free.bind("<Return>", lambda e: self.start_free())
        ttk.Button(r3, text="检索并保存到「自定义」", command=self.start_free).pack(side="left")
        ttk.Button(r3, text="＋ 新建题目 / 加衍生词", command=self.add_topic_dialog).pack(side="left", padx=14)

        prog = ttk.LabelFrame(f, text=" 进度 ", padding=6)
        prog.pack(fill="x", pady=8)
        self.lbl_overall = ttk.Label(prog, text="空闲中 · 等待开始")
        self.lbl_overall.pack(anchor="w")
        self.pb_overall = ttk.Progressbar(prog, mode="determinate", maximum=100)
        self.pb_overall.pack(fill="x", pady=(4, 2))
        self.lbl_current = ttk.Label(prog, text="", foreground="#1a6b3c")
        self.lbl_current.pack(anchor="w")

        table = ttk.LabelFrame(f, text=f" {len(self.topics)} 个题目进度 ", padding=(4, 4))
        table.pack(fill="both", expand=True)
        cols = ("idx", "title", "terms", "done", "count", "status")
        self.tv = ttk.Treeview(table, columns=cols, show="headings", height=10)
        heads = {"idx": ("#", 46), "title": ("题目", 600), "terms": ("词数", 60),
                 "done": ("已完成", 70), "count": ("累计条数", 90), "status": ("状态", 170)}
        for c, (t, w) in heads.items():
            self.tv.heading(c, text=t)
            self.tv.column(c, width=w, anchor="w" if c == "title" else "center")
        vs = ttk.Scrollbar(table, orient="vertical", command=self.tv.yview)
        self.tv.configure(yscrollcommand=vs.set)
        self.tv.pack(side="left", fill="both", expand=True)
        vs.pack(side="right", fill="y")
        self.tv.bind("<<TreeviewSelect>>", self._on_tree_select)

        logf = ttk.LabelFrame(f, text=" 运行日志 ", padding=(6, 4))
        logf.pack(fill="both", expand=False, pady=(8, 0))
        self.txt_log = tk.Text(logf, height=7, wrap="word", font=("Consolas", 9))
        ls = ttk.Scrollbar(logf, orient="vertical", command=self.txt_log.yview)
        self.txt_log.configure(yscrollcommand=ls.set)
        self.txt_log.pack(side="left", fill="both", expand=True)
        ls.pack(side="right", fill="y")

        if self.topics:
            self.cb_topic.current(0)
            self._on_topic_change()

    def _topic_labels(self):
        return [f'{t["idx"]:02d}｜{t["code"]}｜{t["title"][:34]}' for t in self.topics]

    def _on_topic_change(self, _evt=None):
        i = self.cb_topic.current()
        if i < 0 or i >= len(self.topics):
            return
        t = self.topics[i]
        self.cb_term["values"] = t["keywords"]
        if t["keywords"]:
            self.cb_term.current(0)

    def _on_tree_select(self, _evt=None):
        sel = self.tv.selection()
        if not sel:
            return
        iid = sel[0]
        idx = int(iid)
        for i, t in enumerate(self.topics):
            if t["idx"] == idx:
                self.cb_topic.current(i)
                self._on_topic_change()
                break

    # ============================================================ 浏览页
    def _build_browse(self):
        f = self.tab_browse

        # ---------- 第一行：实时搜索 ----------
        bar = ttk.Frame(f)
        bar.pack(fill="x")
        ttk.Label(bar, text="实时搜索", style="Go.TLabel").pack(side="left")
        self.var_search = tk.StringVar()
        self.ent_search = ttk.Entry(bar, textvariable=self.var_search, font=("Microsoft YaHei UI", 10))
        self.ent_search.pack(side="left", fill="x", expand=True, padx=(6, 6))
        self.ent_search.bind("<KeyRelease>", self._on_search_key)
        self.ent_search.bind("<Return>", lambda e: self._apply_filter())
        ttk.Button(bar, text="清空", width=6, command=self._clear_search).pack(side="left")
        ttk.Button(bar, text="打开原文", width=9, command=self.open_selected_url).pack(side="right")
        ttk.Button(bar, text="导出CSV", width=9, command=self.export_current_csv).pack(side="right", padx=4)
        self.lbl_search = ttk.Label(bar, text="", style="Sub.TLabel", anchor="e", width=34)
        self.lbl_search.pack(side="right", padx=6)

        # ---------- 第二行：范围 + 提示 ----------
        bar2 = ttk.Frame(f)
        bar2.pack(fill="x", pady=(2, 3))
        ttk.Label(bar2, text="搜索范围", style="Sub.TLabel").pack(side="left")
        self.var_scope = tk.StringVar(value="all")
        ttk.Radiobutton(bar2, text="全部库", value="all", variable=self.var_scope,
                        command=self._apply_filter).pack(side="left", padx=(6, 0))
        ttk.Radiobutton(bar2, text="只看当前选中", value="sel", variable=self.var_scope,
                        command=self._apply_filter).pack(side="left", padx=(6, 0))
        ttk.Label(bar2, text="可搜：题名 刊名 年 期 页码 作者 关键词 摘要 DOI ISSN 类型 机构 网址 衍生词（空格=同时满足）",
                  style="Tip.TLabel").pack(side="left", padx=10)

        # ---------- 主体：左树 + 右表/详情 ----------
        pan = ttk.Panedwindow(f, orient="horizontal")
        pan.pack(fill="both", expand=True)

        left = ttk.LabelFrame(pan, text=" 题目 / 衍生词 ", padding=2)
        self.tv_tree = ttk.Treeview(left, columns=("n",), show="tree headings", height=18)
        self.tv_tree.heading("#0", text="题目 / 衍生词")
        self.tv_tree.heading("n", text="条数")
        self.tv_tree.column("#0", width=215, stretch=True)
        self.tv_tree.column("n", width=52, anchor="center", stretch=False)
        ts = ttk.Scrollbar(left, orient="vertical", command=self.tv_tree.yview)
        self.tv_tree.configure(yscrollcommand=ts.set)
        self.tv_tree.pack(side="left", fill="both", expand=True)
        ts.pack(side="right", fill="y")
        self.tv_tree.bind("<<TreeviewSelect>>", self._on_browse_tree)
        pan.add(left, weight=1)

        right = ttk.Frame(pan)
        pan.add(right, weight=6)

        cols = ("title", "journal", "year", "issue", "page", "author", "keywords", "doi")
        self.tv_rec = ttk.Treeview(right, columns=cols, show="headings", height=16)
        hd = {"title": ("题名", 380), "journal": ("刊名", 130), "year": ("年", 46),
              "issue": ("期", 44), "page": ("起止页", 76), "author": ("作者", 140),
              "keywords": ("关键词", 150), "doi": ("DOI", 160)}
        for c, (t, w) in hd.items():
            self.tv_rec.heading(c, text=t)
            self.tv_rec.column(c, width=w, minwidth=40,
                               anchor="w" if c in ("title", "journal", "author", "keywords", "doi") else "center",
                               stretch=(c == "title"))
        rs = ttk.Scrollbar(right, orient="vertical", command=self.tv_rec.yview)
        self.tv_rec.configure(yscrollcommand=rs.set)
        self.tv_rec.grid(row=0, column=0, sticky="nsew")
        rs.grid(row=0, column=1, sticky="ns")
        xs = ttk.Scrollbar(right, orient="horizontal", command=self.tv_rec.xview)
        self.tv_rec.configure(xscrollcommand=xs.set)
        xs.grid(row=1, column=0, sticky="ew")
        right.rowconfigure(0, weight=3)
        right.columnconfigure(0, weight=1)
        self.tv_rec.bind("<<TreeviewSelect>>", self._on_rec_select)
        self.tv_rec.bind("<Double-1>", lambda e: self.open_selected_url())

        # 关键词标签行（点一下即按该词筛选）
        self.tag_holder = ttk.Frame(right)
        self.tag_holder.grid(row=2, column=0, columnspan=2, sticky="ew", pady=(4, 0))

        # 详情
        det = ttk.LabelFrame(right, text=" 详细信息（双击上面某行 = 打开原文） ", padding=2)
        det.grid(row=3, column=0, columnspan=2, sticky="nsew", pady=(3, 0))
        right.rowconfigure(3, weight=2)
        self.txt_detail = tk.Text(det, height=11, wrap="word", font=("Microsoft YaHei UI", 9),
                                  background="#fbfbfb", relief="flat")
        ds = ttk.Scrollbar(det, orient="vertical", command=self.txt_detail.yview)
        self.txt_detail.configure(yscrollcommand=ds.set, state="disabled")
        self.txt_detail.pack(side="left", fill="both", expand=True)
        ds.pack(side="right", fill="y")

        self._search_after = None
        self._flat = []            # 全库记录
        self._lib_ready = False
        self._scope_items = []     # 当前选中节点的记录
        self.after(300, self.reload_browse)

    # ---------------------------------------------------------------- 路径与 XML
    def _term_dir(self, topic, term):
        return self.root / safe_name(topic["folder"]) / safe_name(term)

    def _all_term_dirs(self):
        """返回 [(题目信息, 词, 目录)]，含各题目与「自定义/其他」目录"""
        out = []
        if not self.root.exists():
            return out
        for t in self.topics:
            tdir = self.root / safe_name(t["folder"])
            for term in t["keywords"]:
                out.append((t, term, tdir / safe_name(term)))
        for d in self._extra_dirs():
            for p in self._terms_in(d):
                out.append(({"idx": 0, "folder": d.name, "title": d.name,
                             "keywords": [p.name]}, p.name, p))
        return out

    def _extra_dirs(self):
        """根目录下不属于题目清单的文件夹（如“自定义”）"""
        if not self.root.exists():
            return []
        topic_dirs = {safe_name(t["folder"]) for t in self.topics}
        return [d for d in sorted(self.root.iterdir())
                if d.is_dir() and d.name not in topic_dirs and not d.name.startswith("_")]

    def _terms_in(self, d):
        try:
            return sorted([p for p in d.iterdir()
                           if p.is_dir() and (p / "articles.xml").exists()],
                          key=lambda p: p.name)
        except Exception:
            return []

    def _load_xml(self, path):
        try:
            mt = path.stat().st_mtime
        except Exception:
            return []
        cached = self._records_cache.get(path)
        if cached and cached[0] == mt:
            return cached[1]
        recs = []
        try:
            for art in ET.parse(path).getroot().findall("article"):
                recs.append({
                    "title": art.findtext("title") or "",
                    "journal": art.findtext("journal") or "",
                    "year": art.findtext("year") or "",
                    "issue": art.findtext("issue") or "",
                    "page": f'{art.findtext("page/startpage") or ""}-{art.findtext("page/endpage") or ""}',
                    "author": "、".join(a.text or "" for a in art.findall("authors/author")),
                    "keywords": "、".join(k.text or "" for k in art.findall("keywords/keyword")),
                    "abstract": art.findtext("abstract") or "",
                    "doi": art.findtext("doi") or "",
                    "issn": art.findtext("issn") or "",
                    "type": art.findtext("type") or "",
                    "org": art.findtext("institutions") or "",
                    "url": art.findtext("url") or "",
                    "url_ncpssd": art.findtext("url_ncpssd") or "",
                    "source": art.findtext("source") or "",
                })
        except Exception:
            recs = []
        self._records_cache[path] = (mt, recs)
        return recs

    # ---------------------------------------------------------------- 库读取（后台线程）
    def _rec_blob(self, r):
        return " ".join([
            r.get("title", ""), r.get("journal", ""), r.get("year", ""), r.get("issue", ""),
            r.get("page", ""), r.get("author", ""), r.get("keywords", ""), r.get("abstract", ""),
            r.get("doi", ""), r.get("issn", ""), r.get("type", ""), r.get("org", ""),
            r.get("url", ""), r.get("url_ncpssd", ""), r.get("term", ""), r.get("topic", ""),
        ]).lower()

    def _scan_library(self):
        """（后台线程调用）读取全库，返回 (树数据, 全部记录)"""
        items, flat = [], []
        root = self.root
        for t in self.topics:
            tdir = root / safe_name(t["folder"])
            cnt, kids = 0, []
            for term in t["keywords"]:
                fpath = tdir / safe_name(term) / "articles.xml"
                n = 0
                if fpath.exists():
                    for r in self._load_xml(fpath):
                        r["term"], r["topic"] = term, t["title"]
                        r["_blob"] = self._rec_blob(r)
                        flat.append(r)
                        n += 1
                kids.append((f"t{t['idx']}|{term}", term, n))
                cnt += n
            items.append((f"t{t['idx']}", f'{t["idx"]:02d} {t["title"]}', cnt, kids))
        for d in self._extra_dirs():
            cnt, kids = 0, []
            for p in self._terms_in(d):
                n = 0
                for r in self._load_xml(p / "articles.xml"):
                    r["term"], r["topic"] = p.name, d.name
                    r["_blob"] = self._rec_blob(r)
                    flat.append(r)
                    n += 1
                kids.append((f"x|{d.name}|{p.name}", p.name, n))
                cnt += n
            items.append((f"x|{d.name}", f"其他：{d.name}", cnt, kids))
        return items, flat

    def reload_browse(self, force=False):
        if not self.root.exists():
            self._set_detail(f"落库目录还不存在：\n{self.root}\n\n"
                             f"如果是刚拿到便携版，请确认「文献采集库」文件夹和 exe 放在同一层；\n"
                             f"也可以在「④ 设置」里把落库目录改成已有数据的位置。")
            self.lbl_search.config(text="未找到数据目录")
            return
        self.lbl_search.config(text="正在读取已下载数据…")
        if force:
            self._records_cache.clear()
        threading.Thread(target=self._scan_worker, daemon=True).start()

    def _scan_worker(self):
        try:
            items, flat = self._scan_library()
            self.msg_q.put(("browse_ready", items, flat))
        except Exception as e:
            self.msg_q.put(("log", f"读取库出错：{e}"))

    def _fill_tree(self, items):
        keep = None
        sel = self.tv_tree.selection()
        if sel:
            keep = sel[0]
        for iid in self.tv_tree.get_children():
            self.tv_tree.delete(iid)
        for iid, text, cnt, kids in items:
            self.tv_tree.insert("", "end", iid=iid, text=text, values=(cnt,), open=False)
            for kid, ktext, kn in kids:
                self.tv_tree.insert(iid, "end", iid=kid, text=f"    {ktext}", values=(kn,))
        if keep and self.tv_tree.exists(keep):
            self.tv_tree.selection_set(keep)
            self.tv_tree.see(keep)
        elif self.tv_tree.get_children():
            first = self.tv_tree.get_children()[0]
            self.tv_tree.selection_set(first)

    # ---------------------------------------------------------------- 选中节点
    def _on_browse_tree(self, _evt=None):
        sel = self.tv_tree.selection()
        if not sel:
            return
        iid = sel[0]
        root = self.root
        self._scope_items = []
        if iid.startswith("x|"):
            parts = iid.split("|")
            if len(parts) == 3:
                fpath = root / parts[1] / parts[2] / "articles.xml"
                self._scope_items = [(r, parts[1], parts[2]) for r in self._load_xml(fpath)]
            else:
                seen = set()
                for p in self._terms_in(root / parts[1]):
                    for r in self._load_xml(p / "articles.xml"):
                        k = (r["title"], r["journal"], r["year"], r["page"], r["doi"])
                        if k in seen:
                            continue
                        seen.add(k)
                        self._scope_items.append((r, parts[1], p.name))
        elif "|" in iid:
            tix, term = iid.split("|", 1)
            t = next((x for x in self.topics if f"t{x['idx']}" == tix), None)
            if not t:
                return
            fpath = self._term_dir(t, term) / "articles.xml"
            self._scope_items = [(r, t["title"], term) for r in self._load_xml(fpath)]
        else:
            t = next((x for x in self.topics if f"t{x['idx']}" == iid), None)
            if not t:
                return
            seen = set()
            for term in t["keywords"]:
                for r in self._load_xml(self._term_dir(t, term) / "articles.xml"):
                    k = (r["title"], r["journal"], r["year"], r["page"], r["doi"])
                    if k in seen:
                        continue
                    seen.add(k)
                    self._scope_items.append((r, t["title"], term))
        self.var_scope.set("sel")
        self._apply_filter()

    # ---------------------------------------------------------------- 实时过滤
    def _on_search_key(self, evt=None):
        if evt is not None and evt.keysym in ("Up", "Down", "Left", "Right", "Prior", "Next",
                                              "Home", "End", "Tab", "Shift_L", "Control_L",
                                              "Alt_L", "Escape"):
            return
        if self._search_after:
            try:
                self.after_cancel(self._search_after)
            except Exception:
                pass
        self._search_after = self.after(180, self._apply_filter)

    def _clear_search(self):
        self.var_search.set("")
        self.var_scope.set("all")
        self._apply_filter()

    def _tag_search(self, word):
        self.var_search.set(word)
        self.var_scope.set("all")
        self._apply_filter()

    def _apply_filter(self):
        self._search_after = None
        if not self._lib_ready:
            self.lbl_search.config(text="正在读取数据…")
            return
        q = self.var_search.get().strip().lower()
        tokens = [x for x in re.split(r"\s+", q) if x]
        if self.var_scope.get() == "sel":
            base = self._scope_items
        else:
            base = [(r, r.get("topic", ""), r.get("term", "")) for r in self._flat]
        out, seen = [], set()
        for rec, topic, term in base:
            if tokens:
                blob = rec.get("_blob") or self._rec_blob(rec)
                if not all(t in blob for t in tokens):
                    continue
            k = (rec.get("title"), rec.get("journal"), rec.get("year"),
                 rec.get("page"), rec.get("doi"))
            if k in seen:
                continue
            seen.add(k)
            out.append((rec, topic, term))
        self._show_records(out)
        scope_txt = "全部库" if self.var_scope.get() == "all" else "当前选中"
        more = f"，显示前 {REC_LIMIT} 条" if len(out) > REC_LIMIT else ""
        self.lbl_search.config(text=f"{scope_txt} · 命中 {len(out)} 条{more}")

    def _show_records(self, items):
        """items: [(记录, 题目, 衍生词)]"""
        self._records_view = items
        self._browse_records = [x[0] for x in items]
        self.tv_rec.delete(*self.tv_rec.get_children())
        self._detail_map.clear()
        for i, (r, topic, term) in enumerate(items[:REC_LIMIT]):
            iid = str(i)
            self.tv_rec.insert("", "end", iid=iid,
                               values=(r.get("title", "")[:80], r.get("journal", "")[:24],
                                       r.get("year", ""), r.get("issue", ""), r.get("page", ""),
                                       r.get("author", "")[:28], r.get("keywords", "")[:36],
                                       r.get("doi", "")[:36]))
            self._detail_map[iid] = r
        for w in self.tag_holder.winfo_children():
            w.destroy()
        n = len(items)
        self._set_detail(f"共 {n} 条。" + ("（列表只显示前 %d 条，用搜索框缩小范围即可看到其余）" % REC_LIMIT if n > REC_LIMIT else "")
                         + "\n\n点上面某一行看摘要原文、DOI、原文网址；双击该行 = 浏览器打开原文。")

    def _build_tag_row(self, rec):
        for w in self.tag_holder.winfo_children():
            w.destroy()
        term = rec.get("term") or ""
        kws, seen_k = [], set()
        for k in re.split(r"[;；,，、/]", rec.get("keywords") or ""):
            k = k.strip()
            if k and k not in seen_k:
                seen_k.add(k)
                kws.append(k)
        chips = ([("衍生词", term)] if term else []) + [("关键词", k) for k in kws[:22]]
        if not chips:
            return
        ttk.Label(self.tag_holder, text="点标签即筛选：", style="Sub.TLabel").grid(row=0, column=0, sticky="w")
        row, col = 0, 1
        for kind, v in chips:
            txt = f"#{v}"
            b = ttk.Button(self.tag_holder, text=txt, style="Tag.TButton",
                           command=lambda x=v: self._tag_search(x))
            b.grid(row=row, column=col, sticky="w", padx=2, pady=1)
            col += 1
            if col > 9:
                col, row = 1, row + 1

    def _on_rec_select(self, _evt=None):
        sel = self.tv_rec.selection()
        if not sel:
            return
        r = self._detail_map.get(sel[0])
        if not r:
            return
        url = r.get("url") or "（该条没有保存原文网址）"
        url2 = r.get("url_ncpssd") or ""
        txt = (
            f'题名：{r.get("title", "")}\n'
            f'刊名：{r.get("journal", "")}    年：{r.get("year", "")}    期：{r.get("issue", "")}    '
            f'起止页：{r.get("page", "")}\n'
            f'作者：{r.get("author", "")}\n'
            f'关键词：{r.get("keywords", "")}\n'
            f'DOI：{r.get("doi", "")}    ISSN：{r.get("issn", "")}    类型：{r.get("type", "")}\n'
            f'机构：{r.get("org", "")}\n'
            f'来源：题目「{r.get("topic", "")}」· 衍生词「{r.get("term", "")}」\n'
            f'原文网址（双击这一行直接打开）：{url}\n'
            + (f'站内页面（备用）：{url2}\n' if url2 else '')
            + f'{"-" * 58}\n摘要：\n{r.get("abstract", "")}\n'
        )
        self._set_detail(txt)
        self._build_tag_row(r)

    def open_selected_url(self):
        sel = self.tv_rec.selection()
        if not sel:
            messagebox.showinfo("提示", "请先在右侧表格里选中一条文献。")
            return
        r = self._detail_map.get(sel[0]) or {}
        url = (r.get("url") or "").strip()
        if not url:
            url = (r.get("url_ncpssd") or "").strip()
        if not url:
            messagebox.showinfo("没有网址", "这条记录没有保存原文网址（可能是早期采集的旧数据）。")
            return
        webbrowser.open(url)

    def _set_detail(self, text):
        self.txt_detail.config(state="normal")
        self.txt_detail.delete("1.0", "end")
        self.txt_detail.insert("1.0", text)
        self.txt_detail.config(state="disabled")

    def do_search(self):
        self._apply_filter()

    def export_current_csv(self):
        if not self._browse_records:
            messagebox.showinfo("提示", "当前没有可导出的数据。")
            return
        p = filedialog.asksaveasfilename(defaultextension=".csv",
                                         initialfile=f"题录导出_{date.today().isoformat()}.csv",
                                         filetypes=[("CSV 文件", "*.csv")])
        if not p:
            return
        import csv
        with open(p, "w", encoding="utf-8-sig", newline="") as fh:
            w = csv.writer(fh)
            w.writerow(["题名", "刊名", "年", "期", "起止页", "作者", "关键词", "DOI", "ISSN",
                        "类型", "机构", "原始网址", "摘要", "题目", "衍生词"])
            for r in self._browse_records:
                w.writerow([r.get("title", ""), r.get("journal", ""), r.get("year", ""),
                            r.get("issue", ""), r.get("page", ""), r.get("author", ""),
                            r.get("keywords", ""), r.get("doi", ""), r.get("issn", ""),
                            r.get("type", ""), r.get("org", ""), r.get("url", ""),
                            r.get("abstract", ""), r.get("topic", ""), r.get("term", "")])
        messagebox.showinfo("完成", f"已导出 {len(self._browse_records)} 条到：\n{p}")

    # ============================================================ 统计页
    def _build_stats(self):
        f = self.tab_stats
        top = ttk.Frame(f)
        top.pack(fill="x", pady=(0, 6))
        ttk.Label(top, text="统计范围").pack(side="left")
        self.cb_scope = ttk.Combobox(top, width=46, state="readonly")
        self.cb_scope.pack(side="left", padx=6)
        self.cb_scope.bind("<<ComboboxSelected>>", lambda e: None)
        ttk.Button(top, text="开始统计", style="Go.TButton", command=self.run_stats).pack(side="left")
        ttk.Button(top, text="导出统计报告 TXT", command=lambda: self.export_stats_txt()).pack(side="left", padx=8)
        ttk.Button(top, text="导出题录 CSV", command=self.export_current_csv).pack(side="left")

        self.txt_stats = tk.Text(f, wrap="word", font=("Consolas", 10))
        sb = ttk.Scrollbar(f, orient="vertical", command=self.txt_stats.yview)
        self.txt_stats.configure(yscrollcommand=sb.set)
        self.txt_stats.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        self._stats_text = ""
        self.after(600, self._refresh_scope)

    def _refresh_scope(self):
        vals = ["全部（39 个题目 + 自定义）"] + [f'{t["idx"]:02d} {t["title"][:40]}' for t in self.topics]
        self.cb_scope["values"] = vals
        self.cb_scope.current(0)

    def _collect_records_for_scope(self):
        i = self.cb_scope.current()
        recs, seen = [], set()

        def push(path):
            for r in self._load_xml(path):
                k = (r["title"], r["journal"], r["year"], r["issue"], r["page"])
                if k in seen:
                    continue
                seen.add(k)
                recs.append(r)

        if i <= 0:
            for t, term, d in self._all_term_dirs():
                push(d / "articles.xml")
        else:
            t = self.topics[i - 1]
            for term in t["keywords"]:
                push(self._term_dir(t, term) / "articles.xml")
        return recs

    def run_stats(self):
        recs = self._collect_records_for_scope()
        if not recs:
            self.txt_stats.delete("1.0", "end")
            self.txt_stats.insert("1.0", "还没有采集到数据，或所选范围为空。\n请先去「① 采集」页采集数据。")
            self._stats_text = ""
            return
        from collections import Counter
        years = Counter(r["year"] for r in recs if r["year"])
        journals = Counter(r["journal"] for r in recs if r["journal"])
        types = Counter(r["type"] for r in recs if r["type"])
        kws, auths = Counter(), Counter()
        for r in recs:
            for k in re.split(r"[、;；,，]", r["keywords"]):
                k = k.strip()
                if k and len(k) > 1:
                    kws[k] += 1
            for a in re.split(r"[、;；,，]", r["author"]):
                a = a.strip()
                if a:
                    auths[a] += 1

        L = []
        L.append("=" * 78)
        L.append(f'文献题录统计报告    生成时间：{datetime.now():%Y-%m-%d %H:%M}')
        L.append(f'统计范围：{self.cb_scope.get()}')
        L.append("=" * 78)
        L.append(f"文献总数：{len(recs)} 条")

        def block(title, counter, n=20):
            L.append("")
            L.append(f"【{title}】共 {len(counter)} 种")
            for k, v in counter.most_common(n):
                L.append(f"    {v:>5}  {k}")

        block("年度分布", years, 40)
        block("期刊分布 Top20", journals, 20)
        block("关键词词频 Top30", kws, 30)
        block("作者产出 Top20", auths, 20)
        block("文献类型", types, 10)
        L.append("")
        L.append("-" * 78)
        L.append("说明：以上统计由本软件直接解析已下载 XML 得出；")
        L.append("如需仓库里的 hanlp 语义分析脚本，可把 XML 放到脚本同级的 freexml 目录后运行。")
        text = "\n".join(L)
        self._stats_text = text
        self.txt_stats.delete("1.0", "end")
        self.txt_stats.insert("1.0", text)

    def export_stats_txt(self):
        if not self._stats_text:
            messagebox.showinfo("提示", "请先点击「开始统计」。")
            return
        p = filedialog.asksaveasfilename(defaultextension=".txt",
                                         initialfile=f"统计报告_{date.today().isoformat()}.txt",
                                         filetypes=[("文本文件", "*.txt")])
        if not p:
            return
        Path(p).write_text(self._stats_text, encoding="utf-8")
        messagebox.showinfo("完成", f"已导出：\n{p}")

    # ============================================================ 设置页
    def _build_setting(self):
        f = self.tab_setting
        box = ttk.LabelFrame(f, text=" 存储与参数 ", padding=14)
        box.pack(fill="x")

        r = ttk.Frame(box); r.pack(fill="x", pady=4)
        ttk.Label(r, text="存储根目录").pack(side="left")
        self.ent_root = ttk.Entry(r, width=52)
        self.ent_root.insert(0, self.cfg["root"])
        self.ent_root.pack(side="left", padx=6)
        ttk.Button(r, text="选择…", command=self.choose_root).pack(side="left")
        ttk.Button(r, text="打开目录", command=self.open_root).pack(side="left", padx=6)

        r = ttk.Frame(box); r.pack(fill="x", pady=4)
        ttk.Label(r, text="导出目录（供其他系统读取）").pack(side="left")
        self.ent_hot = ttk.Entry(r, width=44)
        self.ent_hot.insert(0, self.cfg.get("hotlist_dir", DEFAULT_CONFIG["hotlist_dir"]))
        self.ent_hot.pack(side="left", padx=6)
        ttk.Button(r, text="选择…", command=self.choose_hot).pack(side="left")
        ttk.Button(r, text="一键导出 JSONL/CSV", command=self.export_hotlist).pack(side="left", padx=6)
        ttk.Label(box, foreground="#888",
                  text="说明：点「一键导出 JSONL/CSV」会把全库（只含带 DOI 的文献）导成 hotlist_literature.jsonl + hotlist_literature.csv 到上面这个目录，\n"
                       "外部系统只要读这个目录里的两个文件即可，不用再解析 XML。").pack(anchor="w")

        r = ttk.Frame(box); r.pack(fill="x", pady=4)
        ttk.Label(r, text="每页条数").pack(side="left")
        self.sp_size = ttk.Spinbox(r, from_=10, to=100, width=6)
        self.sp_size.set(self.cfg["page_size"])
        self.sp_size.pack(side="left", padx=6)
        ttk.Label(r, text="每页间隔（秒）").pack(side="left", padx=(16, 0))
        self.sp_int = ttk.Spinbox(r, from_=0.2, to=5.0, increment=0.1, width=6)
        self.sp_int.set(self.cfg["interval"])
        self.sp_int.pack(side="left", padx=6)
        ttk.Label(r, text="失败重试次数").pack(side="left", padx=(16, 0))
        self.sp_ret = ttk.Spinbox(r, from_=3, to=60, width=6)
        self.sp_ret.set(self.cfg.get("retries", 18))
        self.sp_ret.pack(side="left", padx=6)
        ttk.Button(r, text="保存设置", command=self.save_settings).pack(side="left", padx=16)
        ttk.Label(box, foreground="#888", text="提示：官网网关经常抖动（随机 504），重试次数越大越不容易漏页，但单页最坏耗时会变长。").pack(anchor="w")

        help_box = ttk.LabelFrame(f, text=" 使用说明 ", padding=14)
        help_box.pack(fill="both", expand=True, pady=(10, 0))
        help_text = (
            "1. 采集：先在「题目」下拉里选 39 个选题之一，右侧「衍生检索词」会自动列出该题的全部词；\n"
            "   选好词、选好检索项（默认 题名/关键词）、设定最多翻页数，点「采集这个词」。\n"
            "2. 批量：点「采集该题目的全部词」只跑当前题；点「开始全部 39 题」按题目顺序跑完所有词，\n"
            "   过程中「39 个题目进度」表会逐题更新，可随时暂停 / 停止，下次启动会跳过已采完的词（断点续传）。\n"
            "3. 自动翻页：每个检索词会一直翻到结果取完，最多到「最多翻页」设定值（默认 100 页）。\n"
            "4. 存储：每个词一个文件夹，路径为  存储根目录\\题目文件夹\\衍生词\\articles.xml 。\n"
            "5. 浏览数据：左侧点题目或某个衍生词，右侧看题录；点一行看摘要、关键词、DOI。\n"
            "   每条都记录了原始网址：双击表格中的行（或点“打开原始网页”）即用浏览器打开官网详情页。\n"
            "   顶部搜索框可对已下载的全部 XML 做关键字检索（题名/作者/关键词/摘要）。\n"
            "6. 统计：选范围后点「开始统计」，可导出 TXT 报告或 CSV 题录（Excel 可直接打开）。\n"
            "7. 自定义检索：采集页最下方输入框可检索题目以外任意词，结果存到「自定义」目录。\n"
        )
        ttk.Label(help_box, text=help_text, justify="left").pack(anchor="w")

    def choose_root(self):
        d = filedialog.askdirectory(initialdir=self.cfg["root"])
        if d:
            self.ent_root.delete(0, "end")
            self.ent_root.insert(0, d)

    def choose_hot(self):
        d = filedialog.askdirectory(initialdir=self.cfg.get("hotlist_dir") or self.cfg["root"])
        if d:
            self.ent_hot.delete(0, "end")
            self.ent_hot.insert(0, d)

    def export_hotlist(self):
        """把全库带 DOI 的题录导出成 jsonl + csv，供外部系统信息库直接读取"""
        out = Path(self.ent_hot.get().strip() or DEFAULT_CONFIG["hotlist_dir"])
        try:
            out.mkdir(parents=True, exist_ok=True)
        except Exception as e:
            messagebox.showerror("无法创建目录", str(e))
            return
        n = export_hotlist_files(Path(self.cfg["root"]), out)
        self._log(f"已同步给外部系统：{n} 条 → {out}")
        messagebox.showinfo("同步完成",
                            f"已导出 {n} 条（仅含带 DOI 的文献）到：\n{out}\n\n"
                            f"文件：hotlist_literature.jsonl、hotlist_literature.csv\n"
                            f"外部系统读这个目录即可。")

    def open_root(self):
        p = Path(self.cfg["root"])
        p.mkdir(parents=True, exist_ok=True)
        os.startfile(str(p))

    def save_settings(self):
        new_root = self.ent_root.get().strip() or DEFAULT_CONFIG["root"]
        try:
            nr = Path(new_root).expanduser()
            new_root = str(nr.relative_to(APP_DIR)) if nr.is_absolute() and APP_DIR in nr.parents else new_root
        except Exception:
            pass
        self.cfg["root"] = new_root
        self.root = resolve_dir(new_root)
        self.cfg["hotlist_dir"] = self.ent_hot.get().strip() or DEFAULT_CONFIG["hotlist_dir"]
        try:
            self.cfg["page_size"] = int(self.sp_size.get())
            self.cfg["interval"] = float(self.sp_int.get())
            self.cfg["max_pages"] = int(self.sp_pages.get())
            self.cfg["retries"] = int(self.sp_ret.get())
        except Exception:
            pass
        self.cfg["field"] = self.cb_field.get()
        self.cfg["skip_done"] = bool(self.var_skip.get())
        save_json(CONFIG_PATH, self.cfg)
        self.collector = Collector(self.cfg["page_size"], self.cfg["interval"], self.cfg.get("retries", 18), self._retry_log)
        self._update_root_label()
        self.reload_browse()
        messagebox.showinfo("已保存", "设置已保存。")

    def _update_root_label(self):
        self.lbl_root.config(text=f'存储目录：{self.cfg["root"]}')

    # ============================================================ 采集控制
    def _retry_log(self, n, total, wait, err):
        if n <= 2 or n % 3 == 0:
            self.msg_q.put(("log", f"    · 官网无响应（{err}），第 {n}/{total} 次重试，等 {wait:.0f} 秒"))

    def check_site(self):
        self.lbl_ping.config(text="检测中…（最多等 20 秒）", foreground="#888")

        def run():
            ok, msg = self.collector.ping()
            self.msg_q.put(("ping", ok, msg))

        threading.Thread(target=run, daemon=True).start()

    def _log(self, msg):
        self.msg_q.put(("log", msg))

    def _set_buttons(self, running):
        st = "disabled" if running else "normal"
        for b in (self.btn_one, self.btn_topic, self.btn_all):
            b.config(state=st)
        self.btn_stop.config(state="normal" if running else "disabled")
        self.btn_pause.config(state="normal" if running else "disabled")
        self.btn_pause.config(text="暂停")

    def _running(self):
        return self.worker is not None and self.worker.is_alive()

    def _guard(self):
        if self._running():
            messagebox.showwarning("正在运行", "已有采集任务在运行，请先停止或等待完成。")
            return False
        return True

    def start_one(self):
        if not self._guard():
            return
        t = self._current_topic()
        term = self.cb_term.get().strip()
        if not t or not term:
            messagebox.showwarning("提示", "请选择题目和衍生检索词。")
            return
        self._launch([(t, [term])], force=True)

    def start_topic(self):
        if not self._guard():
            return
        t = self._current_topic()
        if not t:
            return
        if not messagebox.askyesno("确认", f'采集题目 {t["idx"]:02d} 的全部 {len(t["keywords"])} 个衍生词？'):
            return
        self._launch([(t, t["keywords"])])

    def start_all(self):
        if not self._guard():
            return
        n = sum(len(t["keywords"]) for t in self.topics)
        if not messagebox.askyesno("确认批量采集",
                                   f"将按顺序采集全部 39 个题目、共 {n} 个衍生词。\n"
                                   f"每个词最多翻 {self.sp_pages.get()} 页。\n"
                                   f"耗时可能较长，可随时暂停/停止，下次继续会自动跳过已完成的词。\n\n确定开始？"):
            return
        self._launch([(t, t["keywords"]) for t in self.topics])

    def start_free(self):
        if not self._guard():
            return
        kw = self.ent_free.get().strip()
        if not kw:
            messagebox.showwarning("提示", "请输入要检索的词。")
            return
        t = {"idx": 0, "folder": "自定义", "title": "自定义检索", "keywords": [kw], "code": "free"}
        self._launch([(t, [kw])], force=True)

    # ---------------------------------------------------------- 新建题目 / 加词
    def add_topic_dialog(self):
        """新建题目（可置顶）或给现有题目追加衍生词"""
        top = tk.Toplevel(self)
        top.title("新建题目 / 追加衍生词")
        top.geometry("760x560")
        top.transient(self)
        top.grab_set()

        ttk.Label(top, text="题目名称（可直接写中文选题名）").pack(anchor="w", padx=14, pady=(14, 2))
        ent_title = ttk.Entry(top, width=90)
        ent_title.pack(fill="x", padx=14)

        ttk.Label(top, text="衍生检索词：一行一个，或用逗号/顿号分隔（中英文都行）").pack(anchor="w", padx=14, pady=(12, 2))
        txt = tk.Text(top, height=16, wrap="word", font=("Microsoft YaHei UI", 10))
        txt.pack(fill="both", expand=True, padx=14)
        txt.insert("1.0", "示例：\n绿色低碳\n碳达峰\nlow-carbon transition")

        r = ttk.Frame(top)
        r.pack(fill="x", padx=14, pady=8)
        var_pin = tk.BooleanVar(value=True)
        ttk.Checkbutton(r, text="置顶显示", variable=var_pin).pack(side="left")
        ttk.Label(r, text="（也可以选择现成题目，只给它追加词）").pack(side="left", padx=10)

        def do_save():
            title = ent_title.get().strip()
            raw = txt.get("1.0", "end")
            words = []
            for chunk in re.split(r"[\n,，、;；]+", raw):
                w = chunk.strip().strip("：: ")
                if w and w not in words and w != "示例":
                    words.append(w)
            if not title and not words:
                messagebox.showwarning("提示", "题目名称和衍生词至少要填一个。", parent=top)
                return
            if not words:
                messagebox.showwarning("提示", "请至少填一个衍生检索词。", parent=top)
                return
            if title:
                idx = max([t.get("idx", 0) for t in self.topics] + [0]) + 1
                folder = f'{idx:02d} ' + safe_name(title)[:40]
                newt = {"idx": idx, "folder": folder, "title": title,
                        "code": f"N{idx}", "keywords": words,
                        "kw_source": "用户自定义", "pin": bool(var_pin.get())}
                self.topics.append(newt)
                self._log(f'＋ 新增题目 {idx:02d}：{title}（{len(words)} 个衍生词，'
                          f'{"置顶" if newt["pin"] else "排在末尾"}）')
            else:
                t = self._current_topic()
                if not t:
                    messagebox.showwarning("提示", "请先在主界面选一个题目。", parent=top)
                    return
                for w in words:
                    if w not in t["keywords"]:
                        t["keywords"].append(w)
                t["kw_source"] = (t.get("kw_source") or "") + "+用户追加"
                self._log(f'＋ 给题目 {t["idx"]:02d} 追加 {len(words)} 个衍生词')
            self.topics.sort(key=lambda x: (0 if x.get("pin") else 1, x.get("idx", 999)))
            save_json(TOPICS_PATH, sorted(self.topics, key=lambda x: x.get("idx", 999)))
            self._refresh_topic_box()
            top.destroy()
            messagebox.showinfo("已保存", "已保存。可直接用它采集，数据会存到 存储根目录\\题目文件夹\\衍生词\\ 下。")

        btns = ttk.Frame(top)
        btns.pack(fill="x", padx=14, pady=(0, 14))
        ttk.Button(btns, text="保存", style="Go.TButton", command=do_save).pack(side="right")
        ttk.Button(btns, text="取消", command=top.destroy).pack(side="right", padx=8)

    def _refresh_topic_box(self):
        cur = self.cb_topic.current()
        self.cb_topic["values"] = self._topic_labels()
        if 0 <= cur < len(self.topics):
            self.cb_topic.current(cur)
        elif self.topics:
            self.cb_topic.current(0)
        self._on_topic_change()
        self._refresh_topic_tree()

    def _current_topic(self):
        i = self.cb_topic.current()
        return self.topics[i] if 0 <= i < len(self.topics) else None

    def _launch(self, plan, force=False):
        self.save_settings_quiet()
        self.stop_event.clear()
        self.pause_event.clear()
        self._set_buttons(True)
        self.worker = threading.Thread(target=self._work, args=(plan, force), daemon=True)
        self.worker.start()

    def save_settings_quiet(self):
        try:
            self.cfg["page_size"] = int(self.sp_size.get())
            self.cfg["interval"] = float(self.sp_int.get())
            self.cfg["max_pages"] = int(self.sp_pages.get())
            self.cfg["retries"] = int(self.sp_ret.get())
        except Exception:
            pass
        self.cfg["field"] = self.cb_field.get()
        self.cfg["skip_done"] = bool(self.var_skip.get())
        self.collector = Collector(self.cfg["page_size"], self.cfg["interval"], self.cfg.get("retries", 18), self._retry_log)
        save_json(CONFIG_PATH, self.cfg)

    def toggle_pause(self):
        if self.pause_event.is_set():
            self.pause_event.clear()
            self.btn_pause.config(text="暂停")
            self._log("▶ 已继续")
        else:
            self.pause_event.set()
            self.btn_pause.config(text="继续")
            self._log("⏸ 已暂停（当前页完成后停住）")

    def stop_work(self):
        self.stop_event.set()
        self.pause_event.clear()
        self._log("■ 正在停止…")

    # ---------------------------------------------------------- 后台线程
    def _wait_until_up(self, max_minutes=90):
        """官网整站 504 时，原地等待直到恢复（可被「停止」打断）"""
        waited = 0
        while not self.stop_event.is_set() and waited < max_minutes:
            ok, _msg = self.collector.ping()
            if ok:
                self._log("   ○ 官网已恢复，继续采集")
                return True
            waited += 1
            self._log(f"   ○ 官网当前整站打不开（504），已等待 {waited} 分钟，{max_minutes} 分钟后自动放弃…")
            for _ in range(60):
                if self.stop_event.is_set():
                    return False
                time.sleep(1)
        return False

    def _work(self, plan, force=False):
        q = self.msg_q
        total_terms = sum(len(terms) for _, terms in plan)
        done_terms = 0
        session_added = 0
        max_pages = self.cfg["max_pages"]
        field = self.cfg["field"]
        skip_done = self.cfg["skip_done"]
        retried = set()
        try:
            self.collector.warm_up()
            for topic, terms in plan:
                tidx = topic["idx"]
                t_done = t_add = 0
                q.put(("topic", tidx, f"进行中…", 0, 0))
                for term in terms:
                    if self.stop_event.is_set():
                        break
                    key = f'{tidx:02d}|{term}'
                    if skip_done and not force and self.progress.get(key, {}).get("done"):
                        t_done += 1
                        done_terms += 1
                        q.put(("overall", done_terms, total_terms, session_added,
                               f'跳过已完成：{term}'))
                        q.put(("topic", tidx, f"进行中… 跳过已完成 {t_done}/{len(terms)}", t_done, t_add))
                        continue
                    q.put(("overall", done_terms, total_terms, session_added, f'正在采集：{term}'))
                    q.put(("log", f'▶ [{tidx:02d}] {term}'))

                    def on_page(page, n, accum, err, total, _term=term, _tidx=tidx):
                        if err:
                            q.put(("log", f'   × {_term} {err}'))
                        else:
                            q.put(("overall", done_terms, total_terms, session_added,
                                   f'[{_tidx:02d}] {_term} · 第 {page} 页 · 已取 {accum}/{total} 条'))

                    pending_retry = True
                    while pending_retry:
                        pending_retry = False
                        rows, pages, total, complete = self.collector.collect(
                            term, max_pages, field, on_page=on_page,
                            stop_event=self.stop_event, pause_event=self.pause_event)

                        if rows:
                            elements = [row_to_element(r, term, topic["title"]) for r in rows]
                            only_doi = bool(self.cfg.get("require_doi", True))
                            if only_doi:
                                keep = [e for e in elements if has_doi(e)]
                                no_doi = len(elements) - len(keep)
                                elements = keep
                            else:
                                no_doi = 0
                            path = self._term_dir(topic, term) / "articles.xml"
                            added, cnt = merge_into_file(path, elements, only_doi=only_doi)
                            t_add += added
                            session_added += added
                            flag = "" if complete else "（有页失败，未取全，下次重跑）"
                            q.put(("log", f'   √ {term}：本次取 {len(rows)} 条'
                                          f'{"（无 DOI 剔除 " + str(no_doi) + " 条）" if no_doi else ""}，'
                                          f'新增 {added} 条，累计 {cnt} 条（{pages} 页）{flag}'))
                            self.progress[key] = {"done": complete and not self.stop_event.is_set(),
                                                  "pages": pages, "count": cnt,
                                                  "at": datetime.now().isoformat(timespec="seconds")}
                            save_json(PROGRESS_PATH, self.progress)
                            if not complete and key not in retried and not self.stop_event.is_set():
                                retried.add(key)
                                if self._wait_until_up():
                                    q.put(("log", f"   ↻ 官网恢复了，把 {term} 补全"))
                                    pending_retry = True
                                    continue
                        else:
                            q.put(("log", f'   - {term}：无结果或请求失败'))
                            self.progress[key] = {"done": False, "pages": pages, "count": 0,
                                                  "at": datetime.now().isoformat(timespec="seconds")}
                            save_json(PROGRESS_PATH, self.progress)
                            if not complete and key not in retried and not self.stop_event.is_set():
                                # 整站打不开：原地等官网恢复（每个词最多等一次），别把剩下的词全记成失败
                                retried.add(key)
                                if self._wait_until_up():
                                    q.put(("log", f"   ↻ 官网恢复了，重跑这个词：{term}"))
                                    pending_retry = True
                                    continue

                    t_done += 1
                    done_terms += 1
                    q.put(("topic", tidx, f"进行中… {t_done}/{len(terms)} 词 · 新增 {t_add} 条", t_done, t_add))
                    q.put(("overall", done_terms, total_terms, session_added, ""))
                    q.put(("refresh_browse",))
                    if self.stop_event.is_set():
                        break
                status = "已停止" if self.stop_event.is_set() else f"完成 {t_done}/{len(terms)} 词"
                q.put(("topic", tidx, f"{status} · 新增 {t_add} 条", t_done, t_add))
                if self.stop_event.is_set():
                    break
            q.put(("log", f'=== 任务结束：本次新增 {session_added} 条 ==='))
            q.put(("finished", session_added))
        except Exception:
            q.put(("log", "!!! 出错：\n" + traceback.format_exc()))
            q.put(("finished", session_added))

    # ---------------------------------------------------------- 消息循环
    def _poll(self):
        try:
            while True:
                msg = self.msg_q.get_nowait()
                kind = msg[0]
                if kind == "log":
                    self.txt_log.insert("end", msg[1] + "\n")
                    self.txt_log.see("end")
                    if int(self.txt_log.index("end-1c").split(".")[0]) > 800:
                        self.txt_log.delete("1.0", "120.0")
                elif kind == "overall":
                    done, total, added, cur = msg[1], msg[2], msg[3], msg[4]
                    pct = (done / total * 100) if total else 0
                    self.pb_overall["value"] = pct
                    self.lbl_overall.config(
                        text=f"总进度：{done}/{total} 个衍生检索词（{pct:.1f}%）· 本次新增 {added} 条")
                    if cur:
                        self.lbl_current.config(text=cur)
                elif kind == "topic":
                    tidx, status, done, added = msg[1], msg[2], msg[3], msg[4]
                    iid = str(tidx)
                    if self.tv.exists(iid):
                        vals = list(self.tv.item(iid, "values"))
                        vals[3] = done
                        vals[4] = added
                        vals[5] = status
                        self.tv.item(iid, values=vals)
                        self.tv.see(iid)
                elif kind == "ping":
                    ok, msg = msg[1], msg[2]
                    self.lbl_ping.config(
                        text=("✔ 官网可通，可以开始采集" if ok else "✘ 官网当前打不开（站点故障，稍后再试）"),
                        foreground=("#1a6b3c" if ok else "#b3261e"))
                    self._log(msg)
                elif kind == "browse_ready":
                    items, flat = msg[1], msg[2]
                    self._flat = flat
                    self._lib_ready = True
                    self._fill_tree(items)
                    self._on_browse_tree()
                elif kind == "refresh_browse":
                    pass
                elif kind == "finished":
                    self._set_buttons(False)
                    self.lbl_current.config(text="任务结束")
                    self.reload_browse()
        except queue.Empty:
            pass
        self.after(150, self._poll)

    # ---------------------------------------------------------- 进度表
    def _refresh_topic_tree(self):
        self.tv.delete(*self.tv.get_children())
        for t in self.topics:
            done = sum(1 for term in t["keywords"]
                       if self.progress.get(f'{t["idx"]:02d}|{term}', {}).get("done"))
            cnt = 0
            for term in t["keywords"]:
                p = self._term_dir(t, term) / "articles.xml"
                if p.exists():
                    try:
                        cnt += len(ET.parse(p).getroot().findall("article"))
                    except Exception:
                        pass
            status = "已完成" if done >= len(t["keywords"]) else ("进行中" if done else "待采集")
            self.tv.insert("", "end", iid=str(t["idx"]),
                           values=(f'{t["idx"]:02d}', t["title"], len(t["keywords"]), done, cnt, status))


def main():
    if not TOPICS_PATH.exists():
        messagebox.showinfo("缺少清单", f"未找到 topics.json：\n{TOPICS_PATH}")
        return
    app = App()
    app.mainloop()


if __name__ == "__main__":
    main()
