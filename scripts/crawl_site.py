# -*- coding: utf-8 -*-
"""全站页面抓取器：从起始地址出发，结合 sitemap、站内链接与列表分页，输出 pages.jsonl。

用法示例：
  python crawl_site.py --start https://www.example.com/ --out pages.jsonl --max-pages 3000
  python crawl_site.py --start https://www.example.com/ --out pages.jsonl \
      --paginate "https://www.example.com/news?page={n}" --paginate-range 1-120 \
      --paginate-pattern "newsinfo|helpinfo"
"""
import argparse
import json
import os
import re
import sys
import time
import urllib.parse
from concurrent.futures import ThreadPoolExecutor

import requests
import urllib3
from bs4 import BeautifulSoup

urllib3.disable_warnings()

UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36")
SKIP_EXT = re.compile(
    r"\.(pdf|docx?|xlsx?|pptx?|zip|rar|7z|jpe?g|png|gif|webp|svg|ico|mp4|mp3|css|js|"
    r"woff2?|ttf|eot|apk|exe|txt|csv)$", re.I)


def parse_args():
    p = argparse.ArgumentParser(description="全站抓取，输出 pages.jsonl")
    p.add_argument("--start", required=True, help="起始地址，如 https://www.example.com/")
    p.add_argument("--out", default="pages.jsonl", help="输出文件（支持断点续跑）")
    p.add_argument("--max-pages", type=int, default=3000)
    p.add_argument("--threads", type=int, default=20)
    p.add_argument("--timeout", type=int, default=12, help="单页超时秒数")
    p.add_argument("--allow-query", default=r"page=\d+",
                   help="允许保留的查询串正则，默认仅 page=N，传空字符串表示全部丢弃")
    p.add_argument("--paginate", default="", help="列表页模板，含 {n}，如 https://x.com/news?page={n}")
    p.add_argument("--paginate-range", default="", help="列表页码范围，如 1-120")
    p.add_argument("--paginate-pattern", default="", help="列表页中需要抓取的详情页链接正则")
    p.add_argument("--sitemap", default="", help="指定 sitemap 地址，默认自动探测 /sitemap.xml")
    return p.parse_args()


class Crawler:
    def __init__(self, args):
        self.args = args
        u = urllib.parse.urlparse(args.start)
        self.scheme = u.scheme or "https"
        host = u.netloc.lower()
        self.hosts = {host, host.replace("www.", "")} | {"www." + host.replace("www.", "")}
        self.allow_query = re.compile(args.allow_query) if args.allow_query else None
        self.session = requests.Session()
        self.session.headers.update({"User-Agent": UA, "Accept-Language": "zh-CN,zh;q=0.9",
                                     "Connection": "close"})
        self.timeout = (6, args.timeout)

    def norm(self, url):
        url = urllib.parse.urldefrag(url)[0].strip()
        p = urllib.parse.urlparse(url)
        if p.scheme not in ("http", "https") or p.netloc.lower() not in self.hosts:
            return None
        if SKIP_EXT.search(p.path):
            return None
        if p.query and (self.allow_query is None or not self.allow_query.fullmatch(p.query)):
            return None
        return urllib.parse.urlunparse((self.scheme, p.netloc.lower(), p.path or "/", "", p.query, ""))

    def get(self, url):
        try:
            r = self.session.get(url, timeout=self.timeout, verify=False)
            return r if r.status_code == 200 else None
        except Exception:
            return None

    @staticmethod
    def decode(r):
        raw = r.content
        for enc in ("utf-8-sig", "utf-8", "gb18030"):
            try:
                return raw.decode(enc)
            except Exception:
                continue
        return raw.decode("utf-8", "ignore")

    def fetch(self, url):
        r = self.get(url)
        if r is None:
            return None
        try:
            if "html" not in r.headers.get("Content-Type", "").lower():
                return None
            soup = BeautifulSoup(self.decode(r), "lxml")
            for t in soup(["script", "style", "noscript"]):
                t.decompose()
            title = soup.title.get_text(strip=True) if soup.title else ""
            meta = {}
            for k in ("description", "keywords"):
                m = soup.find("meta", attrs={"name": re.compile("^" + k + "$", re.I)})
                if m and m.get("content"):
                    meta[k] = m["content"].strip()
            alts = [(i.get("alt") or "").strip() for i in soup.find_all("img")]
            alts = [a for a in alts if a]
            node = soup.body if soup.body else soup
            text = re.sub(r"[\t\r\f\v\u00a0 ]+", " ", node.get_text(" ")).strip()
            links = []
            for a in soup.find_all("a", href=True):
                u = self.norm(urllib.parse.urljoin(url, a["href"]))
                if u:
                    links.append(u)
            page = {"url": url, "title": title, "meta": meta, "alts": alts,
                    "text": text, "len": len(text)}
            return page, links
        except Exception:
            return None

    def sitemap_seeds(self):
        cands = [self.args.sitemap] if self.args.sitemap else [
            urllib.parse.urljoin(self.args.start, "/sitemap.xml"),
            urllib.parse.urljoin(self.args.start, "/sitemap_index.xml"),
        ]
        seen_sm, out, queue = set(), [], list(cands)
        while queue and len(seen_sm) < 10:
            sm = queue.pop(0)
            if sm in seen_sm:
                continue
            seen_sm.add(sm)
            r = self.get(sm)
            if not r:
                continue
            xml = self.decode(r)
            for loc in re.findall(r"<loc>\s*(.*?)\s*</loc>", xml, re.S):
                if re.search(r"sitemap.*\.xml", loc, re.I):
                    queue.append(loc)
                else:
                    u = self.norm(loc)
                    if u:
                        out.append(u)
        return out

    def paginate_seeds(self):
        if not (self.args.paginate and self.args.paginate_range and self.args.paginate_pattern):
            return []
        m = re.fullmatch(r"\s*(\d+)\s*-\s*(\d+)\s*", self.args.paginate_range)
        if not m:
            print("[warn] --paginate-range 需形如 1-120，已跳过", file=sys.stderr)
            return []
        pat = re.compile(self.args.paginate_pattern, re.I)
        out = []

        def grab(n):
            u = self.args.paginate.replace("{n}", str(n))
            r = self.get(u)
            if not r:
                return []
            html = self.decode(r)
            res = []
            for href in re.findall(r'href="([^"]+)"', html):
                if pat.search(href):
                    nu = self.norm(urllib.parse.urljoin(u, href))
                    if nu:
                        res.append(nu)
            return res

        with ThreadPoolExecutor(max_workers=self.args.threads) as ex:
            for links in ex.map(grab, range(int(m.group(1)), int(m.group(2)) + 1)):
                out.extend(links)
        return out

    def run(self):
        out_path = self.args.out
        queue_path = out_path + ".queue"
        pages, done = {}, set()
        if os.path.exists(out_path):
            with open(out_path, encoding="utf-8") as f:
                for line in f:
                    try:
                        d = json.loads(line)
                        pages[d["url"]] = d
                        done.add(d["url"])
                    except Exception:
                        pass
            print(f"[resume] 已有 {len(pages)} 页", flush=True)

        seeds = [self.args.start]
        seeds += self.sitemap_seeds()
        if os.path.exists(queue_path):
            with open(queue_path, encoding="utf-8") as f:
                pending = [x.strip() for x in f if x.strip()]
        else:
            pending = list(dict.fromkeys(seeds))
        pending += self.paginate_seeds()

        seen = set(done) | set(pending)
        f = open(out_path, "a", encoding="utf-8")
        round_no = 0
        while pending and len(pages) < self.args.max_pages:
            round_no += 1
            limit = min(200, self.args.max_pages - len(pages))
            batch, pending = pending[:limit], pending[limit:]
            fresh = []
            with ThreadPoolExecutor(max_workers=self.args.threads) as ex:
                results = list(ex.map(self.fetch, batch))
            for res in results:
                if not res:
                    continue
                page, links = res
                if page["url"] in pages:
                    continue
                pages[page["url"]] = page
                f.write(json.dumps(page, ensure_ascii=False) + "\n")
                for l in links:
                    if l not in seen:
                        seen.add(l)
                        fresh.append(l)
            f.flush()
            pending.extend(fresh)
            with open(queue_path, "w", encoding="utf-8") as q:
                q.write("\n".join(pending))
            print(f"[round {round_no}] 已抓取 {len(pages)} 页，待抓取 {len(pending)}", flush=True)
        f.close()
        if os.path.exists(queue_path):
            os.remove(queue_path)
        print(f"[done] 共保存 {len(pages)} 页 -> {out_path}")


def main():
    Crawler(parse_args()).run()


if __name__ == "__main__":
    main()
