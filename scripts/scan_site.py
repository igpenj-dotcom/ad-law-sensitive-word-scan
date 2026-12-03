# -*- coding: utf-8 -*-
"""广告法敏感词扫描：读取 pages.jsonl，按规则库匹配，输出 Excel 检测报告。

用法示例：
  python scan_site.py --pages pages.jsonl --out 检测报告.xlsx \
      --site-name 示例公司 --site-url https://www.example.com/
"""
import argparse
import collections
import datetime
import json
import os
import re

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

ORDER = {"高": 0, "中": 1, "低": 2}
SPLIT_CHARS = "。！？!?；;\n"

# 广告相关性判定：排除非商业广告、未指向本站商品/服务、客观事实与技术术语
STRONG_OWN = ("海域云", "我司", "本站", "本平台", "本网站", "本公司")
THIRD_PARTY = ("小米", "华为", "苹果公司", "谷歌", "微软", "亚马逊", "特斯拉", "比亚迪",
               "腾讯", "阿里巴巴", "京东", "网易", "字节跳动", "抖音", "tiktok", "微信",
               "完美日记", "万能钥匙", "宁德时代", "三星", "英特尔", "英伟达", "百度",
               "美团", "拼多多", "滴滴", "荣耀", "联想", "海尔", "格力", "耐克", "阿迪达斯")
TECH_TERM = re.compile(r"唯一(?:标识|ID|编号|性|键|值|索引|约束|地址)|最佳(?:路径|实践|回复|做法)"
                       r"|最高(?:法|院|人民检察院|管理机构|优先级|权限)"
                       r"|第一(?:时间|步|次|版|章|节)", re.I)
OBJ_FACT = re.compile(r"世界上唯一|全球唯一一个|国土面积|最受欢迎的运动|最高峰|最长河流")
QUESTION = re.compile(r"[？?]")


def parse_args():
    here = os.path.dirname(os.path.abspath(__file__))
    p = argparse.ArgumentParser(description="广告法敏感词扫描并生成 Excel 报告")
    p.add_argument("--pages", default="pages.jsonl")
    p.add_argument("--rules", default=os.path.join(here, "..", "assets", "ad_law_rules.json"))
    p.add_argument("--out", default="广告法敏感词检测报告.xlsx")
    p.add_argument("--site-name", default="")
    p.add_argument("--site-url", default="")
    p.add_argument("--ad-only", action="store_true",
                   help="仅保留构成商业广告且指向本站商品/服务的命中，过滤第三方转述、客观事实与技术术语")
    p.add_argument("--drop-list", default="",
                   help="语境白名单 JSON：[{'word':..,'ctx_sub':..}]，命中的条目视为不构成违规并从报告中删除")
    return p.parse_args()


def load_drop_list(path):
    if not path:
        return {}
    m = {}
    for d in json.load(open(path, encoding="utf-8")):
        m.setdefault(d["word"], []).append(d["ctx_sub"])
    return m


def is_ad_relevant(ctx, ptype):
    """判断命中语境是否具备广告属性：商业广告 + 指向本站商品/服务 + 非客观事实/技术术语。"""
    if TECH_TERM.search(ctx) or OBJ_FACT.search(ctx):
        return False
    if QUESTION.search(ctx) and re.search(r"吗|呢|是否|能否|如何|为什么|怎么|多少|哪个|哪些|哪种|哪家|谁", ctx):
        return False
    low = ctx.lower()
    probe = re.sub(r"[-_|—–]\s*海域云.*$", "", low)
    if any(k in probe for k in STRONG_OWN):
        return True
    if any(k in low for k in THIRD_PARTY):
        return False
    if ptype in ("资讯/新闻", "帮助/问答"):
        return "我们" in low
    return True


def norm_ctx(s):
    return re.sub(r"[\s\u00a0]+", " ", s).strip()


def sentence_ctx(txt, s, e):
    start = 0
    for i in range(s - 1, max(-1, s - 120), -1):
        if txt[i] in SPLIT_CHARS:
            start = i + 1
            break
    end = len(txt)
    for j in range(e, min(len(txt), e + 120)):
        if txt[j] in SPLIT_CHARS:
            end = j + 1
            break
    ctx = txt[start:end]
    if len(ctx) > 160:
        ctx = txt[max(0, s - 50):min(len(txt), e + 50)]
    return norm_ctx(ctx)


def page_type(u):
    p = u.lower()
    if any(k in p for k in ("/news", "/article", "/blog", "/press", "/media", "/post", "/notice", "/report")):
        return "资讯/新闻"
    if any(k in p for k in ("/help", "/faq", "/support", "/question", "/ask", "/answer",
                            "/assist", "/ushelp", "/wiki", "/knowledge", "/guide")):
        return "帮助/问答"
    if any(k in p for k in ("/privacy", "/terms", "/agreement", "/legal", "/declaration")):
        return "协议/声明"
    return "业务页面"


def load_rules(path):
    rules = json.load(open(path, encoding="utf-8"))
    for r in rules:
        r["_re"] = re.compile(r["pattern"], re.I)
        r["_ex"] = re.compile(r["exclude"], re.I) if r.get("exclude") else None
    return rules


def action_of(row):
    ptypes = set(row["ptypes"])
    if ptypes and ptypes <= {"资讯/新闻", "帮助/问答"}:
        return "人工复核"
    return "补全规则" if row["risk"] == "低" else "立即整改"


def scan(pages, rules, page_count, ad_only=False, drop_map=None):
    agg = {}
    word_stats = collections.defaultdict(lambda: {"count": 0, "pages": set()})
    page_hits = {}
    total_hits = 0
    scanned = 0

    for pg in pages:
        if not pg.get("text"):
            continue
        scanned += 1
        url = pg["url"]
        ptype = page_type(url)
        fields = []
        if pg.get("title"):
            fields.append(("标题", pg["title"]))
        for k, v in (pg.get("meta") or {}).items():
            if v:
                fields.append(("meta-" + k, v))
        for a in (pg.get("alts") or []):
            fields.append(("图片alt", a))
        fields.append(("正文", pg["text"]))

        for r in rules:
            hits = 0
            for pos_name, txt in fields:
                for m in r["_re"].finditer(txt):
                    ctx = sentence_ctx(txt, m.start(), m.end())
                    if r["_ex"] and r["_ex"].search(ctx):
                        continue
                    if ad_only and not is_ad_relevant(ctx, ptype):
                        continue
                    if drop_map:
                        subs = drop_map.get(r["word"])
                        if subs and any(s in ctx for s in subs):
                            continue
                    key = (r["word"], ctx)
                    item = agg.get(key)
                    if item is None:
                        item = {"risk": r["risk"], "word": r["word"], "type": r["type"],
                                "url": url, "title": pg.get("title", ""), "ctx": ctx,
                                "cnt": 0, "pages": set(), "pos": collections.Counter(),
                                "ptypes": collections.Counter(), "sug": r["suggestion"]}
                        agg[key] = item
                    item["cnt"] += 1
                    item["pages"].add(url)
                    item["pos"][pos_name] += 1
                    item["ptypes"][ptype] += 1
                    hits += 1
            if hits:
                total_hits += hits
                word_stats[r["word"]]["count"] += hits
                word_stats[r["word"]]["pages"].add(url)
                page_hits.setdefault(url, {"words": collections.Counter(),
                                           "title": pg.get("title", ""), "type": ptype})
                page_hits[url]["words"][r["word"]] += hits

    word_risk = {r["word"]: r["risk"] for r in rules}
    for d in page_hits.values():
        d["risk"] = min((word_risk[w] for w in d["words"]), key=lambda x: ORDER[x])

    rows = list(agg.values())
    for row in rows:
        row["action"] = action_of(row)
    rows.sort(key=lambda x: (ORDER[x["risk"]], -len(x["pages"]), -x["cnt"], x["word"]))
    return rows, page_hits, word_stats, scanned, total_hits


def write_excel(rows, page_hits, word_stats, rules, page_count, total_hits, args):
    wb = Workbook()
    head_fill = PatternFill("solid", fgColor="1F3864")
    head_font = Font(name="微软雅黑", size=10, bold=True, color="FFFFFF")
    body_font = Font(name="微软雅黑", size=9)
    link_font = Font(name="微软雅黑", size=9, color="0563C1", underline="single")
    thin = Side(style="thin", color="D9D9D9")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    fills = {"高": PatternFill("solid", fgColor="FFC7CE"),
             "中": PatternFill("solid", fgColor="FFEB9C"),
             "低": PatternFill("solid", fgColor="C6EFCE")}
    risk_font = {"高": Font(name="微软雅黑", size=9, bold=True, color="9C0006"),
                 "中": Font(name="微软雅黑", size=9, bold=True, color="9C6500"),
                 "低": Font(name="微软雅黑", size=9, bold=True, color="006100")}

    headers = ["序号", "风险等级", "命中文字", "风险类型", "页面链接（示例）", "页面标题", "页面类型",
               "处理建议", "命中位置", "出现次数", "涉及页面数", "全站命中次数", "上下文摘录", "整改建议"]
    widths = [6, 9, 14, 17, 56, 30, 12, 14, 14, 10, 12, 13, 64, 58]

    def write_detail(ws, data):
        for i, (h, w) in enumerate(zip(headers, widths), 1):
            c = ws.cell(row=1, column=i, value=h)
            c.fill, c.font = head_fill, head_font
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            c.border = border
            ws.column_dimensions[get_column_letter(i)].width = w
        ws.row_dimensions[1].height = 32
        for idx, r in enumerate(data, 1):
            rn = idx + 1
            ptypes = set(r["ptypes"])
            ptype = r["ptypes"].most_common(1)[0][0] if r["ptypes"] else ""
            if len(ptypes) > 1:
                ptype += f"等{len(ptypes)}类"
            vals = [idx, r["risk"], r["word"], r["type"], r["url"], r["title"], ptype, r["action"],
                    "、".join(k for k, _ in r["pos"].most_common()), r["cnt"], len(r["pages"]),
                    word_stats[r["word"]]["count"], r["ctx"], r["sug"]]
            for ci, v in enumerate(vals, 1):
                c = ws.cell(row=rn, column=ci, value=v)
                c.font = body_font
                c.border = border
                c.alignment = Alignment(vertical="top", wrap_text=ci in (5, 6, 13, 14),
                                        horizontal="center" if ci in (1, 2, 8, 9, 10, 11, 12) else "left")
            ws.cell(row=rn, column=2).fill = fills[r["risk"]]
            ws.cell(row=rn, column=2).font = risk_font[r["risk"]]
            uc = ws.cell(row=rn, column=5)
            uc.hyperlink = r["url"]
            uc.font = link_font
        ws.freeze_panes = "C2"
        if data:
            ws.auto_filter.ref = f"A1:N{len(data) + 1}"

    ws = wb.active
    ws.title = "风险明细（需整改）"
    main_rows = [r for r in rows if r["action"] != "人工复核"]
    ref_rows = [r for r in rows if r["action"] == "人工复核"]
    write_detail(ws, main_rows)
    write_detail(wb.create_sheet("资讯帮助页命中（供复核）"), ref_rows)

    # 页面问题清单
    ws2 = wb.create_sheet("页面问题清单")
    h2 = ["序号", "风险等级", "页面链接", "页面标题", "页面类型", "处理建议", "命中关键词（次数）", "命中总次数"]
    w2 = [6, 9, 58, 34, 12, 12, 62, 12]
    for i, (h, w) in enumerate(zip(h2, w2), 1):
        c = ws2.cell(row=1, column=i, value=h)
        c.fill, c.font = head_fill, head_font
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = border
        ws2.column_dimensions[get_column_letter(i)].width = w
    ws2.row_dimensions[1].height = 30
    p_rows = sorted(page_hits.items(), key=lambda kv: (ORDER[kv[1]["risk"]], -sum(kv[1]["words"].values())))
    for idx, (url, d) in enumerate(p_rows, 1):
        rn = idx + 1
        kw = "、".join(f"{k}({v})" for k, v in d["words"].most_common())
        act = "人工复核" if d["type"] in ("资讯/新闻", "帮助/问答") else ("补全规则" if d["risk"] == "低" else "立即整改")
        vals = [idx, d["risk"], url, d["title"], d["type"], act, kw, sum(d["words"].values())]
        for ci, v in enumerate(vals, 1):
            c = ws2.cell(row=rn, column=ci, value=v)
            c.font = body_font
            c.border = border
            c.alignment = Alignment(vertical="top", wrap_text=ci in (3, 4, 7),
                                    horizontal="center" if ci in (1, 2, 6, 8) else "left")
        ws2.cell(row=rn, column=2).fill = fills[d["risk"]]
        ws2.cell(row=rn, column=2).font = risk_font[d["risk"]]
        uc = ws2.cell(row=rn, column=3)
        uc.hyperlink = url
        uc.font = link_font
    ws2.freeze_panes = "C2"
    ws2.auto_filter.ref = f"A1:H{len(p_rows) + 1}"

    # 关键词统计
    ws3 = wb.create_sheet("关键词统计")
    h3 = ["关键词", "风险等级", "风险类型", "命中总次数", "涉及页面数", "整改建议"]
    w3 = [22, 9, 20, 12, 12, 80]
    for i, (h, w) in enumerate(zip(h3, w3), 1):
        c = ws3.cell(row=1, column=i, value=h)
        c.fill, c.font = head_fill, head_font
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = border
        ws3.column_dimensions[get_column_letter(i)].width = w
    ws3.row_dimensions[1].height = 30
    rule_map = {r["word"]: r for r in rules}
    stat_rows = sorted(word_stats.items(), key=lambda kv: (ORDER[rule_map[kv[0]]["risk"]], -len(kv[1]["pages"])))
    for idx, (word, st) in enumerate(stat_rows, 1):
        rn = idx + 1
        r = rule_map[word]
        vals = [word, r["risk"], r["type"], st["count"], len(st["pages"]), r["suggestion"]]
        for ci, v in enumerate(vals, 1):
            c = ws3.cell(row=rn, column=ci, value=v)
            c.font = body_font
            c.border = border
            c.alignment = Alignment(vertical="top", wrap_text=ci == 6,
                                    horizontal="center" if ci in (2, 4, 5) else "left")
        ws3.cell(row=rn, column=2).fill = fills[r["risk"]]
        ws3.cell(row=rn, column=2).font = risk_font[r["risk"]]
    ws3.freeze_panes = "A2"
    ws3.auto_filter.ref = f"A1:F{len(stat_rows) + 1}"

    # 扫描说明
    ws4 = wb.create_sheet("扫描说明")
    ws4.column_dimensions["A"].width = 20
    ws4.column_dimensions["B"].width = 110
    hi_main = sum(1 for r in main_rows if r["risk"] == "高")
    info = [
        ("报告名称", f"{args.site_name or args.site_url} 广告法敏感词检测报告"),
        ("检测域名", args.site_url or (rows[0]["url"] if rows else "")),
        ("检测时间", datetime.datetime.now().strftime("%Y-%m-%d %H:%M")),
        ("检测范围", f"自动爬取站内页面 {page_count} 个（含首页、业务页、资讯页、帮助页等），覆盖正文、标题、meta 描述/关键词、图片 alt。"),
        ("检测依据", "《广告法》第九条（绝对化用语）、第十四条（驰名商标）、第二十八条（虚假广告）；《商标法》第十四条；《反不正当竞争法》第八条。"),
        ("风险等级", "高：法律明令禁止或明确的绝对化/承诺性用语，建议立即整改；中：需提供证明材料、易引发误解的表述，建议核实后调整；低：促销/诱导类表述，需补充活动规则与期限。"),
        ("命中统计", f"共命中 {total_hits} 处；去重后条目 {len(rows)} 条，其中需整改 {len(main_rows)} 条（高风险 {hi_main} 条），资讯/帮助页 {len(ref_rows)} 条；涉及页面 {len(page_hits)} 个。"),
        ("合并规则", "同一关键词在同一段文案（按句子去重）只保留一条记录，“涉及页面数”表示该文案在全站的复现范围，优先修改复现最多的一条即可批量解决。"),
        ("检测方法", "关键词正则匹配 + 句子级上下文摘录，支持规则库 exclude 字段排除业务术语（如顶级域名、唯一性、最佳实践）等非违规搭配。"),
        ("广告相关性", "已按“商业广告 + 指向本站商品/服务 + 可举证”三重口径过滤：剔除第三方企业/产品转述、客观事实、用户提问及技术术语搭配；未指向本站商品或服务的命中不计入报告。") if args.ad_only else
        ("广告相关性", "未启用过滤，报告包含全部关键词命中，需人工结合语境判断是否构成广告。"),
        ("使用建议", "1) 优先处理高风险且“涉及页面数”大的条目（多为页脚、导航、问答模板，一处修改覆盖大量页面）；2) 资讯/帮助页中的转述、用户提问单独放在第 2 个工作表，供人工判断；3) 修改后请复核语义，避免误删业务术语。"),
        ("免责声明", "本报告由自动化关键词匹配生成，仅作合规自查线索，不构成法律意见；是否构成违法需结合具体语境认定，建议最终由法务复核。"),
    ]
    ws4["A1"], ws4["B1"] = "项目", "内容"
    for c in (ws4["A1"], ws4["B1"]):
        c.fill, c.font = head_fill, head_font
        c.border = border
        c.alignment = Alignment(horizontal="center", vertical="center")
    for i, (k, v) in enumerate(info, 2):
        a = ws4.cell(row=i, column=1, value=k)
        b = ws4.cell(row=i, column=2, value=v)
        a.font = Font(name="微软雅黑", size=10, bold=True)
        b.font = body_font
        a.border = b.border = border
        a.alignment = Alignment(vertical="top")
        b.alignment = Alignment(vertical="top", wrap_text=True)
        ws4.row_dimensions[i].height = 46 if len(v) > 55 else 24

    try:
        wb.save(args.out)
    except PermissionError:
        base, ext = os.path.splitext(args.out)
        args.out = f"{base}-{datetime.datetime.now().strftime('%H%M%S')}{ext}"
        wb.save(args.out)
        print("[warn] 目标文件被占用，已另存：", args.out)
    return len(main_rows), len(ref_rows), hi_main


def main():
    args = parse_args()
    pages = []
    with open(args.pages, encoding="utf-8") as f:
        for line in f:
            try:
                pages.append(json.loads(line))
            except Exception:
                pass
    rules = load_rules(args.rules)
    rows, page_hits, word_stats, scanned, total_hits = scan(pages, rules, len(pages), args.ad_only, load_drop_list(args.drop_list))
    n_main, n_ref, n_hi = write_excel(rows, page_hits, word_stats, rules, scanned, total_hits, args)
    summary = {
        "pages": scanned,
        "hits": total_hits,
        "items": len(rows),
        "main_items": n_main,
        "high_risk_items": n_hi,
        "reference_items": n_ref,
        "pages_hit": len(page_hits),
        "report": os.path.abspath(args.out),
    }
    print(json.dumps(summary, ensure_ascii=False))
    for r in [x for x in rows if x["action"] == "立即整改" and x["risk"] == "高"][:10]:
        print(f"- {r['word']} | {len(r['pages'])} 页 | {r['url']} | {r['ctx'][:60]}")


if __name__ == "__main__":
    main()
