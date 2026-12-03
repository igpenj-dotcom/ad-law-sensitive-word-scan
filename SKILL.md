---
name: ad-law-sensitive-word-scan
description: 全站抓取并检测广告法敏感词（极限词、绝对化用语、结果承诺），输出含链接、命中文字、风险等级与整改建议的 Excel 报告。当用户要求检测网站广告法违禁词、极限词、敏感词，或做合规自查、生成整改清单时使用。不用于单句文案改写或出具法律意见。
---

# 广告法敏感词全站检测

对指定网站做全站抓取 → 关键词规则匹配 → 输出可执行的 Excel 整改清单。

技能目录：`~/.trae-cn/skills/ad-law-sensitive-word-scan/`，下文命令中的 `<skill>` 指该目录。

## 1. 确认输入

- 起始地址（如 `https://www.example.com/`）
- 站点名称（用于报告标题）
- 输出目录（默认用户工作区，报告名建议 `<站点>-广告法敏感词检测报告.xlsx`）
- 站点是否有资讯/帮助类分页归档（有则用 `--paginate` 补全历史页面）
- 页面规模上限（默认 3000，站点大时调高；先小规模试跑）

## 2. 环境准备

```bash
python -m pip install requests beautifulsoup4 lxml openpyxl
```

## 3. 抓取全站

```bash
python <skill>/scripts/crawl_site.py --start "https://www.example.com/" \
  --out "<工作目录>/pages.jsonl" --max-pages 3000
```

有列表分页时追加（示例：新闻列表 1-120 页，详情页链接含 newsinfo）：

```bash
python <skill>/scripts/crawl_site.py --start "https://www.example.com/" \
  --out "<工作目录>/pages.jsonl" --max-pages 3000 \
  --paginate "https://www.example.com/news?page={n}" --paginate-range 1-120 \
  --paginate-pattern "newsinfo|helpinfo"
```

要点：

- `pages.jsonl` 增量写入，中断后重跑同命令自动续抓（队列持久化在 `pages.jsonl.queue`）。
- 只保留同域链接，丢弃静态资源；查询串默认仅允许 `page=N`，避免无限组合。
- 抓完后核对页面数是否合理；若分页归档仍有缺口，重复执行第 3 步补抓。

## 4. 规则扫描并生成报告

```bash
python <skill>/scripts/scan_site.py --pages "<工作目录>/pages.jsonl" \
  --out "<输出目录>/<站点>-广告法敏感词检测报告.xlsx" \
  --site-name "<站点名称>" --site-url "https://www.example.com/" --ad-only
```

`--ad-only` 按广告法认定口径过滤命中，只保留同时满足以下条件的条目：

- 属于商业广告（排除用户提问、协议条款、纯技术说明）
- 指向本站自己的商品/服务（排除第三方企业/产品转述、行业新闻、客户案例描述、他国国情）
- 广告主可能举证（排除客观事实、带“之一”等弱化表述、技术术语搭配）

未加该参数时输出全部命中原句，供人工判断。

默认规则库：`assets/ad_law_rules.json`（83 条，含 `word/pattern/risk/type/suggestion/exclude`）。

- 补充行业词：编辑 JSON 追加对象，`pattern` 用正则，`exclude` 用于排除误报搭配（如 `顶级域名`、`唯一性`、`最佳实践`）。
- 单条规则同时命中多次只按页面去重统计；句子级上下文用于合并全站模板文案。
- 跑完后脚本输出 JSON 摘要与 Top10 高风险，可直接用于汇报。

## 5. 校验（必做）

1. `pages.jsonl` 行数 = 报告“检测范围”页面数，量级合理。
2. 打开 Excel 确认 5 个工作表齐全：风险明细（需整改）、资讯帮助页命中（供复核）、页面问题清单、关键词统计、扫描说明。
3. 抽查“高风险”条目的“上下文摘录”，剔除明显误报（专有名词、他国国情描述、用户提问、产品术语）。
4. 高风险条目按“涉及页面数”降序，确认 Top 条目确实是站内模板（页脚/导航/问答），优先整改。

## 6. 汇报

按以下顺序输出，控制在 5 条以内：

1. 报告文件链接
2. 抓取页面数、命中次数、需整改条目数、高风险条目数
3. 3-5 类典型问题（附最典型的命中文字与涉及页面数）
4. 整改优先级建议（模板类 > 产品页 > 资讯页）
5. 免责说明：自动化线索，最终由法务结合语境认定

## 7. 常见误报，规则维护时优先处理

- 业务术语：`顶级域名/顶级域/新顶级域/顶级注册商`、`唯一性`、`最佳实践`
- 品牌与产品名：`完美日记`、`万能钥匙`（企业/产品专有名称，不作绝对化认定）；同类品牌名一律加入规则库 `exclude`
- 第三方转述：新闻中转述其他企业（小米、华为、宁德时代等）、客户案例里对客户的评价，未指向本站商品/服务，不构成本站广告
- 技术术语：`唯一标识/唯一ID/唯一性`、`最佳路径/最佳实践/最佳做法`、`最高优先级`、`第一时间/第一步`
- 客观描述：他国国情（“世界上唯一一个国土…”“最受欢迎的运动之一”）、法律条文引用（“最高人民法院”“最高管理机构”）
- 语境反转：`不保证百分百`、`无法保证 100%`
- 错别字：`包过亚洲`（实为“包括”）
- 排版词：`第一时间`、`第一步`

## 8. 目录结构

```text
ad-law-sensitive-word-scan/
├── SKILL.md
├── scripts/crawl_site.py     # 全站抓取，支持分页归档与断点续跑
├── scripts/scan_site.py      # 规则匹配 + Excel 报告
├── assets/ad_law_rules.json  # 规则库（可扩展）
└── references/ad-law-basis.md # 法条依据、风险分级口径、整改话术
```

法条依据与分级口径见 `references/ad-law-basis.md`，需要在报告或沟通中引用时读取。
