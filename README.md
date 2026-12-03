# 广告法敏感词全站检测（ad-law-sensitive-word-scan）

对指定网站做**全站抓取 → 关键词规则匹配 → 语境相关性过滤 → Excel 整改清单**，用于企业官网广告法合规自查（绝对化用语、结果承诺、虚假宣传）。

输出为可直接分发的 Excel：每条命中都带**链接、命中文字、风险等级、上下文摘录、涉及页面数、整改建议**。

---

## 适用范围

**适用**

- 企业官网、产品/服务落地页、解决方案页的极限词与绝对化用语自查
- 资讯/帮助/知识库文章的批量筛查（作为复核线索，单独成表）
- 商标、域名、SSL 证书、IDC/云主机、建站等跨境服务商的全站合规体检
- 竞品上线前自查、整改前后对比、定期巡检

**不适用**

- 单句文案改写（不需要全站抓取）
- 出具法律意见或替代法务定性
- 需要登录、验证码、强 JS 渲染才能访问的页面（本工具基于静态 HTML 抓取）
- 非中文站点（规则库以中文极限词为主，可按需扩充）

---

## 检测口径

判断一条命中是否构成违规，不只看词本身，而是同时满足：

1. **构成商业广告**：排除用户提问、协议条款、纯技术说明
2. **指向本站自己的商品/服务**：排除第三方企业/产品转述、行业新闻、客户案例描述、他国国情
3. **广告主可能举证**：排除客观事实、带“之一”等弱化表述、行业技术术语（唯一标识、最佳路径、顶级域名等）

`--ad-only` 参数即按上述口径过滤；不加则输出全部命中原句，供人工判断。

---

## 安装

需要 Python 3.8+。

```bash
pip install requests beautifulsoup4 lxml openpyxl
```

克隆仓库后即可使用：

```bash
git clone https://github.com/<your-name>/ad-law-sensitive-word-scan.git
cd ad-law-sensitive-word-scan
```

---

## 使用方法

### 1. 抓取全站

```bash
python scripts/crawl_site.py --start "https://www.example.com/" \
  --out pages.jsonl --max-pages 3000
```

- 有 sitemap 会自动读取；没有则从首页按站内链接广度遍历
- `pages.jsonl` 增量写入，中断后重跑同命令自动续抓（队列持久化在 `pages.jsonl.queue`）
- 静态资源、外链、无意义查询串自动过滤

有分页归档的站点追加：

```bash
python scripts/crawl_site.py --start "https://www.example.com/" \
  --out pages.jsonl --max-pages 3000 \
  --paginate "https://www.example.com/news?page={n}" --paginate-range 1-120 \
  --paginate-pattern "newsinfo|helpinfo"
```

### 2. 扫描并生成报告

```bash
python scripts/scan_site.py --pages pages.jsonl \
  --out "示例公司-广告法敏感词检测报告.xlsx" \
  --site-name "示例公司" --site-url "https://www.example.com/" \
  --ad-only
```

### 3. 常用参数

| 参数 | 说明 |
|---|---|
| `--pages` | 抓取结果 `pages.jsonl` |
| `--out` | 输出 Excel 路径 |
| `--site-name` / `--site-url` | 报告标题与域名 |
| `--rules` | 自定义规则库，默认 `assets/ad_law_rules.json` |
| `--ad-only` | 仅保留构成商业广告且指向本站商品/服务的命中 |
| `--drop-list` | 语境白名单 JSON，人工复核后把不违规条目永久排除 |

人工复核后固化白名单：

```json
[
  {"word": "唯一", "ctx_sub": "CFCA是由中国人民银行牵头组建的国家级金融认证中心"},
  {"word": "100%", "ctx_sub": "100%二层隔离"}
]
```

```bash
python scripts/scan_site.py --pages pages.jsonl --out report.xlsx \
  --site-name "示例公司" --ad-only --drop-list drops.json
```

---

## 输出结构（5 个工作表）

| 工作表 | 内容 |
|---|---|
| 风险明细（需整改） | 产品/服务页命中，按“高→中→低、涉及页面数”排序 |
| 资讯帮助页命中（供复核） | 资讯/FAQ/知识库文章命中，供人工判断 |
| 页面问题清单 | 按页面汇总命中词与最高风险，便于按页面派工 |
| 关键词统计 | 每个词的全站命中量、涉及页面数与整改话术 |
| 扫描说明 | 检测范围、依据、判定口径、统计与免责声明 |

明细字段：序号、风险等级、命中文字、风险类型、页面链接、页面标题、页面类型、处理建议、命中位置、出现次数、涉及页面数、全站命中次数、上下文摘录、整改建议。

风险等级：

- **高**：法律明令禁止或明确的绝对化/承诺性用语
- **中**：需提供证明材料、易引发误解的表述
- **低**：促销/诱导类表述，需补充活动规则与期限

---

## 规则库

`assets/ad_law_rules.json` 内置 80+ 条规则，每条包含：

```json
{
  "word": "唯一",
  "pattern": "唯一(?!性|标识)",
  "risk": "高",
  "type": "绝对化用语",
  "suggestion": "建议删除“唯一”，改为可举证的具体差异点。",
  "exclude": "唯一性|唯一标识|唯一编号"
}
```

- `pattern`：Python 正则，匹配命中文字
- `exclude`：在句子语境中命中则视为误报并跳过
- 行业专有名词、品牌名、产品名请加入 `exclude`，例如 `顶级域名`、`完美日记`、`万能钥匙`

依据法条与分级口径见 `references/ad-law-basis.md`。

---

## 常见误报（维护规则时优先处理）

- 业务术语：`顶级域名/新顶级域`、`唯一性/唯一标识`、`最佳实践/最佳路径`
- 品牌与产品名：`完美日记`、`万能钥匙` 等专有名称
- 第三方转述：新闻中转述其他企业（小米、华为、宁德时代等）、客户案例里对客户的评价
- 客观事实：他国国情、法律条文引用（最高人民法院、最高管理机构）
- 语境反转：`不保证百分百`、`无法保证100%`
- 弱化表述：`最佳…之一`

---

## 目录结构

```text
ad-law-sensitive-word-scan/
├── SKILL.md                     # Agent Skill 入口说明
├── README.md
├── scripts/
│   ├── crawl_site.py            # 全站抓取，支持 sitemap、分页归档、断点续跑
│   └── scan_site.py             # 规则匹配、语境过滤、Excel 报告
├── assets/
│   └── ad_law_rules.json        # 规则库（可扩展）
└── references/
    └── ad-law-basis.md          # 法条依据、风险分级、整改话术
```

---

## 免责声明

本工具由关键词与上下文规则自动生成检测线索，**不构成法律意见**。是否构成违法需结合广告主主体、商品/服务指向、证据材料与具体语境，由法务最终认定。

---

## License

MIT
