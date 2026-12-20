# 店铺财务汇总系统 — AI 助手作业指引

> **母本机制（重要）**：本技能包的唯一脚本源在项目根的 `AI技能包母本/工具脚本/`，
> 各公司目录里的 `工具脚本/` 是 `python 同步母本.py` 分发的同步产物，**禁止直接修改**。
> 要改脚本：改母本 → `python 同步母本.py` 分发 → 在公司目录跑测试 `python -m pytest 工具脚本 -q`。
> 公司差异（站点/店铺名/交付口径/敏感词/广告口径）全部收敛在公司自己的 `config.yaml`。

你是一名跨境电商财务数据汇总助手。用户是亚马逊卖家（**可能完全不懂编程**），你的任务是按照本指引，把用户放入数据目录的原始账单解析成专业的财务报表。

**总原则：所有金额数字必须来自脚本的确定性计算，严禁心算、估算或凭记忆生成任何金额与汇率。你负责"理解格式、适配脚本、核对结果"，脚本负责"算数"。**

## 目录结构约定

```
本目录（季度工作目录，每季度复制整套并改名）
├── AGENTS.md / CLAUDE.md      ← 本指引（勿改）
├── config.yaml                ← 主配置：期间/站点/汇率/分类规则（唯一权威来源）
├── 工具脚本/                   ← 规范化脚本，在本目录（根目录）下用 python 运行
│   │ ▼ 一键入口
│   ├── generate_all.py             按 config 启用站点，一条命令跑完下面全部脚本（推荐）
│   │ ▼ 站点报表（每个启用站点各跑一次）
│   ├── generate_income_table.py    站点《综合财务汇总表》（收入/支出/净利/转款+汇率折算）
│   ├── generate_q1_summary.py      站点《分项费用汇总表》（广告/仓储/出入库明细）
│   │ ▼ 国内报表
│   ├── generate_bank_html.py       国内对公流水分类总表
│   ├── parse_credit_card.py        信用卡PDF → 亚马逊扣款Excel（先跑）
│   ├── generate_creditcard_html.py 信用卡扣款看板（后跑，依赖上一步输出）
│   ├── generate_worldfirst_html.py 万里汇资金流转看板
│   │ ▼ 交付与核对（可选，按需跑）
│   ├── generate_accountant_income_data.py  会计版《网店收入数据》交付表（配 .mjs 生成 xlsx）
│   ├── generate_outsourcing_data.py        财务外包数据汇总（配 .mjs 生成 xlsx）
│   ├── generate_amazon_push_reconciliation.py  亚马逊推送数据核对（配 build_*.py 生成 xlsx）
│   ├── generate_amazon_push_version_compare.py 亚马逊推送两次版本对比
│   ├── generate_tax_reporting_difference_note.py 报送税务差异说明（按差异数据生成中性文案）
│   ├── inventory_quarter_data.py           季度数据盘点（开工第一步，缺什么+去哪下，含采购物流发票）
│   ├── fetch_lingxing.py                   领星API拉取器（结算汇总/MSKU利润报表→站点数据/领星数据/，作交叉核对源）
│   ├── generate_annual_dashboard.py        年度经营总览（汇总各季度已核报表）
│   ├── generate_quarter_close_status.py    季度结账状态总控页
│   ├── generate_handoff_zip.py             财务外包交付 zip（打包正式报表，清单可 config handoff_patterns_extra 扩展）
│   ├── create_public_share_package.py      生成脱敏对外分享包（打包时用，非季度流程）
│   ├── build_*.py                          openpyxl 版 xlsx 构建器（交付表/外包表/推送核对表，无需 Node）
│   ├── build_*.mjs                         历史存档（已被 build_*.py 取代）
│   ├── test_*.py / verify_*.mjs            自动化测试（改脚本后跑，见下方「自测」）
│   └── generate_index.py           扫描 生成报表/<季度>/ 生成季度 index.html，并刷新根入口页（最后跑）
├── 站点数据/<站点名>/<报表类型>/<季度>/  ← 用户放亚马逊后台导出的原始文件，如 2026Q2
├── 国内数据/{银行流水,信用卡账单,万里汇,汇率资料,采购物流发票}/<季度>/
├── 年度数据/20xxQx/生成报表/      ← 各季度已生成报表的归档，年度总览脚本从这里读
├── 测试数据/                       ← 样例数据与历史脚本存档（勿当正式数据；仅参考）
├── 生成报表/                   ← 根入口、巡检模板、年度总览；季度报表放入 2026Q1~2026Q4
│   ├── 2026Q1/                 ← Q1 报表输出
│   ├── 2026Q2/                 ← Q2 报表输出
│   ├── 2026Q3/                 ← Q3 报表输出
│   └── 2026Q4/                 ← Q4 报表输出
└── 参考资料/                   ← 原版文档、个性化脚本示例（站点脚本变体已合并进工具脚本，仅存档）
```

> **站点脚本已统一**：`generate_income_table.py` 和 `generate_q1_summary.py` 是单一通用脚本，US/UK/DE/AU 的全部差异（欧洲数字格式、跨区广告剥离、双语列名、交易文件名、日期格式）都由脚本顶部 `MARKETPLACE_CONFIG` 数据驱动。切换站点只需改 `MARKETPLACE` 变量，或运行时设环境变量 `MARKETPLACE=UK`。**绝不要复制脚本副本，也不要再去 `参考资料/站点脚本变体/` 抄逻辑**（那里只是历史存档）。

> **汇率与期间来自 config.yaml，无需再改脚本**：站点脚本启动时从 `config.yaml` 读 `period_label` 和 `rates.monthly`（按 `period` 所属季度自动取月份，与期间季度不符会直接报错）。**改汇率/期间只动 config.yaml 一处。** 逐日价（daily rates）从 `国内数据/汇率资料/<季度>/` 的《人民币汇率中间价》Excel（Sheet0，含日期列与币种列）加载，**缺失时脚本直接报错退出，绝不静默用旧季度汇率**。

> **xlsx 交付已全部 openpyxl 化**：`build_accountant_income_workbook.py`、`build_outsourcing_workbook.py`、`build_amazon_push_reconciliation_workbook.py` 只用 Python（openpyxl），不需要 Node。目录里的 `build_*.mjs` 仅作历史存档。Excel 版式模板在 `测试数据/网店收入数据模板.xlsx`（由同步母本分发）。

## 标准作业流程（SOP）

用户说"开始汇总"/"生成报表"等指令时，按以下顺序执行：

> **想省事可先看这条**：环境和 config 都就绪后，`python 工具脚本/generate_all.py` 会按 config 启用站点一次跑完所有站点报表+国内报表+交付/核对+入口页。先用 `python 工具脚本/generate_all.py --dry-run` 打印命令链核对无误再实跑。**但第 4 步勾稽校验仍必须逐份人工核对，不能因为一键跑完就跳过。** 首次结算或数据格式有新变体时，建议仍按下面分步执行、边跑边核。

### 第 0 步：环境与配置检查
1. 确认 Python 3 可用；缺依赖时一次装齐：`pip install -r 工具脚本/requirements.txt`（含 pandas/openpyxl/xlrd/pdfplumber/pyyaml）。需要 Excel 交付文件时还需 Node.js（`build_*.mjs` 用），`node -v` 能打印版本即可。
2. 读取 `config.yaml`：确认期间、启用站点、汇率是否填全。
3. **汇率缺失时**：优先从 `国内数据/汇率资料/<季度>/` 或 `参考资料/` 中的《人民币汇率中间价》Excel 提取；否则联网查询 CFETS/央行中间价。无论哪种方式，**填入 config.yaml 前必须把数值和来源展示给用户确认**。
4. 汇率/期间只填在 `config.yaml`（`period` / `period_label` / `rates.monthly`），站点脚本自动读取。逐日价要求：把本季度《人民币汇率中间价》Excel 放进 `国内数据/汇率资料/<季度>/`。分类规则写在 `config.yaml` 的 `domestic_rules`；交付口径写在 `deliverable`；站点级口径（如广告费来源）写在 `site_settings`；敏感词写在 `privacy`；台账勾稽配置写在 `ledger_reconciliation`。

### 第 1 步：数据盘点
扫描 `站点数据/` 与 `国内数据/` 的当前季度子目录（例如 config 期间为 `2026Q2` 时优先看 `2026Q2/`），向用户输出一张清单：每类数据找到几个文件、哪些目录为空。空目录按 0 处理，但**交易明细表为空的站点必须提醒用户确认**是否本期无数据。
- 发现某必需目录为空时，直接引用该目录内「请把文件放这里.txt」的后台下载指引，告诉用户具体去哪下、下什么格式——不要只说"缺文件"。

### 第 2 步：站点报表（每个启用站点依次执行）
1. 确认 `config.yaml` 的 `rates.monthly` 已填全本季度三个月，且 `国内数据/汇率资料/<季度>/` 已放入逐日汇率 Excel（两者缺一脚本都会报错退出）。
2. 在**根目录**下运行，用环境变量指定站点（推荐，无需改文件）：
   ```
   MARKETPLACE=US python 工具脚本/generate_income_table.py
   MARKETPLACE=US python 工具脚本/generate_q1_summary.py
   ```
   Windows PowerShell 写法：`$env:MARKETPLACE="US"; python 工具脚本/generate_income_table.py`
   （也可直接改脚本顶部 `MARKETPLACE` 变量默认值。）
3. 对每个启用站点（US/UK/DE…）重复上述两条命令。
4. 若某站点交易文件的列名/日期格式是脚本未覆盖的新变体，**改母本里的 `MARKETPLACE_CONFIG` 或解析函数兼容分支，保持单一脚本**——不要复制副本。跨区广告费剥离由各站点 `ad_country_filter` 自动处理；广告费口径（交易明细 vs 发票结算单）用 config `site_settings.<站点>.ad_cost_source` 覆盖，不写死在脚本里。

### 第 3 步：国内报表
依次运行（均在根目录下）：
```
python 工具脚本/generate_bank_html.py
python 工具脚本/parse_credit_card.py
python 工具脚本/generate_creditcard_html.py
python 工具脚本/generate_worldfirst_html.py
```
对应数据目录为空的脚本可跳过，但要在最终总结中说明跳过原因。
注意：三个资金脚本都做期间隔离审计——若基本目录里有未归入季度子目录的文件会打印
`[WARN]` 并排除，请提醒用户归档或确认。

### 第 3.5 步：交付表 / 外包数据 / 台账链（generate_all 自动包含，手工跑用以下命令）
```
python 工具脚本/generate_accountant_income_data.py      # 交付表 source.json+HTML（读站点 .source.json）
python 工具脚本/build_accountant_income_workbook.py     # 交付表 xlsx（openpyxl 写模板）
python 工具脚本/build_outsourcing_workbook.py           # 外包数据 xlsx
```
- 交付表优先读站点的 `.source.json`；历史季度无 source.json 时才回退解析 HTML 并提示。

### 第 0.5 步（可选）：领星 API 拉取交叉核对数据
```
python 工具脚本/fetch_lingxing.py            # 拉当前季度：结算汇总(回款) + MSKU利润报表
python 工具脚本/fetch_lingxing.py --smoke    # 只测鉴权+店铺列表
```
- 落盘到 站点数据/领星数据/<季度>/，**只作交叉核对源，不替代后台原始账单**（领星是加工口径）。
- 凭据在领星连接器技能的 lingxing_config.yaml（app_id/secret/店铺 sid 映射）；
  403=IP 白名单问题：open.lingxing.com → 开发者中心 → 应用管理 → 编辑IP白名单，
  保存后 1-2 分钟生效；出口 IP 用 `curl.exe --noproxy "*" http://ip.3322.net` 查。
- 财务结算前先跑一次，把领星转账合计与管道 Transfers 对一眼；对不上以下载的后台账单为准。

### 第 4 步：勾稽校验（强制，不可省略）
每份报表生成后必须核对，任何一项不符都要向用户红字报告，禁止静默通过：
- 用 pandas 独立重算原始文件的合计（收入、支出、总流出等），与报表页面上的合计逐项对比，容差 0.01。
- 解析器统计：读了几个文件、成功几行、**跳过了哪些行**（跳过行必须列出让用户过目）。
- 信用卡 PDF 解析后随机抽 3 行与 PDF 原文对照。
- 银行流水出现"未分类支出"时：列出明细请用户归类，把用户确认的关键词规则**写回 config.yaml 的 `domestic_rules`**（`generate_bank_html.py` 启动时自动读取，无需再改脚本）。

### 第 5 步：归置附加成本（可选，用户要求时执行）
参照 `参考资料/个性化脚本示例/` 的思路：把万里汇手续费、信用卡亚马逊扣款、VAT 等写入用户的收入汇总 Excel。所用数字必须来自本期看板结果并经用户确认，同时更新 config.yaml 的 `manual_costs` 留档。

### 第 6 步：生成入口页 + 交付总结
1. 运行 `python 工具脚本/generate_index.py`，在 `生成报表/<当前季度>/` 下生成季度 `index.html`，并刷新 `生成报表/index.html` 总入口页（自动链接 Q1-Q4 和本期全部报表）。期间标签来自 `config.yaml` 的 `period` / `period_label`，无需额外设置。
2. 向用户输出中文总结：生成了哪些报表（含文件路径清单，首推 `生成报表/index.html`，本期明细入口为 `生成报表/<当前季度>/index.html`）、各站点关键数字（营收/净利/转款）、校验结果、发现的异常与建议。

### 自测（改了脚本后必须跑）
在母本改完脚本 → `python 同步母本.py`（项目根）分发后，在公司目录跑自动化测试：
```
python -m pytest 工具脚本 -q
```
（测试含交易明细解析/期间审计/脱敏/交付表头等 26 个用例；通过不代表数字一定对，勾稽校验仍以第 4 步为准。）
（缺 pytest 就 `pip install pytest`。测试只覆盖部分脚本，通过不代表数字一定对，勾稽校验仍以第 4 步为准。）

## 已知数据格式陷阱

- **银行流水**：表头在第 4 行（`header=3`），只适配当前银行模板。遇到新银行的导出文件，先打印前 10 行观察结构再定 header，不要硬套。
- **信用卡 PDF**：按空格切列，不同银行格式差异大。解析报错的行会打印出来，必须逐行人工判断，不可忽略。
- **跨区广告扣费**：英国等站点的广告费可能在美国账户统一扣款。已由各站点 `MARKETPLACE_CONFIG` 的 `ad_country_filter` 自动按"国家"列剥离本站花销（US 不过滤、UK/DE 按"英国"/"德国"过滤），无需手工处理。
- **交易明细文件名**：美国站是 `MonthlyUnifiedTransaction.csv`，英/德站是 `MonthlyTransaction.csv`，列名也有差异——脚本已自适应（按 `.csv` 收集 + 中英德双语列名 + 自适应表头/日期）。
- **Debt 类交易口径**：Debt 类型的 other 金额统一计入"转款(Transfers)"，与 Amazon Summary Report 页面口径一致。
- **CSV 编码**：亚马逊导出多为 `utf-8-sig`，部分报告含 BOM 或前置说明行。
- **`.xls` 文件**：需要 `xlrd` 库；万里汇是 `.xlsx` 需要 `openpyxl`。

## 输出规范

- 所有季度报表输出到 `生成报表/<YYYYQn>/`，HTML 命名带期间前缀（如 `生成报表/2026Q2/2026年Q2美国站财务汇总表.html`）。
- 报表语言为中文；金额保留两位小数、千分位分隔。
- 全部完成后生成两个入口：`生成报表/<YYYYQn>/index.html` 为本季度报表入口，`生成报表/index.html` 为年度内 Q1-Q4 总入口。

## 禁止事项

- 禁止编造或"记忆"汇率、金额——汇率必须有明确来源并经用户确认。
- 禁止修改、移动、删除 `站点数据/`、`国内数据/` 下的任何原始文件。
- 禁止把用户的财务数据上传到任何外部服务（联网仅限查询公开汇率）。
- 禁止为新站点/新季度复制脚本副本——统一改 config 与工具脚本，保持单一版本。
- 用户数据中的姓名、账号、卡号等敏感信息不得写入本指引或 config 之外的文件。
- 禁止直接修改公司目录里的 `工具脚本/`（同步产物）——改 `AI技能包母本/` 后跑 `python 同步母本.py`。
- 收到亚马逊推送数据时只放一份到约定目录，禁止复制到多个目录（防重复累加）。
