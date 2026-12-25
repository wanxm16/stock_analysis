# Stock Analysis

用 5+2 分析法写完整的个股基本面分析文章：先做 5 步客观分析（行业、商业模式、管理层、财务、估值），再做 2 步主观判断（投资逻辑、投资风险）。交付一份 Word 文章和一份带公式的估值 Excel。

## 如何使用

直接在对话里提出需求即可，skill 会按 5+2 流程自动触发。例如：

```
分析一下微软
用 5+2 分析法分析 NVDA
深度研究腾讯（0700.HK），写成文章
帮我分析贵州茅台 600519，重点看估值
分析 Realty Income，我想知道现在贵不贵
对 Moderna 做一份完整的基本面分析
```

可以附加要求，skill 会照办：

- 指定字数、输出位置或格式："正文 2000 字以内" "输出到 ~/Desktop" "只要 Markdown 不要 Word"
- 贴社交媒体观点让它核对："有人说 XX 的现金流是假的，帮我看看"
- 指定关注点："重点看管理层和股权激励"

分析结束后，回复里只给结论和最关键的假设，完整内容在 `output/` 里的 Word 和 Excel。

**适用范围**：美股、港股、A 股和在美上市的外国公司（ADR）。

**不触发的场景**：只问股价、单个指标、一条新闻、"这家公司做什么的"——直接回答即可。

## 目录结构

```
stock-analysis/
├── SKILL.md                    # 主流程：文章结构、公司特征判断、每步要查什么、各项规则、交稿前自查
├── references/
│   ├── data-sources.md         # 数据来源优先级、各市场对应的监管文件、币种与 ADR 换算
│   ├── valuation.md            # 估值通用要求：选方法、关键假设表、同行倍数、SOTP、情景与敏感性、检查
│   ├── valuation-dcf.md        # DCF 做法（一般公司）
│   ├── valuation-financials.md # 超额收益模型做法（银行、保险、券商）
│   ├── valuation-reit.md       # 收租类公司做法（NAV、P/AFFO、股利折现、每股增长拆解）
│   ├── valuation-rnpv.md       # 尚无收入公司做法（rNPV）
│   ├── valuation-review.md     # 估值复核的四个问题、选填条件与输入骨架
│   ├── valuation-review-detail.md # 历史分位、EPV、持有回报的计算细则和完整示例
│   ├── fact-check.md           # 事实核查的易错点、核对方法、记录格式
│   └── writing.md              # 写法、Word/图表工具调用、排版检查
└── scripts/
    ├── fetch_expectations.py   # 取一致预期、预期修正、财报 EPS 对比与股价反应（yfinance）
    ├── beta.py                 # 按固定口径算 Beta（5 年周度回归 + Blume 调整）
    ├── dcf.py                  # 通用 DCF
    ├── excess_return.py        # 超额收益模型（银行、保险、券商）
    ├── reit.py                 # 收租类公司（NAV、P/AFFO、股利折现）
    ├── rnpv.py                 # 尚无收入公司的风险调整后现值
    ├── valuation_review.py     # 四个主模型共用的估值复核与回报计算
    ├── test_valuation_review.py # 离线核验输入示例、复核规则和工作簿公式
    ├── add_checks.py           # 把事实核查记录写进估值 Excel 的“核查”工作表
    └── selftest.sh             # 用各脚本自带的示例输入跑一遍，确认能出 Excel 并通过校验
```

## 工作流程

1. 确定标的，有歧义先问。
2. 判断公司特征（见下表），定下财务指标和估值方法。
3. 读 `references/data-sources.md`，取数。
4. 读 `references/valuation.md` 和对应的方法文件，按 `references/valuation-review.md` 选填复核项，跑估值脚本。
5. 读 `references/writing.md`，画图、写文章。
6. 事实核查：按 `references/fact-check.md` 回到原始文件逐条核对，记录写进 Excel。
7. 按 SKILL.md 的"交稿前自查"逐条核对，再交付。

## 文章覆盖什么

七节正文各自回答一个问题，每节第一句给结论：

| 步骤 | 回答什么 | 必查内容 |
|---|---|---|
| 1. 行业 | 赛道多大，竞争格局如何 | 市场空间（多机构口径、自下而上核对）、渗透率与生命周期阶段、政策环境；竞争格局单独成段：对手市占率、进入壁垒、替代方案，回答"为什么是这家公司" |
| 2. 商业模式 | 怎么赚钱，未来靠什么增长 | 收入构成、定价与合同、渠道地区、客户指标、单位经济（有口径时）、护城河类型与证据；增长来源单独成段：量、价、新产品、新市场、老客户扩张 |
| 3. 管理层 | 谁在掌舵，钱花得怎么样 | 背景与变动、投票权、薪酬挂钩指标、指引兑现记录（≥4 季）、资本配置记录（回购均价、并购事后回报、增发）、诚信记录 |
| 4. 财务 | 赚钱是否真实可持续 | 收入利润率趋势图、GAAP vs 调整后、FCF/OCF 比、负债与利息覆盖、股权激励稀释、经营杠杆、ROIC、市场预期对比与预期修正 |
| 5. 估值 | 现在贵不贵 | 同行倍数、三情景、两种终值法、关键假设表（含默认口径、另一种取法、每股差多少）、反推现价隐含增速、敏感性表，随文交付 Excel |
| 6. 投资逻辑 | 看多的理由 | 3–5 条，每条带数据和验证它的下一个催化剂 |
| 7. 投资风险 | 看空的理由 | 最大风险放第一，每条写明伤到哪个估值假设 |

正文之外还有：开篇公司介绍、一句话结论、总览表、本文判断、未来 12 个月的催化剂时间表（带日期）、会改变判断的信号、资料缺口。

技术面和资金面（趋势、相对强度、机构持仓、买卖时点）不在范围内。

## 公司特征 → 估值方法

| 公司特征 | 主方法 | 脚本 |
|---|---|---|
| 成熟盈利公司（默认） | DCF + 同行倍数 | `dcf.py`，见 `valuation-dcf.md` |
| 负债是经营工具（银行、保险、券商） | P/B 或 P/TBV、超额收益 | `excess_return.py`，见 `valuation-financials.md` |
| 会计利润与现金收益脱节（REITs 等收租类） | NAV、P/AFFO、股利折现 | `reit.py`，见 `valuation-reit.md` |
| 尚无收入（临床阶段药企等） | 风险调整后现值，标明置信度低 | `rnpv.py`，见 `valuation-rnpv.md` |
| 周期股 / 高增长 / 亏损 / 多业务 / 近期大额并购 | 在上述基础上叠加规则 | 见 SKILL.md "动手前" |

一家公司可以同时符合几条，规则叠加使用；冲突时取更保守的一条并在文中写明。

## 脚本用法

所有脚本通过 `uv run` 调用，不需要预装依赖。

```bash
# 市场预期（可一次传多个代码；港股 0700.HK，A 股 600519.SS / 000001.SZ）
uv run --no-project --with yfinance --with lxml python scripts/fetch_expectations.py MSFT

# Beta（可另填指数和截止日）
uv run --no-project --with yfinance --with lxml python scripts/beta.py MSFT

# 估值脚本：输入 JSON，输出带公式的 Excel
uv run --no-project --with openpyxl python scripts/dcf.py 输入.json 输出.xlsx
uv run --no-project --with openpyxl python scripts/excess_return.py 输入.json 输出.xlsx
uv run --no-project --with openpyxl python scripts/reit.py 输入.json 输出.xlsx
uv run --no-project --with openpyxl python scripts/rnpv.py 输入.json 输出.xlsx

# 核查记录写进估值 Excel（在最后一次跑估值脚本之后）
uv run --no-project --with openpyxl python scripts/add_checks.py 核查.json 估值.xlsx

# 改过脚本后自测
bash scripts/selftest.sh
```

[估值复核与持有回报](references/valuation-review.md) 说明共用的 `review` 输入。四个模型均输出安全边际。有可追溯的时点数据时才做历史分位。填写 `history`、`epv` 或 `returns` 时按需查阅[计算细则与完整示例](references/valuation-review-detail.md)。普通企业 DCF 另支持按分部收入、成本率建模，输出二维压力测试，并在“回报一致性”页把持有期末的现金流估值和市场退出假设放在一起比较。

每个估值脚本的输入 JSON 格式和字段说明写在脚本文件开头的 docstring 里。共同特点：

- `dcf.py`、`excess_return.py`、`reit.py` 支持悲观 / 基准 / 乐观多情景，按这个顺序填，中间那个用于敏感性和压力测试；折现率和永续增速默认各情景相同，不同时会给出警告。`dcf.py` 可填 `alternatives`，换一种取法重算每股价值。`rnpv.py` 用"成功率 × 销售峰值"二维表代替情景。
- 自动做反推现价（隐含增速、隐含回报率、隐含资本化率或销售峰值）和敏感性表，并对常见问题给出警告（终值占比过高、两种终值法差距大、末年增速未收敛等）。
- `dcf.py` 的年份标签默认取财年结束年份；财年在 1 月初结束（如 1 月 1 日）时自动减一年，也可用 `first_year` 指定。
- 股价与财报币种不同时填 `fx` 和 `price_currency`，ADR 填 `ads_ratio`，不手工换算。
- 输入会原样存进 Excel 的"输入"工作表，改假设时从那里取回重跑。

## 交付物

- 位置：当前项目根目录的 `output/`，不按股票分子文件夹。
- 命名：`<代码或简称>_基本面分析_<YYYY-MM-DD>.docx` 和 `<代码或简称>_估值模型_<YYYY-MM-DD>.xlsx`。
- 文章：开篇公司介绍 → 一句话结论 → 总览表 → 七节正文（每节第一句给结论）→ 本文判断、催化剂时间表、会改变判断的信号。篇幅以内容完整为准，不设字数上限；面向非专业读者，术语首次出现要解释。
- 工具：`python-docx` 写 Word，`matplotlib` 画图（两者和估值脚本一样通过 `uv run --no-project --with python-docx --with matplotlib python ...` 调用，不依赖系统 Python 里有没有装），`officecli validate` 校验、`officecli view <文件> issues` 查排版问题、`officecli view <文件> screenshot` 渲染。标题设 `keep_with_next` 防孤立页尾；图片插入前要打开看过，成稿后逐页截图复查（macOS 上为 HTML 渲染，分页是近似）。

## 核心规则（摘要）

- **数据**：监管文件 > 行情工具 > yfinance > 媒体。会变的信息一律现查并标"数据截至"日期；查不到写"未查到"。所有计算用代码跑。
- **计算**：分子分母期间匹配、口径匹配、币种匹配；写"因为 X"之前先单独改动 X 重算验证。
- **口径与判断**：计算口径用固定默认值，未来判断要列出另一种合理取值和每股变化。
- **核查**：初稿写完后重新打开原文逐条对，未能核实的在正文标出。
- **来源**：进入总览表、估值或结论的数字都附链接；分清读过原文、只读摘要、第三方转述。
- **判断**：结论不能强于证据，换一种合理方法结论就变的写成"取决于"；多种方法差距大时给区间；只说"按这些假设偏贵或偏便宜"，不给买卖建议；文末注明不构成投资建议。

完整规则见 `SKILL.md`。

## License

MIT，见 `LICENSE`。
