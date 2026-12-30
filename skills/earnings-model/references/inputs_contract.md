# 盈利模型输入说明

可以复制[可运行示例](../examples/earnings_inputs.yaml)另存。下列片段说明可选字段，省略号表示尚待填写。所有未提供的成本与其他默认项都要在研究记录中核实，不把默认值当作数据来源。

## 1. 公司、基期与计量

在 `meta` 中写 `company`（代码）、`ticker`（简称）、`market`、`currency`、`unit`、`analysis_date`。本版示例使用亿元、亿股和元每股。若用其他币种，金额、股数与每股金额的换算必须一致。比率用小数。数量与价格相乘后用 `scale` 换算，例如万吨乘元每吨需乘 0.0001 才得到亿元。

- `base` 提供完整年度、收入、毛利率、营业利润、归母净利润及有效税率。可加 `ytd`（revenue、net_parent、quarters_reported）和 `last_year_same_period_revenue` 检查剩余期要求。
- `balance_sheet_base` 要满足现金＋应收＋存货＋长期经营资产＋其他资产＝应付＋有息负债＋其他负债＋归母权益＋少数股东权益。
- `horizon.explicit` 为基期后逐年递增的预测期，`extended` 可为空列表。指定市场定价年、比较年和争议年。`shares.base` 为股本，`shares.path` 可给逐年稀释路径。
- `consensus` 可选，保留来源、统计日和分年均值、最高、最低、覆盖家数。仅用可核实的统计口径。无覆盖时整段省略。
- 逐年值可写标量、同序列表或年份字典。列表短于预测期会延用末值；年份映射缺年通常前向填充。逐项查验外推是否合理，尤其是一次性项目。

## 2. 情景和证据

`narratives` 是情景列表。工作簿采用 `mainstream`、`bull_plausible` 和 `bear_plausible` 三个键。权重有依据时总和为 1，缺乏依据时省略所有 probability 字段，不解读未加权的占位值。每个情景分别写明标签、业务定位、原型、分部、费用及资产负债假设。

`evidence_cards` 逐项填写 id、driver、value、source_type、source、date、confidence、accessibility、gap。每个关键变量一张，明确事实与推断。`visibility` 按年记录可验证程度。停止条件和翻转方向写在报告中。

## 3. 分部（`revenue.segments[]`）—— 8 原型驱动槽位

每个分部：`name`、`model`、原型驱动、`scale`、可选 `gross_margin`（分部毛利率）。分部提供的**成本**（unit_cost / cash_cost）与**毛利率**二选一；都不给则用 `costs.cogs.gross_margin`。

| model | 必填驱动 | 可选 | 收入公式 | 分部成本 |
|---|---|---|---|---|
| `simple` | `revenue:{年:值}` **或** `base_revenue` + `growth` | `gross_margin` | 直接给 / 基数×(1+g) | — |
| `A_volume_price` | `volume`、`price`、`scale` | `unit_cost`、`fixed_cost`、`gross_margin` | 量 × 价 × scale | 量×单位成本×scale + 固定成本 |
| `B_capacity` | `capacity`、`asp`、`scale` | `yield`（默认 1）、`demand`、`unit_cost` | min(产能×良率, 需求) × ASP × scale | 量×单位成本×scale |
| `C_cycle_spread` | `capacity`、`price`、`cash_cost`、`scale` | `utilization`（默认 1）、`fixed_cash_cost`、`mid_cycle_price` | 产能×开工率×价格×scale | **现金成本** = 量×单位现金成本×scale + 固定现金成本（D&A 另加，见 §4） |
| `E_penetration` | `tam`、`penetration`、`scale` | `share`（默认 1）、`price`（TAM 为数量时）、`unit_cost` | TAM×渗透率×份额(×价格)×scale | 量×单位成本×scale |
| `F_pipeline` | `assets:[{name,pos,peak_sales,launch_year}]` | `ramp`（默认 [0.1,0.3,0.6,0.85,1.0]）、`loe_year`+`decline_rate`、`pnl_basis: risk_adjusted|success` | Σ 峰值×放量[t−上市年]（×PoS） | — |
| `G_subscription` | `mode: users`：`arpu`、`scale` + (`users` 或 `users_base`+`gross_adds`+`retention`)；`mode: gmv`：`gmv`、`take_rate` | `use_average`（默认 true） | 平均用户×ARPU×scale / GMV×take rate | — |
| `H_backlog` | `backlog_base`、`new_orders`、`conversion_rate` | `inyear_rate`（默认 0） | 期初在手×转化率 + 新签×当年确认比 | — |

`D_rd_leverage` 不是分部模型，是**成本侧叠加层**：声明后研发/管理必须用 `absolute` 或 `headcount` 模式（引擎会校验）。

## 4. `costs`

```yaml
costs:
  cogs:
    mode: gross_margin | from_segments | hybrid    # 省略则自动推断：全部分部自带成本→from_segments；部分→hybrid；否则 gross_margin
    gross_margin: {2026: 0.54, ...}                # 无分部毛利率时的默认毛利率（gross_margin/hybrid 用）
    fixed_cash_cost: 2.0                           # 现金成本口径下的固定现金成本（绝对额）
  da: {mode: ratio, values: 0.02}                  # 或 {mode: absolute, values: ...} / {mode: capex_schedule, base_da: 9, useful_life: 12}
  da_in_cogs: 1.0          # 现金成本口径（from_segments/hybrid）下 D&A 计入 COGS 的比例，其余作独立费用行；毛利率口径忽略（D&A 已含在毛利率里，只作 EBITDA memo）
  rd:      {mode: ratio, values: 0.10}                                   # 三种模式：ratio 占收入比 / absolute 绝对额 / headcount 人头×人均成本
  # 或 rd: {mode: headcount, headcount: {2026: 1400, ...}, cost_per_head: {2026: 0.0095, ...}}
  selling: 0.02                                    # 裸标量/列表/{年:值} = ratio
  admin:   {mode: absolute, values: {2026: 3.0, ...}}
  tax_surcharge: 0.006
  other_opex: null
  other_income: {mode: absolute, values: 1.2}      # 经常性其他收益（投资收益/政府补助常态部分）；裸数字 = 绝对额
  non_recurring: {2026: 0.8}                       # 非经常性损益（一次性）；引擎出扣非/归母双口径
  finance: {cash_yield: 0.015, debt_rate: 0.04}    # 财务净收益 = 期初现金×利率 − 期初债务×利率（无循环引用）；或 {mode: absolute, values: ...}
  effective_tax: {2026: 0.05, 2027: 0.10, ...}     # 税率路径（优惠正常化写在这里）
  minority_ratio: 0.05
```

## 5. `capex_and_wc`

```yaml
capex_and_wc:
  capex: {mode: absolute, values: {...}}   # 或 {mode: ratio, values: 0.05}；裸值 = 绝对额
  receivable_days: 20      # 应收天数（按收入）；省略 = 基期水平
  inventory_days: 32       # 存货天数（按成本）
  payable_days: 67         # 应付天数（按成本）
  dividend_payout: 0.30    # 分红率（按归母）；或 dps: {年: 每股股利}
  buyback: {2027: 5.0}     # 回购金额（减现金与权益；股本减少请在 shares.path 体现）
  equity_raise: {2027: 8.0}# 股权融资金额（增现金与权益；新增股本在 shares.path 体现）
  debt: {2026: 60, 2027: 55, ...}   # 有息负债路径；省略 = 基期不变
  other_assets_growth: 0.0
```
BS/CF 逻辑：营运资本按天数；PPE = 期初 + capex − D&A；现金 = 期初 + CFO − capex − 分红 − 回购 + Δ债务 + 股权融资；权益 = 期初 + 归母 − 分红 − 回购 + 融资。恒等式由构造保证并输出 `balance_check`。**现金转负不自动加杠杆**，只在检验里 warn。

## 6. `extended`（延伸期，粗略）

```yaml
extended:
  revenue_growth: {2030: 0.22, 2031: 0.16}      # 必填（有延伸期时）
  gross_margin: {2030: 0.52}                    # 可省 = 沿用显式末年
  operating_margin: {2030: 0.16, 2031: 0.17}    # 可省；给则反解总费用使营业利润率收敛到目标（按末年结构分摊）
  absolute_opex_growth: {2030: 0.12}            # 可省；绝对额/人头类费用在延伸期的增速（默认 = 收入增速/2）
```

## 7. `terminal_state`（终局 = 状态不是年份）

```yaml
terminal_state:
  reached_year: 2033
  revenue: 1200            # 或 tam + share（引擎算 revenue = tam×share）
  tam: 4000
  share: 0.28
  share_cap: 0.35          # 可省；给则检验 share ≤ cap
  operating_margin: 0.35
  effective_tax: 0.15
  roic: 0.30
  reinvestment_rate: null  # 省略 = growth_after / roic
  growth_after: 0.05       # ≤ perpetual_g_cap
  description: "……"
```
引擎输出：稳态 NOPAT、稳态 FCFF、延伸末年→到达年隐含 CAGR、g 上限/ROIC vs WACC/份额上限检验。**valuation-analysis 用它做终值输入。**

## 8. 校验与输出

`earnings.yaml` 保存基期与情景、分部、利润表、资产负债和现金流、校验、证据及估值输入。`earnings_tables.md` 提供逐年摘要。检查期初余额与首次预测是否衔接，期末现金、资产负债平衡、终局增长与资本回报、毛利率偏移及对照组差异。`fail` 表示需要修正；`warn` 需要逐条解释。Excel 的隐藏工作表 `_qa` 存放复算预期值，保留该表用于核对。
