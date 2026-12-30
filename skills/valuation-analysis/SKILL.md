---
name: valuation-analysis
description: 选用适合公司生命周期和商业模式的估值方法，比较三种经营情景、检验市场隐含假设，生成估值表和敏感性分析。可独立估算，也可接收盈利模型生成的 earnings.yaml。适合估值、反推预期、比较 PE 或 DCF 及检验定价框架变化。
---

# 公司估值与情景定价

回答三个问题。市场给哪一种业务定价？在不同故事下，经营业绩和资本需求会怎样变化？什么证据足以让估值方法或关键参数改变？

## 1. 选方法

先确认公司、估值日、币种、股本、参考价格及日期、目标财年和研究资料边界。区分已披露数字、外部预测与自己的假设。若有 `story.yaml`，按情景逐一检查生命阶段、盈利方式与证伪点。没有叙事输入时，从用户材料概括主流及替代解释。逐情景查阅[选法矩阵](references/method_selector.md)及[行业框架](references/industry_valuation_frameworks.md)，给出主方法、独立复核方法和放弃其他方法的原因，先请用户确认有实质分歧的选项。

- 稳定盈利可按前瞻 PE 定价。盈利异常时优先查常态化利润、现金流和资产回报。负 EPS 不做正倍数外推。需要 EV/EBITDA 时，核对资本开支、租赁、净债务和少数股东权益。
- 使用 DCF 时先读 [DCF 手册](references/dcf_handbook.md)。利率、再投资、竞争优势持续时间和终值必须彼此一致。引擎用整年年末折现，若分析日与基期不重合，标明时点差，另做必要的过渡期计算。
- 项目风险调整估值、分部加总、资源净值等专项方法单列底稿。框架正在切换时保留新旧两套结果，明确哪一项可观察证据触发切换。

## 2. 取得经营假设并计算

优先读取经过检验的 `earnings.yaml`，逐一核对情景键、年度、股数、净债务及非经常项目。只有简要材料时可用独立模式给出条件测算，写清缺失的业务分部和现金流假设。参数含义见[输入与复核](references/inputs.md)。

**倍数须有依据。** 同业样本列出公司、业务、预测期、口径、增长和风险差异。历史区间说明样本期、异常值处理和当前周期位置。使用增长调整时说明增长分母和可比性。缺少可比证据时只做参数敏感性演示，不给出声称代表市场的精确点值。

以下命令以当前技能目录为起点，使用 Python 3.10+ 和 PyYAML。按实际任务替换输入和输出目录，两种模式任选其一。

```sh
python3 scripts/forecast_engine.py --in examples/forecast_inputs.yaml --out output/standalone --sensitivity
```

联用时把澄光科技练习的盈利结果放在 `output/earnings.yaml`，再运行以下命令。只有在需追加估值页时才执行第二行，须安装 openpyxl。请使用已备份的工作簿副本，重名工作表默认拒绝覆盖。

```sh
python3 scripts/forecast_engine.py --from-earnings output/earnings.yaml --val examples/valuation_inputs.yaml --out output --sensitivity
python3 scripts/append_valuation_sheet.py --xlsx output/earnings.xlsx --models output/forecast_models.yaml --val examples/valuation_inputs.yaml
```

## 3. 核对并解释

留存输入、脚本输出的 `forecast_models.md`、`forecast_models.yaml` 和敏感性日志。核对目标年 EPS、每股价值和概率。发现校验失败先修正输入，每个预警须写影响。当前内在价值、未来定价和清算回收应分开列示。仅对同一口径且概率完备的互斥情景加权。缺少概率依据时不填权重，不把加权结果写成承诺回报。

用参考价格反推隐含 EPS、份额或利润率，说明反推中固定了什么、还存在什么可能解。对关键变量做单项扰动，再给一组联动变化，用可观察指标写明推翻条件。对照卖方或市场的数字要标明来源、覆盖数和日期，材料不足时列出缺口。

文字报告依次写明核心判断、方法与定价依据、分情景推导、市场隐含假设、敏感性、翻转条件及来源。Excel 追加页为生成时点的数值，修改输入后需重跑。若无脚本执行条件，明确说明只完成方法与假设审查。

[可直接试用的提问与结果](examples/walkthrough.md)
