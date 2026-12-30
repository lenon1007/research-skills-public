# 中文投研 Skills｜从公司初筛到盈利预测和估值

这里有九个可以单独使用的 AI 投研技能。想快速看懂一家公司，先用**个股快研**。要做行业研究、项目尽调或财务测算，按下面的表格选一个，点中文名称就能看示例。

[下载全部九项](https://github.com/lenon1007/research-skills-public/archive/refs/heads/main.zip) · [按项下载](https://github.com/lenon1007/research-skills-public/releases/latest) · [看一份完整示例](skills/first-principle/examples/walkthrough.md)

**怎么用**　下载并解压，把所选技能的完整文件夹导入支持技能的 AI 助手，或让能读取本地文件的助手打开该目录。附上研究对象、截止日和已有资料，再复制表中的提问。第一次可以直接试：

> 读 stock-quick-research 文件夹里的 SKILL.md，只用 examples 中的虚构材料做一份快研。请告诉我最值得核实的问题，先不要联网。

## 做一份研究

| 技能与示例 | 准备什么 | 会得到什么 | 可复制的提问 |
|---|---|---|---|
| [个股快研](skills/stock-quick-research/examples/walkthrough.md) | 公司名称或代码、最新财报、行情，可附近期公告 | 五节简报，指出经营变化与市场预期的差异，给出跟踪、暂缓或升级深研的理由 | 用 stock-quick-research 看这家公司，收入增长但利润下降，值得继续深挖吗？ |
| [个股深研与更新](skills/stock-research/examples/walkthrough.md) | 公司财报、行业和同行资料、可用研报与行情；做更新时附上次报告 | 标准报告、深度覆盖或增量更新，含财务核对、估值、反方观点与调研问题 | 用 stock-research 深入研究这家公司。现价需要多高的增长？找出最强的反证。 |
| [行业研究](skills/industry-research/examples/walkthrough.md) | 行业范围、地区、时间段，供需、价格、成本及主要企业材料 | 行业全景或景气更新，算清单位产品赚多少钱，列出景气转折的跟踪指标 | 用 industry-research 分析这个行业，需求回升，为何交付和盈利还没跟上？ |
| [一级项目研究](skills/pe-research/examples/walkthrough.md) | 在获准环境中提供项目介绍、财务、股权结构及本轮融资条款 | 尽调重点、投资备忘录，以及考虑后续稀释和退出时间的股东回报测算 | 用 pe-research 检查这轮融资，如果退出推迟两年，股东回报会怎样？项目材料仅限当前获准环境。 |

## 解决一个分析问题

| 技能与示例 | 准备什么 | 会得到什么 | 可复制的提问 |
|---|---|---|---|
| [第一性原理拆解](skills/first-principle/examples/walkthrough.md) | 一个具体问题、已知事实和边界条件 | 把问题拆成驱动树，找出决定结果的变量、临界值和最值得补的一份证据 | 用 first-principle 拆解，订单增长要在什么条件下才能变成收入增长？ |
| [产业链卡点](skills/chain-bottleneck/examples/haijia.md) | 产品链条、各环节产能、交付周期、替代供应商等线索 | 判断哪个环节限制最终交付、瓶颈能否被绕开、利润可能留在哪里 | 用 chain-bottleneck 检查这条产业链，产品缺货时，谁最有议价权？ |
| [叙事分析](skills/story-analysis/examples/dialogue.md) | 业务材料、市场上的增长故事，以及支持或反驳它的证据 | 主流、乐观、悲观情景及各自可检验的信号，可交给盈利模型 | 用 story-analysis 比较这家公司增长的三种解释，下一季看什么能区分它们？ |
| [盈利预测](skills/earnings-model/examples/walkthrough.md) | 历史财务、分部业务量价、成本费用、资本开支及经营假设 | 各情景的收入、利润、现金流和每股收益，可生成可编辑的 Excel 模型 | 用 earnings-model 测算，如果一批设备延期验收，今年的利润和现金流各变多少？ |
| [估值分析](skills/valuation-analysis/examples/walkthrough.md) | 盈利预测或独立经营假设、现价、股本，以及可比倍数或折现参数 | 各情景的估值表、敏感性分析，以及现价要求公司兑现的经营结果 | 用 valuation-analysis 反推，在这组可比倍数下，现价要求公司赚多少钱？ |

## 资料从哪里来

已有财报、调研纪要或导出表可以直接用。要补行情、财务和盈利预期，推荐 [Wind Alice Market](https://market.windalice.com/)。**公开网页搜索首选 [Tavily](https://docs.tavily.com/documentation/api-reference/endpoint/search)**，用于定位原文和发现线索。核对关键数字时回到原始公告、财报或授权数据表。已有其他渠道也可以用。

[数据与资讯接入指南](SOURCES.md) · [运行绘图、模型与校验脚本](RUN.md)

**一级项目材料不外发。** 商业计划书、股东名册、融资条款及未公开财务数据仅在获准环境处理，不提交给公开网页搜索、外部服务或公共仓库。

## 看一个问题怎样接到模型

虚构公司澄光科技去年收入 10 亿元。今年期初设备订单 10 亿元，预计新签 8 亿元，新单当年验收 25%，维保收入 2.2 亿元。设备验收后确认收入。要追平去年，期初订单须贡献 10 − 8 × 25% − 2.2 = 5.8 亿元，所以验收率为 **58% 时持平，高于 58% 才增长**。

![虚构案例的收入驱动图，区分期初订单验收、新单当年验收和维保收入](skills/first-principle/examples/logic-tree.png)

沿着这个问题，可以先检查不同验收情景的证据，再补成本费用预测每股收益，最后算不同倍数对应的价格。已有盈利预测时可直接从估值开始。[叙事情景](skills/story-analysis/examples/story.yaml) · [盈利模型输入](skills/earnings-model/examples/earnings_inputs.yaml) · [估值模型输入](skills/valuation-analysis/examples/valuation_inputs.yaml) · [独立估值练习](skills/valuation-analysis/examples/forecast_inputs.yaml)

示例公司、数字和概率均为教学设定。产业链卡点改编自 [muxuuu/serenity-skill](https://github.com/muxuuu/serenity-skill)，对应目录保留[上游 MIT 许可证](skills/chain-bottleneck/LICENSE)。其他方法归属见[第一性原理参考书目](skills/first-principle/references/sources.md)和[叙事分析说明](skills/story-analysis/SKILL.md)。
