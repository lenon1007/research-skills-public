# 投研 Skills · 从问题拆解到估值

九个中文 Agent Skills。四个用于完成研究任务，五个用于拆解问题、分析叙事和构建模型。每个目录都包含 `SKILL.md`、方法说明和虚构示例。练习不需要行情终端、付费账号或 API 密钥。

[下载全部九个技能](https://github.com/lenon1007/research-skills-public/archive/refs/heads/main.zip) · [单项下载](https://github.com/lenon1007/research-skills-public/releases/latest) · [从示例开始](skills/first-principle/examples/walkthrough.md)

## 做一份研究

**[先看数据与资讯接入指南](SOURCES.md)** · 有自己的材料就能开始。推荐用 [Wind Alice Market](https://market.windalice.com/) 补充数据，也支持其他已授权工具和手工导出。四项均附带自有取数清单、证据目录、虚构案例和可单独运行的离线工具。

| 任务 | 适用场景 | 试一个例子 |
|---|---|---|
| [行业研究](skills/industry-research/) | 全景覆盖、景气更新、框架重估、主题研究 | [需求上升为何没有带来更多交付？](skills/industry-research/examples/walkthrough.md) |
| [个股快研](skills/stock-quick-research/) | 五节简报、预期对照、是否升级深研 | [收入增长但利润下降，先查什么？](skills/stock-quick-research/examples/walkthrough.md) |
| [个股深研](skills/stock-research/) | 标准研究、深度覆盖、跟踪更新 | [市场价格要求多高的订单验收率？](skills/stock-research/examples/walkthrough.md) |
| [一级项目研究](skills/pe-research/) | 项目尽调、融资条款、稀释及退出测算 | [项目盈利后，股东多久收回多少钱？](skills/pe-research/examples/walkthrough.md) |

首次使用可以对助手说：“请读 stock-quick-research 的 SKILL.md，只用自带示例生成第一份快研。然后告诉我换成自己的公司还要提供哪些数据。先不要联网。”

## 选用分析方法与模型

| 你想解决什么问题 | 技能 | 可以看到的结果 |
|---|---|---|
| 一笔订单怎样变成收入？ | [第一性原理拆解](skills/first-principle/) | [收入临界值、逻辑图和补证清单](skills/first-principle/examples/walkthrough.md) |
| 设备紧缺，利润就一定留在设备厂吗？ | [产业链卡点](skills/chain-bottleneck/) | [瓶颈归属、证据等级和评分](skills/chain-bottleneck/examples/haijia.md) |
| 增长故事里，哪一条假设最容易被推翻？ | [叙事分析](skills/story-analysis/) | [三个可区分的经营情景](skills/story-analysis/examples/dialogue.md) |
| 验收延迟会少赚多少钱？ | [盈利预测](skills/earnings-model/) | [简化三表、每股收益和预期差](skills/earnings-model/examples/walkthrough.md) |
| 估值变化有多少来自盈利，有多少来自倍数？ | [估值分析](skills/valuation-analysis/) | [目标年定价和固定倍数对照](skills/valuation-analysis/examples/walkthrough.md) |

## 安装与体验

下载并解压，选择 `skills/` 下想用的完整目录。支持导入技能的客户端可按其说明导入单项压缩包或文件夹。也可以让能读本地文件的助手打开解压目录，直接发下面这段话。只试这个问题，无需安装 Python。

> 读 first-principle 目录里的 SKILL.md，用快速模式分析下面的虚构案例。澄光科技去年收入 10 亿元。今年期初有 10 亿元设备订单，预计新签 8 亿元，新单当年验收 25%，维保收入 2.2 亿元。设备验收才确认收入。期初订单至少要验收多少才能实现收入增长？只能向公司要一份补充材料，你选什么？

期初订单验收率恰为 **58%** 时，全年收入与去年持平。要实现增长，验收率需高于 58%。请留意助手能否区分签单、发货、验收和收款，并说清什么证据会改变答案。

![澄光科技模拟案例的收入驱动图](skills/first-principle/examples/logic-tree.png)

## 把研究接到模型

1. 用 [story-analysis](skills/story-analysis/examples/story.yaml) 比较客户按期验收、加速验收和验收延期三种情况。
2. 把订单驱动映射到 [earnings-model 输入](skills/earnings-model/examples/earnings_inputs.yaml)，补上成本、费用、资本开支和营运资本。故事文件提供判断，不能直接代替财务输入。
3. 将盈利模型生成的 `earnings.yaml` 交给 [valuation-analysis](skills/valuation-analysis/examples/valuation_inputs.yaml)，统一对比 2028 年 EPS 和倍数。另有[独立估值练习](skills/valuation-analysis/examples/forecast_inputs.yaml)，无需先跑盈利预测。

[产业链卡点案例](skills/chain-bottleneck/examples/haijia.md) 用另一家虚构企业演示如何从“产品紧缺”追问到“谁控制最终交付”。

## 运行计算和绘图

只读材料和跟随研究步骤无需 Python。运行脚本需 Python 3.10 或更新版本。第二批的四个研究工具只用标准库，可在仓库根目录运行 `python3 -B tests/check_research.py`。以下命令单独验证第一批的五个方法和模型技能。若本机使用 `python` 启动 Python 3，将命令中的 `python3` 换成 `python`。

```sh
python3 -m pip install -r requirements.txt
python3 -B tests/check_examples.py
```

测试会在临时目录复算五个示例，结束后自动清理。若需要保留输出，请阅读[逐步运行说明](RUN.md)。绘图需中文字体。工作簿公式复算另需 LibreOffice，可执行 `python3 -B tests/check_examples.py --excel`。默认测试不调用办公软件。

## 材料与适用范围

所有示例公司、证据、数字和概率均为教学设定。实际研究请使用有权使用的资料，保留来源、日期、计量单位和关键假设。内置脚本只在本地计算。接入外部工具后，助手会按获准范围调用相应来源。使用在线助手前请确认材料可以在该环境处理，不要把项目材料或密钥提交到公共仓库。输出供研究讨论，使用前请自行复核。

产业链卡点改编自 [muxuuu/serenity-skill](https://github.com/muxuuu/serenity-skill)，保留[上游 MIT 许可证](skills/chain-bottleneck/LICENSE)。[第一性原理参考书目](skills/first-principle/references/sources.md)与[叙事分析方法来源](skills/story-analysis/SKILL.md)见各自目录。上游许可证适用于对应目录。
