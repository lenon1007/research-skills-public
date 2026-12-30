# 在本地复算示例

先进入解压后的仓库根目录。每个技能也能单独复制，各自的 `SKILL.md` 中使用的是技能目录下的相对路径。这里的命令统一从仓库根目录运行。确保 `demo-output` 中没有要保留的同名文件。每步成功后再继续。

## 第二批 · 四个研究任务

这四项脚本只需要 Python 3.10 或更新版本的标准库。先看[来源指南](SOURCES.md)，下列例子用随包虚构数据，不连接外部服务。每条都从仓库根目录执行。

```sh
python3 -B tests/check_research.py
python3 skills/stock-quick-research/scripts/check_sources.py skills/stock-quick-research/examples/sources.json skills/stock-quick-research/examples/evidence.csv
python3 skills/stock-quick-research/scripts/quick_check.py multiples skills/stock-quick-research/examples/forecast.csv
python3 skills/stock-quick-research/scripts/quick_check.py brief skills/stock-quick-research/examples/brief.md
python3 skills/industry-research/scripts/industry_tracker.py skills/industry-research/examples/indicators.csv --as-of 2030-06-30 --html tracker.html
python3 skills/stock-research/scripts/check_financials.py skills/stock-research/examples/financials.csv --as-of 2026-06-30
python3 skills/stock-research/scripts/check_case.py skills/stock-research/examples/pe-case.json
python3 skills/pe-research/scripts/exit_returns.py skills/pe-research/examples/exit-input.json
```

快研 2026 年 PE 约 20.87 倍，2028 年标为更新中。行业结果可打开本地 tracker.html 查看。个股深研用另一家虚构公司。财务样例有意保留 0.01 亿元资产平衡差，并演示排除截止日之后的修订。定价案例中，固定利润率与倍数后验收率门槛为 78%。一级项目基准情景的年化毛回报约 5.58%。每个结果只适用于对应的教学输入。已有同名看板时换一个输出名。

## 第一批 · 五个方法与模型技能

### 准备

可选用独立的虚拟环境。macOS 和 Linux 使用以下命令。

```sh
python3 -m venv .venv
source .venv/bin/activate
python3 -m pip install -r requirements.txt
```

Windows PowerShell 可使用以下命令。后文把 `python3` 换成 `.\.venv\Scripts\python.exe`。

```powershell
py -3 -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
```

只阅读示例或做叙事分析无需安装依赖。评分脚本仅用 Python 标准库。绘图需要 Matplotlib 与中文字体，例如 Microsoft YaHei、Hiragino Sans GB 或 Noto Sans CJK SC。数值脚本的示例需要 PyYAML，工作簿工具另需 openpyxl。单个技能的依赖可按需安装。

### 1. 画出收入逻辑，验证瓶颈评分

```sh
python3 skills/first-principle/scripts/draw_logic_map.py skills/first-principle/examples/logic-tree.json demo-output/tree.png
python3 skills/chain-bottleneck/scripts/bottleneck_scorecard.py skills/chain-bottleneck/examples/haijia-scorecard.json --format md
```

检查图中两批订单是否分开，海岬设备应得到 61 分。评分表示研究优先级。具体依据见[评分说明](skills/chain-bottleneck/examples/haijia.md)。

### 2. 从叙事到盈利

先打开[叙事情景](skills/story-analysis/examples/story.yaml)，核对期初订单验收率和权重，再看[盈利输入](skills/earnings-model/examples/earnings_inputs.yaml)如何补上费用和现金流假设。

```sh
python3 skills/earnings-model/scripts/earnings_engine.py --in skills/earnings-model/examples/earnings_inputs.yaml --out demo-output
python3 skills/earnings-model/scripts/build_excel.py --in skills/earnings-model/examples/earnings_inputs.yaml --out demo-output/earnings.xlsx
```

阅读 `demo-output/earnings_tables.md`。悲观情景会出现一条预期差提示，原因见[预警解释](skills/earnings-model/examples/walkthrough.md)。如果更换输入后遇到校验失败，请检查假设再继续。

### 3. 估值与重算

```sh
python3 skills/valuation-analysis/scripts/forecast_engine.py --from-earnings demo-output/earnings.yaml --val skills/valuation-analysis/examples/valuation_inputs.yaml --out demo-output --sensitivity
python3 skills/valuation-analysis/scripts/append_valuation_sheet.py --xlsx demo-output/earnings.xlsx --models demo-output/forecast_models.yaml --val skills/valuation-analysis/examples/valuation_inputs.yaml
python3 skills/earnings-model/scripts/excel_recalc_qa.py --xlsx demo-output/earnings.xlsx
```

前两条命令生成 `forecast_models.md`、`forecast_models.yaml` 并追加估值工作表。第三条需要已安装 LibreOffice，且能在终端找到 `soffice`，macOS 默认应用目录也可识别。程序使用独立临时配置重算副本，对比 60 个关键结果并检查错误值。没有复算工具时，不能认定工作簿已通过校验。

只想看估值算法时，可独立运行远帆样本。

```sh
python3 skills/valuation-analysis/scripts/forecast_engine.py --in skills/valuation-analysis/examples/forecast_inputs.yaml --out demo-output/standalone --sensitivity
```

### 4. 换成自己的材料

把输入另存到自己的工作目录。替换企业、日期、基数、分部、证据、情景、股本、参考价和定价依据，逐项确认计量单位，删除没有依据的示意值。把上述命令的输入路径和输出目录换成对应位置。示例中已审验的路径为设备订单与维保、三种情景和 PE 定价。使用其他原型或估值方法时另行复核。
