#!/usr/bin/env python3
"""earnings-model Excel 生成器：earnings_inputs.yaml → earnings.xlsx（活公式，三情景并排，开关驱动输出摘要）。

设计：
- 新建 .xlsx（openpyxl），无 行情终端 函数、无宏、无循环引用（利息用期初余额）；
- 骨架层 13 表固定；`驱动假设` 表按各叙事的商业模式原型生成不同驱动行（可复用模板 = 本脚本）；
- 三个叙事在 驱动假设/收入拆分/成本与费用/利润表/资产负债与现金流 各占一个并排块（全部活公式），
  `说明` 页情景开关只决定 `输出摘要` 展示哪个叙事；
- 引擎（earnings_engine.py）同时计算一遍：写 `情景对比`/`合理性检验`/`敏感性` 的值表，并把关键格的期望值写进隐藏表 `_qa`，
  供 excel_recalc_qa.py 重算后逐格对账。
- 蓝字 = 输入（可改），黑字 = 公式；金额单位 = meta.unit。

用法：
    python3 build_excel.py --in 附件/earnings_inputs.yaml --out {REPORT_DIR}/earnings.xlsx
    python3 build_excel.py --in examples/earnings_inputs.yaml --out earnings_template.xlsx --template
"""

from __future__ import annotations

import argparse
import copy
import logging
import sys
from pathlib import Path
from typing import Any, Optional

import yaml
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

sys.path.insert(0, str(Path(__file__).resolve().parent))
import earnings_engine as EE  # noqa: E402

logger = logging.getLogger("build_excel")

# ---------------------------------------------------------------- 样式
F_INPUT = Font(color="0000FF")
F_BOLD = Font(bold=True)
F_HDR = Font(bold=True, color="FFFFFF")
F_TITLE = Font(bold=True, size=14)
F_NOTE = Font(italic=True, color="7F7F7F", size=9)
FILL_HDR = PatternFill("solid", fgColor="1F4E78")
FILL_SUB = PatternFill("solid", fgColor="D9E1F2")
FILL_SCEN = {"mainstream": "DDEBF7", "bull_plausible": "E2EFDA", "bear_plausible": "FCE4D6"}
FILL_KEY = PatternFill("solid", fgColor="FFF2CC")
THIN = Side(style="thin", color="BFBFBF")
BORDER_B = Border(bottom=THIN)
FMT_MONEY = '#,##0.0;[Red]-#,##0.0;"-"'
FMT_PCT = '0.0%;[Red]-0.0%;"-"'
FMT_EPS = '0.00;[Red]-0.00;"-"'
FMT_X = '#,##0.00;[Red]-#,##0.00;"-"'
FMT_INT = '#,##0;[Red]-#,##0;"-"'
SCEN_LABEL = {"mainstream": "主流", "bull_plausible": "合理乐观", "bear_plausible": "合理悲观"}
OPEX_LINES = (("rd", "研发费用"), ("selling", "销售费用"), ("admin", "管理费用"), ("tax_surcharge", "税金及附加"), ("other_opex", "其他经营费用"))
MODEL_CN = {"simple": "简单增长", "A_volume_price": "A 量价型", "B_capacity": "B 产能约束型", "C_cycle_spread": "C 周期价差型",
            "E_penetration": "E 渗透S型", "F_pipeline": "F 管线期权型", "G_subscription": "G 订阅平台型", "H_backlog": "H 订单型"}

COL_LABEL, COL_UNIT, COL_NOTE, COL_Y0 = 1, 2, 3, 4


def q(sheet: str) -> str:
    return f"'{sheet}'!"


class XBook:
    """工作簿构造器：统一年份列、行注册表、公式引用。"""

    def __init__(self, data: dict, results: list[dict], template: bool = False):
        self.data = data
        self.meta = data["meta"]
        self.results = results
        self.template = template
        self.unit = self.meta.get("unit", "亿元")
        hz = self.meta["horizon"]
        self.years_ex = [int(y) for y in hz["explicit"]]
        self.years_ext = [int(y) for y in (hz.get("extended") or [])]
        self.years_fc = self.years_ex + self.years_ext
        self.base_year = int(self.meta["base"]["year"])
        hist_rev = (self.meta.get("history") or {}).get("revenue") or {}
        self.years_hist = sorted(int(y) for y in hist_rev.keys() if int(y) < self.base_year)
        self.years_all = self.years_hist + [self.base_year] + self.years_fc
        self.col = {y: COL_Y0 + i for i, y in enumerate(self.years_all)}
        self.base_col = self.col[self.base_year]
        self.first_fc_col = self.col[self.years_fc[0]]
        self.last_col = self.col[self.years_all[-1]]
        self.wb = Workbook()
        self.wb.remove(self.wb.active)
        self.R: dict[tuple, int] = {}          # (sheet, nkey, line) -> row
        self.C: dict[tuple, str] = {}          # (sheet, nkey, line) -> single cell address (参数格)
        self.qa: list[tuple[str, str, str, float]] = []   # (label, sheet, cell, expected)
        self.narr_inputs = {n["key"]: n for n in data["narratives"]}
        self.res_by_key = {r["key"]: r for r in results}
        self.keys = [r["key"] for r in results]

    # ---------------------------------------------------------- 基础工具
    def L(self, col: int) -> str:
        return get_column_letter(col)

    def cell(self, sheet: str, nkey: str, line: str, year: int, cur: Optional[str] = None, abs_row: bool = False) -> str:
        row = self.R[(sheet, nkey, line)]
        a = f"{self.L(self.col[year])}{'$' if abs_row else ''}{row}"
        return a if cur == sheet else f"{q(sheet)}{a}"

    def param(self, sheet: str, nkey: str, line: str, cur: Optional[str] = None) -> str:
        a = self.C[(sheet, nkey, line)]
        return a if cur == sheet else f"{q(sheet)}{a}"

    def prev_year(self, y: int) -> int:
        i = self.years_all.index(y)
        return self.years_all[i - 1]

    def new_sheet(self, name: str, title: str, year_header: bool = True, freeze: str = "D5") -> Any:
        ws = self.wb.create_sheet(name)
        ws.cell(1, 1, title).font = F_TITLE
        ws.cell(2, 1, f"{self.meta.get('ticker','')}（{self.meta.get('company','')}） · 单位 {self.unit} · 蓝字=输入可改，黑字=公式 · 生成 {self.meta.get('analysis_date','')}").font = F_NOTE
        if year_header:
            ws.cell(4, COL_LABEL, "项目").font = F_HDR
            ws.cell(4, COL_UNIT, "单位/模式").font = F_HDR
            ws.cell(4, COL_NOTE, "参数/依据").font = F_HDR
            for c in (COL_LABEL, COL_UNIT, COL_NOTE):
                ws.cell(4, c).fill = FILL_HDR
            for y in self.years_all:
                c = ws.cell(4, self.col[y], f"{y}{'A' if y <= self.base_year else 'E'}")
                c.font = F_HDR
                c.fill = FILL_HDR
                c.alignment = Alignment(horizontal="center")
            ws.column_dimensions["A"].width = 30
            ws.column_dimensions["B"].width = 12
            ws.column_dimensions["C"].width = 22
            for y in self.years_all:
                ws.column_dimensions[self.L(self.col[y])].width = 11
            ws.freeze_panes = freeze
        return ws

    def hide_hist(self, ws) -> None:
        for y in self.years_hist:
            ws.column_dimensions[self.L(self.col[y])].hidden = True

    def scen_header(self, ws, row: int, nkey: str, extra: str = "") -> int:
        lbl = f"【{SCEN_LABEL.get(nkey, nkey)}】{self.narr_inputs[nkey].get('label', '')}  {extra}"
        c = ws.cell(row, 1, lbl)
        c.font = F_BOLD
        for cc in range(1, self.last_col + 1):
            ws.cell(row, cc).fill = PatternFill("solid", fgColor=FILL_SCEN.get(nkey, "EDEDED"))
        return row + 1

    def sub_header(self, ws, row: int, text: str) -> int:
        c = ws.cell(row, 1, text)
        c.font = F_BOLD
        c.fill = FILL_SUB
        return row + 1

    def write_series(self, ws, row: int, label: str, sheet: str, nkey: str, line: str, *,
                     values: Optional[dict] = None, formulas: Optional[dict] = None, years: Optional[list] = None,
                     unit: str = "", note: str = "", fmt: str = FMT_MONEY, is_input: bool = False, bold: bool = False,
                     register: bool = True) -> int:
        """写一行：values 为 {year: 值}（输入蓝字），formulas 为 {year: '=...'}；两者可同时给（不同年份）。"""
        ws.cell(row, COL_LABEL, label).font = F_BOLD if bold else Font()
        if unit:
            ws.cell(row, COL_UNIT, unit)
        if note:
            ws.cell(row, COL_NOTE, note).font = F_NOTE
        for y, v in (values or {}).items():
            c = ws.cell(row, self.col[int(y)], v)
            c.number_format = fmt
            if is_input:
                c.font = F_INPUT
        for y, f in (formulas or {}).items():
            c = ws.cell(row, self.col[int(y)], f)
            c.number_format = fmt
            if bold:
                c.font = F_BOLD
        if register:
            self.R[(sheet, nkey, line)] = row
        return row + 1

    def write_param(self, ws, row: int, label: str, value: Any, sheet: str, nkey: str, line: str, note: str = "", fmt: Optional[str] = None) -> int:
        ws.cell(row, COL_LABEL, label)
        c = ws.cell(row, COL_NOTE, value)
        c.font = F_INPUT
        if fmt:
            c.number_format = fmt
        if note:
            ws.cell(row, COL_UNIT, note).font = F_NOTE
        self.C[(sheet, nkey, line)] = f"$C${row}"
        return row + 1

    def ser(self, spec: Any, label: str, years: Optional[list] = None, default: Optional[float] = None) -> dict[int, float]:
        return EE.as_series(spec, years or self.years_ex, label, default=default)

    # ================================================================ 0 说明
    def build_cover(self) -> None:
        ws = self.wb.create_sheet("说明")
        m = self.meta
        hz = m["horizon"]
        ws.column_dimensions["A"].width = 26
        ws.column_dimensions["B"].width = 60
        ws.column_dimensions["C"].width = 40
        ws.cell(1, 1, "盈利预测模型（earnings-model）" + ("  —— 空白模板：数字均为占位，请替换；改分部 model 即可切换原型" if self.template else "")).font = F_TITLE
        rows = [
            ("证券代码 / 简称", f"{m.get('company')} / {m.get('ticker')}"),
            ("市场 / 币种 / 金额单位", f"{m.get('market')} / {m.get('currency')} / {self.unit}（股本 亿股，EPS 元）"),
            ("分析日期", str(m.get("analysis_date"))),
            ("基期", f"{m['base'].get('year')}A" + (f" + {m['base'].get('last_period')}（YTD 已披露）" if m['base'].get('last_period') else "")),
            ("显式期 / 延伸期", f"{self.years_ex[0]}–{self.years_ex[-1]}E / {('–'.join(str(y) for y in (self.years_ext[0], self.years_ext[-1])) + 'E') if self.years_ext else '无'}"),
            ("已定价年 / 定价锚年 / 争议年", f"{hz.get('priced_year')} / {hz.get('anchor_year')} / {hz.get('debate_year')}"),
        ]
        r = 3
        for k, v in rows:
            ws.cell(r, 1, k).font = F_BOLD
            ws.cell(r, 2, v)
            r += 1
        r += 1
        ws.cell(r, 1, "情景开关（输出摘要用）").font = F_BOLD
        labels = [SCEN_LABEL.get(k, k) for k in self.keys]
        sw = ws.cell(r, 2, labels[0])
        sw.font = F_INPUT
        sw.fill = FILL_KEY
        dv = DataValidation(type="list", formula1='"' + ",".join(labels) + '"', allow_blank=False)
        ws.add_data_validation(dv)
        dv.add(sw)
        self.switch_cell = f"'说明'!$B${r}"
        r += 1
        ws.cell(r, 1, "情景序号（自动）")
        # 列表放在 D 列隐藏区
        for i, lb in enumerate(labels):
            ws.cell(r + i, 4, lb)
        ws.cell(r, 2, f"=MATCH($B${r-1},$D${r}:$D${r+len(labels)-1},0)")
        self.switch_idx = f"'说明'!$B${r}"
        ws.column_dimensions["D"].hidden = True
        r += 2
        ws.cell(r, 1, "工作表导航").font = F_BOLD
        r += 1
        nav = [
            ("历史财务", "年度历史（值，来源见 C 列）"),
            ("驱动假设 ★", "按商业模式原型的驱动行 × 三情景（蓝字可改）；含成本/费用/资本开支/延伸期/终局/证据卡"),
            ("收入拆分", "分部收入构建（公式）"),
            ("成本与费用", "变动/固定成本、折旧摊销、费用行（公式）"),
            ("利润表", "三情景利润表并排（公式），扣非/归母双口径，稀释 EPS"),
            ("资产负债与现金流", "简化 BS/CF：营运资本天数、capex、折旧、债务、分红 → FCF/净负债/BVPS/DPS/ROIC（公式）"),
            ("一致预期对照", "我们 vs 卖方（均值/高/低）逐年 + 差异分解 + 需归因标记"),
            ("情景对比", "三情景并排 + 能见度 + 终局状态（引擎值表）"),
            ("合理性检验", "引擎检验 + 活公式校验"),
            ("敏感性", "枢纽驱动 × 次驱动 → 争议年 EPS（引擎值表）"),
            ("估值接口", "交 valuation-analysis：逐年 EPS/归母/EBITDA/FCF/BVPS/DPS + 中枢 EPS/终局"),
            ("输出摘要", "一页纸（随情景开关切换）"),
        ]
        for k, v in nav:
            ws.cell(r, 1, k)
            ws.cell(r, 2, v)
            r += 1
        r += 1
        ws.cell(r, 1, "使用约定").font = F_BOLD
        r += 1
        for t in ("蓝字 = 输入假设，可直接改；黑字 = 公式，改后自动联动（三情景各自独立公式链）",
                  "改了假设后 情景对比/合理性检验/敏感性 三张值表不会自动更新，需重跑 build_excel.py（或以 利润表/估值接口 的公式为准）",
                  "利息用期初现金/债务计算，无循环引用；现金转负不自动加杠杆（合理性检验会提示）",
                  "延伸期（T+4/T+5）只给增速与利润率收敛，不建分部；终局是状态（稳态收入/利润率/ROIC/到达年）不是年份",
                  "数据来源：历史财务/一致预期见各表 C 列与 earnings.md 数据附录；本工作簿不依赖 行情终端 插件"):
            ws.cell(r, 1, "•")
            ws.cell(r, 2, t)
            r += 1
        self.ws_cover = ws

    # ================================================================ 1 历史财务
    def build_history(self) -> None:
        ws = self.new_sheet("历史财务", "历史财务（年度）", freeze="D5")
        hist = self.meta.get("history") or {}
        r = 5
        base = self.meta["base"]
        rows = [("营业总收入", "revenue", FMT_MONEY), ("毛利率", "gross_margin", FMT_PCT), ("营业利润率", "operating_margin", FMT_PCT),
                ("归母净利润", "net_parent", FMT_MONEY), ("EPS", "eps", FMT_EPS), ("经营现金流", "cfo", FMT_MONEY), ("资本开支", "capex", FMT_MONEY)]
        for lbl, k, fmt in rows:
            vals = {}
            h = hist.get(k) or {}
            for y, v in h.items():
                if int(y) in self.col and int(y) <= self.base_year and v is not None:
                    vals[int(y)] = float(v)
            if k in ("revenue", "gross_margin", "operating_margin", "net_parent") and base.get(k if k != "operating_margin" else "operating_profit") is not None:
                if k == "operating_margin":
                    vals[self.base_year] = float(base["operating_profit"]) / float(base["revenue"])
                else:
                    vals.setdefault(self.base_year, float(base[k]))
            r = self.write_series(ws, r, lbl, "历史财务", "_", k, values=vals, fmt=fmt, is_input=True, note=str(hist.get("source", "")) if lbl == "营业总收入" else "")
        # 增速
        rr = self.R[("历史财务", "_", "revenue")]
        f = {}
        for y in self.years_hist[1:] + [self.base_year]:
            py = self.prev_year(y)
            f[y] = f"=IF({self.L(self.col[py])}{rr}>0,{self.L(self.col[y])}{rr}/{self.L(self.col[py])}{rr}-1,\"\")"
        self.write_series(ws, r, "　收入同比", "历史财务", "_", "rev_yoy", formulas=f, fmt=FMT_PCT)
        r += 2
        hq = self.meta.get("history_quarterly")
        if hq:
            ws.cell(r, 1, "季度（近 8–12 季）").font = F_BOLD
            r += 1
            qs = list(hq.keys())
            ws.cell(r, 1, "期间")
            for i, qk in enumerate(qs):
                ws.cell(r, 4 + i, str(qk)).font = F_BOLD
            r += 1
            for lbl, k, fmt in (("营业总收入", "revenue", FMT_MONEY), ("归母净利润", "net_parent", FMT_MONEY), ("毛利率", "gross_margin", FMT_PCT)):
                ws.cell(r, 1, lbl)
                for i, qk in enumerate(qs):
                    v = (hq[qk] or {}).get(k)
                    if v is not None:
                        c = ws.cell(r, 4 + i, float(v))
                        c.number_format = fmt
                        c.font = F_INPUT
                r += 1
        for y in self.years_fc:
            ws.column_dimensions[self.L(self.col[y])].hidden = True

    # ================================================================ 2 驱动假设
    def build_drivers(self) -> None:
        S = "驱动假设"
        ws = self.new_sheet(S, "驱动假设 ★（按商业模式原型；蓝字可改）")
        self.hide_hist(ws)
        r = 5
        for nkey in self.keys:
            n = self.narr_inputs[nkey]
            arch = n.get("archetype") or {}
            r = self.scen_header(ws, r, nkey, f"原型：{MODEL_CN.get(arch.get('primary'), arch.get('primary'))}"
                                 + (f" + 叠加 {'/'.join(arch.get('overlays'))}" if arch.get("overlays") else "") + f"  概率 {n.get('probability')}")
            vis = n.get("visibility") or {}
            if vis:
                r = self.write_series(ws, r, "能见度（人判）", S, nkey, "visibility", values={int(y): v for y, v in vis.items() if int(y) in self.col},
                                      fmt="@", is_input=True, note="高/中高/中/中低/低")
            # ---- 分部
            for seg in (n.get("revenue") or {}).get("segments") or []:
                r = self.build_driver_segment(ws, r, nkey, seg)
            # ---- 成本
            r = self.build_driver_costs(ws, r, nkey, n)
            # ---- capex & wc
            r = self.build_driver_capex(ws, r, nkey, n)
            # ---- 延伸期 / 终局
            r = self.build_driver_extended(ws, r, nkey, n)
            # ---- 证据卡
            cards = n.get("evidence_cards") or []
            if cards:
                r = self.sub_header(ws, r, "证据卡（枢纽驱动研究留痕）")
                hdrs = ["id", "驱动", "取值", "来源类型", "来源", "日期", "置信度", "可达性", "缺口"]
                for i, h in enumerate(hdrs):
                    ws.cell(r, 1 + i, h).font = F_BOLD
                r += 1
                for cd in cards:
                    for i, k in enumerate(("id", "driver", "value", "source_type", "source", "date", "confidence", "accessibility", "gap")):
                        ws.cell(r, 1 + i, str(cd.get(k, "")))
                    r += 1
            r += 1
        self.ws_drivers = ws

    def build_driver_segment(self, ws, r: int, nkey: str, seg: dict) -> int:
        S = "驱动假设"
        name = seg.get("name", "分部")
        model = seg.get("model", "simple")
        r = self.sub_header(ws, r, f"分部：{name}（{MODEL_CN.get(model, model)}）")
        yrs = self.years_ex
        lbl = f"segments[{name}]"

        def W(line: str, label: str, spec: Any, unit: str = "", fmt: str = FMT_X, default: Optional[float] = None, note: str = "") -> None:
            nonlocal r
            if spec is None and default is None:
                return
            vals = self.ser(spec, f"{lbl}.{line}", default=default)
            r = self.write_series(ws, r, f"　{label}", S, nkey, f"seg:{name}:{line}", values=vals, unit=unit, fmt=fmt, is_input=True, note=note)

        def P(line: str, label: str, value: Any, note: str = "", fmt: Optional[str] = None) -> None:
            nonlocal r
            if value is None:
                return
            r = self.write_param(ws, r, f"　{label}", value, S, nkey, f"seg:{name}:{line}", note=note, fmt=fmt)

        scale = seg.get("scale", 1.0)
        if model == "simple":
            if seg.get("revenue") is not None:
                W("revenue", "分部收入", seg["revenue"], self.unit, FMT_MONEY)
            else:
                P("base_revenue", "基期收入", float(seg["base_revenue"]), note=self.unit, fmt=FMT_MONEY)
                W("growth", "收入增速", seg["growth"], "%", FMT_PCT)
        elif model == "A_volume_price":
            W("volume", "销量", seg.get("volume"), seg.get("volume_unit", "量"))
            W("price", "单价", seg.get("price"), seg.get("price_unit", "价"))
            P("scale", "换算系数 scale", scale, note="量×价×scale=金额单位")
            W("unit_cost", "单位变动成本", seg.get("unit_cost"), seg.get("price_unit", "价"))
            W("fixed_cost", "固定成本", seg.get("fixed_cost"), self.unit, FMT_MONEY)
        elif model == "B_capacity":
            W("capacity", "产能/配额", seg.get("capacity"), seg.get("volume_unit", "量"))
            W("yield", "良率", seg.get("yield"), "%", FMT_PCT, default=1.0)
            W("asp", "ASP", seg.get("asp"), seg.get("price_unit", "价"))
            W("demand", "需求上限", seg.get("demand"), seg.get("volume_unit", "量"))
            P("scale", "换算系数 scale", scale, note="量×价×scale=金额单位")
            W("unit_cost", "单位成本", seg.get("unit_cost"), seg.get("price_unit", "价"))
        elif model == "C_cycle_spread":
            W("capacity", "产能", seg.get("capacity"), seg.get("volume_unit", "量"))
            W("utilization", "开工率", seg.get("utilization"), "%", FMT_PCT, default=1.0)
            W("price", "价格", seg.get("price"), seg.get("price_unit", "价"))
            W("cash_cost", "单位现金成本", seg.get("cash_cost"), seg.get("price_unit", "价"))
            W("fixed_cash_cost", "固定现金成本", seg.get("fixed_cash_cost"), self.unit, FMT_MONEY)
            P("scale", "换算系数 scale", scale, note="量×价×scale=金额单位")
            P("mid_cycle_price", "周期中枢价格", seg.get("mid_cycle_price"), note="估值接口用（中枢 EPS）")
        elif model == "E_penetration":
            W("tam", "TAM", seg.get("tam"), seg.get("volume_unit", "量/额"))
            W("penetration", "渗透率", seg.get("penetration"), "%", FMT_PCT)
            W("share", "份额", seg.get("share"), "%", FMT_PCT, default=1.0)
            W("price", "单价", seg.get("price"), seg.get("price_unit", "价"))
            P("scale", "换算系数 scale", scale, note="TAM×渗透×份额(×价)×scale")
            W("unit_cost", "单位成本", seg.get("unit_cost"), seg.get("price_unit", "价"))
        elif model == "F_pipeline":
            P("pnl_basis", "P&L 口径", seg.get("pnl_basis", "risk_adjusted"), note="risk_adjusted / success")
            for a in seg.get("assets") or []:
                an = a.get("name", "资产")
                r = self.write_param(ws, r, f"　资产 {an}：峰值销售", float(a.get("peak_sales")), S, nkey, f"seg:{name}:asset:{an}:peak", note=self.unit, fmt=FMT_MONEY)
                r = self.write_param(ws, r, f"　资产 {an}：成功概率 PoS", float(a.get("pos", 1.0)), S, nkey, f"seg:{name}:asset:{an}:pos", fmt=FMT_PCT)
                r = self.write_param(ws, r, f"　资产 {an}：上市年", int(a.get("launch_year")), S, nkey, f"seg:{name}:asset:{an}:launch")
                ramp = [float(x) for x in (a.get("ramp") or [0.1, 0.3, 0.6, 0.85, 1.0])]
                ws.cell(r, COL_LABEL, f"　资产 {an}：放量曲线（上市第1..n年）")
                for i, v in enumerate(ramp):
                    c = ws.cell(r, COL_Y0 + i, v)
                    c.font = F_INPUT
                    c.number_format = FMT_PCT
                self.C[(S, nkey, f"seg:{name}:asset:{an}:ramp")] = f"${self.L(COL_Y0)}${r}:${self.L(COL_Y0 + len(ramp) - 1)}${r}"
                r += 1
                if a.get("loe_year") is not None:
                    ws.cell(r, COL_LABEL, f"　资产 {an}：专利到期 {a.get('loe_year')} 后年衰减 {a.get('decline_rate', 0)}（Excel 公式未含衰减，以引擎值为准）").font = F_NOTE
                    r += 1
        elif model == "G_subscription":
            mode = seg.get("mode", "users")
            P("mode", "模式", mode, note="users / gmv")
            if mode == "gmv":
                W("gmv", "GMV", seg.get("gmv"), seg.get("volume_unit", "额"), FMT_MONEY)
                W("take_rate", "变现率 take rate", seg.get("take_rate"), "%", FMT_PCT)
                P("scale", "换算系数 scale", scale)
            else:
                if seg.get("users") is not None:
                    W("users", "期末用户", seg["users"], seg.get("volume_unit", "人"))
                    P("users_base", "基期用户", float(seg.get("users_base", self.ser(seg["users"], "u")[yrs[0]])))
                else:
                    P("users_base", "基期用户", float(seg.get("users_base")))
                    W("gross_adds", "新增用户", seg.get("gross_adds"), seg.get("volume_unit", "人"), default=0.0)
                    W("retention", "留存率", seg.get("retention"), "%", FMT_PCT, default=1.0)
                W("arpu", "ARPU", seg.get("arpu"), seg.get("price_unit", "价"))
                P("scale", "换算系数 scale", scale)
                P("use_average", "按平均用户计收入", 1 if seg.get("use_average", True) else 0, note="1=平均，0=期末")
        elif model == "H_backlog":
            P("backlog_base", "基期在手订单", float(seg.get("backlog_base")), note=self.unit, fmt=FMT_MONEY)
            W("new_orders", "新签订单", seg.get("new_orders"), self.unit, FMT_MONEY)
            W("conversion_rate", "期初在手转化率", seg.get("conversion_rate"), "%", FMT_PCT)
            W("inyear_rate", "新签当年确认比", seg.get("inyear_rate"), "%", FMT_PCT, default=0.0)
        if seg.get("gross_margin") is not None:
            W("gross_margin", "分部毛利率", seg["gross_margin"], "%", FMT_PCT)
        return r

    def build_driver_costs(self, ws, r: int, nkey: str, n: dict) -> int:
        S = "驱动假设"
        costs = n.get("costs") or {}
        res = self.res_by_key[nkey]
        r = self.sub_header(ws, r, "成本与费用假设")
        cogs = costs.get("cogs") or {}
        r = self.write_param(ws, r, "营业成本口径", res["cogs_mode"], S, nkey, "cogs_mode", note="gross_margin/from_segments/hybrid")
        if cogs.get("gross_margin") is not None:
            r = self.write_series(ws, r, "默认毛利率（无分部毛利率时）", S, nkey, "cogs_gm", values=self.ser(cogs["gross_margin"], "cogs.gm"), unit="%", fmt=FMT_PCT, is_input=True)
        r = self.write_series(ws, r, "固定现金成本", S, nkey, "fixed_cash_cost", values=self.ser(cogs.get("fixed_cash_cost"), "fcc", default=0.0), unit=self.unit, fmt=FMT_MONEY, is_input=True)
        da = costs.get("da") or {"mode": "ratio", "values": 0.0}
        r = self.write_param(ws, r, "折旧摊销模式", da.get("mode", "ratio"), S, nkey, "da_mode", note="ratio/absolute/capex_schedule")
        if da.get("mode") == "capex_schedule":
            r = self.write_param(ws, r, "　基期 D&A（常数）", float(da.get("base_da", 0.0)), S, nkey, "da_base", note=self.unit, fmt=FMT_MONEY)
            r = self.write_param(ws, r, "　新增 capex 折旧年限", float(da.get("useful_life", 10)), S, nkey, "da_life", note="年（次年起提）")
        elif da.get("mode") == "absolute":
            r = self.write_series(ws, r, "　折旧摊销（绝对额）", S, nkey, "da_values", values=self.ser(da.get("values"), "da", years=self.years_fc), unit=self.unit, fmt=FMT_MONEY, is_input=True)
        else:
            r = self.write_series(ws, r, "　折旧摊销/收入", S, nkey, "da_values", values=self.ser(da.get("values", 0.0), "da", years=self.years_fc), unit="%", fmt=FMT_PCT, is_input=True)
        da_in = costs.get("da_in_cogs", 1.0 if res["cogs_mode"] == "from_segments" else 0.0)
        r = self.write_param(ws, r, "D&A 计入营业成本比例（现金成本口径）", float(da_in), S, nkey, "da_in_cogs", fmt=FMT_PCT)
        for k, lbl in OPEX_LINES:
            spec = costs.get(k)
            mode = res["opex_modes"].get(k, "none")
            if mode == "none":
                continue
            r = self.write_param(ws, r, f"{lbl}：模式", mode, S, nkey, f"opex_mode:{k}", note="ratio/absolute/headcount")
            if mode == "ratio":
                vals = spec.get("values") if (isinstance(spec, dict) and "mode" in spec) else spec
                r = self.write_series(ws, r, f"　{lbl}/收入", S, nkey, f"opex:{k}", values=self.ser(vals, k), unit="%", fmt=FMT_PCT, is_input=True)
            elif mode == "absolute":
                r = self.write_series(ws, r, f"　{lbl}（绝对额）", S, nkey, f"opex:{k}", values=self.ser(spec.get("values"), k), unit=self.unit, fmt=FMT_MONEY, is_input=True)
            elif mode == "headcount":
                r = self.write_series(ws, r, f"　{lbl}：人头", S, nkey, f"opex_hc:{k}", values=self.ser(spec.get("headcount"), k), unit="人", fmt=FMT_INT, is_input=True)
                r = self.write_series(ws, r, f"　{lbl}：人均成本", S, nkey, f"opex_cph:{k}", values=self.ser(spec.get("cost_per_head"), k), unit=f"{self.unit}/人", fmt="0.0000", is_input=True)
        # 其他收益 / 非经常 / 财务 / 税率 / 少数股东 / 股本
        for k, lbl in (("other_income", "其他收益（经常）"), ("non_recurring", "非经常性损益")):
            spec = costs.get(k)
            if isinstance(spec, dict) and spec.get("mode") == "ratio":
                r = self.write_param(ws, r, f"{lbl}：模式", "ratio", S, nkey, f"{k}_mode")
                r = self.write_series(ws, r, f"　{lbl}/收入", S, nkey, k, values=self.ser(spec.get("values"), k, years=self.years_fc), unit="%", fmt=FMT_PCT, is_input=True)
            else:
                vals = spec.get("values") if (isinstance(spec, dict) and "mode" in spec) else spec
                r = self.write_param(ws, r, f"{lbl}：模式", "absolute", S, nkey, f"{k}_mode")
                r = self.write_series(ws, r, f"　{lbl}（绝对额）", S, nkey, k, values=self.ser(vals, k, years=self.years_fc, default=0.0), unit=self.unit, fmt=FMT_MONEY, is_input=True)
        fin = costs.get("finance") or {}
        if fin.get("mode") == "absolute":
            r = self.write_param(ws, r, "财务净收益：模式", "absolute", S, nkey, "fin_mode")
            r = self.write_series(ws, r, "　财务净收益（绝对额）", S, nkey, "fin_values", values=self.ser(fin.get("values"), "fin", years=self.years_fc), unit=self.unit, fmt=FMT_MONEY, is_input=True)
        else:
            r = self.write_param(ws, r, "财务净收益：模式", "from_bs", S, nkey, "fin_mode", note="期初现金×利率−期初债务×利率")
            r = self.write_series(ws, r, "　现金收益率", S, nkey, "cash_yield", values=self.ser(fin.get("cash_yield"), "cy", years=self.years_fc, default=0.0), unit="%", fmt=FMT_PCT, is_input=True)
            r = self.write_series(ws, r, "　债务利率", S, nkey, "debt_rate", values=self.ser(fin.get("debt_rate"), "dr", years=self.years_fc, default=0.0), unit="%", fmt=FMT_PCT, is_input=True)
        base = self.meta["base"]
        r = self.write_series(ws, r, "有效税率", S, nkey, "tax_rate", values=self.ser(costs.get("effective_tax"), "tax", years=self.years_fc, default=float(base.get("effective_tax", 0.25))), unit="%", fmt=FMT_PCT, is_input=True)
        r = self.write_series(ws, r, "少数股东损益/净利润", S, nkey, "minority_ratio", values=self.ser(costs.get("minority_ratio"), "mr", years=self.years_fc, default=float(self.meta.get("minority_ratio", 0.0))), unit="%", fmt=FMT_PCT, is_input=True)
        sh = self.meta.get("shares") or {}
        r = self.write_series(ws, r, "稀释股本", S, nkey, "shares", values=self.ser(n.get("shares_path", sh.get("path")), "shares", years=self.years_fc, default=float(sh.get("base"))), unit="亿股", fmt=FMT_X, is_input=True)
        return r

    def build_driver_capex(self, ws, r: int, nkey: str, n: dict) -> int:
        S = "驱动假设"
        cw = n.get("capex_and_wc") or {}
        r = self.sub_header(ws, r, "资本开支 / 营运资本 / 融资分红")
        capex = cw.get("capex")
        if isinstance(capex, dict) and capex.get("mode") == "ratio":
            r = self.write_param(ws, r, "资本开支：模式", "ratio", S, nkey, "capex_mode")
            r = self.write_series(ws, r, "　资本开支/收入", S, nkey, "capex", values=self.ser(capex.get("values"), "capex", years=self.years_fc), unit="%", fmt=FMT_PCT, is_input=True)
        else:
            vals = capex.get("values") if (isinstance(capex, dict) and "mode" in capex) else capex
            r = self.write_param(ws, r, "资本开支：模式", "absolute", S, nkey, "capex_mode")
            r = self.write_series(ws, r, "　资本开支（绝对额）", S, nkey, "capex", values=self.ser(vals, "capex", years=self.years_fc, default=0.0), unit=self.unit, fmt=FMT_MONEY, is_input=True)
        base = self.meta["base"]
        bsb = self.meta.get("balance_sheet_base") or {}
        base_rev = float(base["revenue"])
        base_cogs = float(base.get("cogs", base_rev * (1 - float(base.get("gross_margin", 0)))))
        d_ar = float(bsb.get("receivables", 0)) / base_rev * 365 if base_rev else 0.0
        d_inv = float(bsb.get("inventory", 0)) / base_cogs * 365 if base_cogs else 0.0
        d_ap = float(bsb.get("payables", 0)) / base_cogs * 365 if base_cogs else 0.0
        r = self.write_series(ws, r, "应收天数（按收入）", S, nkey, "ar_days", values=self.ser(cw.get("receivable_days"), "ar", years=self.years_fc, default=d_ar), unit="天", fmt=FMT_X, is_input=True)
        r = self.write_series(ws, r, "存货天数（按成本）", S, nkey, "inv_days", values=self.ser(cw.get("inventory_days"), "inv", years=self.years_fc, default=d_inv), unit="天", fmt=FMT_X, is_input=True)
        r = self.write_series(ws, r, "应付天数（按成本）", S, nkey, "ap_days", values=self.ser(cw.get("payable_days"), "ap", years=self.years_fc, default=d_ap), unit="天", fmt=FMT_X, is_input=True)
        if cw.get("dps") is not None:
            r = self.write_param(ws, r, "分红：模式", "dps", S, nkey, "div_mode")
            r = self.write_series(ws, r, "　每股股利 DPS", S, nkey, "dps", values=self.ser(cw.get("dps"), "dps", years=self.years_fc), unit="元", fmt=FMT_EPS, is_input=True)
        else:
            r = self.write_param(ws, r, "分红：模式", "payout", S, nkey, "div_mode")
            r = self.write_series(ws, r, "　分红率（按归母）", S, nkey, "payout", values=self.ser(cw.get("dividend_payout"), "payout", years=self.years_fc, default=0.0), unit="%", fmt=FMT_PCT, is_input=True)
        r = self.write_series(ws, r, "回购金额", S, nkey, "buyback", values=self.ser(cw.get("buyback"), "bb", years=self.years_fc, default=0.0), unit=self.unit, fmt=FMT_MONEY, is_input=True)
        r = self.write_series(ws, r, "股权融资金额", S, nkey, "equity_raise", values=self.ser(cw.get("equity_raise"), "er", years=self.years_fc, default=0.0), unit=self.unit, fmt=FMT_MONEY, is_input=True)
        r = self.write_series(ws, r, "有息负债（期末）", S, nkey, "debt", values=self.ser(cw.get("debt"), "debt", years=self.years_fc, default=float(bsb.get("debt", 0.0))), unit=self.unit, fmt=FMT_MONEY, is_input=True)
        r = self.write_series(ws, r, "其他资产增速", S, nkey, "oa_growth", values=self.ser(cw.get("other_assets_growth"), "oag", years=self.years_fc, default=0.0), unit="%", fmt=FMT_PCT, is_input=True)
        return r

    def build_driver_extended(self, ws, r: int, nkey: str, n: dict) -> int:
        S = "驱动假设"
        ext = n.get("extended") or {}
        if self.years_ext:
            r = self.sub_header(ws, r, "延伸期（T+4/T+5，粗略：只给增速与利润率收敛）")
            r = self.write_series(ws, r, "总收入增速", S, nkey, "ext_growth", values=self.ser(ext.get("revenue_growth"), "extg", years=self.years_ext), unit="%", fmt=FMT_PCT, is_input=True)
            gm = ext.get("gross_margin")
            r = self.write_series(ws, r, "毛利率（空=沿用显式末年）", S, nkey, "ext_gm", values=(self.ser(gm, "extgm", years=self.years_ext) if gm is not None else {}), unit="%", fmt=FMT_PCT, is_input=True)
            om = ext.get("operating_margin")
            r = self.write_series(ws, r, "营业利润率目标（空=不收敛）", S, nkey, "ext_opm", values=(self.ser(om, "extom", years=self.years_ext) if om is not None else {}), unit="%", fmt=FMT_PCT, is_input=True)
            ag = ext.get("absolute_opex_growth")
            r = self.write_series(ws, r, "绝对额费用增速（空=收入增速/2）", S, nkey, "ext_absg", values=(self.ser(ag, "extag", years=self.years_ext) if ag is not None else {}), unit="%", fmt=FMT_PCT, is_input=True)
        ts = n.get("terminal_state") or {}
        if ts:
            r = self.sub_header(ws, r, "终局状态（状态不是年份）")
            r = self.write_param(ws, r, "到达年", int(ts.get("reached_year", self.years_fc[-1])), S, nkey, "ts_year")
            if ts.get("revenue") is not None:
                r = self.write_param(ws, r, "稳态收入", float(ts["revenue"]), S, nkey, "ts_rev", note=self.unit, fmt=FMT_MONEY)
            if ts.get("tam") is not None:
                r = self.write_param(ws, r, "终局 TAM", float(ts["tam"]), S, nkey, "ts_tam", note=self.unit, fmt=FMT_MONEY)
                r = self.write_param(ws, r, "终局份额", float(ts.get("share", 0)), S, nkey, "ts_share", fmt=FMT_PCT)
                if ts.get("share_cap") is not None:
                    r = self.write_param(ws, r, "份额上限", float(ts["share_cap"]), S, nkey, "ts_share_cap", fmt=FMT_PCT)
            r = self.write_param(ws, r, "稳态营业利润率", float(ts.get("operating_margin", 0)), S, nkey, "ts_opm", fmt=FMT_PCT)
            r = self.write_param(ws, r, "稳态税率", float(ts.get("effective_tax", 0.25)), S, nkey, "ts_tax", fmt=FMT_PCT)
            if ts.get("roic") is not None:
                r = self.write_param(ws, r, "稳态 ROIC", float(ts["roic"]), S, nkey, "ts_roic", fmt=FMT_PCT)
            r = self.write_param(ws, r, "终局后增速", float(ts.get("growth_after", 0.03)), S, nkey, "ts_g", fmt=FMT_PCT)
            if ts.get("description"):
                ws.cell(r, COL_LABEL, "描述")
                ws.cell(r, COL_NOTE, str(ts["description"])).font = F_NOTE
                r += 1
        return r

    # ================================================================ 3 收入拆分
    def build_revenue(self) -> None:
        S, D = "收入拆分", "驱动假设"
        ws = self.new_sheet(S, "收入拆分（分部收入构建，公式）")
        self.hide_hist(ws)
        r = 5
        for nkey in self.keys:
            n = self.narr_inputs[nkey]
            r = self.scen_header(ws, r, nkey)
            seg_rev_rows = []
            for seg in (n.get("revenue") or {}).get("segments") or []:
                r, rev_row = self.build_revenue_segment(ws, r, nkey, seg)
                seg_rev_rows.append(rev_row)
            # 合计
            f = {}
            for y in self.years_ex:
                c = self.L(self.col[y])
                f[y] = "=" + "+".join(f"{c}{rr}" for rr in seg_rev_rows)
            for y in self.years_ext:
                c, cp = self.L(self.col[y]), self.L(self.col[self.prev_year(y)])
                f[y] = f"={cp}{{row}}*(1+{self.cell(D, nkey, 'ext_growth', y)})"
            row_total = r
            f = {y: v.replace("{row}", str(row_total)) for y, v in f.items()}
            r = self.write_series(ws, r, "营业总收入合计", S, nkey, "revenue", formulas=f, unit=self.unit, bold=True)
            yoy = {}
            for y in self.years_fc:
                cp = self.L(self.col[self.prev_year(y)])
                c = self.L(self.col[y])
                prev_ref = f"{cp}{row_total}" if y != self.years_fc[0] else f"{q(D)}$C${self._base_rev_row}" if False else None
                if y == self.years_fc[0]:
                    yoy[y] = f"=IF({float(self.meta['base']['revenue'])}>0,{c}{row_total}/{float(self.meta['base']['revenue'])}-1,\"\")"
                else:
                    yoy[y] = f"=IF({cp}{row_total}>0,{c}{row_total}/{cp}{row_total}-1,\"\")"
            r = self.write_series(ws, r, "　同比", S, nkey, "revenue_yoy", formulas=yoy, fmt=FMT_PCT)
            r += 1

    def build_revenue_segment(self, ws, r: int, nkey: str, seg: dict) -> tuple[int, int]:
        S, D = "收入拆分", "驱动假设"
        name = seg.get("name", "分部")
        model = seg.get("model", "simple")
        yrs = self.years_ex
        r = self.sub_header(ws, r, f"分部：{name}（{MODEL_CN.get(model, model)}）")

        def dref(line: str, y: int) -> str:
            return self.cell(D, nkey, f"seg:{name}:{line}", y)

        def dp(line: str) -> str:
            return self.param(D, nkey, f"seg:{name}:{line}")

        def has(line: str) -> bool:
            return (D, nkey, f"seg:{name}:{line}") in self.R

        def hasp(line: str) -> bool:
            return (D, nkey, f"seg:{name}:{line}") in self.C

        def Wf(line: str, label: str, fmls: dict, fmt: str = FMT_X, unit: str = "", bold: bool = False) -> int:
            nonlocal r
            row = r
            r = self.write_series(ws, r, f"　{label}", S, nkey, f"seg:{name}:{line}", formulas=fmls, fmt=fmt, unit=unit, bold=bold)
            return row

        rev_f, cogs_f = {}, {}
        if model == "simple":
            if has("revenue"):
                rev_f = {y: f"={dref('revenue', y)}" for y in yrs}
            else:
                for i, y in enumerate(yrs):
                    if i == 0:
                        rev_f[y] = f"={dp('base_revenue')}*(1+{dref('growth', y)})"
                    else:
                        rev_f[y] = f"={self.L(self.col[yrs[i-1]])}{{ROW}}*(1+{dref('growth', y)})"
        elif model == "A_volume_price":
            for y in yrs:
                rev_f[y] = f"={dref('volume', y)}*{dref('price', y)}*{dp('scale')}"
                if has("unit_cost"):
                    cogs_f[y] = f"={dref('volume', y)}*{dref('unit_cost', y)}*{dp('scale')}" + (f"+{dref('fixed_cost', y)}" if has("fixed_cost") else "")
            if has("unit_cost"):
                Wf("unit_spread", "单位价差", {y: f"={dref('price', y)}-{dref('unit_cost', y)}" for y in yrs})
        elif model == "B_capacity":
            r_del = Wf("deliverable", "可交付量 = 产能×良率", {y: f"={dref('capacity', y)}*{dref('yield', y)}" for y in yrs})
            if has("demand"):
                r_vol = Wf("volume", "销量 = MIN(可交付, 需求)", {y: f"=MIN({self.L(self.col[y])}{r_del},{dref('demand', y)})" for y in yrs})
                Wf("binding", "约束端", {y: f"=IF({self.L(self.col[y])}{r_del}<={dref('demand', y)},\"供给约束\",\"需求约束\")" for y in yrs}, fmt="@")
            else:
                r_vol = Wf("volume", "销量 = 可交付量", {y: f"={self.L(self.col[y])}{r_del}" for y in yrs})
            for y in yrs:
                c = self.L(self.col[y])
                rev_f[y] = f"={c}{r_vol}*{dref('asp', y)}*{dp('scale')}"
                if has("unit_cost"):
                    cogs_f[y] = f"={c}{r_vol}*{dref('unit_cost', y)}*{dp('scale')}"
        elif model == "C_cycle_spread":
            r_vol = Wf("volume", "销量 = 产能×开工率", {y: f"={dref('capacity', y)}*{dref('utilization', y)}" for y in yrs})
            Wf("spread", "价差 = 价格−现金成本", {y: f"={dref('price', y)}-{dref('cash_cost', y)}" for y in yrs})
            for y in yrs:
                c = self.L(self.col[y])
                rev_f[y] = f"={c}{r_vol}*{dref('price', y)}*{dp('scale')}"
                cogs_f[y] = f"={c}{r_vol}*{dref('cash_cost', y)}*{dp('scale')}" + (f"+{dref('fixed_cash_cost', y)}" if has("fixed_cash_cost") else "")
            Wf("contribution", "边际贡献 = 量×价差", {y: f"={self.L(self.col[y])}{r_vol}*({dref('price', y)}-{dref('cash_cost', y)})*{dp('scale')}" for y in yrs}, fmt=FMT_MONEY, unit=self.unit)
        elif model == "E_penetration":
            r_units = Wf("units", "量 = TAM×渗透率×份额", {y: f"={dref('tam', y)}*{dref('penetration', y)}*{dref('share', y)}" for y in yrs})
            for y in yrs:
                c = self.L(self.col[y])
                rev_f[y] = f"={c}{r_units}*{dref('price', y)}*{dp('scale')}" if has("price") else f"={c}{r_units}*{dp('scale')}"
                if has("unit_cost") and has("price"):
                    cogs_f[y] = f"={c}{r_units}*{dref('unit_cost', y)}*{dp('scale')}"
        elif model == "F_pipeline":
            basis = seg.get("pnl_basis", "risk_adjusted")
            succ_rows, risk_rows = [], []
            for a in seg.get("assets") or []:
                an = a.get("name", "资产")
                pk = self.param(D, nkey, f"seg:{name}:asset:{an}:peak")
                pos = self.param(D, nkey, f"seg:{name}:asset:{an}:pos")
                lc = self.param(D, nkey, f"seg:{name}:asset:{an}:launch")
                ramp = self.param(D, nkey, f"seg:{name}:asset:{an}:ramp")
                fac = {}
                for y in yrs:
                    fac[y] = f"=IF({y}<{lc},0,IF({y}-{lc}+1<=COUNT({ramp}),INDEX({ramp},1,{y}-{lc}+1),1))"
                r_fac = Wf(f"asset:{an}:factor", f"资产 {an}：放量因子", fac, fmt=FMT_PCT)
                r_s = Wf(f"asset:{an}:success", f"资产 {an}：成功路径收入", {y: f"={pk}*{self.L(self.col[y])}{r_fac}" for y in yrs}, fmt=FMT_MONEY, unit=self.unit)
                r_r = Wf(f"asset:{an}:risk", f"资产 {an}：风险调整收入（×PoS）", {y: f"={pos}*{self.L(self.col[y])}{r_s}" for y in yrs}, fmt=FMT_MONEY, unit=self.unit)
                succ_rows.append(r_s)
                risk_rows.append(r_r)
            r_ts = Wf("revenue_success_path", "成功路径合计", {y: "=" + "+".join(f"{self.L(self.col[y])}{rr}" for rr in succ_rows) for y in yrs}, fmt=FMT_MONEY, unit=self.unit)
            r_tr = Wf("revenue_risk_adjusted", "风险调整合计", {y: "=" + "+".join(f"{self.L(self.col[y])}{rr}" for rr in risk_rows) for y in yrs}, fmt=FMT_MONEY, unit=self.unit)
            src = r_tr if basis == "risk_adjusted" else r_ts
            rev_f = {y: f"={self.L(self.col[y])}{src}" for y in yrs}
        elif model == "G_subscription":
            mode = seg.get("mode", "users")
            if mode == "gmv":
                rev_f = {y: f"={dref('gmv', y)}*{dref('take_rate', y)}*{dp('scale')}" for y in yrs}
            else:
                if has("users"):
                    r_u = Wf("users", "期末用户", {y: f"={dref('users', y)}" for y in yrs})
                else:
                    uf = {}
                    for i, y in enumerate(yrs):
                        prev = dp("users_base") if i == 0 else f"{self.L(self.col[yrs[i-1]])}{{ROW}}"
                        uf[y] = f"={prev}*{dref('retention', y)}+{dref('gross_adds', y)}"
                    r_u = r
                    uf = {y: v.replace("{ROW}", str(r_u)) for y, v in uf.items()}
                    Wf("users", "期末用户 = 期初×留存 + 新增", uf)
                avg = {}
                for i, y in enumerate(yrs):
                    c = self.L(self.col[y])
                    prev = dp("users_base") if i == 0 else f"{self.L(self.col[yrs[i-1]])}{r_u}"
                    avg[y] = f"=IF({dp('use_average')}=1,({prev}+{c}{r_u})/2,{c}{r_u})"
                r_avg = Wf("avg_users", "计费用户（平均/期末）", avg)
                rev_f = {y: f"={self.L(self.col[y])}{r_avg}*{dref('arpu', y)}*{dp('scale')}" for y in yrs}
        elif model == "H_backlog":
            r_open = r
            open_f, rev_tmp, end_f = {}, {}, {}
            r_rev_tmp = r + 1
            r_end = r + 2
            for i, y in enumerate(yrs):
                c = self.L(self.col[y])
                open_f[y] = f"={dp('backlog_base')}" if i == 0 else f"={self.L(self.col[yrs[i-1]])}{r_end}"
                rev_tmp[y] = f"={c}{r_open}*{dref('conversion_rate', y)}+{dref('new_orders', y)}*{dref('inyear_rate', y)}"
                end_f[y] = f"={c}{r_open}+{dref('new_orders', y)}-{c}{r_rev_tmp}"
            Wf("backlog_open", "期初在手订单", open_f, fmt=FMT_MONEY, unit=self.unit)
            Wf("rev_calc", "确认收入 = 期初×转化率 + 新签×当年确认比", rev_tmp, fmt=FMT_MONEY, unit=self.unit)
            Wf("backlog_end", "期末在手订单", end_f, fmt=FMT_MONEY, unit=self.unit)
            Wf("coverage", "订单覆盖倍数 = 期末在手/收入", {y: f"=IF({self.L(self.col[y])}{r_rev_tmp}>0,{self.L(self.col[y])}{r_end}/{self.L(self.col[y])}{r_rev_tmp},\"\")" for y in yrs})
            rev_f = {y: f"={self.L(self.col[y])}{r_rev_tmp}" for y in yrs}
        # 分部收入行
        row_rev = r
        rev_f = {y: v.replace("{ROW}", str(row_rev)) for y, v in rev_f.items()}
        r = self.write_series(ws, r, f"　{name} 收入", S, nkey, f"seg_rev:{name}", formulas=rev_f, fmt=FMT_MONEY, unit=self.unit, bold=True)
        if cogs_f:
            r = self.write_series(ws, r, f"　{name} 变动/现金成本", S, nkey, f"seg_cogs:{name}", formulas=cogs_f, fmt=FMT_MONEY, unit=self.unit)
        return r, row_rev

    # ================================================================ 4 成本与费用
    def build_costs(self) -> None:
        S, D, RV, BS = "成本与费用", "驱动假设", "收入拆分", "资产负债与现金流"
        ws = self.new_sheet(S, "成本与费用（变动/固定拆分、折旧摊销、费用行；公式）")
        self.hide_hist(ws)
        r = 5
        for nkey in self.keys:
            n = self.narr_inputs[nkey]
            res = self.res_by_key[nkey]
            costs = n.get("costs") or {}
            r = self.scen_header(ws, r, nkey)
            # 收入
            r = self.write_series(ws, r, "营业总收入", S, nkey, "revenue", formulas={y: f"={self.cell(RV, nkey, 'revenue', y)}" for y in self.years_fc}, unit=self.unit, bold=True)
            # 分部成本
            seg_cost_rows = []
            cash_mode = res["cogs_mode"] in ("from_segments", "hybrid")
            for seg in (n.get("revenue") or {}).get("segments") or []:
                name = seg.get("name", "分部")
                f = {}
                for y in self.years_ex:
                    if (RV, nkey, f"seg_cogs:{name}") in self.R and cash_mode:
                        f[y] = f"={self.cell(RV, nkey, f'seg_cogs:{name}', y)}"
                    elif (D, nkey, f"seg:{name}:gross_margin") in self.R:
                        f[y] = f"={self.cell(RV, nkey, f'seg_rev:{name}', y)}*(1-{self.cell(D, nkey, f'seg:{name}:gross_margin', y)})"
                    else:
                        f[y] = f"={self.cell(RV, nkey, f'seg_rev:{name}', y)}*(1-{self.cell(D, nkey, 'cogs_gm', y)})"
                seg_cost_rows.append(r)
                r = self.write_series(ws, r, f"　{name} 成本", S, nkey, f"seg_cost:{name}", formulas=f, unit=self.unit)
            r_fixed = r
            r = self.write_series(ws, r, "　固定现金成本", S, nkey, "fixed_cash", formulas={y: f"={self.cell(D, nkey, 'fixed_cash_cost', y)}" for y in self.years_ex}, unit=self.unit)
            # D&A
            da_mode = (costs.get("da") or {}).get("mode", "ratio")
            f = {}
            for i, y in enumerate(self.years_fc):
                c = self.L(self.col[y])
                if da_mode == "ratio":
                    f[y] = f"={c}{self.R[(S, nkey, 'revenue')]}*{self.cell(D, nkey, 'da_values', y)}"
                elif da_mode == "absolute":
                    f[y] = f"={self.cell(D, nkey, 'da_values', y)}"
                else:
                    capex_prior = "0" if i == 0 else f"SUM({q(BS)}{self.L(self.first_fc_col)}{{CAPEX}}:{self.L(self.col[self.years_fc[i-1]])}{{CAPEX}})"
                    f[y] = f"={self.param(D, nkey, 'da_base')}+{capex_prior}/{self.param(D, nkey, 'da_life')}"
            r_da = r
            r = self.write_series(ws, r, "折旧摊销 D&A", S, nkey, "da", formulas=f, unit=self.unit)
            # 营业成本合计
            f = {}
            for y in self.years_ex:
                c = self.L(self.col[y])
                parts = [f"{c}{rr}" for rr in seg_cost_rows] + [f"{c}{r_fixed}"]
                expr = "+".join(parts)
                if cash_mode:
                    expr += f"+{c}{r_da}*{self.param(D, nkey, 'da_in_cogs')}"
                f[y] = "=" + expr
            r_cogs = r
            r_gm_ext = r + 2   # 预留：延伸期毛利率行在 毛利率 行之后
            for y in self.years_ext:
                c = self.L(self.col[y])
                f[y] = f"={c}{self.R[(S, nkey, 'revenue')]}*(1-{c}{r_gm_ext})"
            r = self.write_series(ws, r, "营业成本合计", S, nkey, "cogs", formulas=f, unit=self.unit, bold=True)
            r_gp = r
            r = self.write_series(ws, r, "毛利", S, nkey, "gross_profit", formulas={y: f"={self.L(self.col[y])}{self.R[(S, nkey, 'revenue')]}-{self.L(self.col[y])}{r_cogs}" for y in self.years_fc}, unit=self.unit)
            # 毛利率行（显式期=公式；延伸期=输入或沿用末年）
            f = {}
            last_c = self.L(self.col[self.years_ex[-1]])
            for y in self.years_ex:
                c = self.L(self.col[y])
                f[y] = f"=IF({c}{self.R[(S, nkey, 'revenue')]}<>0,{c}{r_gp}/{c}{self.R[(S, nkey, 'revenue')]},0)"
            for y in self.years_ext:
                ext_cell = self.cell(D, nkey, "ext_gm", y)
                f[y] = f"=IF({ext_cell}<>\"\",{ext_cell},{last_c}{r_gm_ext})"
            assert r == r_gm_ext, "毛利率行位置与预留不一致"
            r = self.write_series(ws, r, "　毛利率（延伸期=输入或沿用末年）", S, nkey, "gross_margin", formulas=f, fmt=FMT_PCT)
            # 费用行
            opex_rows = {}
            for k, lbl in OPEX_LINES:
                mode = res["opex_modes"].get(k, "none")
                if mode == "none":
                    continue
                f = {}
                for y in self.years_ex:
                    c = self.L(self.col[y])
                    if mode == "ratio":
                        f[y] = f"={c}{self.R[(S, nkey, 'revenue')]}*{self.cell(D, nkey, f'opex:{k}', y)}"
                    elif mode == "absolute":
                        f[y] = f"={self.cell(D, nkey, f'opex:{k}', y)}"
                    else:
                        f[y] = f"={self.cell(D, nkey, f'opex_hc:{k}', y)}*{self.cell(D, nkey, f'opex_cph:{k}', y)}"
                opex_rows[k] = (r, mode, f)
                r += 1
            r_opex_total = r
            r += 1
            # 延伸期费用公式（需要合计行号）
            for k, (row_k, mode, f) in opex_rows.items():
                for y in self.years_ext:
                    c, cp = self.L(self.col[y]), self.L(self.col[self.prev_year(y)])
                    opm_cell = self.cell(D, nkey, "ext_opm", y)
                    target = f"({c}{r_gp}-{c}{self.R[(S, nkey, 'revenue')]}*{opm_cell})*({last_c}{row_k}/{last_c}{r_opex_total})"
                    if mode in ("absolute", "headcount"):
                        g_cell = self.cell(D, nkey, "ext_absg", y)
                        default_g = f"{self.cell(D, nkey, 'ext_growth', y)}/2"
                        base_expr = f"{cp}{row_k}*(1+IF({g_cell}<>\"\",{g_cell},{default_g}))"
                    else:
                        base_expr = f"{c}{self.R[(S, nkey, 'revenue')]}*({last_c}{row_k}/{last_c}{self.R[(S, nkey, 'revenue')]})"
                    f[y] = f"=IF({opm_cell}<>\"\",{target},{base_expr})"
                self.write_series(ws, row_k, dict(OPEX_LINES)[k] + f"（{mode}）", S, nkey, f"opex:{k}", formulas=f, unit=self.unit)
            f = {}
            for y in self.years_fc:
                c = self.L(self.col[y])
                f[y] = "=" + ("+".join(f"{c}{row_k}" for row_k, _, _ in opex_rows.values()) if opex_rows else "0")
            self.write_series(ws, r_opex_total, "费用合计", S, nkey, "opex_total", formulas=f, unit=self.unit, bold=True)
            # D&A 费用部分
            f = {y: (f"={self.L(self.col[y])}{r_da}*(1-{self.param(D, nkey, 'da_in_cogs')})" if cash_mode else "=0") for y in self.years_fc}
            r = self.write_series(ws, r, "折旧摊销（费用部分）", S, nkey, "da_in_opex", formulas=f, unit=self.unit)
            # 其他收益 / 非经常 / 财务
            for k, lbl in (("other_income", "其他收益（经常）"), ("non_recurring", "非经常性损益")):
                mode = (costs.get(k) or {}).get("mode") if isinstance(costs.get(k), dict) else None
                if mode == "ratio":
                    f = {y: f"={self.L(self.col[y])}{self.R[(S, nkey, 'revenue')]}*{self.cell(D, nkey, k, y)}" for y in self.years_fc}
                else:
                    f = {y: f"={self.cell(D, nkey, k, y)}" for y in self.years_fc}
                r = self.write_series(ws, r, lbl, S, nkey, k, formulas=f, unit=self.unit)
            fin = costs.get("finance") or {}
            f = {}
            for i, y in enumerate(self.years_fc):
                if fin.get("mode") == "absolute":
                    f[y] = f"={self.cell(D, nkey, 'fin_values', y)}"
                else:
                    if i == 0:
                        cash_prev = f"{q(BS)}${self.L(self.base_col)}${{CASH}}"
                        debt_prev = f"{q(BS)}${self.L(self.base_col)}${{DEBT}}"
                    else:
                        cp = self.L(self.col[self.years_fc[i-1]])
                        cash_prev = f"{q(BS)}{cp}{{CASH}}"
                        debt_prev = f"{q(BS)}{cp}{{DEBT}}"
                    f[y] = f"={cash_prev}*{self.cell(D, nkey, 'cash_yield', y)}-{debt_prev}*{self.cell(D, nkey, 'debt_rate', y)}"
            r = self.write_series(ws, r, "财务净收益（期初余额法）", S, nkey, "finance_net", formulas=f, unit=self.unit)
            r += 1
        self._costs_fixups = True   # {CAPEX}/{CASH}/{DEBT} 占位在 BS 建好后回填

    def fixup_placeholders(self) -> None:
        """回填 成本与费用 里对 BS 行号的占位（capex 行、现金行、债务行）。"""
        S, BS = "成本与费用", "资产负债与现金流"
        ws = self.wb[S]
        for nkey in self.keys:
            capex_row = self.R[(BS, nkey, "capex")]
            cash_row = self.R[(BS, nkey, "cash")]
            debt_row = self.R[(BS, nkey, "debt")]
            for line in ("da", "finance_net"):
                row = self.R[(S, nkey, line)]
                for y in self.years_fc:
                    c = ws.cell(row, self.col[y])
                    if isinstance(c.value, str):
                        c.value = c.value.replace("{CAPEX}", str(capex_row)).replace("{CASH}", str(cash_row)).replace("{DEBT}", str(debt_row))

    # ================================================================ 5 利润表
    def build_pnl(self) -> None:
        S, D, CO = "利润表", "驱动假设", "成本与费用"
        ws = self.new_sheet(S, "利润表（三情景并排，公式；扣非/归母双口径）")
        r = 5
        base = self.meta["base"]
        bc = self.L(self.base_col)
        for nkey in self.keys:
            r = self.scen_header(ws, r, nkey)

            def C(line: str, y: int) -> str:
                return self.cell(CO, nkey, line, y)

            def me(line: str, y: int) -> str:
                return f"{self.L(self.col[y])}{self.R[(S, nkey, line)]}"

            # 收入
            r = self.write_series(ws, r, "营业总收入", S, nkey, "revenue", values={self.base_year: float(base["revenue"])},
                                  formulas={y: f"={C('revenue', y)}" for y in self.years_fc}, unit=self.unit, bold=True)
            hist_rev = (self.meta.get("history") or {}).get("revenue") or {}
            for y in self.years_hist:
                if y in [int(k) for k in hist_rev]:
                    ws.cell(self.R[(S, nkey, "revenue")], self.col[y], float(hist_rev.get(y, hist_rev.get(str(y))))).number_format = FMT_MONEY
            f = {}
            for y in self.years_fc:
                cp = self.L(self.col[self.prev_year(y)])
                f[y] = f"=IF({cp}{{R}}>0,{self.L(self.col[y])}{{R}}/{cp}{{R}}-1,\"\")".replace("{R}", str(self.R[(S, nkey, "revenue")]))
            r = self.write_series(ws, r, "　同比", S, nkey, "revenue_yoy", formulas=f, fmt=FMT_PCT)
            r = self.write_series(ws, r, "减：营业成本", S, nkey, "cogs", values={self.base_year: float(base.get("cogs", float(base["revenue"]) * (1 - float(base.get("gross_margin", 0)))))},
                                  formulas={y: f"={C('cogs', y)}" for y in self.years_fc}, unit=self.unit)
            r = self.write_series(ws, r, "毛利", S, nkey, "gross_profit", formulas={y: f"={me('revenue', y)}-{me('cogs', y)}" for y in [self.base_year] + self.years_fc}, unit=self.unit, bold=True)
            r = self.write_series(ws, r, "　毛利率", S, nkey, "gross_margin", formulas={y: f"=IF({me('revenue', y)}<>0,{me('gross_profit', y)}/{me('revenue', y)},\"\")" for y in [self.base_year] + self.years_fc}, fmt=FMT_PCT)
            res = self.res_by_key[nkey]
            opex_terms = []
            for k, lbl in OPEX_LINES:
                if res["opex_modes"].get(k, "none") == "none":
                    continue
                r = self.write_series(ws, r, f"减：{lbl}", S, nkey, k, formulas={y: f"={C(f'opex:{k}', y)}" for y in self.years_fc}, unit=self.unit)
                opex_terms.append(k)
            r = self.write_series(ws, r, "减：折旧摊销（费用部分）", S, nkey, "da_in_opex", formulas={y: f"={C('da_in_opex', y)}" for y in self.years_fc}, unit=self.unit)
            f = {}
            for y in self.years_fc:
                terms = "+".join(me(k, y) for k in opex_terms) if opex_terms else "0"
                f[y] = f"={me('gross_profit', y)}-({terms})-{me('da_in_opex', y)}"
            op_vals = {self.base_year: float(base["operating_profit"])} if base.get("operating_profit") is not None else {}
            r = self.write_series(ws, r, "营业利润（经营）", S, nkey, "operating_profit", values=op_vals, formulas=f, unit=self.unit, bold=True)
            r = self.write_series(ws, r, "　营业利润率", S, nkey, "operating_margin", formulas={y: f"=IF({me('revenue', y)}<>0,{me('operating_profit', y)}/{me('revenue', y)},\"\")" for y in ([self.base_year] if op_vals else []) + self.years_fc}, fmt=FMT_PCT)
            r = self.write_series(ws, r, "　折旧摊销 D&A（memo）", S, nkey, "da", formulas={y: f"={C('da', y)}" for y in self.years_fc}, unit=self.unit)
            r = self.write_series(ws, r, "　EBITDA", S, nkey, "ebitda", formulas={y: f"={me('operating_profit', y)}+{me('da', y)}" for y in self.years_fc}, unit=self.unit)
            r = self.write_series(ws, r, "加：其他收益（经常）", S, nkey, "other_income", formulas={y: f"={C('other_income', y)}" for y in self.years_fc}, unit=self.unit)
            r = self.write_series(ws, r, "加：非经常性损益", S, nkey, "non_recurring", formulas={y: f"={C('non_recurring', y)}" for y in self.years_fc}, unit=self.unit)
            r = self.write_series(ws, r, "加：财务净收益", S, nkey, "finance_net", formulas={y: f"={C('finance_net', y)}" for y in self.years_fc}, unit=self.unit)
            r = self.write_series(ws, r, "利润总额", S, nkey, "pretax", formulas={y: f"={me('operating_profit', y)}+{me('other_income', y)}+{me('non_recurring', y)}+{me('finance_net', y)}" for y in self.years_fc}, unit=self.unit, bold=True)
            r = self.write_series(ws, r, "　有效税率", S, nkey, "tax_rate", formulas={y: f"={self.cell(D, nkey, 'tax_rate', y)}" for y in self.years_fc}, fmt=FMT_PCT)
            r = self.write_series(ws, r, "减：所得税", S, nkey, "tax", formulas={y: f"=MAX({me('pretax', y)},0)*{me('tax_rate', y)}" for y in self.years_fc}, unit=self.unit)
            r = self.write_series(ws, r, "净利润", S, nkey, "net_profit", formulas={y: f"={me('pretax', y)}-{me('tax', y)}" for y in self.years_fc}, unit=self.unit)
            r = self.write_series(ws, r, "　少数股东损益占比", S, nkey, "minority_ratio", formulas={y: f"={self.cell(D, nkey, 'minority_ratio', y)}" for y in self.years_fc}, fmt=FMT_PCT)
            r = self.write_series(ws, r, "减：少数股东损益", S, nkey, "minority", formulas={y: f"={me('net_profit', y)}*{me('minority_ratio', y)}" for y in self.years_fc}, unit=self.unit)
            np_vals = {self.base_year: float(base["net_parent"])} if base.get("net_parent") is not None else {}
            hist_np = (self.meta.get("history") or {}).get("net_parent") or {}
            for y in self.years_hist:
                v = hist_np.get(y, hist_np.get(str(y)))
                if v is not None:
                    np_vals[y] = float(v)
            r = self.write_series(ws, r, "归母净利润", S, nkey, "net_parent", values=np_vals, formulas={y: f"={me('net_profit', y)}-{me('minority', y)}" for y in self.years_fc}, unit=self.unit, bold=True)
            f = {}
            for y in self.years_fc:
                cp = self.L(self.col[self.prev_year(y)])
                rr = self.R[(S, nkey, "net_parent")]
                f[y] = f"=IF({cp}{rr}>0,{self.L(self.col[y])}{rr}/{cp}{rr}-1,\"\")"
            r = self.write_series(ws, r, "　归母同比", S, nkey, "net_parent_yoy", formulas=f, fmt=FMT_PCT)
            r = self.write_series(ws, r, "　净利率", S, nkey, "net_margin", formulas={y: f"=IF({me('revenue', y)}<>0,{me('net_parent', y)}/{me('revenue', y)},\"\")" for y in self.years_fc}, fmt=FMT_PCT)
            r = self.write_series(ws, r, "扣非归母", S, nkey, "net_parent_recurring", formulas={y: f"={me('net_parent', y)}-{me('non_recurring', y)}*(1-{me('tax_rate', y)})*(1-{me('minority_ratio', y)})" for y in self.years_fc}, unit=self.unit)
            r = self.write_series(ws, r, "稀释股本", S, nkey, "shares", formulas={y: f"={self.cell(D, nkey, 'shares', y)}" for y in self.years_fc}, unit="亿股", fmt=FMT_X)
            r = self.write_series(ws, r, "EPS", S, nkey, "eps", formulas={y: f"=IF({me('shares', y)}>0,{me('net_parent', y)}/{me('shares', y)},\"\")" for y in self.years_fc}, unit="元", fmt=FMT_EPS, bold=True)
            r = self.write_series(ws, r, "扣非 EPS", S, nkey, "eps_recurring", formulas={y: f"=IF({me('shares', y)}>0,{me('net_parent_recurring', y)}/{me('shares', y)},\"\")" for y in self.years_fc}, unit="元", fmt=FMT_EPS)
            # QA 登记
            for y in self.years_fc:
                for line in ("revenue", "net_parent", "eps"):
                    self.qa.append((f"{nkey}.{line}.{y}", S, f"{self.L(self.col[y])}{self.R[(S, nkey, line)]}", float(self.res_by_key[nkey]["pnl"][line][y])))
            r += 1

    # ================================================================ 6 资产负债与现金流
    def build_bs(self) -> None:
        S, D, PL, CO = "资产负债与现金流", "驱动假设", "利润表", "成本与费用"
        ws = self.new_sheet(S, "简化资产负债表与现金流（公式；期初余额法，无循环引用）")
        r = 5
        bsb = self.meta.get("balance_sheet_base") or {}
        bc = self.L(self.base_col)
        for nkey in self.keys:
            r = self.scen_header(ws, r, nkey)

            def P(line: str, y: int) -> str:
                return self.cell(PL, nkey, line, y)

            def me(line: str, y: int) -> str:
                return f"{self.L(self.col[y])}{self.R[(S, nkey, line)]}"

            def prev(line: str, y: int) -> str:
                return f"{self.L(self.col[self.prev_year(y)])}{self.R[(S, nkey, line)]}"

            def pre(line: str) -> None:
                # 自引用行（期末=期初+…）需先登记行号再写公式
                self.R[(S, nkey, line)] = r

            yfc = self.years_fc
            # 营运资本
            r = self.write_series(ws, r, "应收款项", S, nkey, "receivables", values={self.base_year: float(bsb.get("receivables", 0))}, formulas={y: f"={P('revenue', y)}*{self.cell(D, nkey, 'ar_days', y)}/365" for y in yfc}, unit=self.unit)
            r = self.write_series(ws, r, "存货", S, nkey, "inventory", values={self.base_year: float(bsb.get("inventory", 0))}, formulas={y: f"={P('cogs', y)}*{self.cell(D, nkey, 'inv_days', y)}/365" for y in yfc}, unit=self.unit)
            r = self.write_series(ws, r, "应付款项", S, nkey, "payables", values={self.base_year: float(bsb.get("payables", 0))}, formulas={y: f"={P('cogs', y)}*{self.cell(D, nkey, 'ap_days', y)}/365" for y in yfc}, unit=self.unit)
            r = self.write_series(ws, r, "营运资本变动（增加为正）", S, nkey, "wc_change", formulas={y: f"=({me('receivables', y)}-{prev('receivables', y)})+({me('inventory', y)}-{prev('inventory', y)})-({me('payables', y)}-{prev('payables', y)})" for y in yfc}, unit=self.unit)
            # 现金流
            r = self.write_series(ws, r, "经营现金流 = 净利润 + D&A − Δ营运资本", S, nkey, "cfo", formulas={y: f"={P('net_profit', y)}+{P('da', y)}-{me('wc_change', y)}" for y in yfc}, unit=self.unit, bold=True)
            capex_mode = self.narr_inputs[nkey].get("capex_and_wc", {}).get("capex")
            capex_is_ratio = isinstance(capex_mode, dict) and capex_mode.get("mode") == "ratio"
            r = self.write_series(ws, r, "资本开支", S, nkey, "capex", formulas={y: (f"={P('revenue', y)}*{self.cell(D, nkey, 'capex', y)}" if capex_is_ratio else f"={self.cell(D, nkey, 'capex', y)}") for y in yfc}, unit=self.unit)
            r = self.write_series(ws, r, "自由现金流 FCF = CFO − capex", S, nkey, "fcf", formulas={y: f"={me('cfo', y)}-{me('capex', y)}" for y in yfc}, unit=self.unit, bold=True)
            div_mode = "dps" if (D, nkey, "dps") in self.R else "payout"
            r = self.write_series(ws, r, "分红", S, nkey, "dividends", formulas={y: (f"={self.cell(D, nkey, 'dps', y)}*{P('shares', y)}" if div_mode == "dps" else f"=MAX({P('net_parent', y)},0)*{self.cell(D, nkey, 'payout', y)}") for y in yfc}, unit=self.unit)
            r = self.write_series(ws, r, "回购", S, nkey, "buyback", formulas={y: f"={self.cell(D, nkey, 'buyback', y)}" for y in yfc}, unit=self.unit)
            r = self.write_series(ws, r, "股权融资", S, nkey, "equity_raise", formulas={y: f"={self.cell(D, nkey, 'equity_raise', y)}" for y in yfc}, unit=self.unit)
            r = self.write_series(ws, r, "有息负债（期末）", S, nkey, "debt", values={self.base_year: float(bsb.get("debt", 0))}, formulas={y: f"={self.cell(D, nkey, 'debt', y)}" for y in yfc}, unit=self.unit)
            r = self.write_series(ws, r, "Δ债务", S, nkey, "d_debt", formulas={y: f"={me('debt', y)}-{prev('debt', y)}" for y in yfc}, unit=self.unit)
            r = self.write_series(ws, r, "FCFE = FCF + Δ债务", S, nkey, "fcfe", formulas={y: f"={me('fcf', y)}+{me('d_debt', y)}" for y in yfc}, unit=self.unit)
            pre("cash")
            r = self.write_series(ws, r, "现金（期末）", S, nkey, "cash", values={self.base_year: float(bsb.get("cash", 0))}, formulas={y: f"={prev('cash', y)}+{me('cfo', y)}-{me('capex', y)}-{me('dividends', y)}-{me('buyback', y)}+{me('d_debt', y)}+{me('equity_raise', y)}" for y in yfc}, unit=self.unit, bold=True)
            pre("ppe")
            r = self.write_series(ws, r, "固定资产及无形（净）", S, nkey, "ppe", values={self.base_year: float(bsb.get("ppe", 0))}, formulas={y: f"={prev('ppe', y)}+{me('capex', y)}-{P('da', y)}" for y in yfc}, unit=self.unit)
            pre("other_assets")
            r = self.write_series(ws, r, "其他资产", S, nkey, "other_assets", values={self.base_year: float(bsb.get("other_assets", 0))}, formulas={y: f"={prev('other_assets', y)}*(1+{self.cell(D, nkey, 'oa_growth', y)})" for y in yfc}, unit=self.unit)
            r = self.write_series(ws, r, "资产合计", S, nkey, "total_assets", formulas={y: f"={me('cash', y)}+{me('receivables', y)}+{me('inventory', y)}+{me('ppe', y)}+{me('other_assets', y)}" for y in [self.base_year] + yfc}, unit=self.unit, bold=True)
            pre("other_liab")
            r = self.write_series(ws, r, "其他负债", S, nkey, "other_liab", values={self.base_year: float(bsb.get("other_liab", 0))}, formulas={y: f"={prev('other_liab', y)}+({me('other_assets', y)}-{prev('other_assets', y)})" for y in yfc}, unit=self.unit)
            pre("equity_parent")
            r = self.write_series(ws, r, "归母权益", S, nkey, "equity_parent", values={self.base_year: float(bsb.get("equity_parent", 0))}, formulas={y: f"={prev('equity_parent', y)}+{P('net_parent', y)}-{me('dividends', y)}-{me('buyback', y)}+{me('equity_raise', y)}" for y in yfc}, unit=self.unit, bold=True)
            pre("minority_equity")
            r = self.write_series(ws, r, "少数股东权益", S, nkey, "minority_equity", values={self.base_year: float(bsb.get("minority_equity", 0))}, formulas={y: f"={prev('minority_equity', y)}+{P('minority', y)}" for y in yfc}, unit=self.unit)
            r = self.write_series(ws, r, "负债及权益合计", S, nkey, "total_le", formulas={y: f"={me('payables', y)}+{me('debt', y)}+{me('other_liab', y)}+{me('equity_parent', y)}+{me('minority_equity', y)}" for y in [self.base_year] + yfc}, unit=self.unit, bold=True)
            r = self.write_series(ws, r, "平衡校验（应=0）", S, nkey, "balance_check", formulas={y: f"={me('total_assets', y)}-{me('total_le', y)}" for y in [self.base_year] + yfc}, unit=self.unit)
            r = self.write_series(ws, r, "净负债", S, nkey, "net_debt", formulas={y: f"={me('debt', y)}-{me('cash', y)}" for y in [self.base_year] + yfc}, unit=self.unit)
            r = self.write_series(ws, r, "BVPS", S, nkey, "bvps", formulas={y: f"=IF({P('shares', y)}>0,{me('equity_parent', y)}/{P('shares', y)},\"\")" for y in yfc}, unit="元", fmt=FMT_EPS)
            r = self.write_series(ws, r, "DPS", S, nkey, "dps", formulas={y: f"=IF({P('shares', y)}>0,{me('dividends', y)}/{P('shares', y)},\"\")" for y in yfc}, unit="元", fmt=FMT_EPS)
            r = self.write_series(ws, r, "ROIC（NOPAT/期初投入资本）", S, nkey, "roic", formulas={y: f"=IFERROR({P('operating_profit', y)}*(1-{P('tax_rate', y)})/({prev('debt', y)}+{prev('equity_parent', y)}+{prev('minority_equity', y)}-{prev('cash', y)}),\"\")" for y in yfc}, fmt=FMT_PCT)
            r = self.write_series(ws, r, "ROE（归母/期初归母权益）", S, nkey, "roe", formulas={y: f"=IFERROR({P('net_parent', y)}/{prev('equity_parent', y)},\"\")" for y in yfc}, fmt=FMT_PCT)
            for y in yfc:
                self.qa.append((f"{nkey}.cash.{y}", S, f"{self.L(self.col[y])}{self.R[(S, nkey, 'cash')]}", float(self.res_by_key[nkey]["bs_cf"]["cash"][y])))
                self.qa.append((f"{nkey}.balance_check.{y}", S, f"{self.L(self.col[y])}{self.R[(S, nkey, 'balance_check')]}", 0.0))
            r += 1

    # ================================================================ 7 一致预期对照
    def build_consensus(self) -> None:
        S, PL = "一致预期对照", "利润表"
        ws = self.new_sheet(S, "一致预期对照（我们 vs 卖方；主流↔均值、乐观↔最高、悲观↔最低）")
        self.hide_hist(ws)
        cons = (self.meta.get("consensus") or {})
        cy = cons.get("years") or {}
        r = 5
        ws.cell(r, 1, f"来源：{cons.get('source', '')}  截至 {cons.get('as_of', '')}").font = F_NOTE
        r += 1
        # 卖方行（值）
        r = self.sub_header(ws, r, "卖方一致预期（值）")
        crow = {}
        for lbl, k, stat, fmt in (("营业收入 均值", "revenue", "mean", FMT_MONEY), ("归母 均值", "net_parent", "mean", FMT_MONEY), ("归母 最高", "net_parent", "high", FMT_MONEY),
                                  ("归母 最低", "net_parent", "low", FMT_MONEY), ("覆盖家数", "net_parent", "n", FMT_INT), ("EPS 均值", "eps", "mean", FMT_EPS)):
            vals = {}
            for y in self.years_fc:
                c = cy.get(y) or cy.get(str(y)) or {}
                v = (c.get(k) or {}).get(stat)
                if v is not None:
                    vals[y] = float(v)
            crow[(k, stat)] = r
            r = self.write_series(ws, r, lbl, S, "_", f"cons:{k}:{stat}", values=vals, fmt=fmt, is_input=True)
        r += 1
        stat_of = {"mainstream": "mean", "bull_plausible": "high", "bear_plausible": "low"}
        for nkey in self.keys:
            st = stat_of.get(nkey, "mean")
            r = self.scen_header(ws, r, nkey, f"对标卖方{ {'mean': '均值', 'high': '最高', 'low': '最低'}[st] }")
            r_rev = r
            r = self.write_series(ws, r, "我们：营业收入", S, nkey, "revenue", formulas={y: f"={self.cell(PL, nkey, 'revenue', y)}" for y in self.years_fc}, unit=self.unit)
            r_np = r
            r = self.write_series(ws, r, "我们：归母净利润", S, nkey, "net_parent", formulas={y: f"={self.cell(PL, nkey, 'net_parent', y)}" for y in self.years_fc}, unit=self.unit, bold=True)
            r_eps = r
            r = self.write_series(ws, r, "我们：EPS", S, nkey, "eps", formulas={y: f"={self.cell(PL, nkey, 'eps', y)}" for y in self.years_fc}, fmt=FMT_EPS)
            m_rev, m_np, h_np, l_np, e_np = crow[("revenue", "mean")], crow[("net_parent", "mean")], crow[("net_parent", "high")], crow[("net_parent", "low")], crow[("eps", "mean")]
            f_rev = {y: f"=IF({self.L(self.col[y])}{m_rev}>0,{self.L(self.col[y])}{r_rev}/{self.L(self.col[y])}{m_rev}-1,\"\")" for y in self.years_fc}
            r = self.write_series(ws, r, "收入 vs 卖方均值", S, nkey, "rev_diff", formulas=f_rev, fmt=FMT_PCT)
            f_np = {y: f"=IF({self.L(self.col[y])}{m_np}>0,{self.L(self.col[y])}{r_np}/{self.L(self.col[y])}{m_np}-1,\"\")" for y in self.years_fc}
            r = self.write_series(ws, r, "归母 vs 卖方均值", S, nkey, "np_diff_mean", formulas=f_np, fmt=FMT_PCT)
            matched_row = {"mean": m_np, "high": h_np, "low": l_np}[st]
            f_m = {y: f"=IF({self.L(self.col[y])}{matched_row}>0,{self.L(self.col[y])}{r_np}/{self.L(self.col[y])}{matched_row}-1,\"\")" for y in self.years_fc}
            r_match = r
            r = self.write_series(ws, r, f"归母 vs 对标（卖方{ {'mean': '均值', 'high': '最高', 'low': '最低'}[st] }）", S, nkey, "np_diff_matched", formulas=f_m, fmt=FMT_PCT, bold=True)
            f_pos = {}
            for y in self.years_fc:
                c = self.L(self.col[y])
                f_pos[y] = f"=IF({c}{m_np}=\"\",\"\",IF({c}{r_np}>{c}{h_np},\"高于卖方最高\",IF({c}{r_np}<{c}{l_np},\"低于卖方最低\",\"落在卖方区间内\")))"
            r_pos = r
            r = self.write_series(ws, r, "落点", S, nkey, "position", formulas=f_pos, fmt="@")
            # 差异分解
            f1 = {y: f"=IF({self.L(self.col[y])}{m_rev}>0,({self.L(self.col[y])}{r_rev}-{self.L(self.col[y])}{m_rev})*({self.L(self.col[y])}{m_np}/{self.L(self.col[y])}{m_rev}),\"\")" for y in self.years_fc}
            r = self.write_series(ws, r, "　差异分解：收入效应", S, nkey, "revenue_effect", formulas=f1, unit=self.unit)
            f2 = {y: f"=IF({self.L(self.col[y])}{m_rev}>0,{self.L(self.col[y])}{r_rev}*({self.L(self.col[y])}{r_np}/{self.L(self.col[y])}{r_rev}-{self.L(self.col[y])}{m_np}/{self.L(self.col[y])}{m_rev}),\"\")" for y in self.years_fc}
            r = self.write_series(ws, r, "　差异分解：净利率效应", S, nkey, "margin_effect", formulas=f2, unit=self.unit)
            f_flag = {}
            for y in self.years_fc:
                c = self.L(self.col[y])
                cond = f"ABS({c}{r_match})>{EE.CONSENSUS_FLAG_PCT}"
                if st == "mean":
                    cond += f",{c}{r_pos}<>\"落在卖方区间内\""
                elif st == "high":
                    cond += f",{c}{r_np}<{c}{m_np}"
                else:
                    cond += f",{c}{r_np}>{c}{m_np}"
                f_flag[y] = f"=IF({c}{m_np}=\"\",\"\",IF(OR({cond}),\"是\",\"否\"))"
            r = self.write_series(ws, r, "需归因（±15% 或越界/方向反常）", S, nkey, "flag", formulas=f_flag, fmt="@", bold=True)
            r += 1

    # ================================================================ 8 情景对比（值）
    def build_scenarios(self) -> None:
        S = "情景对比"
        ws = self.new_sheet(S, "情景对比（引擎值表：改假设后需重跑脚本刷新）")
        self.hide_hist(ws)
        r = 5
        for lbl, key, fmt in (("营业收入", "revenue", FMT_MONEY), ("归母净利润", "net_parent", FMT_MONEY), ("EPS", "eps", FMT_EPS),
                              ("营业利润率", "operating_margin", FMT_PCT), ("自由现金流", "fcf", FMT_MONEY), ("BVPS", "bvps", FMT_EPS), ("ROE", "roe", FMT_PCT)):
            r = self.sub_header(ws, r, lbl)
            for res in self.results:
                src = res["pnl"] if key in res["pnl"] else res["bs_cf"]
                vals = {y: src[key][y] for y in self.years_fc if src[key][y] is not None}
                r = self.write_series(ws, r, f"　{SCEN_LABEL.get(res['key'], res['key'])}（p={res['probability']:.0%}）", S, res["key"], f"sc:{key}", values=vals, fmt=fmt)
            if key == "net_parent":
                cy = (self.meta.get("consensus") or {}).get("years") or {}
                vals = {y: float(((cy.get(y) or cy.get(str(y)) or {}).get("net_parent") or {}).get("mean")) for y in self.years_fc if ((cy.get(y) or cy.get(str(y)) or {}).get("net_parent") or {}).get("mean") is not None}
                if vals:
                    r = self.write_series(ws, r, "　卖方一致预期（均值）", S, "_", "sc:cons_np", values=vals, fmt=fmt, is_input=True)
        # 能见度
        r = self.sub_header(ws, r, "能见度（人判）")
        for res in self.results:
            vis = res.get("visibility") or {}
            r = self.write_series(ws, r, f"　{SCEN_LABEL.get(res['key'], res['key'])}", S, res["key"], "sc:vis", values={int(y): v for y, v in vis.items() if int(y) in self.col}, fmt="@")
        # 置信带（可选）
        for res in self.results:
            if res.get("bands"):
                r = self.sub_header(ws, r, f"置信带 · {SCEN_LABEL.get(res['key'])}（枢纽驱动 {[d['driver'] for d in res['bands']['drivers']]} 低/中/高）")
                for m, lbl, fmt in (("net_parent", "归母", FMT_MONEY), ("eps", "EPS", FMT_EPS)):
                    for side, sl in (("high", "高"), ("mid", "中"), ("low", "低")):
                        r = self.write_series(ws, r, f"　{lbl}·{sl}", S, res["key"], f"band:{m}:{side}", values={y: res['bands'][m][side][y] for y in self.years_fc}, fmt=fmt)
        # 终局
        r = self.sub_header(ws, r, "终局状态（状态不是年份）")
        hdr = ["情景", "到达年", "稳态收入", "营业利润率", "ROIC", "再投资率", "之后增速", "稳态 NOPAT", "稳态 FCFF", "隐含 CAGR(延伸末年→到达)", "描述"]
        for i, h in enumerate(hdr):
            ws.cell(r, 1 + i, h).font = F_BOLD
        r += 1
        for res in self.results:
            t = res.get("terminal_state")
            if not t:
                continue
            vals = [SCEN_LABEL.get(res["key"]), t["reached_year"], t["revenue"], t["operating_margin"], t.get("roic"), t.get("reinvestment_rate"), t["growth_after"], t["nopat"], t.get("fcff_steady"), t.get("cagr_from_last_extended"), t.get("description")]
            fmts = ["@", FMT_INT, FMT_MONEY, FMT_PCT, FMT_PCT, FMT_PCT, FMT_PCT, FMT_MONEY, FMT_MONEY, FMT_PCT, "@"]
            for i, (v, fm) in enumerate(zip(vals, fmts)):
                c = ws.cell(r, 1 + i, v)
                c.number_format = fm
            r += 1
        # 中枢 EPS / 盈亏平衡
        r += 1
        for res in self.results:
            vm = res.get("valuation_metrics") or {}
            if vm.get("mid_cycle_eps"):
                r = self.write_series(ws, r, f"中枢 EPS · {SCEN_LABEL.get(res['key'])}（周期分部按中枢价重算）", S, res["key"], "sc:mid_eps", values={y: vm["mid_cycle_eps"][y] for y in self.years_fc}, fmt=FMT_EPS)
            if vm.get("breakeven_year_net_parent") not in (None, "已盈利"):
                ws.cell(r, 1, f"盈亏平衡年（归母）· {SCEN_LABEL.get(res['key'])}")
                ws.cell(r, 3, vm["breakeven_year_net_parent"])
                r += 1

    # ================================================================ 9 合理性检验
    def build_checks(self) -> None:
        S, BS, PL = "合理性检验", "资产负债与现金流", "利润表"
        ws = self.wb.create_sheet(S)
        ws.cell(1, 1, "合理性检验").font = F_TITLE
        ws.cell(2, 1, "上半部为引擎检验（值，改假设后重跑刷新）；下半部为活公式校验").font = F_NOTE
        ws.column_dimensions["A"].width = 34
        ws.column_dimensions["B"].width = 12
        ws.column_dimensions["C"].width = 100
        r = 4
        for res in self.results:
            r = self.scen_header(ws, r, res["key"])
            for nm, c in (res.get("checks") or {}).items():
                ws.cell(r, 1, nm)
                st = ws.cell(r, 2, c["status"])
                st.font = Font(bold=True, color={"pass": "008000", "warn": "C55A11", "fail": "C00000"}.get(c["status"], "000000"))
                ws.cell(r, 3, c["detail"])
                r += 1
            r += 1
        r = self.sub_header(ws, r, "活公式校验")
        for nkey in self.keys:
            rr = self.R[(BS, nkey, "balance_check")]
            rng = f"{q(BS)}{self.L(self.first_fc_col)}{rr}:{self.L(self.last_col)}{rr}"
            ws.cell(r, 1, f"{SCEN_LABEL.get(nkey)}：BS 平衡最大偏差")
            ws.cell(r, 2, f"=SUMPRODUCT(ABS({rng}))").number_format = "0.000000"
            ws.cell(r, 3, "应为 0")
            r += 1
            rc = self.R[(BS, nkey, "cash")]
            rng = f"{q(BS)}{self.L(self.first_fc_col)}{rc}:{self.L(self.last_col)}{rc}"
            ws.cell(r, 1, f"{SCEN_LABEL.get(nkey)}：最低现金")
            ws.cell(r, 2, f"=MIN({rng})").number_format = FMT_MONEY
            ws.cell(r, 3, "转负=需外部融资（模型不自动加杠杆）")
            r += 1
            rg = self.R[(PL, nkey, "gross_margin")]
            rng = f"{q(PL)}{self.L(self.first_fc_col)}{rg}:{self.L(self.last_col)}{rg}"
            ws.cell(r, 1, f"{SCEN_LABEL.get(nkey)}：毛利率区间")
            ws.cell(r, 2, f"=TEXT(MIN({rng}),\"0.0%\")&\" ~ \"&TEXT(MAX({rng}),\"0.0%\")")
            r += 1

    # ================================================================ 10 敏感性（引擎值表）
    def build_sensitivity(self) -> None:
        S = "敏感性"
        ws = self.wb.create_sheet(S)
        ws.cell(1, 1, "敏感性（引擎值表：枢纽驱动 × 次驱动 → 争议年 EPS）").font = F_TITLE
        ws.column_dimensions["A"].width = 30
        r = 3
        debate = int(self.meta["horizon"].get("debate_year", self.years_ex[-1]))
        anchor = int(self.meta["horizon"].get("anchor_year", self.years_ex[0]))
        mults = [-0.20, -0.10, 0.0, 0.10, 0.20]
        for res in self.results:
            n = self.narr_inputs[res["key"]]
            grid = sensitivity_grid(n, self.meta, res, debate, mults)
            if not grid:
                continue
            for target_year, g in ((debate, grid),):
                ws.cell(r, 1, f"【{SCEN_LABEL.get(res['key'])}】{g['segment']}：行 = {g['d1']} 乘数，列 = {g['d2']} {'加减(pp)' if g['d2_additive'] else '乘数'} → {target_year}E EPS（元）").font = F_BOLD
                r += 1
                ws.cell(r, 1, f"{g['d1']} \\ {g['d2']}")
                for j, m2 in enumerate(mults):
                    c = ws.cell(r, 2 + j, (f"{m2:+.0%}" if not g["d2_additive"] else f"{m2*10:+.0f}pp"))
                    c.font = F_BOLD
                    c.alignment = Alignment(horizontal="center")
                r += 1
                for i, m1 in enumerate(mults):
                    ws.cell(r, 1, f"{m1:+.0%}").font = F_BOLD
                    for j, m2 in enumerate(mults):
                        v = g["eps"][i][j]
                        c = ws.cell(r, 2 + j, v)
                        c.number_format = FMT_EPS
                        if i == 2 and j == 2:
                            c.fill = FILL_KEY
                    r += 1
                r += 1
            ws.cell(r, 1, f"（{anchor}E 锚年 EPS 基准 {res['pnl']['eps'][anchor]:.2f}；{debate}E 争议年 EPS 基准 {res['pnl']['eps'][debate]:.2f}）").font = F_NOTE
            r += 2

    # ================================================================ 11 估值接口
    def build_interface(self) -> None:
        S, PL, BS = "估值接口", "利润表", "资产负债与现金流"
        ws = self.new_sheet(S, "估值接口（交 valuation-analysis：逐年指标为公式；中枢/终局为值）")
        self.hide_hist(ws)
        r = 5
        hz = self.meta["horizon"]
        ws.cell(r, 1, f"定价锚年 {hz.get('anchor_year')} · 争议年 {hz.get('debate_year')} · 已定价年 {hz.get('priced_year')}").font = F_NOTE
        r += 1
        for res in self.results:
            nkey = res["key"]
            r = self.scen_header(ws, r, nkey, f"概率 {res['probability']:.0%}")
            for lbl, sheet, line, fmt in (("EPS", PL, "eps", FMT_EPS), ("扣非 EPS", PL, "eps_recurring", FMT_EPS), ("归母净利润", PL, "net_parent", FMT_MONEY),
                                          ("扣非归母", PL, "net_parent_recurring", FMT_MONEY), ("EBITDA", PL, "ebitda", FMT_MONEY), ("FCF", BS, "fcf", FMT_MONEY),
                                          ("FCFE", BS, "fcfe", FMT_MONEY), ("BVPS", BS, "bvps", FMT_EPS), ("DPS", BS, "dps", FMT_EPS), ("净负债", BS, "net_debt", FMT_MONEY),
                                          ("稀释股本", PL, "shares", FMT_X)):
                r = self.write_series(ws, r, lbl, S, nkey, f"vi:{line}", formulas={y: f"={self.cell(sheet, nkey, line, y)}" for y in self.years_fc}, fmt=fmt)
            vm = res.get("valuation_metrics") or {}
            if vm.get("mid_cycle_eps"):
                r = self.write_series(ws, r, "中枢 EPS（值）", S, nkey, "vi:mid_eps", values={y: vm["mid_cycle_eps"][y] for y in self.years_fc}, fmt=FMT_EPS)
            if vm.get("breakeven_year_net_parent") not in (None, "已盈利"):
                ws.cell(r, 1, "盈亏平衡年（归母）")
                ws.cell(r, 3, vm["breakeven_year_net_parent"])
                r += 1
            for sname, pdata in (vm.get("pipeline") or {}).items():
                ws.cell(r, 1, f"管线 {sname} 峰值销售合计（值）")
                ws.cell(r, 3, pdata.get("peak_sales_total")).number_format = FMT_MONEY
                r += 1
            t = res.get("terminal_state")
            if t:
                ws.cell(r, 1, "终局（值）")
                ws.cell(r, 3, f"到达年 {t['reached_year']}；稳态收入 {t['revenue']:.1f}；营业利润率 {t['operating_margin']:.1%}；ROIC {('%.1f%%' % (t['roic']*100)) if t.get('roic') is not None else '—'}；再投资率 {('%.1f%%' % (t['reinvestment_rate']*100)) if t.get('reinvestment_rate') is not None else '—'}；之后增速 {t['growth_after']:.1%}；稳态 NOPAT {t['nopat']:.1f}；稳态 FCFF {(('%.1f' % t['fcff_steady']) if t.get('fcff_steady') is not None else '—')}")
                r += 1
            r += 1

    # ================================================================ 12 输出摘要（开关）
    def build_summary(self) -> None:
        S, PL, BS, CS = "输出摘要", "利润表", "资产负债与现金流", "一致预期对照"
        ws = self.new_sheet(S, "输出摘要（随「说明」页情景开关切换）")
        r = 5
        ws.cell(r, 1, "当前情景：").font = F_BOLD
        ws.cell(r, 3, f"={self.switch_cell}").font = F_BOLD
        r += 1
        m = self.meta
        ws.cell(r, 1, f"{m.get('ticker')}（{m.get('company')}）· 基期 {m['base'].get('year')}A · 定价锚年 {m['horizon'].get('anchor_year')} · 争议年 {m['horizon'].get('debate_year')}").font = F_NOTE
        r += 2

        def choose(sheet: str, line: str, y: int) -> str:
            refs = ",".join(self.cell(sheet, k, line, y) for k in self.keys)
            return f"=CHOOSE({self.switch_idx},{refs})"

        r = self.sub_header(ws, r, "财务摘要（活情景）")
        base_vals = {"revenue": float(m["base"]["revenue"]), "net_parent": float(m["base"].get("net_parent", 0) or 0)}
        for lbl, sheet, line, fmt in (("营业总收入", PL, "revenue", FMT_MONEY), ("　同比", PL, "revenue_yoy", FMT_PCT), ("毛利率", PL, "gross_margin", FMT_PCT),
                                      ("营业利润率", PL, "operating_margin", FMT_PCT), ("归母净利润", PL, "net_parent", FMT_MONEY), ("　同比", PL, "net_parent_yoy", FMT_PCT),
                                      ("净利率", PL, "net_margin", FMT_PCT), ("EPS（元）", PL, "eps", FMT_EPS), ("扣非 EPS（元）", PL, "eps_recurring", FMT_EPS),
                                      ("ROE", BS, "roe", FMT_PCT), ("ROIC", BS, "roic", FMT_PCT), ("自由现金流", BS, "fcf", FMT_MONEY), ("BVPS（元）", BS, "bvps", FMT_EPS),
                                      ("DPS（元）", BS, "dps", FMT_EPS), ("净负债", BS, "net_debt", FMT_MONEY)):
            f = {y: choose(sheet, line, y) for y in self.years_fc}
            vals = {self.base_year: base_vals[line]} if line in base_vals else {}
            r = self.write_series(ws, r, lbl, S, "_", f"sum:{line}", values=vals, formulas=f, fmt=fmt, register=False)
        r += 1
        r = self.sub_header(ws, r, "三情景归母 vs 卖方一致预期")
        for nkey in self.keys:
            r = self.write_series(ws, r, f"{SCEN_LABEL.get(nkey)}（p={self.narr_inputs[nkey].get('probability')}）", S, nkey, "sum:np", formulas={y: f"={self.cell(PL, nkey, 'net_parent', y)}" for y in self.years_fc}, fmt=FMT_MONEY, register=False)
        if (CS, "_", "cons:net_parent:mean") in self.R:
            r = self.write_series(ws, r, "卖方一致预期（均值）", S, "_", "sum:cons", formulas={y: f"={self.cell(CS, '_', 'cons:net_parent:mean', y)}" for y in self.years_fc}, fmt=FMT_MONEY, register=False)
            for nkey in self.keys:
                r = self.write_series(ws, r, f"　{SCEN_LABEL.get(nkey)} vs 对标 / 需归因", S, nkey, "sum:flag",
                                      formulas={y: f"=IF({self.cell(CS, nkey, 'np_diff_matched', y)}=\"\",\"\",TEXT({self.cell(CS, nkey, 'np_diff_matched', y)},\"+0.0%;-0.0%\")&\" / \"&{self.cell(CS, nkey, 'flag', y)})" for y in self.years_fc}, fmt="@", register=False)
        r += 1
        r = self.sub_header(ws, r, "各情景原型与分部")
        for nkey in self.keys:
            n = self.narr_inputs[nkey]
            arch = n.get("archetype") or {}
            segs = "；".join(f"{s.get('name')}（{MODEL_CN.get(s.get('model'), s.get('model'))}）" for s in (n.get("revenue") or {}).get("segments") or [])
            ws.cell(r, 1, SCEN_LABEL.get(nkey))
            ws.cell(r, 3, f"{MODEL_CN.get(arch.get('primary'), arch.get('primary'))}" + (f" + {'/'.join(arch.get('overlays'))}" if arch.get('overlays') else "") + f" ｜ {segs}")
            r += 1
        r += 1
        r = self.sub_header(ws, r, "终局（活情景）")
        ts_desc = []
        for nkey in self.keys:
            t = self.res_by_key[nkey].get("terminal_state")
            ts_desc.append(f"\"{('到达年 %d，稳态收入 %.0f，营业利润率 %.1f%%，之后增速 %.1f%%' % (t['reached_year'], t['revenue'], t['operating_margin']*100, t['growth_after']*100)) if t else '未给终局'}\"")
        ws.cell(r, 1, "终局状态")
        ws.cell(r, 3, f"=CHOOSE({self.switch_idx},{','.join(ts_desc)})")
        r += 1
        ws.cell(r + 1, 1, "* 以上数字由 earnings-model 生成；估值倍数/目标价见 valuation-analysis 追加的估值 sheet").font = F_NOTE

    # ================================================================ 隐藏 _qa
    def build_qa(self) -> None:
        ws = self.wb.create_sheet("_qa")
        ws.append(["label", "sheet", "cell", "expected"])
        for row in self.qa:
            ws.append(list(row))
        ws.sheet_state = "hidden"

    # ================================================================ 总装
    def build(self) -> Workbook:
        self.build_cover()
        self.build_history()
        self.build_drivers()
        self.build_revenue()
        self.build_costs()
        self.build_pnl()
        self.build_bs()
        self.fixup_placeholders()
        self.build_consensus()
        self.build_scenarios()
        self.build_checks()
        self.build_sensitivity()
        self.build_interface()
        self.build_summary()
        self.build_qa()
        # 表顺序：说明 历史财务 驱动假设 收入拆分 成本与费用 利润表 资产负债与现金流 一致预期对照 情景对比 合理性检验 敏感性 估值接口 输出摘要 _qa
        order = ["说明", "历史财务", "驱动假设", "收入拆分", "成本与费用", "利润表", "资产负债与现金流", "一致预期对照", "情景对比", "合理性检验", "敏感性", "估值接口", "输出摘要", "_qa"]
        self.wb._sheets = [self.wb[n] for n in order if n in self.wb.sheetnames]
        self.wb.active = 0
        return self.wb


# ---------------------------------------------------------------- 敏感性网格（引擎重算）
SENS_PAIRS = {
    "A_volume_price": ("volume", "price"), "B_capacity": ("capacity", "asp"), "C_cycle_spread": ("price", "utilization"),
    "E_penetration": ("penetration", "share"), "G_subscription": ("arpu", "gross_adds"), "H_backlog": ("new_orders", "conversion_rate"),
    "simple": ("revenue", "gross_margin"), "F_pipeline": ("peak_sales", "pos"),
}


def _scale_series(spec: Any, years: list[int], mult: float, additive: bool = False) -> dict:
    s = EE.as_series(spec, years, "sens")
    return {y: (v + mult if additive else v * (1.0 + mult)) for y, v in s.items()}


def sensitivity_grid(narr: dict, meta: dict, res: dict, target_year: int, mults: list[float]) -> Optional[dict]:
    """主分部（争议年收入最大）的两个关键驱动 ±乘数网格 → 目标年 EPS。"""
    segs = res["segments"]
    if not segs:
        return None
    main_seg = max(segs, key=lambda s: s["revenue"].get(target_year, 0.0) if target_year in s["revenue"] else 0.0)
    model = main_seg["model"]
    d1, d2 = SENS_PAIRS.get(model, ("revenue", "gross_margin"))
    years_ex = res["years_explicit"]
    seg_in = next(s for s in (narr.get("revenue") or {}).get("segments") or [] if s.get("name") == main_seg["name"])
    d2_additive = d2 in ("gross_margin", "utilization", "share", "conversion_rate", "pos", "penetration")

    def apply(n2: dict, seg2: dict, driver: str, m: float, additive: bool) -> bool:
        if model == "F_pipeline":
            assets = seg2.get("assets") or []
            if not assets:
                return False
            big = max(assets, key=lambda a: float(a.get("peak_sales", 0)))
            if driver == "peak_sales":
                big["peak_sales"] = float(big["peak_sales"]) * (1.0 + m)
            else:
                big["pos"] = min(1.0, max(0.0, float(big.get("pos", 1.0)) + m))
            return True
        if driver == "gross_margin":
            if seg2.get("gross_margin") is not None:
                seg2["gross_margin"] = _scale_series(seg2["gross_margin"], years_ex, m, additive=True)
            else:
                cg = n2.setdefault("costs", {}).setdefault("cogs", {})
                if cg.get("gross_margin") is None:
                    return False
                cg["gross_margin"] = _scale_series(cg["gross_margin"], years_ex, m, additive=True)
            return True
        if seg2.get(driver) is None:
            return False
        if driver in ("utilization", "share", "conversion_rate", "penetration"):
            s = _scale_series(seg2[driver], years_ex, m * 0.5, additive=True)   # 比率类：±10%档=±5pp
            seg2[driver] = {y: min(1.0, max(0.0, v)) for y, v in s.items()}
        else:
            seg2[driver] = _scale_series(seg2[driver], years_ex, m)
        return True

    grid = []
    for m1 in mults:
        row = []
        for m2 in mults:
            n2 = copy.deepcopy(narr)
            seg2 = next(s for s in n2["revenue"]["segments"] if s.get("name") == main_seg["name"])
            ok1 = apply(n2, seg2, d1, m1, False)
            ok2 = apply(n2, seg2, d2, m2, d2_additive)
            if not (ok1 and ok2):
                return None
            try:
                r2 = EE.build_narrative(n2, meta)
                row.append(r2["pnl"]["eps"].get(target_year))
            except Exception as e:  # noqa: BLE001
                logger.warning("敏感性重算失败 %s", e)
                row.append(None)
        grid.append(row)
    return {"segment": main_seg["name"], "d1": d1, "d2": d2, "d2_additive": d2_additive, "eps": grid}


# ---------------------------------------------------------------- main
def main(argv: Optional[list[str]] = None) -> int:
    ap = argparse.ArgumentParser(description="earnings-model Excel 生成器")
    ap.add_argument("--in", dest="inp", required=True)
    ap.add_argument("--out", dest="out", required=True, help="输出 .xlsx 路径")
    ap.add_argument("--template", action="store_true", help="模板模式（说明页标注为模板）")
    args = ap.parse_args(argv)
    logging.basicConfig(level=logging.INFO, format="%(levelname)s %(message)s", stream=sys.stdout)
    data = yaml.safe_load(Path(args.inp).expanduser().read_text(encoding="utf-8"))
    results = EE.run(data)
    if any(c["status"] == "fail" for r in results for c in r["checks"].values()):
        logger.error("模型检验未通过，请先检查盈利预测的检验表")
        return 1
    book = XBook(data, results, template=args.template)
    wb = book.build()
    out = Path(args.out).expanduser()
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out)
    logger.info("已写出 %s（%d 表，QA 登记 %d 格）", out, len(wb.sheetnames), len(book.qa))
    return 0


if __name__ == "__main__":
    sys.exit(main())
