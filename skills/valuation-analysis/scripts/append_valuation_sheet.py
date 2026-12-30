#!/usr/bin/env python3
"""把 valuation-analysis 的估值结果追加为 earnings.xlsx 的一张 `估值` sheet(值,不含公式)。

输入:
    --xlsx   {REPORT_DIR}/earnings.xlsx(earnings-model 产物;不存在则新建只含估值 sheet 的工作簿)
    --models {REPORT_DIR}/附件/forecast_models.yaml(forecast_engine.py 产物)
    --val    {REPORT_DIR}/附件/valuation_inputs.yaml(方法/倍数/WACC;可含 targets_rationale 文本)
    --price  现价(可省,取 val.meta.current_price)
已有默认估值表时，需 --replace 才会替换。
"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

import yaml
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill

F_TITLE = Font(bold=True, size=14)
F_BOLD = Font(bold=True)
F_HDR = Font(bold=True, color="FFFFFF")
F_NOTE = Font(italic=True, color="7F7F7F", size=9)
FILL_HDR = PatternFill("solid", fgColor="1F4E78")
FILL_SUB = PatternFill("solid", fgColor="D9E1F2")
SCEN = {"mainstream": "主流", "bull_plausible": "合理乐观", "bear_plausible": "合理悲观"}
FMT_PX = '#,##0.00;[Red]-#,##0.00;"-"'
FMT_PCT = '0.0%;[Red]-0.0%;"-"'


def hdr(ws, r, cols):
    for i, c in enumerate(cols):
        cell = ws.cell(r, 1 + i, c)
        cell.font = F_HDR
        cell.fill = FILL_HDR
        cell.alignment = Alignment(horizontal="center")
    return r + 1


def sub(ws, r, text):
    c = ws.cell(r, 1, text)
    c.font = F_BOLD
    c.fill = FILL_SUB
    return r + 1


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="追加估值 sheet 到 earnings.xlsx")
    ap.add_argument("--xlsx", required=True)
    ap.add_argument("--models", required=True)
    ap.add_argument("--val", required=True)
    ap.add_argument("--price", type=float, default=None)
    ap.add_argument("--sheet", default="估值")
    ap.add_argument("--replace", action="store_true", help="明确允许覆盖已有同名估值表")
    args = ap.parse_args(argv)

    xlsx = Path(args.xlsx).expanduser()
    models = yaml.safe_load(Path(args.models).expanduser().read_text(encoding="utf-8")) or {}
    val = yaml.safe_load(Path(args.val).expanduser().read_text(encoding="utf-8")) or {}
    price = args.price if args.price is not None else (val.get("meta") or {}).get("current_price")
    val_n = {n["key"]: n for n in (val.get("narratives") or [])}

    if xlsx.exists():
        wb = load_workbook(xlsx)
        if args.sheet in wb.sheetnames:
            if not args.replace or args.sheet != "估值":
                ap.error("已有同名工作表，请另存副本或用 --replace 更新默认估值表")
            wb.remove(wb[args.sheet])
    else:
        wb = Workbook()
        wb.remove(wb.active)
    ws = wb.create_sheet(args.sheet)
    for col, w in (("A", 34), ("B", 14), ("C", 12), ("D", 14), ("E", 14), ("F", 16), ("G", 12), ("H", 60)):
        ws.column_dimensions[col].width = w

    ws.cell(1, 1, "估值（valuation-analysis 追加；盈利路径来自输入模型）").font = F_TITLE
    ws.cell(2, 1, f"现价 {price}；估值算术由 forecast_engine.py --from-earnings 完成；倍数依据见下表与 valuation.md").font = F_NOTE
    r = 4
    r = sub(ws, r, "叙事 → 定价/估值目标 主表")
    r = hdr(ws, r, ["叙事", "方法", "目标年", "目标（元）", "隐含年化空间", "价差（today 口径）", "概率", "倍数/参数"])
    nmap = models.get("narrative_valuation_map") or {}
    for key, m in nmap.items():
        vn = val_n.get(key) or {}
        t = vn.get("targets") or {}
        params = ", ".join(f"{k}={v}" for k, v in t.items() if v is not None)
        if vn.get("use_mid_cycle_eps"):
            params += "；PE×中枢 EPS"
        if vn.get("wacc"):
            params += f"；WACC {vn['wacc']}"
        vals = [SCEN.get(key, key), "/".join(m.get("method") or []), m.get("target_year"), m.get("headline_value"),
                m.get("implied_cagr"), m.get("implied_gap"), m.get("probability"), params]
        for i, v in enumerate(vals):
            c = ws.cell(r, 1 + i, v)
            if i == 3:
                c.number_format = FMT_PX
            if i in (4, 5, 6):
                c.number_format = FMT_PCT
        r += 1
    r += 1
    if models.get("weighted_valuation") is not None:
        ws.cell(r, 1, "概率加权目标（同口径，仅参考）"); ws.cell(r, 4, models["weighted_valuation"]).number_format = FMT_PX; r += 1
    if models.get("expected_annual_return") is not None:
        ws.cell(r, 1, "期望年化回报 Σ(概率×年化)"); ws.cell(r, 4, models["expected_annual_return"]).number_format = FMT_PCT; r += 1
    ie = models.get("implied_expectations")
    if ie:
        ws.cell(r, 1, "隐含预期对照（PE 口径反推）")
        ws.cell(r, 8, f"现价 ÷ 合理 PE {ie.get('reasonable_pe')} = 隐含 {ie.get('horizon')} 年后 EPS {ie.get('implied_eps_terminal')} → 隐含 EPS CAGR {ie.get('implied_eps_cagr')}")
        r += 1
    eb = models.get("extreme_bounds") or {}
    if eb:
        ws.cell(r, 1, "极端尾部边界（不参与加权）")
        ws.cell(r, 8, "；".join(f"{k}: {v}" for k, v in eb.items()))
        r += 1
    r += 1
    r = sub(ws, r, "倍数依据（可比公司 / PEG / 历史区间 三选一锚定）")
    r = hdr(ws, r, ["叙事", "方法", "倍数", "锚（对标谁 / 增速档 / 溢价折价逻辑）"])
    for key, vn in val_n.items():
        t = vn.get("targets") or {}
        rationale = vn.get("targets_rationale") or (val.get("targets_rationale") or {}).get(key) or ""
        ws.cell(r, 1, SCEN.get(key, key)); ws.cell(r, 2, "/".join(vn.get("method") or [])); ws.cell(r, 3, ", ".join(f"{k}={v}" for k, v in t.items() if v is not None)); ws.cell(r, 4, rationale)
        r += 1
    r += 1
    r = sub(ws, r, "逐叙事明细")
    r = hdr(ws, r, ["叙事", "方法", "驱动/参数", "预测（目标年或显式末年）", "目标（各方法）", "口径", "一致性校验"])
    for key, m in nmap.items():
        ws.cell(r, 1, SCEN.get(key, key)); ws.cell(r, 2, "/".join(m.get("method") or []))
        ws.cell(r, 3, ", ".join(f"{k}={v}" for k, v in (m.get("drivers") or {}).items()))
        ws.cell(r, 4, ", ".join(f"{k}={v}" for k, v in (m.get("forecast") or {}).items()))
        ws.cell(r, 5, ", ".join(f"{k}={v}" for k, v in (m.get("target") or {}).items()))
        ws.cell(r, 6, str(m.get("target_year")))
        ws.cell(r, 7, ", ".join(f"{k}:{v}" for k, v in (m.get("consistency") or {}).items()))
        r += 1
    ws.cell(r + 1, 1, "* 本 sheet 为值表；改盈利假设请同步到输入 YAML 后重跑 earnings-model / valuation-analysis").font = F_NOTE
    xlsx.parent.mkdir(parents=True, exist_ok=True)
    wb.save(xlsx)
    print(f"✅ 已写入 {xlsx} → sheet「{args.sheet}」")
    return 0


if __name__ == "__main__":
    sys.exit(main())
