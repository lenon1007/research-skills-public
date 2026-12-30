#!/usr/bin/env python3
"""逐叙事盈利预测 / 估值引擎(valuation-analysis skill 专用)。

定位:纯计算 + 一致性校验。LLM 把"叙事 → 量化驱动假设"写成输入 YAML,
本脚本读入后,对每个叙事产出:
  1. 利润表预测(营收→毛利→费用→营业利润→净利→归母→EPS)
  2. FCFF 推导 + DCF(永续法终值,营收资本比反推再投资)
  3. 该叙事方法对应的估值目标(dcf / pe / ev_ebitda / pb / ddm)
  4. 失败概率截尾(若 failure_prob > 0)
  5. 6 大约束一致性校验(g≤cap / ROIC vs WACC / 营收资本比 / TV 占 EV / 截尾)
并汇总成主表 + 概率加权估值 + 极端尾部边界。

设计原则:纯标准库 + PyYAML(无 numpy/pandas/matplotlib),无需联网;
输入支持 .yaml(优先)或 .json(PyYAML 缺失时降级)。算法依据见同目录
references/dcf_handbook.md、method_selector.md、inputs.md。

用法:
    # 独立模式:LLM 直接给驱动比率
    python3 forecast_engine.py --in 路径/forecast_inputs.yaml --out 路径/附件/ [--sensitivity]
    # 联用模式:P&L 来自 earnings-model 的 earnings.yaml,本脚本只做估值算术
    python3 forecast_engine.py --from-earnings 路径/earnings.yaml --val 路径/附件/valuation_inputs.yaml --out 路径/附件/ [--sensitivity]
"""

import argparse
import json
import math
import logging
import sys
from pathlib import Path
from typing import Any, Optional

try:
    import yaml  # PyYAML,普遍可得;缺失时降级到 json 输入
    _HAS_YAML = True
except ImportError:  # pragma: no cover - 仅在无 PyYAML 环境触发
    _HAS_YAML = False

logger = logging.getLogger("forecast_engine")

# 永续增长率默认上限(经济体名义增速),输入未给 perpetual_g_cap 时按币种兜底
DEFAULT_G_CAP = {"CNY": 0.06, "USD": 0.04, "EUR": 0.035, "JPY": 0.02, "HKD": 0.04}
# 终值占 EV 的预警阈值(超过则提示估值过度依赖远期假设)
TV_PCT_WARN = 0.75


# ----------------------------------------------------------------------------
# 输入加载
# ----------------------------------------------------------------------------
def load_inputs(path: Path) -> dict:
    """读取 forecast_inputs(.yaml 优先,.json 兜底)。"""
    text = path.read_text(encoding="utf-8")
    if path.suffix.lower() in (".yaml", ".yml"):
        if not _HAS_YAML:
            raise RuntimeError(
                "输入为 YAML 但当前环境缺 PyYAML;请 pip install pyyaml 或改用 .json 输入"
            )
        data = yaml.safe_load(text)
    else:
        data = json.loads(text)
    if not isinstance(data, dict):
        raise ValueError("输入文件顶层必须是对象(含 meta / narratives)")
    return data


def _pad(seq: list[float], n: int, label: str) -> list[float]:
    """把逐年驱动列表补齐到 n 年:不足则用末值外推并告警,超出则截断。"""
    if not seq:
        raise ValueError(f"驱动 {label} 为空")
    out = list(seq)
    if len(out) < n:
        logger.warning("驱动 %s 长度 %d < 预测期 %d,用末值 %.4f 外推", label, len(out), n, out[-1])
        out += [out[-1]] * (n - len(out))
    return out[:n]


def _as_list(value: Any, n: int, label: str) -> list[float]:
    """把标量或列表统一成长度 n 的逐年列表。"""
    if isinstance(value, (int, float)):
        return [float(value)] * n
    if isinstance(value, list):
        return _pad([float(x) for x in value], n, label)
    raise ValueError(f"驱动 {label} 必须是数字或数字列表,得到 {type(value)}")


# ----------------------------------------------------------------------------
# 利润表预测
# ----------------------------------------------------------------------------
def project_pnl(narr: dict, meta: dict, n_years: int) -> dict:
    """构建 n_years 年利润表财务摘要,展示 营业总收入 → ... → 归母净利润 完整链条。

    详细模式(提供 tax_surcharge_rate/selling_expense_rate/admin_expense_rate/rd_expense_rate 任一):
      营业利润 = 毛利 − 税金及附加 − 销售/管理/研发费用 (+ 其他收益净额),营业利润率为派生值。
    简易模式(只提供 operating_margin):营业利润 = 营收 × 营业利润率,费用合并展示。
    两模式统一:利润总额 = 营业利润 + 营业外收支净额;净利润 = 利润总额 ×(1−有效税率);
      归母净利润 = 净利润 − 少数股东损益(净利润 × minority_ratio)。
    base_year 可选含 net_parent(上年归母),用于第 1 预测年的归母同比。
    """
    base = meta["base_year"]
    drivers = narr["drivers"]

    base_rev = float(base["revenue"])
    base_gm = float(base.get("gross_margin", 0.0))
    minority_ratio = float(meta.get("minority_ratio", 0.0))
    shares = float(meta["shares_out"])

    growth = _as_list(drivers["revenue_growth"], n_years, "revenue_growth")
    gm = _as_list(drivers.get("gross_margin", base_gm), n_years, "gross_margin")
    tax = _as_list(drivers.get("effective_tax", base.get("effective_tax", 0.25)), n_years, "effective_tax")

    # 详细模式:提供任一费用率字段 → 自下而上建营业利润;否则用 operating_margin 简易模式
    detail_keys = ("tax_surcharge_rate", "selling_expense_rate", "admin_expense_rate", "rd_expense_rate")
    detailed = any(k in drivers for k in detail_keys)
    if detailed:
        ts_r = _as_list(drivers.get("tax_surcharge_rate", 0.0), n_years, "tax_surcharge_rate")
        sell_r = _as_list(drivers.get("selling_expense_rate", 0.0), n_years, "selling_expense_rate")
        adm_r = _as_list(drivers.get("admin_expense_rate", 0.0), n_years, "admin_expense_rate")
        rd_r = _as_list(drivers.get("rd_expense_rate", 0.0), n_years, "rd_expense_rate")
        other_r = _as_list(drivers.get("other_income_rate", 0.0), n_years, "other_income_rate")
    else:
        op_margin_in = _as_list(drivers["operating_margin"], n_years, "operating_margin")
    nonop_r = _as_list(drivers.get("non_operating_rate", 0.0), n_years, "non_operating_rate")

    keys = ("years", "revenue", "yoy", "cogs", "gross_profit", "gross_margin",
            "tax_surcharge", "selling_expense", "admin_expense", "rd_expense", "other_net",
            "operating_profit", "operating_margin", "non_operating_net", "pretax",
            "income_tax", "effective_tax", "net_profit", "minority_profit",
            "net_parent", "net_parent_yoy", "eps")
    out: dict[str, Any] = {k: [] for k in keys}
    out["detailed"] = detailed
    out["base_revenue"] = base_rev

    prev_rev = base_rev
    prev_parent = float(base["net_parent"]) if "net_parent" in base else None
    base_year_num = int(base.get("year", 0))
    for i in range(n_years):
        rev = prev_rev * (1.0 + growth[i])
        gp = rev * gm[i]
        cogs = rev - gp
        if detailed:
            ts, sell, adm, rd = rev * ts_r[i], rev * sell_r[i], rev * adm_r[i], rev * rd_r[i]
            other = rev * other_r[i]
            op = gp - ts - sell - adm - rd + other
        else:
            ts = sell = adm = rd = other = 0.0
            op = rev * op_margin_in[i]
        nonop = rev * nonop_r[i]
        ptx = op + nonop                      # 利润总额
        itax = ptx * tax[i]
        npf = ptx - itax                      # 净利润
        minority = npf * minority_ratio
        nparent = npf - minority              # 归母净利润

        out["years"].append(base_year_num + i + 1 if base_year_num else i + 1)
        out["revenue"].append(rev)
        out["yoy"].append(growth[i])
        out["cogs"].append(cogs)
        out["gross_profit"].append(gp)
        out["gross_margin"].append(gm[i])
        out["tax_surcharge"].append(ts)
        out["selling_expense"].append(sell)
        out["admin_expense"].append(adm)
        out["rd_expense"].append(rd)
        out["other_net"].append(other)
        out["operating_profit"].append(op)
        out["operating_margin"].append(op / rev if rev else 0.0)
        out["non_operating_net"].append(nonop)
        out["pretax"].append(ptx)
        out["income_tax"].append(itax)
        out["effective_tax"].append(tax[i])
        out["net_profit"].append(npf)
        out["minority_profit"].append(minority)
        out["net_parent"].append(nparent)
        out["net_parent_yoy"].append((nparent / prev_parent - 1.0) if prev_parent else None)
        out["eps"].append(nparent / shares)
        prev_rev = rev
        prev_parent = nparent

    return out


# ----------------------------------------------------------------------------
# 估值方法
# ----------------------------------------------------------------------------
def _dcf_from_fcff(narr: dict, meta: dict, pnl: dict, n_years: int) -> dict:
    """from-earnings 模式 DCF:显式期 FCFF 直接取 earnings-model 三表推出的
    FCFF = 营业利润×(1−税率) + D&A − capex − Δ营运资本;终值优先用 earnings 终局状态
    (稳态 FCFF / 之后增速),缺则以末年 FCFF × (1+g) 永续。"""
    wacc = narr.get("wacc", {})
    wacc_hg = float(wacc.get("high_growth", wacc.get("stable", 0.09)))
    wacc_st = float(wacc.get("stable", wacc_hg))
    g = float(narr.get("perpetual_g", 0.03))
    fcff = [float(x) for x in pnl["fcff"]]
    pv_fcff, pv_explicit = [], 0.0
    for i, f in enumerate(fcff):
        df = 1.0 / (1.0 + wacc_hg) ** (i + 1)
        pv_fcff.append(f * df)
        pv_explicit += f * df
    term = narr.get("terminal_override") or {}
    roic_stable = term.get("roic")
    reinvest_rate = term.get("reinvestment_rate")
    if term.get("fcff_steady") is not None:
        if term.get("reached_year") and int(term["reached_year"]) != int(pnl["years"][-1]) + 1:
            raise ValueError("请补齐过渡期现金流，使稳态第一年紧接预测期末年")
        fcff_terminal = float(term["fcff_steady"])
        g = float(term.get("growth_after", g))
        tv_note = "终值=earnings 终局稳态 FCFF(视作第 n+1 年流量)"
    else:
        fcff_terminal = fcff[-1] * (1.0 + g)
        tv_note = "终值=末年 FCFF×(1+g)(earnings 未给终局)"
    tv, pv_tv = None, 0.0
    if wacc_st > g:
        tv = fcff_terminal / (wacc_st - g)
        pv_tv = tv / (1.0 + wacc_hg) ** n_years
    else:
        logger.warning("[%s] 稳定 WACC %.3f ≤ 永续增长 g %.3f,终值无法用永续法", narr.get("key"), wacc_st, g)
    ev = pv_explicit + pv_tv
    net_debt = float(meta.get("net_debt", 0.0))
    minority_interest = float(meta.get("minority_interest", 0.0))
    equity = ev - net_debt - minority_interest
    per_share = equity / float(meta["shares_out"])
    return {
        "fcff": fcff, "pv_fcff": pv_fcff, "pv_explicit": pv_explicit, "tv": tv, "pv_tv": pv_tv,
        "tv_pct": (pv_tv / ev) if ev else 0.0, "ev": ev, "equity": equity, "per_share": per_share,
        "wacc_high_growth": wacc_hg, "wacc_stable": wacc_st, "perpetual_g": g,
        "roic_stable": (float(roic_stable) if roic_stable is not None else None),
        "reinvest_rate_terminal": (float(reinvest_rate) if reinvest_rate is not None else 0.0),
        "tv_note": tv_note,
    }


def compute_dcf(narr: dict, meta: dict, pnl: dict, n_years: int) -> dict:
    """两阶段 FCFF DCF。FCFF = 税后EBIT − 净再投资(ΔRevenue / 营收资本比);
    终值用永续法,终端再投资率 = g / ROIC_稳定 保持内部一致。
    from-earnings 模式(pnl 含 fcff)走 _dcf_from_fcff。
    """
    if pnl.get("fcff") is not None:
        return _dcf_from_fcff(narr, meta, pnl, n_years)
    drivers = narr["drivers"]
    wacc = narr.get("wacc", {})
    wacc_hg = float(wacc.get("high_growth", wacc.get("stable", 0.09)))
    wacc_st = float(wacc.get("stable", wacc_hg))
    g = float(narr.get("perpetual_g", 0.03))
    s2c = float(drivers.get("sales_to_capital", 0.0))

    if s2c <= 0:
        raise ValueError("独立 DCF 需要正的营收资本比 sales_to_capital")
    op_profit = pnl["operating_profit"]
    tax = pnl["effective_tax"]
    revenue = pnl["revenue"]
    base_rev = pnl["base_revenue"]

    # 逐年 FCFF 与现值
    fcff, pv_fcff = [], []
    pv_explicit = 0.0
    for i in range(n_years):
        ebit = op_profit[i]
        tax_ebit = ebit * (1.0 - tax[i])
        prev_rev = base_rev if i == 0 else revenue[i - 1]
        delta_rev = revenue[i] - prev_rev
        reinvest = (delta_rev / s2c) if s2c > 0 else 0.0
        f = tax_ebit - reinvest
        df = 1.0 / (1.0 + wacc_hg) ** (i + 1)
        fcff.append(f)
        pv_fcff.append(f * df)
        pv_explicit += f * df

    # 终值(永续法 + 再投资一致性)
    op_margin_terminal = pnl["operating_margin"][-1]
    tax_terminal = tax[-1]
    roic_stable = op_margin_terminal * s2c * (1.0 - tax_terminal) if s2c > 0 else None
    ebit_n = op_profit[-1]
    tax_ebit_next = ebit_n * (1.0 + g) * (1.0 - tax_terminal)
    if roic_stable and roic_stable > 0:
        reinvest_rate = g / roic_stable
    else:
        reinvest_rate = 0.0
    fcff_terminal = tax_ebit_next * (1.0 - reinvest_rate)

    tv = None
    pv_tv = 0.0
    if wacc_st > g:
        tv = fcff_terminal / (wacc_st - g)
        pv_tv = tv / (1.0 + wacc_hg) ** n_years
    else:
        logger.warning("[%s] 稳定 WACC %.3f ≤ 永续增长 g %.3f,终值无法用永续法", narr.get("key"), wacc_st, g)

    ev = pv_explicit + pv_tv
    net_debt = float(meta.get("net_debt", 0.0))
    minority_interest = float(meta.get("minority_interest", 0.0))
    equity = ev - net_debt - minority_interest
    per_share = equity / float(meta["shares_out"])
    tv_pct = (pv_tv / ev) if ev else 0.0

    return {
        "fcff": fcff,
        "pv_fcff": pv_fcff,
        "pv_explicit": pv_explicit,
        "tv": tv,
        "pv_tv": pv_tv,
        "tv_pct": tv_pct,
        "ev": ev,
        "equity": equity,
        "per_share": per_share,
        "wacc_high_growth": wacc_hg,
        "wacc_stable": wacc_st,
        "perpetual_g": g,
        "roic_stable": roic_stable,
        "reinvest_rate_terminal": reinvest_rate,
    }


def compute_pe(narr: dict, meta: dict, pnl: dict) -> Optional[dict]:
    """前瞻 PE 锚:目标价 = pe_exit × 终端预测年 EPS(默认不折现)。"""
    pe_exit = narr.get("targets", {}).get("pe_exit")
    if pe_exit is None:
        logger.warning("[%s] 方法含 pe 但未给 targets.pe_exit,跳过", narr.get("key"))
        return None
    ty = narr.get("target_year")
    if ty is not None and int(ty) in [int(y) for y in pnl["years"]]:
        idx = [int(y) for y in pnl["years"]].index(int(ty))
    else:
        pe_year = int(narr.get("horizon", {}).get("pe", len(pnl["eps"])))
        idx = max(1, min(pe_year, len(pnl["eps"]))) - 1
    series = pnl["eps"]
    basis = "eps"
    if narr.get("use_mid_cycle_eps") and not pnl.get("mid_cycle_eps"):
        raise ValueError("未找到中枢 EPS，无法按中枢口径计算")
    if narr.get("use_mid_cycle_eps") and pnl.get("mid_cycle_eps"):
        series, basis = pnl["mid_cycle_eps"], "mid_cycle_eps"   # C 周期型:PE 乘中枢 EPS
    eps = series[idx]
    if eps is None or eps <= 0 or float(pe_exit) <= 0:
        raise ValueError("PE 定价需正的每股盈利和倍数，请改用适用的方法")
    return {
        "pe_exit": float(pe_exit),
        "pe_year": pnl["years"][idx],
        "eps": eps,
        "eps_basis": basis,
        "target_price": float(pe_exit) * eps,
    }


def compute_ev_ebitda(narr: dict, meta: dict, pnl: dict) -> Optional[dict]:
    """EV/EBITDA:EBITDA = 营业利润 + 折旧摊销(da_pct_revenue × 营收)。"""
    mult = narr.get("targets", {}).get("ev_ebitda_exit")
    if mult is None:
        logger.warning("[%s] 方法含 ev_ebitda 但未给 targets.ev_ebitda_exit,跳过", narr.get("key"))
        return None
    da_pct = float(narr.get("drivers", {}).get("da_pct_revenue", 0.0))
    ev_year = int(narr.get("horizon", {}).get("ev_ebitda", len(pnl["eps"])))
    ev_year = max(1, min(ev_year, len(pnl["eps"])))
    idx = ev_year - 1
    ty = narr.get("target_year")
    if ty is not None and int(ty) in [int(y) for y in pnl["years"]]:
        idx = [int(y) for y in pnl["years"]].index(int(ty))
    ebitda = pnl["ebitda"][idx] if pnl.get("ebitda") else pnl["operating_profit"][idx] + pnl["revenue"][idx] * da_pct
    ev = float(mult) * ebitda
    equity = ev - float(meta.get("net_debt", 0.0)) - float(meta.get("minority_interest", 0.0))
    return {
        "ev_ebitda_exit": float(mult),
        "ev_year": pnl["years"][idx],
        "ebitda": ebitda,
        "ev": ev,
        "equity": equity,
        "target_price": equity / float(meta["shares_out"]),
    }


def compute_pb(narr: dict, meta: dict, pnl: Optional[dict] = None) -> Optional[dict]:
    """PB:目标价 = target_pb × BVPS。from-earnings 模式默认取目标年(target_year / horizon.pb)的 BVPS 路径。"""
    t = narr.get("targets", {})
    target_pb = t.get("target_pb")
    bvps = t.get("bvps")
    pb_year = None
    if bvps is None and pnl and pnl.get("bvps"):
        years = [int(y) for y in pnl["years"]]
        ty = narr.get("target_year")
        idx = years.index(int(ty)) if (ty is not None and int(ty) in years) else max(1, min(int(narr.get("horizon", {}).get("pb", 1)), len(years))) - 1
        bvps, pb_year = pnl["bvps"][idx], years[idx]
    if bvps is None:
        bvps = meta.get("bvps")
    if target_pb is None or bvps is None:
        logger.warning("[%s] 方法含 pb 但缺 target_pb / bvps,跳过", narr.get("key"))
        return None
    return {"target_pb": float(target_pb), "bvps": float(bvps), "pb_year": pb_year, "target_price": float(target_pb) * float(bvps)}


def compute_ddm(narr: dict, meta: dict, pnl: Optional[dict] = None) -> Optional[dict]:
    """DDM(Gordon 增长):价值 = D1 /(CoE − g_div)。from-earnings 模式 dps 缺省取首个预测年 DPS。"""
    t = narr.get("targets", {})
    dps = t.get("dps")
    projected = dps is None and pnl and pnl.get("dps")
    if projected:
        dps = pnl["dps"][0]
    coe = t.get("coe", narr.get("wacc", {}).get("stable"))
    g_div = float(t.get("div_growth", 0.0))
    if dps is None or coe is None:
        logger.warning("[%s] 方法含 ddm 但缺 dps / coe,跳过", narr.get("key"))
        return None
    coe = float(coe)
    if coe <= g_div:
        logger.warning("[%s] DDM 中 CoE %.3f ≤ 股利增速 %.3f,无法用 Gordon", narr.get("key"), coe, g_div)
        return None
    d1 = float(dps) if projected else float(dps) * (1.0 + g_div)
    return {"dps": float(dps), "d1": d1, "coe": coe, "div_growth": g_div, "target_price": d1 / (coe - g_div)}


# ----------------------------------------------------------------------------
# 失败截尾 + 一致性校验
# ----------------------------------------------------------------------------
def apply_failure_truncation(narr: dict, meta: dict, going_concern: float,
                             results: dict) -> Optional[dict]:
    """failure_prob > 0 时:最终值 = (1−p)×持续经营值 + p×清算值(优先 pb,其次显式清算价)。"""
    p = float(narr.get("failure_prob", 0.0))
    if not 0 <= p <= 1:
        raise ValueError("失败概率须在 0 与 1 之间")
    if p == 0:
        return None
    liq = None
    if results.get("pb"):
        liq = results["pb"]["target_price"]
    elif narr.get("targets", {}).get("liquidation_per_share") is not None:
        liq = float(narr["targets"]["liquidation_per_share"])
    if liq is None:
        raise ValueError("给出非零失败概率时，请提供同口径清算价值")
    final = (1.0 - p) * going_concern + p * liq
    return {"failure_prob": p, "going_concern": going_concern, "liquidation": liq, "truncated_value": final}


def run_consistency_checks(narr: dict, meta: dict, dcf: Optional[dict], truncation: Optional[dict]) -> dict:
    """6 大约束校验,返回每项 pass/warn/fail/na + 说明。"""
    currency = meta.get("currency", "CNY")
    g_cap = float(meta.get("perpetual_g_cap", DEFAULT_G_CAP.get(currency, 0.04)))
    checks: dict[str, Any] = {}

    if dcf:
        g = dcf["perpetual_g"]
        if dcf["wacc_stable"] <= g:
            raise ValueError("稳定期 WACC 必须高于永续增长率，无法计算终值")
        checks["perpetual_g"] = {
            "status": "pass" if g <= g_cap else "fail",
            "detail": f"永续 g {g:.2%} vs 上限 {g_cap:.2%}",
        }
        roic = dcf.get("roic_stable")
        wacc_st = dcf["wacc_stable"]
        if roic is None:
            checks["roic_vs_wacc"] = {"status": "na", "detail": "未给营收资本比,无法算 ROIC"}
        elif g > 0 and roic <= wacc_st:
            checks["roic_vs_wacc"] = {
                "status": "fail",
                "detail": f"稳态 ROIC {roic:.2%} ≤ 稳定 WACC {wacc_st:.2%} 却假设正增长 → 增长毁灭价值(检验锚=终值年,修复期低 ROIC 不在此 fail)",
            }
        else:
            checks["roic_vs_wacc"] = {"status": "pass", "detail": f"稳态 ROIC {roic:.2%} vs WACC {wacc_st:.2%}(锚终值年)"}
        s2c = float(narr.get("drivers", {}).get("sales_to_capital", 0.0))
        s2c_status = "pass"
        if s2c <= 0:
            s2c_status = "na"
        elif s2c > 5.0 or s2c < 0.3:
            s2c_status = "warn"
        checks["sales_to_capital"] = {"status": s2c_status, "detail": f"营收资本比 {s2c:.2f}(常态 0.3–5)"}
        tv_pct = dcf["tv_pct"]
        checks["tv_pct_ev"] = {
            "status": "warn" if tv_pct > TV_PCT_WARN else "pass",
            "detail": f"终值占 EV {tv_pct:.1%}(预警阈值 {TV_PCT_WARN:.0%})",
            "value": round(tv_pct, 4),
        }
    checks["failure_truncation"] = {
        "status": "applied" if truncation else "na",
        "detail": (f"p={truncation['failure_prob']:.0%},清算锚 {truncation['liquidation']:.1f}"
                   if truncation else "未启用(failure_prob=0 或无清算锚)"),
    }
    return checks


# ----------------------------------------------------------------------------
# 单叙事汇总
# ----------------------------------------------------------------------------
def evaluate_narrative(narr: dict, meta: dict) -> dict:
    """对单个叙事跑 P&L + 全部声明方法 + 截尾 + 校验,返回结构化结果。"""
    key = narr.get("key", "unknown")
    methods = [m.lower() for m in narr.get("method", [])]

    if "manual" in methods:
        logger.info("[%s] method=manual → 走专项框架(rNPV/NAV/SOTP),引擎不计算,见 industry_valuation_frameworks.md", key)
        return {"key": key, "label": narr.get("label", key), "method": methods,
                "manual": True, "probability": float(narr.get("probability", 0.0))}

    horizon = narr.get("horizon", {})
    if narr.get("pnl_override"):
        # from-earnings 模式:P&L 由 earnings-model 给定,本引擎只做估值算术
        pnl = narr["pnl_override"]
        n_years = len(pnl["years"])
    else:
        n_years = max([int(v) for v in horizon.values()] + [1]) if horizon else len(
            narr.get("drivers", {}).get("revenue_growth", [1]))
        pnl = project_pnl(narr, meta, n_years)
    if narr.get("target_year") is not None and int(narr["target_year"]) not in pnl["years"]:
        raise ValueError(f"{key} 目标年不在预测路径内")
    results: dict[str, Any] = {}

    dcf = compute_dcf(narr, meta, pnl, n_years) if "dcf" in methods else None
    if dcf:
        results["dcf"] = dcf
    if "pe" in methods:
        r = compute_pe(narr, meta, pnl)
        if r:
            results["pe"] = r
    if "ev_ebitda" in methods:
        r = compute_ev_ebitda(narr, meta, pnl)
        if r:
            results["ev_ebitda"] = r
    if "pb" in methods:
        r = compute_pb(narr, meta, pnl)
        if r:
            results["pb"] = r
    if "ddm" in methods:
        r = compute_ddm(narr, meta, pnl)
        if r:
            results["ddm"] = r

    if not methods or set(methods) != set(results):
        raise ValueError(f"{key} 未能算出全部指定方法，请检查方法和参数")
    # 持续经营基准值:优先 dcf,其次 pe,再 ev_ebitda / ddm / pb
    going_concern = None
    for m in ("dcf", "pe", "ev_ebitda", "ddm", "pb"):
        if results.get(m):
            going_concern = results[m]["per_share"] if m == "dcf" else results[m]["target_price"]
            break

    truncation = apply_failure_truncation(narr, meta, going_concern, results) if going_concern is not None else None
    checks = run_consistency_checks(narr, meta, dcf, truncation)

    headline = truncation["truncated_value"] if truncation else going_concern

    # 目标口径:PE/EV-EBITDA 为 T+N 定价目标(带日历目标年),DCF/PB/DDM 为当日内在值("today")
    headline_method = next((m for m in ("dcf", "pe", "ev_ebitda", "ddm", "pb") if results.get(m)), None)
    base_yr = int(meta.get("base_year", {}).get("year", 0))
    target_year: Any = "today"
    if headline_method == "pe" and results.get("pe"):
        target_year = results["pe"]["pe_year"]
    elif headline_method == "ev_ebitda" and results.get("ev_ebitda"):
        target_year = results["ev_ebitda"]["ev_year"]
    elif headline_method == "pb" and results.get("pb") and results["pb"].get("pb_year"):
        target_year = results["pb"]["pb_year"]      # from-earnings:PB × 目标年 BVPS 路径 = T+N 定价目标
    # 隐含年化空间:(目标/现价)^(1/N)−1;today 口径只给价差%(非年化,不进比较与加权)
    implied_cagr = None
    implied_gap = None
    cur_price = meta.get("current_price")
    if cur_price and float(cur_price) > 0 and headline is not None and headline > 0:
        n_yrs = (int(target_year) - base_yr) if (isinstance(target_year, int) and base_yr) else None
        if n_yrs and n_yrs > 0:
            implied_cagr = (headline / float(cur_price)) ** (1.0 / n_yrs) - 1.0
        else:
            implied_gap = headline / float(cur_price) - 1.0

    return {
        "key": key,
        "label": narr.get("label", key),
        "method": methods,
        "manual": False,
        "probability": float(narr.get("probability", 0.0)),
        "coordinate": narr.get("coordinate", {}),
        "pnl": pnl,
        "results": results,
        "truncation": truncation,
        "checks": checks,
        "headline_value": headline,
        "headline_method": headline_method,
        "target_year": target_year,
        "implied_cagr": implied_cagr,
        "implied_gap": implied_gap,
    }


# ----------------------------------------------------------------------------
# 极端尾部边界
# ----------------------------------------------------------------------------
def compute_extreme_bound(base_narr: dict, meta: dict, override: dict) -> dict:
    """以基准叙事(主流)为底,覆盖驱动 + 估值倍数到极值,跑其方法得边界估值(不建完整模型)。

    override 支持(可组合,让尾部同时压/抬 PE 与经营驱动,避免比"合理"叙事还不极端):
      - driver + value:单个经营驱动设为常数(向后兼容)
      - driver_overrides: {驱动: 值}:多个经营驱动各设为常数
      - pe_exit / ev_ebitda_exit / target_pb:估值倍数 override(关键!尾部应同时改 PE)
    支持的经营驱动:operating_margin / revenue_growth / revenue_growth_terminal / wacc / perpetual_g
    """
    import copy

    narr = copy.deepcopy(base_narr)
    drivers = narr.setdefault("drivers", {})
    targets = narr.setdefault("targets", {})
    applied: dict[str, Any] = {}
    if narr.get("pnl_override") and override.get("eps_multiplier") is not None:
        # from-earnings 模式:按倍数缩放盈利路径(EPS/归母/EBITDA/FCFF/中枢 EPS)
        m = float(override["eps_multiplier"])
        po = narr["pnl_override"]
        for k in ("eps", "net_parent", "ebitda", "fcff", "mid_cycle_eps"):
            if po.get(k):
                po[k] = [(v * m if v is not None else None) for v in po[k]]
        applied["eps_multiplier"] = m

    def set_driver(name: str, val: float) -> None:
        val = float(val)
        if name == "operating_margin":
            # 若基准在详细模式,清掉费用率分项强制切简易模式,使营业利润率 override 生效
            for k in ("tax_surcharge_rate", "selling_expense_rate", "admin_expense_rate",
                      "rd_expense_rate", "other_income_rate"):
                drivers.pop(k, None)
            n = max(len(drivers.get("operating_margin", [val])), 1)
            drivers["operating_margin"] = [val] * n
        elif name == "revenue_growth":
            n = max(len(drivers.get("revenue_growth", [val])), 1)
            drivers["revenue_growth"] = [val] * n
        elif name == "revenue_growth_terminal":
            narr["perpetual_g"] = min(val, float(meta.get("perpetual_g_cap", 0.06)))
            rg = drivers.get("revenue_growth", [val])
            if rg:
                rg[-1] = val
        elif name == "wacc":
            w = narr.setdefault("wacc", {})
            w["high_growth"] = val
            w["stable"] = val
        elif name == "perpetual_g":
            narr["perpetual_g"] = val
        else:
            logger.warning("极端边界不支持的驱动 %s,跳过", name)
            return
        applied[name] = val

    # 1) 经营驱动 override(单个 driver/value + 多驱动 driver_overrides)
    if override.get("driver") is not None and override.get("value") is not None:
        set_driver(override["driver"], override["value"])
    for name, val in (override.get("driver_overrides") or {}).items():
        set_driver(name, val)
    # 2) 估值倍数 override(让尾部同时压/抬 PE 等)
    for mult_key in ("pe_exit", "ev_ebitda_exit", "target_pb"):
        if override.get(mult_key) is not None:
            targets[mult_key] = float(override[mult_key])
            applied[mult_key] = float(override[mult_key])

    evaln = evaluate_narrative(narr, meta)
    return {"note": override.get("note", ""), "applied": applied,
            "bound_value": evaln.get("headline_value")}


# ----------------------------------------------------------------------------
# 渲染:markdown + yaml dict
# ----------------------------------------------------------------------------
def _pf(x: Optional[float]) -> str:
    """价格类数字自适应精度:<100 保留 2 位,否则整数(低价股 %.0f 会把 4.6/6.1 都打成 5/6)。"""
    if x is None:
        return "—"
    return f"{x:,.2f}" if abs(x) < 100 else f"{x:,.0f}"


def _fmt(x: Optional[float], pct: bool = False, nd: int = 2) -> str:
    if x is None:
        return "—"
    return f"{x:.{nd}%}" if pct else f"{x:,.{nd}f}"


def render_income_statement_override(pnl: dict) -> list[str]:
    """from-earnings 模式:P&L 细节见 earnings.md/earnings.xlsx,这里只列估值用到的行。"""
    years = pnl["years"]
    lines = ["### 盈利路径(来自 earnings-model,细节见 earnings.md / earnings.xlsx)\n"]
    lines.append("| 项目 | " + " | ".join(f"{y}E" for y in years) + " |")
    lines.append("|" + "---|" * (len(years) + 1))
    def row(label, key, fmt):
        if pnl.get(key) is None:
            return
        lines.append(f"| {label} | " + " | ".join(("—" if v is None else fmt(v)) for v in pnl[key]) + " |")
    m = lambda v: f"{v:,.3f}"
    pc = lambda v: f"{v:.1%}"
    e = lambda v: f"{v:,.4f}"
    row("营业总收入", "revenue", m); row("　同比", "yoy", pc); row("营业利润", "operating_profit", m)
    row("　营业利润率", "operating_margin", pc); row("EBITDA", "ebitda", m); row("**归母净利润**", "net_parent", m)
    row("**EPS(元)**", "eps", e); row("中枢 EPS(元)", "mid_cycle_eps", e); row("FCFF", "fcff", m)
    row("BVPS(元)", "bvps", e); row("DPS(元)", "dps", e)
    return lines


def render_income_statement(pnl: dict) -> list[str]:
    """渲染利润表财务摘要(科目为行、年份为列),展示 营业总收入 → 归母净利润 完整链条。"""
    if pnl.get("override"):
        return render_income_statement_override(pnl)
    years = pnl["years"]
    lines: list[str] = ["### 盈利预测模型(利润表财务摘要,单位:亿元)\n"]
    lines.append("| 利润表(亿元) | " + " | ".join(f"{y}E" for y in years) + " |")
    lines.append("|" + "---|" * (len(years) + 1))

    def _money(v: Optional[float]) -> str:
        return "—" if v is None else f"{v:,.1f}"

    def _pct(v: Optional[float]) -> str:
        return "—" if v is None else f"{v:.1%}"

    def row(label: str, key: str, fmt) -> None:
        lines.append(f"| {label} | " + " | ".join(fmt(v) for v in pnl[key]) + " |")

    row("营业总收入", "revenue", _money)
    row("　同比", "yoy", _pct)
    row("减:营业成本", "cogs", _money)
    row("毛利", "gross_profit", _money)
    row("　毛利率", "gross_margin", _pct)
    if pnl["detailed"]:
        row("减:税金及附加", "tax_surcharge", _money)
        row("减:销售费用", "selling_expense", _money)
        row("减:管理费用", "admin_expense", _money)
        if any(x for x in pnl["rd_expense"]):
            row("减:研发费用", "rd_expense", _money)
        if any(abs(x) > 1e-9 for x in pnl["other_net"]):
            row("加:其他收益及净额", "other_net", _money)
    else:
        lump = [pnl["gross_profit"][i] - pnl["operating_profit"][i] for i in range(len(years))]
        lines.append("| 减:税金及附加+期间费用(合并) | " + " | ".join(_money(v) for v in lump) + " |")
    row("营业利润", "operating_profit", _money)
    row("　营业利润率", "operating_margin", _pct)
    if any(abs(x) > 1e-9 for x in pnl["non_operating_net"]):
        row("加:营业外收支净额", "non_operating_net", _money)
    row("利润总额", "pretax", _money)
    row("减:所得税", "income_tax", _money)
    row("　有效税率", "effective_tax", _pct)
    row("净利润", "net_profit", _money)
    row("减:少数股东损益", "minority_profit", _money)
    row("**归母净利润**", "net_parent", _money)
    row("　归母同比", "net_parent_yoy", _pct)
    lines.append("| **EPS(元)** | " + " | ".join(f"{v:,.4f}" for v in pnl["eps"]) + " |")
    return lines


def render_markdown(data: dict, evals: list[dict], extremes: dict, weighted: Optional[float],
                    expected_annual_return: Optional[float] = None,
                    implied_exp: Optional[dict] = None) -> str:
    meta = data["meta"]
    lines: list[str] = []
    lines.append(f"# {meta.get('ticker', '')}({meta.get('company', '')})逐叙事盈利预测与估值目标\n")
    cur = meta.get("current_price")
    lines.append(f"> 输入价格 **{_fmt(cur)}** | 币种 {meta.get('currency', '')} | 摊薄股本 {meta.get('shares_out')} | 净负债 {meta.get('net_debt')}\n")
    lines.append("> 年化按目标财年减基期财年计算，未计入股利与期中估值日调整。示例的价格、倍数和概率均为教学假设。\n")
    if meta.get("from_earnings"):
        lines.append(f"> 盈利路径来自 earnings-model(earnings.yaml,分析日 {meta.get('earnings_analysis_date')});本文件只做估值算术,方法/倍数/WACC 见 valuation_inputs.yaml。\n")
    else:
        lines.append("> 数字由 forecast_engine.py 计算,假设来源见输入文件 forecast_inputs.yaml。\n")

    # 汇总主表(口径纪律:PE/EV-EBITDA=T+N 定价目标,DCF/PB/DDM=当日内在值;跨叙事比较用隐含年化空间)
    lines.append("\n## 叙事 → 盈利预测 → 定价/估值目标 主表\n")
    lines.append("| 叙事 | 方法 | 目标年 | PE 基准 EPS（其他方法列末年） | 定价/估值目标 | 隐含年化空间 | 概率 |")
    lines.append("|---|---|---|---|---|---|---|")
    for ev in evals:
        if ev.get("manual"):
            lines.append(f"| {ev['label']} | {'/'.join(ev['method'])} | — | — | 走专项框架 | — | {ev['probability']:.0%} |")
            continue
        pnl = ev["pnl"]
        term_eps = ev["results"].get("pe", {}).get("eps", pnl["eps"][-1])
        ty = ev.get("target_year")
        ty_s = "今天" if ty == "today" else f"{ty}"
        if ev.get("implied_cagr") is not None:
            ann = f"{ev['implied_cagr']:+.1%}/年"
        elif ev.get("implied_gap") is not None:
            ann = f"价差{ev['implied_gap']:+.0%}(非年化)"
        else:
            ann = "—"
        lines.append(
            f"| {ev['label']} | {'/'.join(ev['method'])} | {ty_s} | {term_eps:,.4f} | "
            f"{_pf(ev['headline_value'])} | {ann} | {ev['probability']:.0%} |"
        )
    if weighted is not None:
        lines.append(f"\n**概率加权目标** = Σ(目标×概率) = **{_pf(weighted)}**(同口径叙事,仅参考,市场总在某个具体叙事下,不要当目标价)\n")
    if expected_annual_return is not None:
        lines.append(f"\n**期望年化回报** = Σ(概率×隐含年化空间) = **{expected_annual_return:+.1%}/年**(仅参考,情景假设不保证实现)\n")
    if implied_exp:
        ig = implied_exp.get("implied_eps_cagr")
        lines.append(
            f"\n**隐含预期对照(PE 口径反推,零 DCF)**:现价 {_fmt(cur, nd=0)} ÷ 合理 PE {implied_exp['reasonable_pe']:.0f}"
            f" = 隐含 {implied_exp['horizon']} 年后 EPS **{implied_exp['implied_eps_terminal']:,.4f}**"
            f" → 隐含 EPS CAGR **{f'{ig:+.1%}' if ig is not None else '—'}**"
            f"(对照主表各叙事 EPS 路径,判断市场价走在哪条叙事的盈利轨道上;3P 速检在报告正文做)\n"
        )
    if extremes:
        eb = "、".join(f"{k}: {_pf(v['bound_value'])}({v['note']})" for k, v in extremes.items() if v.get("bound_value") is not None)
        lines.append(f"\n**极端尾部边界**(经营驱动+PE 极值,非完整模型;只过 3P 第一关,不参与加权):{eb}\n")

    # 逐叙事明细
    for ev in evals:
        if ev.get("manual"):
            continue
        lines.append(f"\n## {ev['label']}（{ev['key']}）\n")
        pnl = ev["pnl"]
        # 详细利润表财务摘要(科目为行,年份为列)
        lines.extend(render_income_statement(pnl))
        # DCF 明细
        dcf = ev["results"].get("dcf")
        if dcf:
            lines.append("\n### DCF 估值明细\n")
            lines.append("| 年份 | FCFF | 现值 |")
            lines.append("|---|---|---|")
            for i, yr in enumerate(pnl["years"]):
                lines.append(f"| {yr} | {dcf['fcff'][i]:,.0f} | {dcf['pv_fcff'][i]:,.0f} |")
            lines.append(f"| 终值 | {_fmt(dcf['tv'], nd=0)} | {dcf['pv_tv']:,.0f} |")
            lines.append(
                f"\n- 显式期现值 {dcf['pv_explicit']:,.0f} + 终值现值 {dcf['pv_tv']:,.0f} = **EV {dcf['ev']:,.0f}**"
                f" → 股权 {dcf['equity']:,.0f} → **每股 {dcf['per_share']:,.0f}**"
            )
            lines.append(
                f"- WACC 高增长 {dcf['wacc_high_growth']:.2%} / 稳定 {dcf['wacc_stable']:.2%};永续 g {dcf['perpetual_g']:.2%};"
                f"终值占 EV {dcf['tv_pct']:.1%};ROIC稳定 {_fmt(dcf['roic_stable'], pct=True) if dcf['roic_stable'] else '—'}"
            )
        # 其他方法
        for m, label in (("pe", "PE"), ("ev_ebitda", "EV/EBITDA"), ("pb", "PB"), ("ddm", "DDM")):
            r = ev["results"].get(m)
            if not r:
                continue
            if m == "pe":
                lines.append(f"\n### PE 目标(T+N 定价目标,口径见主表目标年列)\n- {r['pe_year']}E {'中枢 ' if r.get('eps_basis') == 'mid_cycle_eps' else ''}EPS {r['eps']:,.4f} × 前瞻PE {r['pe_exit']:.1f} = **目标价 {_pf(r['target_price'])}**")
            elif m == "ev_ebitda":
                lines.append(f"\n### EV/EBITDA 目标\n- {r['ev_year']}E EBITDA {r['ebitda']:,.0f} × {r['ev_ebitda_exit']:.1f} = EV {r['ev']:,.0f} → **每股 {r['target_price']:,.0f}**")
            elif m == "pb":
                lines.append(f"\n### PB 目标\n- {str(r.get('pb_year')) + 'E ' if r.get('pb_year') else ''}BVPS {r['bvps']:,.2f} × 目标PB {r['target_pb']:.2f} = **目标价 {_pf(r['target_price'])}**")
            elif m == "ddm":
                lines.append(f"\n### DDM 目标\n- D1 {r['d1']:,.2f} /(CoE {r['coe']:.2%} − g {r['div_growth']:.2%}) = **{r['target_price']:,.0f}**")
        # 截尾
        if ev["truncation"]:
            t = ev["truncation"]
            lines.append(f"\n### 失败概率截尾\n- (1−{t['failure_prob']:.0%})×持续经营 {t['going_concern']:,.0f} + {t['failure_prob']:.0%}×清算 {t['liquidation']:,.0f} = **{t['truncated_value']:,.0f}**")
        # 一致性校验
        lines.append("\n### 一致性校验\n")
        lines.append("| 检查项 | 结果 | 说明 |")
        lines.append("|---|---|---|")
        for name, c in ev["checks"].items():
            lines.append(f"| {name} | {c['status']} | {c['detail']} |")

    return "\n".join(lines) + "\n"


def build_yaml_dict(evals: list[dict], extremes: dict, weighted: Optional[float],
                    expected_annual_return: Optional[float] = None,
                    implied_exp: Optional[dict] = None) -> dict:
    """折成 valuation.yaml.narrative_valuation_map 可直接采用的结构。"""
    nmap: dict[str, Any] = {}
    for ev in evals:
        if ev.get("manual"):
            nmap[ev["key"]] = {"method": ev["method"], "manual": True, "probability": ev["probability"]}
            continue
        pnl = ev["pnl"]
        dcf = ev["results"].get("dcf")
        drivers_out = {}
        if dcf:
            drivers_out = {
                "wacc": round(dcf["wacc_stable"], 4),
                "perpetual_g": round(dcf["perpetual_g"], 4),
                "terminal_op_margin": round(pnl["operating_margin"][-1], 4) if pnl["operating_margin"][-1] is not None else None,
                "roic_stable": round(dcf["roic_stable"], 4) if dcf["roic_stable"] else None,
            }
            if dcf.get("tv_note"):
                drivers_out["tv_note"] = dcf["tv_note"]
        if pnl.get("override"):
            drivers_out["source"] = "earnings-model earnings.yaml"
        targets_out = {}
        for m, r in ev["results"].items():
            targets_out[m] = round(r["per_share"] if m == "dcf" else r["target_price"], 2)
        if ev["truncation"]:
            targets_out["truncated"] = round(ev["truncation"]["truncated_value"], 2)
        # 交接表展示用于定价的财年。内在价值没有目标年时展示显式期末年。
        ty = ev["target_year"]
        idx = pnl["years"].index(ty) if ty in pnl["years"] else -1
        forecast = {f"{label}_{pnl['years'][idx]}e": round(pnl[k][idx], 6)
                    for label, k in (("rev", "revenue"), ("net_parent", "net_parent"), ("eps", "eps"))
                    if pnl[k][idx] is not None}
        if "pe" in ev["results"]:
            forecast["pe_basis_eps"] = round(ev["results"]["pe"]["eps"], 6)
        nmap[ev["key"]] = {
            "coordinate": ev.get("coordinate", {}),
            "method": ev["method"],
            "drivers": drivers_out,
            "forecast": forecast,
            "target": targets_out,
            "headline_value": round(ev["headline_value"], 2) if ev["headline_value"] is not None else None,
            "target_year": ev.get("target_year"),
            "implied_cagr": round(ev["implied_cagr"], 4) if ev.get("implied_cagr") is not None else None,
            "implied_gap": round(ev["implied_gap"], 4) if ev.get("implied_gap") is not None else None,
            "probability": ev["probability"],
            "consistency": {k: c["status"] for k, c in ev["checks"].items()},
        }
    out = {"narrative_valuation_map": nmap}
    if weighted is not None:
        out["weighted_valuation"] = round(weighted, 2)
    if expected_annual_return is not None:
        out["expected_annual_return"] = round(expected_annual_return, 4)
    if implied_exp:
        out["implied_expectations"] = {
            "reasonable_pe": implied_exp["reasonable_pe"],
            "implied_eps_terminal": round(implied_exp["implied_eps_terminal"], 5),
            "implied_eps_cagr": (round(implied_exp["implied_eps_cagr"], 4)
                                 if implied_exp.get("implied_eps_cagr") is not None else None),
            "horizon": implied_exp["horizon"],
        }
    if extremes:
        out["extreme_bounds"] = {k: round(v["bound_value"], 2) for k, v in extremes.items() if v.get("bound_value") is not None}
    return out


def dump_yaml(obj: dict) -> str:
    if _HAS_YAML:
        return yaml.safe_dump(obj, allow_unicode=True, sort_keys=False, default_flow_style=False)
    return json.dumps(obj, ensure_ascii=False, indent=2)


# ----------------------------------------------------------------------------
# from-earnings:把 earnings.yaml + valuation_inputs.yaml 折成本引擎的内部输入
# ----------------------------------------------------------------------------
def build_from_earnings(earn: dict, val: dict) -> dict:
    """earnings.yaml(earnings-model 产物)+ valuation_inputs.yaml(方法/倍数/WACC)→ {meta, narratives, extreme_bounds}。

    valuation_inputs.yaml 契约:
      meta: {current_price, net_debt?, minority_interest?, perpetual_g_cap?}
      narratives: [{key, method[], horizon{pe,dcf,pb}, target_year?, wacc{}, perpetual_g, failure_prob, targets{}, use_mid_cycle_eps?}]
      extreme_bounds: {bull_extreme: {eps_multiplier, pe_exit, note}, bear_extreme: {...}}
    """
    em = earn["meta"]
    vm = val.get("meta") or {}
    base = em.get("base") or {}
    shares_out = float(((em.get("shares") or {}).get("base")) or 0.0)
    if shares_out <= 0:
        raise ValueError("earnings.yaml meta.shares.base 缺失")
    narrs_e = earn.get("narratives") or {}
    first = next(iter(narrs_e.values()), None)
    net_debt = vm.get("net_debt")
    minority_interest = vm.get("minority_interest")
    if first is not None:
        bs = first.get("bs_cf") or {}
        y0 = first["years"][0]
        if net_debt is None and bs.get("net_debt"):
            # 基期净负债 = 首预测年期初:用 首年净负债 − 首年 FCFE 近似太粗,直接取 earnings 基期(若 meta.balance_sheet_base 缺失则用首年值)
            bsb = em.get("balance_sheet_base") or {}
            if bsb:
                net_debt = float(bsb.get("debt", 0.0)) - float(bsb.get("cash", 0.0))
            else:
                net_debt = float(bs["net_debt"][y0])
        if minority_interest is None:
            bsb = em.get("balance_sheet_base") or {}
            minority_interest = float(bsb.get("minority_equity", 0.0)) if bsb else 0.0
    meta = {
        "company": em.get("company"), "ticker": em.get("ticker"), "currency": em.get("currency", "CNY"),
        "shares_out": shares_out, "current_price": vm.get("current_price"),
        "net_debt": float(net_debt or 0.0), "minority_interest": float(minority_interest or 0.0),
        "minority_ratio": 0.0, "perpetual_g_cap": float(vm.get("perpetual_g_cap", em.get("perpetual_g_cap") or DEFAULT_G_CAP.get(em.get("currency", "CNY"), 0.04))),
        "base_year": {"year": int(base.get("year", 0)), "revenue": base.get("revenue"), "net_parent": base.get("net_parent"),
                      "gross_margin": base.get("gross_margin"), "operating_margin": None, "effective_tax": base.get("effective_tax", 0.25)},
        "from_earnings": True, "earnings_analysis_date": str(em.get("analysis_date")),
        "anchor_year": (em.get("horizon") or {}).get("anchor_year"), "debate_year": (em.get("horizon") or {}).get("debate_year"),
    }
    out_narrs = []
    for vn in val.get("narratives") or []:
        key = vn["key"]
        en = narrs_e.get(key)
        if en is None:
            raise ValueError(f"earnings.yaml 无叙事 {key}")
        P, B = en["pnl"], en["bs_cf"]
        years = [int(y) for y in en["years"]]
        def col(d, k):
            src = d.get(k) or {}
            return [src.get(y, src.get(str(y))) for y in years]
        op = col(P, "operating_profit"); tax = col(P, "tax_rate"); da = col(P, "da")
        capex = col(B, "capex"); wc = col(B, "wc_change")
        fcff = [((o or 0.0) * (1.0 - (t or 0.0)) + (d or 0.0) - (c or 0.0) - (w or 0.0)) for o, t, d, c, w in zip(op, tax, da, capex, wc)]
        vmx = en.get("valuation_metrics") or {}
        pnl_override = {
            "override": True, "years": years, "revenue": col(P, "revenue"), "yoy": col(P, "revenue_yoy"),
            "operating_profit": op, "operating_margin": col(P, "operating_margin"), "effective_tax": tax,
            "gross_profit": col(P, "gross_profit"), "gross_margin": col(P, "gross_margin"), "ebitda": col(P, "ebitda"),
            "net_profit": col(P, "net_profit"), "net_parent": col(P, "net_parent"), "net_parent_yoy": col(P, "net_parent_yoy"),
            "eps": col(P, "eps"), "shares": col(P, "shares"), "fcff": fcff, "bvps": col(B, "bvps"), "dps": col(B, "dps"),
            "base_revenue": base.get("revenue"),
            "mid_cycle_eps": (col(vmx, "mid_cycle_eps") if vmx.get("mid_cycle_eps") else None),
        }
        out_narrs.append({
            "key": key, "label": en.get("label", key), "probability": float(en.get("probability", 0.0)),
            "coordinate": en.get("coordinate", {}), "archetype": en.get("archetype"),
            "method": vn.get("method") or ["pe"], "horizon": vn.get("horizon") or {"pe": 3},
            "target_year": vn.get("target_year"), "use_mid_cycle_eps": bool(vn.get("use_mid_cycle_eps", False)),
            "wacc": vn.get("wacc") or {}, "perpetual_g": vn.get("perpetual_g", 0.03), "failure_prob": vn.get("failure_prob", 0.0),
            "targets": vn.get("targets") or {}, "drivers": {}, "pnl_override": pnl_override,
            "terminal_override": en.get("terminal_state") or {},
        })
    return {"meta": meta, "narratives": out_narrs, "extreme_bounds": val.get("extreme_bounds") or {}}


def _run_sensitivity_override(base_narr: dict, meta: dict) -> None:
    """from-earnings 模式敏感性:倍数 ±2x(PE)/±1x(EV-EBITDA)、盈利路径 ±10%、WACC∓50bp、g±50bp。"""
    import copy
    base_val = evaluate_narrative(base_narr, meta).get("headline_value")
    logger.info("主流叙事单变量敏感性(from-earnings,基准 %s):", _pf(base_val))
    def ev_with(mut):
        n = copy.deepcopy(base_narr); mut(n); return evaluate_narrative(n, meta).get("headline_value")
    t = base_narr.get("targets") or {}
    if t.get("pe_exit") is not None and float(t["pe_exit"]) > 2:
        lo = ev_with(lambda n: n["targets"].__setitem__("pe_exit", float(t["pe_exit"]) - 2))
        hi = ev_with(lambda n: n["targets"].__setitem__("pe_exit", float(t["pe_exit"]) + 2))
        logger.info("  PE 倍数 ±2x: %s ↔ %s", _pf(lo), _pf(hi))
    def scale(n, m):
        po = n["pnl_override"]
        for k in ("eps", "net_parent", "ebitda", "fcff", "mid_cycle_eps"):
            if po.get(k):
                po[k] = [(v * m if v is not None else None) for v in po[k]]
    lo = ev_with(lambda n: scale(n, 0.9)); hi = ev_with(lambda n: scale(n, 1.1))
    logger.info("  盈利路径 ±10%%: %s ↔ %s", _pf(lo), _pf(hi))
    if "dcf" in [m.lower() for m in base_narr.get("method", [])]:
        def w(n, d):
            ww = n.setdefault("wacc", {}); ww["high_growth"] = ww.get("high_growth", 0.09) + d; ww["stable"] = ww.get("stable", 0.09) + d
        lo = ev_with(lambda n: w(n, 0.005)); hi = ev_with(lambda n: w(n, -0.005))
        logger.info("  WACC∓50bp: %s ↔ %s", _pf(lo), _pf(hi))
        lo = ev_with(lambda n: n.__setitem__("perpetual_g", n.get("perpetual_g", 0.03) - 0.005))
        hi = ev_with(lambda n: n.__setitem__("perpetual_g", n.get("perpetual_g", 0.03) + 0.005))
        logger.info("  永续g±50bp: %s ↔ %s", _pf(lo), _pf(hi))


# ----------------------------------------------------------------------------
# main
# ----------------------------------------------------------------------------
def main(argv: Optional[list[str]] = None) -> int:
    parser = argparse.ArgumentParser(description="逐叙事盈利预测 / 估值引擎")
    parser.add_argument("--in", dest="inp", help="forecast_inputs.yaml / .json 路径(独立模式)")
    parser.add_argument("--from-earnings", dest="earn", help="earnings.yaml 路径(earnings-model 产物;与 --val 搭配)")
    parser.add_argument("--val", dest="val", help="valuation_inputs.yaml 路径(方法/倍数/WACC;from-earnings 模式必填)")
    parser.add_argument("--out", dest="out", required=True, help="产物输出目录(附件/)")
    parser.add_argument("--sensitivity", action="store_true", help="对主流叙事跑单变量敏感性")
    args = parser.parse_args(argv)

    logging.basicConfig(level=logging.INFO, format="%(levelname)s %(message)s", stream=sys.stdout)

    out_dir = Path(args.out).expanduser()
    out_dir.mkdir(parents=True, exist_ok=True)

    if args.earn and args.inp:
        parser.error("联用模式与独立模式只能选一种")
    if args.earn:
        if not args.val:
            logger.error("--from-earnings 需同时给 --val valuation_inputs.yaml")
            return 2
        earn = load_inputs(Path(args.earn).expanduser())
        val = load_inputs(Path(args.val).expanduser())
        if any(c["status"] == "fail" for n in earn["narratives"].values() for c in n.get("checks", {}).values()):
            parser.error("盈利模型存在未通过的检验，修正后再估值")
        data = build_from_earnings(earn, val)
        logger.info("from-earnings 模式:P&L 取自 %s(分析日 %s),本引擎只做估值算术", args.earn, data["meta"].get("earnings_analysis_date"))
    else:
        if not args.inp:
            logger.error("需给 --in forecast_inputs.yaml 或 --from-earnings earnings.yaml --val valuation_inputs.yaml")
            return 2
        data = load_inputs(Path(args.inp).expanduser())
    meta = data["meta"]
    narratives = data.get("narratives", [])
    if not narratives:
        logger.error("输入未含 narratives")
        return 2

    if float(meta.get("shares_out", 0)) <= 0:
        parser.error("股本必须为正")
    evals = [evaluate_narrative(n, meta) for n in narratives]

    keys = [n.get("key") for n in narratives]
    if not all(keys) or len(keys) != len(set(keys)):
        parser.error("情景 key 必填且不可重复")
    probabilities = [e["probability"] for e in evals]
    if any(not 0 <= w <= 1 for w in probabilities) or (any(probabilities) and not math.isclose(sum(probabilities), 1, abs_tol=1e-6)):
        parser.error("情景概率必须在 0 到 1 之间，且合计为 1；不加权时可全部省略")
    # 概率加权:只对同口径(同目标年)叙事加权目标价;年化口径另给期望年化回报
    weighted = None
    expected_annual_return = None
    non_manual = [ev for ev in evals if not ev.get("manual") and ev.get("headline_value") is not None]
    year_set = {ev.get("target_year") for ev in non_manual}
    if len(non_manual) == len(evals) and len(year_set) == 1 and any(probabilities):
        weighted = sum(ev["headline_value"] * ev["probability"] for ev in non_manual)
    elif len(year_set) > 1:
        logger.warning("各叙事目标口径不一(%s),不输出混口径加权目标价;以年化空间比较", year_set)
    cagr_evs = [ev for ev in non_manual if ev.get("implied_cagr") is not None]
    if cagr_evs and len(cagr_evs) == len(evals) and any(probabilities):
        expected_annual_return = sum(ev["implied_cagr"] * ev["probability"] for ev in non_manual)

    # 市场隐含盈利路径(PE 口径反推,零 DCF):现价 ÷ 主流 pe_exit → 隐含终端年 EPS → 隐含 CAGR
    implied_exp = None
    cur = meta.get("current_price")
    base_np = meta.get("base_year", {}).get("net_parent")
    main_input = next((n for n in narratives if n.get("key") == "mainstream"), None)
    pe_exit = ((main_input or {}).get("targets") or {}).get("pe_exit")
    if cur and pe_exit and base_np and any("pe" in e.get("results", {}) and e["key"] == "mainstream" for e in evals):
        eps0 = float(base_np) / float(meta["shares_out"])
        pe_result = next((ev["results"]["pe"] for ev in evals if ev["key"] == "mainstream" and "pe" in ev.get("results", {})), None)
        n_pe = int(pe_result["pe_year"]) - int(meta["base_year"]["year"]) if pe_result else int((main_input.get("horizon") or {}).get("pe", 3))
        implied_eps = float(cur) / float(pe_exit)
        implied_growth = (implied_eps / eps0) ** (1.0 / n_pe) - 1.0 if eps0 > 0 else None
        implied_exp = {"reasonable_pe": float(pe_exit), "implied_eps_terminal": implied_eps,
                       "implied_eps_cagr": implied_growth, "horizon": n_pe}

    # 极端尾部:以主流叙事为基
    extremes: dict[str, Any] = {}
    base_narr = next((n for n in narratives if n.get("key") == "mainstream"), narratives[0])
    for k, ov in (data.get("extreme_bounds") or {}).items():
        extremes[k] = compute_extreme_bound(base_narr, meta, ov)

    md = render_markdown(data, evals, extremes, weighted, expected_annual_return, implied_exp)
    ydict = build_yaml_dict(evals, extremes, weighted, expected_annual_return, implied_exp)

    md_path = out_dir / "forecast_models.md"
    yaml_path = out_dir / "forecast_models.yaml"
    md_path.write_text(md, encoding="utf-8")
    yaml_path.write_text(dump_yaml(ydict), encoding="utf-8")

    # 控制台汇总(用 logger,不用 print)
    logger.info("已写出 %s", md_path)
    logger.info("已写出 %s", yaml_path)
    for ev in evals:
        if ev.get("manual"):
            logger.info("  [%s] manual → 走专项框架", ev["key"])
            continue
        hv = ev["headline_value"]
        ty = ev.get("target_year")
        if ev.get("implied_cagr") is not None:
            ann = f"年化{ev['implied_cagr']:+.1%}"
        elif ev.get("implied_gap") is not None:
            ann = f"价差{ev['implied_gap']:+.0%}(非年化)"
        else:
            ann = ""
        fails = [n for n, c in ev["checks"].items() if c["status"] in ("fail", "warn")]
        logger.info("  [%s] 目标≈%s(%s) %s 概率%.0f%% 校验提示:%s",
                    ev["key"], _pf(hv), "今天" if ty == "today" else ty, ann,
                    ev["probability"] * 100, ",".join(fails) or "无")
    if weighted is not None:
        logger.info("概率加权目标 ≈ %s(同口径,仅参考)", _pf(weighted))
    if expected_annual_return is not None:
        logger.info("期望年化回报 ≈ %+.1f%%/年(Σ概率×年化,仅参考,情景假设不保证实现)", expected_annual_return * 100)
    if implied_exp:
        ig = implied_exp.get("implied_eps_cagr")
        logger.info("隐含预期对照(PE反推):现价%.2f ÷ PE %.2f = 隐含%d年后EPS %.4f → 隐含CAGR %s",
                    cur, implied_exp["reasonable_pe"], implied_exp["horizon"],
                    implied_exp["implied_eps_terminal"], f"{ig:+.1%}" if ig is not None else "—")

    if args.sensitivity and "manual" not in base_narr.get("method", []):
        if base_narr.get("pnl_override"):
            _run_sensitivity_override(base_narr, meta)
        else:
            _run_sensitivity(base_narr, meta)
    return int(any(c["status"] == "fail" for ev in evals for c in ev.get("checks", {}).values()))


def _run_sensitivity(base_narr: dict, meta: dict) -> None:
    """主流叙事单变量敏感性:增速±1pp、营业利润率(终端)±2pp、WACC±50bp、永续g±50bp。"""
    import copy

    drivers0 = base_narr.get("drivers", {})
    detailed = any(k in drivers0 for k in ("tax_surcharge_rate", "selling_expense_rate",
                                           "admin_expense_rate", "rd_expense_rate"))
    base_gm = float(meta.get("base_year", {}).get("gross_margin", 0.0))

    def perturb(driver: str, delta: float) -> Optional[float]:
        n = copy.deepcopy(base_narr)
        d = n.setdefault("drivers", {})
        if driver == "growth":
            values = d.get("revenue_growth", [])
            d["revenue_growth"] = [g + delta for g in values] if isinstance(values, list) else values + delta
        elif driver == "op_margin":
            if detailed:
                # 详细模式:扰动毛利率(1:1 传导到营业利润率)
                gm = d.get("gross_margin", base_gm)
                gm = gm if isinstance(gm, list) else [gm]
                d["gross_margin"] = [m + delta for m in gm]
            else:
                orig = d["operating_margin"]
                d["operating_margin"] = [m + delta for m in orig] if isinstance(orig, list) else orig + delta
        elif driver == "wacc":
            w = n.setdefault("wacc", {})
            w["high_growth"] = w.get("high_growth", 0.09) + delta
            w["stable"] = w.get("stable", 0.09) + delta
        elif driver == "perp_g":
            n["perpetual_g"] = n.get("perpetual_g", 0.03) + delta
        ev = evaluate_narrative(n, meta)
        return ev.get("headline_value")

    base_val = evaluate_narrative(base_narr, meta).get("headline_value")
    logger.info("主流叙事单变量敏感性(基准 %s):", _pf(base_val))
    for driver, lo, hi, label in (
        ("growth", -0.01, 0.01, "营收增速±1pp"),
        ("op_margin", -0.02, 0.02, "营业利润率±2pp"),
        ("wacc", -0.005, 0.005, "WACC∓50bp"),
        ("perp_g", -0.005, 0.005, "永续g±50bp"),
    ):
        if driver in ("wacc", "perp_g") and "dcf" not in base_narr.get("method", []):
            continue
        v_lo, v_hi = perturb(driver, lo), perturb(driver, hi)
        logger.info("  %s: %s ↔ %s", label, _pf(v_lo), _pf(v_hi))


if __name__ == "__main__":
    sys.exit(main())
