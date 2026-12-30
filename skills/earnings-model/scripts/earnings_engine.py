#!/usr/bin/env python3
"""earnings-model 引擎：叙事 → 商业模式原型驱动 → 三表(P&L + 简化 BS/CF) → EPS/FCF/BVPS/DPS
+ 置信带 + 合理性检验 + 一致预期差异归因 + 终局状态。

定位：纯计算 + 一致性校验，不选估值方法、不给目标价（那是 valuation-analysis 的活）。
LLM 按 references/inputs_contract.md 把每个叙事的驱动假设写成 earnings_inputs.yaml，
本脚本读入后产出：
    earnings.yaml         机器契约（供 valuation-analysis / build_excel.py 消费）
    earnings_tables.md    人读表格（嵌进 earnings.md）
并在 stdout 打汇总。

设计原则：纯标准库 + PyYAML（无 numpy/pandas），Mac 直跑；金额单位统一为 meta.unit（默认亿元），
股本单位 亿股，EPS 单位 元；比率一律小数。所有年份键为 int。

用法：
    python3 earnings_engine.py --in 附件/earnings_inputs.yaml --out 附件/
"""

from __future__ import annotations

import argparse
import copy
import json
import logging
import math
import sys
from pathlib import Path
from typing import Any, Optional

import yaml

logger = logging.getLogger("earnings_engine")

ARCHETYPES = {
    "simple", "A_volume_price", "B_capacity", "C_cycle_spread", "E_penetration",
    "F_pipeline", "G_subscription", "H_backlog",
}
OVERLAYS = {"D_rd_leverage"}
DEFAULT_G_CAP = {"CNY": 0.06, "USD": 0.04, "EUR": 0.035, "JPY": 0.02, "HKD": 0.04}
CONSENSUS_FLAG_PCT = 0.15      # 归母偏离一致预期 ±15% 触发强制归因


# ============================================================================
# 通用工具
# ============================================================================
class InputError(ValueError):
    """输入契约错误（带位置信息）。"""


def _f(x: Any, label: str = "") -> float:
    if x is None:
        raise InputError(f"{label} 缺失（None）")
    try:
        return float(x)
    except (TypeError, ValueError) as e:
        raise InputError(f"{label} 不是数字: {x!r}") from e


def as_series(spec: Any, years: list[int], label: str, *, default: Optional[float] = None,
              ffill: bool = True) -> dict[int, float]:
    """把 标量 / {year: v} / [v1, v2, ...] 统一成 {year: float}。

    - 标量：全年份同值
    - dict：键为年份（int/str 均可）；缺年前向填充（首年缺则用 default，无 default 报错）
    - list：按 years 顺序对齐，不足则末值外推
    - None：全部 default（default 也为 None 时报错）
    """
    if spec is None:
        if default is None:
            raise InputError(f"{label} 缺失且无默认值")
        return {y: float(default) for y in years}
    if isinstance(spec, (int, float)):
        return {y: float(spec) for y in years}
    if isinstance(spec, list):
        if not spec:
            raise InputError(f"{label} 为空列表")
        vals = [_f(v, label) for v in spec]
        out = {}
        for i, y in enumerate(years):
            out[y] = vals[i] if i < len(vals) else vals[-1]
        return out
    if isinstance(spec, dict):
        d = {}
        for k, v in spec.items():
            try:
                d[int(k)] = _f(v, f"{label}[{k}]")
            except (TypeError, ValueError) as e:
                raise InputError(f"{label} 的键 {k!r} 不是年份") from e
        out = {}
        last = default
        for y in years:
            if y in d:
                last = d[y]
            elif last is None:
                raise InputError(f"{label} 缺 {y} 年且无前值/默认值")
            elif not ffill:
                raise InputError(f"{label} 缺 {y} 年")
            out[y] = float(last)
        return out
    raise InputError(f"{label} 类型不支持: {type(spec).__name__}")


def _growth_series(base_value: float, growth: Any, years: list[int], label: str) -> dict[int, float]:
    g = as_series(growth, years, f"{label}.growth")
    out, prev = {}, float(base_value)
    for y in years:
        prev = prev * (1.0 + g[y])
        out[y] = prev
    return out


def _sum_series(series_list: list[dict[int, float]], years: list[int]) -> dict[int, float]:
    return {y: sum(s.get(y, 0.0) for s in series_list) for y in years}


def _safe_div(a: Optional[float], b: Optional[float]) -> Optional[float]:
    if a is None or b is None or b == 0:
        return None
    return a / b


def _r(x: Optional[float], nd: int = 4) -> Optional[float]:
    if x is None:
        return None
    if isinstance(x, float) and (math.isnan(x) or math.isinf(x)):
        return None
    return round(float(x), nd)


def _round_series(s: dict[int, Any], nd: int = 4) -> dict[int, Any]:
    return {int(y): _r(v, nd) for y, v in s.items()}


# ============================================================================
# 分部收入构建（8 原型）
# ============================================================================
def _seg_common(seg: dict, years: list[int]) -> dict:
    return {
        "name": seg.get("name", "分部"),
        "model": seg.get("model", "simple"),
        "revenue": {},
        "cogs": None,          # None = 本分部不提供成本（用毛利率），dict = 提供变动/现金成本
        "physical": {},        # 物理驱动展示（量/价/产能/用户……）
        "gross_margin": None,  # 分部毛利率（若给）
        "notes": [],
    }


def seg_simple(seg: dict, years: list[int]) -> dict:
    """simple：直接给收入 {year: v} 或 base_revenue + growth。"""
    out = _seg_common(seg, years)
    lbl = f"segments[{out['name']}]"
    if seg.get("revenue") is not None:
        out["revenue"] = as_series(seg["revenue"], years, f"{lbl}.revenue")
    elif seg.get("growth") is not None and seg.get("base_revenue") is not None:
        out["revenue"] = _growth_series(_f(seg["base_revenue"], f"{lbl}.base_revenue"), seg["growth"], years, lbl)
        out["physical"]["growth"] = as_series(seg["growth"], years, f"{lbl}.growth")
    else:
        raise InputError(f"{lbl}: simple 模式需给 revenue 或 base_revenue+growth")
    return out


def seg_A(seg: dict, years: list[int]) -> dict:
    """A 量价型：收入 = 销量 × 单价 × scale；可选 unit_cost（变动单位成本）+ fixed_cost → 分部成本。"""
    out = _seg_common(seg, years)
    lbl = f"segments[{out['name']}]"
    vol = as_series(seg.get("volume"), years, f"{lbl}.volume")
    price = as_series(seg.get("price"), years, f"{lbl}.price")
    scale = _f(seg.get("scale", 1.0), f"{lbl}.scale")
    out["revenue"] = {y: vol[y] * price[y] * scale for y in years}
    out["physical"]["volume"] = vol
    out["physical"]["price"] = price
    if seg.get("unit_cost") is not None:
        uc = as_series(seg["unit_cost"], years, f"{lbl}.unit_cost")
        fixed = as_series(seg.get("fixed_cost"), years, f"{lbl}.fixed_cost", default=0.0)
        out["cogs"] = {y: vol[y] * uc[y] * scale + fixed[y] for y in years}
        out["physical"]["unit_cost"] = uc
        out["physical"]["unit_spread"] = {y: price[y] - uc[y] for y in years}
    return out


def seg_B(seg: dict, years: list[int]) -> dict:
    """B 产能约束型：可交付 = 产能(配额) × 良率；销量 = min(可交付, 需求)；收入 = 销量 × ASP × scale。"""
    out = _seg_common(seg, years)
    lbl = f"segments[{out['name']}]"
    cap = as_series(seg.get("capacity"), years, f"{lbl}.capacity")
    yld = as_series(seg.get("yield"), years, f"{lbl}.yield", default=1.0)
    asp = as_series(seg.get("asp"), years, f"{lbl}.asp")
    scale = _f(seg.get("scale", 1.0), f"{lbl}.scale")
    deliverable = {y: cap[y] * yld[y] for y in years}
    if seg.get("demand") is not None:
        demand = as_series(seg["demand"], years, f"{lbl}.demand")
        vol = {y: min(deliverable[y], demand[y]) for y in years}
        out["physical"]["demand"] = demand
        out["physical"]["binding"] = {y: ("供给约束" if deliverable[y] <= demand[y] else "需求约束") for y in years}
    else:
        vol = deliverable
    out["revenue"] = {y: vol[y] * asp[y] * scale for y in years}
    out["physical"]["capacity"] = cap
    out["physical"]["yield"] = yld
    out["physical"]["deliverable"] = deliverable
    out["physical"]["volume"] = vol
    out["physical"]["asp"] = asp
    if seg.get("unit_cost") is not None:
        uc = as_series(seg["unit_cost"], years, f"{lbl}.unit_cost")
        out["cogs"] = {y: vol[y] * uc[y] * scale for y in years}
        out["physical"]["unit_cost"] = uc
    return out


def seg_C(seg: dict, years: list[int]) -> dict:
    """C 周期价差型：销量 = 产能 × 开工率；收入 = 销量 × 价格 × scale；
    现金成本 = 销量 × 单位现金成本 × scale + 固定现金成本 → 利润 ≈ 量 × (价 − 现金成本)。"""
    out = _seg_common(seg, years)
    lbl = f"segments[{out['name']}]"
    cap = as_series(seg.get("capacity"), years, f"{lbl}.capacity")
    util = as_series(seg.get("utilization"), years, f"{lbl}.utilization", default=1.0)
    price = as_series(seg.get("price"), years, f"{lbl}.price")
    cash_cost = as_series(seg.get("cash_cost"), years, f"{lbl}.cash_cost")
    fixed = as_series(seg.get("fixed_cash_cost"), years, f"{lbl}.fixed_cash_cost", default=0.0)
    scale = _f(seg.get("scale", 1.0), f"{lbl}.scale")
    vol = {y: cap[y] * util[y] for y in years}
    out["revenue"] = {y: vol[y] * price[y] * scale for y in years}
    out["cogs"] = {y: vol[y] * cash_cost[y] * scale + fixed[y] for y in years}
    out["physical"].update({
        "capacity": cap, "utilization": util, "volume": vol, "price": price, "cash_cost": cash_cost,
        "spread": {y: price[y] - cash_cost[y] for y in years},
        "contribution": {y: vol[y] * (price[y] - cash_cost[y]) * scale for y in years},
    })
    if seg.get("mid_cycle_price") is not None:
        out["mid_cycle_price"] = _f(seg["mid_cycle_price"], f"{lbl}.mid_cycle_price")
    return out


def seg_E(seg: dict, years: list[int]) -> dict:
    """E 渗透 S 型：收入 = TAM × 渗透率 × 份额（TAM 为金额）或 × 价格 × scale（TAM 为数量）。"""
    out = _seg_common(seg, years)
    lbl = f"segments[{out['name']}]"
    tam = as_series(seg.get("tam"), years, f"{lbl}.tam")
    pen = as_series(seg.get("penetration"), years, f"{lbl}.penetration")
    share = as_series(seg.get("share"), years, f"{lbl}.share", default=1.0)
    scale = _f(seg.get("scale", 1.0), f"{lbl}.scale")
    units = {y: tam[y] * pen[y] * share[y] for y in years}
    if seg.get("price") is not None:
        price = as_series(seg["price"], years, f"{lbl}.price")
        out["revenue"] = {y: units[y] * price[y] * scale for y in years}
        out["physical"]["price"] = price
        out["physical"]["volume"] = units
    else:
        out["revenue"] = {y: units[y] * scale for y in years}
    out["physical"].update({"tam": tam, "penetration": pen, "share": share})
    if seg.get("unit_cost") is not None and seg.get("price") is not None:
        uc = as_series(seg["unit_cost"], years, f"{lbl}.unit_cost")
        out["cogs"] = {y: units[y] * uc[y] * scale for y in years}
    return out


def seg_F(seg: dict, years: list[int]) -> dict:
    """F 管线期权型：逐资产 收入 = 峰值销售 × 放量曲线[t − 上市年]；风险调整 = × PoS。
    同时输出 成功路径(unadjusted) 与 风险调整路径(risk_adjusted)，P&L 取 pnl_basis（默认 risk_adjusted）。"""
    out = _seg_common(seg, years)
    lbl = f"segments[{out['name']}]"
    assets = seg.get("assets") or []
    if not assets:
        raise InputError(f"{lbl}: F_pipeline 需给 assets 列表")
    basis = seg.get("pnl_basis", "risk_adjusted")
    total_success = {y: 0.0 for y in years}
    total_risk = {y: 0.0 for y in years}
    per_asset = {}
    for a in assets:
        nm = a.get("name", "资产")
        pos = _f(a.get("pos", 1.0), f"{lbl}.{nm}.pos")
        peak = _f(a.get("peak_sales"), f"{lbl}.{nm}.peak_sales")
        launch = int(a.get("launch_year"))
        ramp = [float(x) for x in (a.get("ramp") or [0.1, 0.3, 0.6, 0.85, 1.0])]
        decline = float(a.get("decline_rate", 0.0))
        loe = a.get("loe_year")
        s_success, s_risk = {}, {}
        for y in years:
            k = y - launch
            if k < 0:
                v = 0.0
            elif k < len(ramp):
                v = peak * ramp[k]
            else:
                v = peak
                if loe is not None and y >= int(loe):
                    v = peak * (1.0 - decline) ** (y - int(loe) + 1)
            s_success[y] = v
            s_risk[y] = v * pos
            total_success[y] += v
            total_risk[y] += v * pos
        per_asset[nm] = {"pos": pos, "peak_sales": peak, "launch_year": launch,
                         "success": s_success, "risk_adjusted": s_risk}
    out["revenue"] = total_risk if basis == "risk_adjusted" else total_success
    out["physical"]["revenue_success_path"] = total_success
    out["physical"]["revenue_risk_adjusted"] = total_risk
    out["assets"] = per_asset
    out["pnl_basis"] = basis
    out["peak_sales_total"] = sum(a["peak_sales"] for a in per_asset.values())
    return out


def seg_G(seg: dict, years: list[int]) -> dict:
    """G 订阅/平台型：users 模式 收入 = 平均用户 × ARPU × scale（用户可直接给或 期初 × 留存 + 新增）；
    gmv 模式 收入 = GMV × take_rate。"""
    out = _seg_common(seg, years)
    lbl = f"segments[{out['name']}]"
    mode = seg.get("mode", "users")
    scale = _f(seg.get("scale", 1.0), f"{lbl}.scale")
    if mode == "gmv":
        gmv = as_series(seg.get("gmv"), years, f"{lbl}.gmv")
        take = as_series(seg.get("take_rate"), years, f"{lbl}.take_rate")
        out["revenue"] = {y: gmv[y] * take[y] * scale for y in years}
        out["physical"].update({"gmv": gmv, "take_rate": take})
        return out
    arpu = as_series(seg.get("arpu"), years, f"{lbl}.arpu")
    if seg.get("users") is not None:
        users = as_series(seg["users"], years, f"{lbl}.users")
        users_open = {years[0]: _f(seg.get("users_base", users[years[0]]), f"{lbl}.users_base")}
    else:
        base = _f(seg.get("users_base"), f"{lbl}.users_base")
        adds = as_series(seg.get("gross_adds"), years, f"{lbl}.gross_adds", default=0.0)
        ret = as_series(seg.get("retention"), years, f"{lbl}.retention", default=1.0)
        users, users_open, prev = {}, {}, base
        for y in years:
            users_open[y] = prev
            prev = prev * ret[y] + adds[y]
            users[y] = prev
        out["physical"]["gross_adds"] = adds
        out["physical"]["retention"] = ret
    use_avg = bool(seg.get("use_average", True))
    rev = {}
    prev_u = users_open.get(years[0], users[years[0]])
    for y in years:
        u = (prev_u + users[y]) / 2.0 if use_avg else users[y]
        rev[y] = u * arpu[y] * scale
        prev_u = users[y]
    out["revenue"] = rev
    out["physical"].update({"users": users, "arpu": arpu})
    return out


def seg_H(seg: dict, years: list[int]) -> dict:
    """H 订单/项目型：收入 = 期初在手 × 转化率 + 当年新签 × 当年确认比例；期末在手 = 期初 + 新签 − 收入。"""
    out = _seg_common(seg, years)
    lbl = f"segments[{out['name']}]"
    backlog = _f(seg.get("backlog_base"), f"{lbl}.backlog_base")
    new = as_series(seg.get("new_orders"), years, f"{lbl}.new_orders")
    conv = as_series(seg.get("conversion_rate"), years, f"{lbl}.conversion_rate")
    inyear = as_series(seg.get("inyear_rate"), years, f"{lbl}.inyear_rate", default=0.0)
    rev, bl_end, bl_open = {}, {}, {}
    for y in years:
        bl_open[y] = backlog
        if backlog < 0 or new[y] < 0 or not (0 <= conv[y] <= 1 and 0 <= inyear[y] <= 1):
            raise InputError(f"{lbl} {y} 订单金额应非负，两类确认率必须在 0 到 1 之间")
        r = backlog * conv[y] + new[y] * inyear[y]
        backlog = backlog + new[y] - r
        rev[y] = r
        bl_end[y] = backlog
    out["revenue"] = rev
    out["physical"].update({
        "new_orders": new, "backlog_open": bl_open, "backlog_end": bl_end,
        "coverage": {y: _safe_div(bl_end[y], rev[y]) for y in years},
    })
    return out


BUILDERS = {
    "simple": seg_simple, "A_volume_price": seg_A, "B_capacity": seg_B, "C_cycle_spread": seg_C,
    "E_penetration": seg_E, "F_pipeline": seg_F, "G_subscription": seg_G, "H_backlog": seg_H,
}


def build_segment(seg: dict, years: list[int]) -> dict:
    model = seg.get("model", "simple")
    if model not in BUILDERS:
        raise InputError(f"分部 {seg.get('name')} 的 model={model!r} 不在原型库 {sorted(BUILDERS)}")
    out = BUILDERS[model](seg, years)
    if seg.get("gross_margin") is not None:
        out["gross_margin"] = as_series(seg["gross_margin"], years, f"segments[{out['name']}].gross_margin")
    return out


# ============================================================================
# 费用行 / 折旧 / 现金流辅助
# ============================================================================
def opex_line(spec: Any, years: list[int], revenue: dict[int, float], label: str) -> tuple[dict[int, float], str]:
    """费用行三种模式：ratio（占收入比）/ absolute（绝对额）/ headcount（人头 × 人均成本）。
    spec 为 None → 全 0；spec 为标量或纯数组 → 视作 ratio。返回 (金额序列, 模式)。"""
    if spec is None:
        return {y: 0.0 for y in years}, "none"
    if isinstance(spec, (int, float, list)):
        r = as_series(spec, years, label)
        return {y: revenue[y] * r[y] for y in years}, "ratio"
    if not isinstance(spec, dict):
        raise InputError(f"{label} 类型不支持")
    mode = spec.get("mode", "ratio")
    if mode == "ratio":
        r = as_series(spec.get("values"), years, f"{label}.values")
        return {y: revenue[y] * r[y] for y in years}, "ratio"
    if mode == "absolute":
        v = as_series(spec.get("values"), years, f"{label}.values")
        return dict(v), "absolute"
    if mode == "headcount":
        hc = as_series(spec.get("headcount"), years, f"{label}.headcount")
        cph = as_series(spec.get("cost_per_head"), years, f"{label}.cost_per_head")
        return {y: hc[y] * cph[y] for y in years}, "headcount"
    raise InputError(f"{label}.mode={mode!r} 不支持（ratio/absolute/headcount）")


def da_schedule(da_spec: dict, capex: dict[int, float], revenue: dict[int, float], years: list[int]) -> dict[int, float]:
    """折旧摊销：capex_schedule（基期 D&A 常数 + 各年新增 capex/寿命 自次年起提）/ ratio（占收入比）/ absolute。"""
    da_spec = da_spec or {"mode": "ratio", "values": 0.0}
    mode = da_spec.get("mode", "ratio")
    if mode == "ratio":
        r = as_series(da_spec.get("values", 0.0), years, "costs.da.values")
        return {y: revenue[y] * r[y] for y in years}
    if mode == "absolute":
        return as_series(da_spec.get("values"), years, "costs.da.values")
    if mode == "capex_schedule":
        base_da = _f(da_spec.get("base_da", 0.0), "costs.da.base_da")
        life = _f(da_spec.get("useful_life", 10), "costs.da.useful_life")
        out = {}
        for i, y in enumerate(years):
            new_da = sum(capex[yy] for yy in years[:i]) / life if life > 0 else 0.0
            out[y] = base_da + new_da
        return out
    raise InputError(f"costs.da.mode={mode!r} 不支持")


# ============================================================================
# 单叙事：三表
# ============================================================================
def build_narrative(narr: dict, meta: dict) -> dict:
    """对单个叙事跑：分部收入 → 成本/费用 → P&L → 简化 BS/CF，返回结构化结果。"""
    key = narr.get("key", "unknown")
    hz = meta["horizon"]
    years_ex = [int(y) for y in hz["explicit"]]
    years_ext = [int(y) for y in (hz.get("extended") or [])]
    years = years_ex + years_ext
    n = len(years)
    unit = meta.get("unit", "亿元")
    base = meta["base"]
    base_rev = _f(base.get("revenue"), "meta.base.revenue")

    # ---------- 1. 分部收入（显式期）----------
    segs_in = (narr.get("revenue") or {}).get("segments") or []
    if not segs_in:
        raise InputError(f"[{key}] revenue.segments 为空：至少给一个分部（可用 model: simple 直接给收入）")
    segments = [build_segment(s, years_ex) for s in segs_in]
    rev_ex = _sum_series([s["revenue"] for s in segments], years_ex)

    # ---------- 2. 延伸期：总收入按增速外推，利润率收敛 ----------
    ext = narr.get("extended") or {}
    revenue = dict(rev_ex)
    if years_ext:
        g_ext = as_series(ext.get("revenue_growth"), years_ext, f"[{key}] extended.revenue_growth")
        prev = rev_ex[years_ex[-1]]
        for y in years_ext:
            prev = prev * (1.0 + g_ext[y])
            revenue[y] = prev

    # ---------- 3. 成本 ----------
    costs = narr.get("costs") or {}
    cogs_spec = costs.get("cogs") or {}
    cogs_mode = cogs_spec.get("mode")
    if cogs_mode is None:
        # 未声明则按分部推断：全部分部自带成本 → from_segments；部分 → hybrid；否则 gross_margin
        with_cogs = [s for s in segments if s["cogs"] is not None]
        cogs_mode = "from_segments" if (with_cogs and len(with_cogs) == len(segments)) else ("hybrid" if with_cogs else "gross_margin")
    # 3a. COGS 显式期
    cogs = {}
    seg_gm_default = cogs_spec.get("gross_margin")
    for y in years_ex:
        total = 0.0
        for s in segments:
            if s["cogs"] is not None and cogs_mode in ("from_segments", "hybrid"):
                total += s["cogs"][y]
            elif s["gross_margin"] is not None:
                total += s["revenue"][y] * (1.0 - s["gross_margin"][y])
            else:
                if seg_gm_default is None:
                    raise InputError(f"[{key}] 分部 {s['name']} 无成本也无毛利率，且 costs.cogs.gross_margin 未给")
                gm = as_series(seg_gm_default, years_ex, f"[{key}] costs.cogs.gross_margin")[y]
                total += s["revenue"][y] * (1.0 - gm)
        cogs[y] = total
    fixed_cash = as_series(cogs_spec.get("fixed_cash_cost"), years, f"[{key}] costs.cogs.fixed_cash_cost", default=0.0)
    for y in years_ex:
        cogs[y] += fixed_cash[y]
    # 3b. capex（BS/CF 与 D&A 都要）
    cw = narr.get("capex_and_wc") or {}
    capex_spec = cw.get("capex")
    if capex_spec is None:
        capex = {y: 0.0 for y in years}
    elif isinstance(capex_spec, dict) and capex_spec.get("mode") == "ratio":
        r = as_series(capex_spec.get("values"), years, f"[{key}] capex.values")
        capex = {y: revenue[y] * r[y] for y in years}
    elif isinstance(capex_spec, dict) and "mode" in capex_spec:
        capex = as_series(capex_spec.get("values"), years, f"[{key}] capex.values")
    else:
        capex = as_series(capex_spec, years, f"[{key}] capex")
    da = da_schedule(costs.get("da"), capex, revenue, years)
    da_in_cogs = _f(costs.get("da_in_cogs", 1.0 if cogs_mode == "from_segments" else 0.0), "costs.da_in_cogs")
    if cogs_mode in ("from_segments", "hybrid"):
        for y in years_ex:
            cogs[y] += da[y] * da_in_cogs
    # 3c. 延伸期 COGS：毛利率沿用末年或 extended.gross_margin
    gm_last = 1.0 - _safe_div(cogs[years_ex[-1]], rev_ex[years_ex[-1]]) if rev_ex[years_ex[-1]] else 0.0
    if years_ext:
        gm_ext = as_series(ext.get("gross_margin"), years_ext, f"[{key}] extended.gross_margin", default=gm_last)
        for y in years_ext:
            cogs[y] = revenue[y] * (1.0 - gm_ext[y])
    gross_profit = {y: revenue[y] - cogs[y] for y in years}

    # 3d. 费用行（显式期按各自模式；延伸期按末年比率，或按 extended.operating_margin 反解总费用）
    opex_names = ("rd", "selling", "admin", "tax_surcharge", "other_opex")
    opex_lines: dict[str, dict[int, float]] = {}
    opex_modes: dict[str, str] = {}
    for nm in opex_names:
        vals, mode = opex_line(costs.get(nm), years_ex, revenue, f"[{key}] costs.{nm}")
        opex_lines[nm] = dict(vals)
        opex_modes[nm] = mode
    # 其他收益 / 非经常性：裸标量、{年:值}、列表 = 绝对额；{mode: ratio|absolute, values} 显式声明
    def _money_line(spec: Any, label: str) -> dict[int, float]:
        if isinstance(spec, dict) and "mode" in spec:
            vals, _ = opex_line(spec, years, revenue, label)
            return vals
        return as_series(spec, years, label, default=0.0)
    other_income = _money_line(costs.get("other_income"), f"[{key}] costs.other_income")
    non_recurring = _money_line(costs.get("non_recurring"), f"[{key}] costs.non_recurring")
    if years_ext:
        y_last = years_ex[-1]
        ratios_last = {nm: _safe_div(opex_lines[nm][y_last], revenue[y_last]) or 0.0 for nm in opex_names}
        opm_target = ext.get("operating_margin")
        opm_ext = as_series(opm_target, years_ext, f"[{key}] extended.operating_margin") if opm_target is not None else None
        for y in years_ext:
            if opm_ext is not None:
                # 反解总费用使 (毛利 − 总费用)/收入 = 目标营业利润率，按末年结构分摊
                opex_total_target = gross_profit[y] - revenue[y] * opm_ext[y]
                w = sum(ratios_last.values())
                for nm in opex_names:
                    opex_lines[nm][y] = opex_total_target * (ratios_last[nm] / w if w > 0 else 0.0)
            else:
                for nm in opex_names:
                    if opex_modes[nm] in ("absolute", "headcount"):
                        # 绝对额费用延伸期按 extended.absolute_opex_growth（默认 = 收入增速的一半）增长
                        g_abs = ext.get("absolute_opex_growth")
                        g = as_series(g_abs, years_ext, f"[{key}] extended.absolute_opex_growth")[y] if g_abs is not None \
                            else (as_series(ext.get("revenue_growth"), years_ext, "g")[y] / 2.0)
                        prev_y = years[years.index(y) - 1]
                        opex_lines[nm][y] = opex_lines[nm][prev_y] * (1.0 + g)
                    else:
                        opex_lines[nm][y] = revenue[y] * ratios_last[nm]
    opex_total = _sum_series([opex_lines[nm] for nm in opex_names], years)
    # D&A：现金成本口径（from_segments/hybrid）下 D&A 不在分部成本里，按 da_in_cogs 分摊进 COGS，其余作独立费用行；
    # 毛利率口径（gross_margin）下 D&A 已含在毛利率与费用率内，只作 memo（EBITDA 用），不再单列
    da_in_opex = {y: da[y] * (1.0 - da_in_cogs) if cogs_mode in ("from_segments", "hybrid") else 0.0 for y in years}
    operating_profit = {y: gross_profit[y] - opex_total[y] - da_in_opex[y] for y in years}
    ebitda = {y: operating_profit[y] + da[y] for y in years}

    # ---------- 4. 税率 / 少数股东 / 股本 ----------
    tax_rate = as_series(costs.get("effective_tax"), years, f"[{key}] costs.effective_tax", default=_f(base.get("effective_tax", 0.25), "base.effective_tax"))
    minority_ratio = as_series(costs.get("minority_ratio"), years, f"[{key}] costs.minority_ratio", default=_f(meta.get("minority_ratio", 0.0), "meta.minority_ratio"))
    shares_meta = meta.get("shares") or {}
    shares_base = _f(shares_meta.get("base"), "meta.shares.base")
    shares = as_series(narr.get("shares_path", shares_meta.get("path")), years, "shares.path", default=shares_base)

    # ---------- 5. BS 基期 & 参数 ----------
    bsb = meta.get("balance_sheet_base") or {}
    cash = _f(bsb.get("cash", 0.0), "bs.cash")
    debt = _f(bsb.get("debt", 0.0), "bs.debt")
    ar = _f(bsb.get("receivables", 0.0), "bs.receivables")
    inv = _f(bsb.get("inventory", 0.0), "bs.inventory")
    ap = _f(bsb.get("payables", 0.0), "bs.payables")
    ppe = _f(bsb.get("ppe", 0.0), "bs.ppe")
    other_assets = _f(bsb.get("other_assets", 0.0), "bs.other_assets")
    other_liab = _f(bsb.get("other_liab", 0.0), "bs.other_liab")
    eq_parent = _f(bsb.get("equity_parent", 0.0), "bs.equity_parent")
    eq_min = _f(bsb.get("minority_equity", 0.0), "bs.minority_equity")
    base_cogs = _f(base.get("cogs", base_rev * (1.0 - _f(base.get("gross_margin", 0.0), "base.gross_margin"))), "base.cogs")
    ar_days = as_series(cw.get("receivable_days"), years, "receivable_days", default=(ar / base_rev * 365.0 if base_rev else 0.0))
    inv_days = as_series(cw.get("inventory_days"), years, "inventory_days", default=(inv / base_cogs * 365.0 if base_cogs else 0.0))
    ap_days = as_series(cw.get("payable_days"), years, "payable_days", default=(ap / base_cogs * 365.0 if base_cogs else 0.0))
    payout = as_series(cw.get("dividend_payout"), years, "dividend_payout", default=0.0)
    dps_spec = cw.get("dps")
    dps_given = as_series(dps_spec, years, "dps") if dps_spec is not None else None
    buyback = as_series(cw.get("buyback"), years, "buyback", default=0.0)
    equity_raise = as_series(cw.get("equity_raise"), years, "equity_raise", default=0.0)
    debt_spec = cw.get("debt")
    debt_path = as_series(debt_spec, years, "debt", default=debt) if debt_spec is not None else {y: debt for y in years}
    fin = costs.get("finance") or {}
    cash_yield = as_series(fin.get("cash_yield"), years, "finance.cash_yield", default=0.0)
    debt_rate = as_series(fin.get("debt_rate"), years, "finance.debt_rate", default=0.0)
    fin_abs = as_series(fin.get("values"), years, "finance.values") if fin.get("mode") == "absolute" else None
    other_assets_growth = as_series(cw.get("other_assets_growth"), years, "other_assets_growth", default=0.0)

    # ---------- 6. 逐年 P&L + BS/CF ----------
    P: dict[str, dict[int, Any]] = {k: {} for k in (
        "revenue", "revenue_yoy", "cogs", "gross_profit", "gross_margin", "rd", "selling", "admin",
        "tax_surcharge", "other_opex", "opex_total", "da", "da_in_opex", "ebitda", "ebitda_margin",
        "operating_profit", "operating_margin", "other_income", "non_recurring", "finance_net", "pretax",
        "tax", "tax_rate", "net_profit", "minority", "net_parent", "net_parent_yoy", "net_margin",
        "net_parent_recurring", "shares", "eps", "eps_recurring", "incremental_margin")}
    B: dict[str, dict[int, Any]] = {k: {} for k in (
        "cash", "receivables", "inventory", "payables", "ppe", "other_assets", "total_assets", "debt",
        "other_liab", "equity_parent", "minority_equity", "total_liab_equity", "balance_check", "cfo",
        "capex", "fcf", "fcfe", "dividends", "dps", "bvps", "net_debt", "wc_change", "roic", "roe",
        "invested_capital", "cash_to_revenue")}
    prev_rev, prev_np = base_rev, base.get("net_parent")
    prev_np = _f(prev_np, "base.net_parent") if prev_np is not None else None
    prev_op = base.get("operating_profit")
    prev_op = _f(prev_op, "base.operating_profit") if prev_op is not None else None
    for y in years:
        rev = revenue[y]
        gp = gross_profit[y]
        op = operating_profit[y]
        # 财务费用净额（期初余额，避免循环引用）：+ 为净收益
        if fin_abs is not None:
            fin_net = fin_abs[y]
        else:
            fin_net = cash * cash_yield[y] - debt * debt_rate[y]
        pretax = op + other_income[y] + non_recurring[y] + fin_net
        tax = pretax * tax_rate[y] if pretax > 0 else 0.0
        npf = pretax - tax
        minority = npf * minority_ratio[y]
        nparent = npf - minority
        nrec_after_tax = non_recurring[y] * (1.0 - tax_rate[y]) * (1.0 - minority_ratio[y])
        nparent_rec = nparent - nrec_after_tax
        sh = shares[y]
        # ---- BS/CF ----
        ar_new = rev * ar_days[y] / 365.0
        inv_new = cogs[y] * inv_days[y] / 365.0
        ap_new = cogs[y] * ap_days[y] / 365.0
        wc_change = (ar_new - ar) + (inv_new - inv) - (ap_new - ap)
        cfo = npf + da[y] - wc_change
        div = dps_given[y] * sh if dps_given is not None else max(nparent, 0.0) * payout[y]
        d_debt = debt_path[y] - debt
        cash_new = cash + cfo - capex[y] - div - buyback[y] + d_debt + equity_raise[y]
        ppe_new = ppe + capex[y] - da[y]
        oa_new = other_assets * (1.0 + other_assets_growth[y])
        eq_parent_new = eq_parent + nparent - div - buyback[y] + equity_raise[y]
        eq_min_new = eq_min + minority
        # 其他资产变动以其他负债/权益吸收：为保持平衡，把 Δ其他资产 计入 other_liab（简化，默认 growth=0 无影响）
        other_liab_new = other_liab + (oa_new - other_assets)
        total_assets = cash_new + ar_new + inv_new + ppe_new + oa_new
        total_le = ap_new + debt_path[y] + other_liab_new + eq_parent_new + eq_min_new
        fcf = cfo - capex[y]
        fcfe = fcf + d_debt
        ic_open = debt + eq_parent + eq_min - cash
        nopat = op * (1.0 - tax_rate[y])
        roic = _safe_div(nopat, ic_open) if ic_open and ic_open > 0 else None
        roe = _safe_div(nparent, eq_parent) if eq_parent > 0 else None
        # ---- 记录 ----
        P["revenue"][y] = rev
        P["revenue_yoy"][y] = _safe_div(rev, prev_rev) - 1.0 if prev_rev else None
        P["cogs"][y] = cogs[y]
        P["gross_profit"][y] = gp
        P["gross_margin"][y] = _safe_div(gp, rev)
        for nm in opex_names:
            P[nm][y] = opex_lines[nm][y]
        P["opex_total"][y] = opex_total[y]
        P["da"][y] = da[y]
        P["da_in_opex"][y] = da_in_opex[y]
        P["ebitda"][y] = ebitda[y]
        P["ebitda_margin"][y] = _safe_div(ebitda[y], rev)
        P["operating_profit"][y] = op
        P["operating_margin"][y] = _safe_div(op, rev)
        P["other_income"][y] = other_income[y]
        P["non_recurring"][y] = non_recurring[y]
        P["finance_net"][y] = fin_net
        P["pretax"][y] = pretax
        P["tax"][y] = tax
        P["tax_rate"][y] = tax_rate[y]
        P["net_profit"][y] = npf
        P["minority"][y] = minority
        P["net_parent"][y] = nparent
        P["net_parent_yoy"][y] = (_safe_div(nparent, prev_np) - 1.0) if (prev_np and prev_np > 0 and nparent is not None) else None
        P["net_margin"][y] = _safe_div(nparent, rev)
        P["net_parent_recurring"][y] = nparent_rec
        P["shares"][y] = sh
        P["eps"][y] = _safe_div(nparent, sh)
        P["eps_recurring"][y] = _safe_div(nparent_rec, sh)
        # 增量营业利润率 ΔOP/ΔRev：收入变动 <1% 时分母失真，不报
        P["incremental_margin"][y] = _safe_div(op - prev_op, rev - prev_rev) if (prev_op is not None and prev_rev and abs(rev - prev_rev) / prev_rev >= 0.01) else None
        B["cash"][y] = cash_new
        B["receivables"][y] = ar_new
        B["inventory"][y] = inv_new
        B["payables"][y] = ap_new
        B["ppe"][y] = ppe_new
        B["other_assets"][y] = oa_new
        B["total_assets"][y] = total_assets
        B["debt"][y] = debt_path[y]
        B["other_liab"][y] = other_liab_new
        B["equity_parent"][y] = eq_parent_new
        B["minority_equity"][y] = eq_min_new
        B["total_liab_equity"][y] = total_le
        B["balance_check"][y] = total_assets - total_le
        B["cfo"][y] = cfo
        B["capex"][y] = capex[y]
        B["fcf"][y] = fcf
        B["fcfe"][y] = fcfe
        B["dividends"][y] = div
        B["dps"][y] = _safe_div(div, sh)
        B["bvps"][y] = _safe_div(eq_parent_new, sh)
        B["net_debt"][y] = debt_path[y] - cash_new
        B["wc_change"][y] = wc_change
        B["roic"][y] = roic
        B["roe"][y] = roe
        B["invested_capital"][y] = ic_open
        B["cash_to_revenue"][y] = _safe_div(cash_new, rev)
        # roll
        prev_rev, prev_np, prev_op = rev, nparent, op
        cash, debt, ar, inv, ap, ppe = cash_new, debt_path[y], ar_new, inv_new, ap_new, ppe_new
        other_assets, other_liab, eq_parent, eq_min = oa_new, other_liab_new, eq_parent_new, eq_min_new

    return {
        "key": key,
        "label": narr.get("label", key),
        "probability": float(narr.get("probability", 0.0)),
        "coordinate": narr.get("coordinate", {}),
        "archetype": narr.get("archetype") or {"primary": "simple", "overlays": []},
        "years": years,
        "years_explicit": years_ex,
        "years_extended": years_ext,
        "segments": segments,
        "cogs_mode": cogs_mode,
        "opex_modes": opex_modes,
        "pnl": P,
        "bs_cf": B,
        "unit": unit,
    }


# ============================================================================
# 置信带：枢纽驱动 低/中/高 → 整链重算
# ============================================================================
def _apply_driver_override(narr: dict, seg_name: Optional[str], driver: str, values: Any) -> None:
    """就地把叙事里 某分部.driver（或叙事级 costs.<driver>）替换为 values。"""
    if seg_name:
        for s in (narr.get("revenue") or {}).get("segments") or []:
            if s.get("name") == seg_name:
                s[driver] = values
                return
        raise InputError(f"bands: 找不到分部 {seg_name!r}")
    # 叙事级：costs.cogs.gross_margin / costs.rd 等
    costs = narr.setdefault("costs", {})
    if driver == "gross_margin":
        costs.setdefault("cogs", {})["gross_margin"] = values
    elif driver in ("rd", "selling", "admin", "tax_surcharge", "other_opex"):
        spec = costs.get(driver)
        if isinstance(spec, dict):
            spec["values"] = values
        else:
            costs[driver] = values
    elif driver == "effective_tax":
        costs["effective_tax"] = values
    else:
        raise InputError(f"bands: 叙事级驱动 {driver!r} 不支持（gross_margin/rd/selling/admin/tax_surcharge/other_opex/effective_tax）")


def compute_bands(narr: dict, meta: dict, mid: dict) -> Optional[dict]:
    """bands.pivotal: [{segment, driver, low:{y}, high:{y}}]；低/高各驱动同向联动整链重算。
    延伸期：默认沿用末显式年的相对宽度（extended: carry_ratio）。"""
    bands = narr.get("bands") or {}
    piv = bands.get("pivotal") or []
    if not piv:
        return None
    years = mid["years"]
    years_ex = mid["years_explicit"]
    years_ext = mid["years_extended"]
    out_side = {}
    for side in ("low", "high"):
        n2 = copy.deepcopy(narr)
        for p in piv:
            vals = p.get(side)
            if vals is None:
                raise InputError(f"bands.pivotal[{p.get('driver')}] 缺 {side}")
            _apply_driver_override(n2, p.get("segment"), p["driver"], vals)
        res = build_narrative(n2, meta)
        out_side[side] = res
    band = {"drivers": [{"segment": p.get("segment"), "driver": p["driver"]} for p in piv],
            "extended_method": bands.get("extended", "carry_ratio")}
    for metric, src in (("revenue", "pnl"), ("net_parent", "pnl"), ("eps", "pnl"), ("operating_profit", "pnl")):
        m_mid = mid[src][metric]
        lo = {y: out_side["low"][src][metric][y] for y in years}
        hi = {y: out_side["high"][src][metric][y] for y in years}
        # 延伸期按末显式年的相对宽度外推（若两侧在延伸期已由 extended.revenue_growth 各自外推，则保持）
        if years_ext and band["extended_method"] == "carry_ratio":
            yl = years_ex[-1]
            r_lo = _safe_div(lo[yl], m_mid[yl])
            r_hi = _safe_div(hi[yl], m_mid[yl])
            for y in years_ext:
                if r_lo is not None and m_mid[y] is not None:
                    lo[y] = m_mid[y] * r_lo
                if r_hi is not None and m_mid[y] is not None:
                    hi[y] = m_mid[y] * r_hi
        # 低/高排序保护（某些驱动方向反着来）
        low_s, high_s = {}, {}
        for y in years:
            a, b = lo[y], hi[y]
            if a is None or b is None:
                low_s[y], high_s[y] = a, b
            else:
                low_s[y], high_s[y] = min(a, b), max(a, b)
        band[metric] = {"low": low_s, "mid": dict(m_mid), "high": high_s}
    return band


# ============================================================================
# 一致预期差异归因 / T+0 桥 / 终局 / 估值指标 / 检验
# ============================================================================
def _matched_stat(key: str) -> str:
    """叙事 ↔ 卖方统计量映射：悲观对卖方最低、乐观对卖方最高、其余对均值。"""
    if key in ("bear_plausible", "bear_extreme"):
        return "low"
    if key in ("bull_plausible", "bull_extreme"):
        return "high"
    return "mean"


def consensus_diff(res: dict, meta: dict) -> dict:
    """逐年 我们 vs 一致预期：
    - 对均值的差异 + 两因子分解（收入效应 / 净利率效应）
    - 对'匹配统计量'的差异（主流↔均值、乐观↔卖方最高、悲观↔卖方最低）
    - 触发标记：|对匹配统计量偏离| > 15%，或落在卖方高低区间之外（主流），或乐观低于均值 / 悲观高于均值（方向反常）
    """
    cons = (meta.get("consensus") or {}).get("years") or {}
    out = {}
    P = res["pnl"]
    key = res.get("key", "mainstream")
    stat = _matched_stat(key)
    for y_raw, c in cons.items():
        y = int(y_raw)
        if y not in P["revenue"]:
            continue
        rev_c = (c.get("revenue") or {}).get("mean")
        np_c = (c.get("net_parent") or {}).get("mean")
        np_hi = (c.get("net_parent") or {}).get("high")
        np_lo = (c.get("net_parent") or {}).get("low")
        eps_c = (c.get("eps") or {}).get("mean")
        our_rev, our_np, our_eps = P["revenue"][y], P["net_parent"][y], P["eps"][y]
        row: dict[str, Any] = {"n": (c.get("net_parent") or {}).get("n"), "matched_stat": stat}
        if rev_c:
            row["revenue"] = {"ours": our_rev, "consensus": rev_c, "diff_pct": our_rev / rev_c - 1.0}
        if np_c:
            diff_pct = our_np / np_c - 1.0 if np_c else None
            pos = None
            if np_hi is not None and np_lo is not None:
                pos = "高于卖方最高" if our_np > np_hi else ("低于卖方最低" if our_np < np_lo else "落在卖方区间内")
            matched_val = {"mean": np_c, "high": np_hi, "low": np_lo}.get(stat) or np_c
            matched_diff_pct = our_np / matched_val - 1.0 if matched_val else None
            flag = matched_diff_pct is not None and abs(matched_diff_pct) > CONSENSUS_FLAG_PCT
            if stat == "mean" and pos in ("高于卖方最高", "低于卖方最低"):
                flag = True
            direction_note = None
            if stat == "high" and our_np < np_c:
                flag, direction_note = True, "乐观叙事归母低于卖方均值（方向反常）"
            if stat == "low" and our_np > np_c:
                flag, direction_note = True, "悲观叙事归母高于卖方均值（方向反常）"
            row["net_parent"] = {"ours": our_np, "consensus": np_c, "high": np_hi, "low": np_lo,
                                 "diff": our_np - np_c, "diff_pct": diff_pct, "position": pos,
                                 "matched_stat": stat, "matched_value": matched_val, "matched_diff_pct": matched_diff_pct,
                                 "direction_note": direction_note,
                                 "flag_explain_required": bool(flag)}
            if rev_c:
                m_c = np_c / rev_c
                m_o = our_np / our_rev if our_rev else 0.0
                row["decomposition"] = {
                    "revenue_effect": (our_rev - rev_c) * m_c,      # 收入差异 × 卖方净利率
                    "margin_effect": our_rev * (m_o - m_c),         # 我们收入 × 净利率差异
                    "our_net_margin": m_o, "consensus_net_margin": m_c,
                }
        if eps_c:
            row["eps"] = {"ours": our_eps, "consensus": eps_c, "diff_pct": (our_eps / eps_c - 1.0) if eps_c else None}
        out[y] = row
    return out


def t0_bridge(meta: dict, res: dict) -> Optional[dict]:
    """T+0 季度桥：YTD 实际 + 季节性 → 全年隐含；对比叙事 T+0 值给'锁定比例/剩余期隐含增速'。"""
    base = meta.get("base") or {}
    ytd = base.get("ytd")
    if not ytd:
        return None
    seas = (meta.get("seasonality") or {}).get("revenue")
    q = int(ytd.get("quarters_reported", 0))
    t0 = res["years"][0]
    out: dict[str, Any] = {"year": t0, "quarters_reported": q}
    rev_ytd = ytd.get("revenue")
    np_ytd = ytd.get("net_parent")
    rev_t0 = res["pnl"]["revenue"][t0]
    np_t0 = res["pnl"]["net_parent"][t0]
    if rev_ytd is not None:
        out["revenue_ytd"] = rev_ytd
        out["revenue_t0_model"] = rev_t0
        out["locked_share_revenue"] = _safe_div(rev_ytd, rev_t0)
        if seas and q > 0 and sum(seas[:q]) > 0:
            implied = rev_ytd / sum(seas[:q])
            out["revenue_seasonality_implied_fy"] = implied
            out["model_vs_seasonality_pct"] = rev_t0 / implied - 1.0 if implied else None
        ly = base.get("last_year_same_period_revenue")
        ly_full = base.get("revenue")
        if ly and ly_full and ly_full > ly:
            out["remaining_period_implied_yoy"] = (rev_t0 - rev_ytd) / (ly_full - ly) - 1.0
        if rev_t0 < rev_ytd:
            out["error"] = "叙事 T+0 收入低于 YTD 实际（不可能）"
    if np_ytd is not None:
        out["net_parent_ytd"] = np_ytd
        out["net_parent_t0_model"] = np_t0
        out["locked_share_net_parent"] = _safe_div(np_ytd, np_t0)
    return out


def terminal_block(narr: dict, meta: dict, res: dict) -> Optional[dict]:
    """终局状态：稳态收入/利润率/ROIC/再投资率 → NOPAT、FCFF、到达路径 CAGR、一致性检查。"""
    ts = narr.get("terminal_state")
    if not ts:
        return None
    years = res["years"]
    y_last = years[-1]
    rev_last = res["pnl"]["revenue"][y_last]
    reached = int(ts.get("reached_year", y_last))
    if ts.get("revenue") is not None:
        rev_t = _f(ts["revenue"], "terminal_state.revenue")
    elif ts.get("tam") is not None and ts.get("share") is not None:
        rev_t = _f(ts["tam"], "terminal_state.tam") * _f(ts["share"], "terminal_state.share")
    else:
        rev_t = rev_last
    opm = _f(ts.get("operating_margin", res["pnl"]["operating_margin"][y_last] or 0.0), "terminal_state.operating_margin")
    tax = _f(ts.get("effective_tax", res["pnl"]["tax_rate"][y_last]), "terminal_state.effective_tax")
    g_after = _f(ts.get("growth_after", 0.03), "terminal_state.growth_after")
    roic = ts.get("roic")
    roic = _f(roic, "terminal_state.roic") if roic is not None else None
    reinv = ts.get("reinvestment_rate")
    if reinv is None and roic:
        reinv = g_after / roic if roic > 0 else None
    nopat = rev_t * opm * (1.0 - tax)
    fcff = nopat * (1.0 - reinv) if reinv is not None else None
    n_years = reached - y_last
    cagr = (rev_t / rev_last) ** (1.0 / n_years) - 1.0 if (n_years > 0 and rev_last > 0 and rev_t > 0) else None
    currency = meta.get("currency", "CNY")
    g_cap = float(meta.get("perpetual_g_cap", DEFAULT_G_CAP.get(currency, 0.04)))
    return {
        "reached_year": reached, "revenue": rev_t, "operating_margin": opm, "effective_tax": tax,
        "roic": roic, "reinvestment_rate": reinv, "growth_after": g_after, "nopat": nopat, "fcff_steady": fcff,
        "cagr_from_last_extended": cagr, "years_from_last_extended": n_years,
        "g_after_within_cap": g_after <= g_cap, "g_cap": g_cap,
        "description": ts.get("description"), "share_cap": ts.get("share_cap"), "share": ts.get("share"),
    }


def valuation_metrics(narr: dict, meta: dict, res: dict) -> dict:
    """按原型给'对的利润'：EPS/归母/EBITDA/FCF/BVPS/DPS 逐年 + 盈亏平衡年 / 中枢 EPS / 峰值销售 / 终局收入。"""
    P, B = res["pnl"], res["bs_cf"]
    hz = meta["horizon"]
    out: dict[str, Any] = {
        "eps": dict(P["eps"]), "eps_recurring": dict(P["eps_recurring"]), "net_parent": dict(P["net_parent"]),
        "net_parent_recurring": dict(P["net_parent_recurring"]), "ebitda": dict(P["ebitda"]),
        "fcf": dict(B["fcf"]), "fcfe": dict(B["fcfe"]), "bvps": dict(B["bvps"]), "dps": dict(B["dps"]),
        "net_debt": dict(B["net_debt"]), "shares": dict(P["shares"]),
        "anchor_year": hz.get("anchor_year"), "debate_year": hz.get("debate_year"),
    }
    # 盈亏平衡年（营业利润转正 / 归母转正）
    be_op = next((y for y in res["years"] if (P["operating_profit"][y] or 0) > 0), None)
    be_np = next((y for y in res["years"] if (P["net_parent"][y] or 0) > 0), None)
    base_np = (meta.get("base") or {}).get("net_parent")
    out["breakeven_year_operating"] = be_op if (base_np is None or base_np <= 0) else "已盈利"
    out["breakeven_year_net_parent"] = be_np if (base_np is None or base_np <= 0) else "已盈利"
    # C 型：中枢价格 → 中枢 EPS（整链重算）
    mids = []
    for s in res["segments"]:
        if s["model"] == "C_cycle_spread" and s.get("mid_cycle_price") is not None:
            mids.append((s["name"], s["mid_cycle_price"]))
    if mids:
        n2 = copy.deepcopy(narr)
        for nm, mp in mids:
            _apply_driver_override(n2, nm, "price", mp)
        r2 = build_narrative(n2, meta)
        out["mid_cycle_eps"] = dict(r2["pnl"]["eps"])
        out["mid_cycle_net_parent"] = dict(r2["pnl"]["net_parent"])
        out["mid_cycle_note"] = "按各周期分部 mid_cycle_price 覆盖价格后整链重算（其余假设不变）"
    # F 型：峰值销售 / 成功路径
    for s in res["segments"]:
        if s["model"] == "F_pipeline":
            out.setdefault("pipeline", {})[s["name"]] = {
                "peak_sales_total": s.get("peak_sales_total"),
                "revenue_success_path": s["physical"]["revenue_success_path"],
                "revenue_risk_adjusted": s["physical"]["revenue_risk_adjusted"],
                "pnl_basis": s.get("pnl_basis"),
            }
    return out


def run_checks(narr: dict, meta: dict, res: dict, cdiff: dict, term: Optional[dict], bridge: Optional[dict]) -> dict:
    """合理性检验：pass / warn / fail + 说明。"""
    P, B = res["pnl"], res["bs_cf"]
    years, years_ex, years_ext = res["years"], res["years_explicit"], res["years_extended"]
    hist = meta.get("history") or {}
    checks: dict[str, dict[str, str]] = {}

    def put(name: str, status: str, detail: str) -> None:
        checks[name] = {"status": status, "detail": detail}

    # 1 增速收敛：延伸期（粗略年）不得高于显式期平均增速（不许远期再加速）；终局 g ≤ cap
    g_ex = [P["revenue_yoy"][y] for y in years_ex if P["revenue_yoy"][y] is not None]
    if years_ext and g_ex:
        g_avg = sum(g_ex) / len(g_ex)
        g_ext = [P["revenue_yoy"][y] for y in years_ext if P["revenue_yoy"][y] is not None]
        bad = [g for g in g_ext if g > g_avg + 1e-9 and g > 0.03]   # 再加速且高于 3% 才提示（低基数微增不算）
        put("growth_convergence", "warn" if bad else "pass",
            f"显式期平均增速 {g_avg:.1%} → 延伸期 {', '.join(f'{g:.1%}' for g in g_ext)}" + ("（延伸期再加速，需说明）" if bad else ""))
    if term:
        put("terminal_growth_cap", "pass" if term["g_after_within_cap"] else "fail",
        f"终局后增速 {term['growth_after']:.1%} vs 上限 {term['g_cap']:.1%}")
        wacc = meta.get("wacc_hint")
        if term.get("roic") is not None and wacc is not None:
            if term["growth_after"] > 0 and term["roic"] <= float(wacc):
                put("terminal_roic_vs_wacc", "fail", f"终局 ROIC {term['roic']:.1%} ≤ WACC {float(wacc):.1%} 却假设正增长")
            else:
                put("terminal_roic_vs_wacc", "pass", f"终局 ROIC {term['roic']:.1%} vs WACC {float(wacc):.1%}")
        if term.get("share_cap") is not None and term.get("share") is not None:
            ok = float(term["share"]) <= float(term["share_cap"])
            put("terminal_share_cap", "pass" if ok else "fail", f"终局份额 {float(term['share']):.1%} vs 上限 {float(term['share_cap']):.1%}")
    # 2 利润率 vs 历史带
    for m, lbl in (("gross_margin", "毛利率"), ("operating_margin", "营业利润率")):
        h = hist.get(m)
        if h:
            hv = [float(v) for v in (h.values() if isinstance(h, dict) else h) if v is not None]
            if hv:
                lo, hi = min(hv), max(hv)
                fv = [P[m][y] for y in years if P[m][y] is not None]
                mx, mn = max(fv), min(fv)
                status = "pass"
                if mx > hi + 0.10 or mn < lo - 0.10:
                    status = "warn"
                put(f"{m}_vs_history", status, f"{lbl} 预测区间 [{mn:.1%}, {mx:.1%}] vs 历史 [{lo:.1%}, {hi:.1%}]（超出 ±10pp 预警）")
    # 3 capex/D&A、营运资本
    ratios = [_safe_div(B["capex"][y], P["da"][y]) for y in years]
    ratios = [r for r in ratios if r is not None]
    if ratios:
        mn, mx = min(ratios), max(ratios)
        put("capex_to_da", "warn" if (mn < 0.3 or mx > 4.0) else "pass", f"capex/D&A 区间 [{mn:.2f}, {mx:.2f}]（常态 0.3–4）")
    neg_cash = [y for y in years if B["cash"][y] < 0]
    put("cash_nonnegative", "warn" if neg_cash else "pass",
        f"现金转负年份 {neg_cash} → 需外部融资（模型未自动加杠杆）" if neg_cash else "全部年份现金为正")
    bal = max(abs(B["balance_check"][y]) for y in years)
    put("balance_sheet_identity", "pass" if bal < 1e-6 else "fail", f"资产−负债权益 最大偏差 {bal:.6f}")
    # 4 D 层：研发绝对额与叠加层声明一致
    overlays = (res.get("archetype") or {}).get("overlays") or []
    if "D_rd_leverage" in overlays and res["opex_modes"].get("rd") == "ratio":
        put("rd_leverage_overlay", "warn", "声明 D_rd_leverage 叠加层但研发仍按占收入比建模（应为 absolute/headcount）")
    elif "D_rd_leverage" in overlays:
        put("rd_leverage_overlay", "pass", f"研发按 {res['opex_modes'].get('rd')} 建模")
    # 5 C 型：增量利润率
    if any(s["model"] == "C_cycle_spread" for s in res["segments"]):
        im = [P["incremental_margin"][y] for y in years_ex if P["incremental_margin"][y] is not None]
        if im:
            put("cycle_incremental_margin", "pass", "增量营业利润率 " + ", ".join(f"{v:.0%}" for v in im) + "（价差型接近 100% 属正常，取决于成本刚性）")
    # 6 一致预期偏离
    flagged = [y for y, r in cdiff.items() if (r.get("net_parent") or {}).get("flag_explain_required")]
    if cdiff:
        put("consensus_deviation", "warn" if flagged else "pass",
            f"归母偏离触发线（±{CONSENSUS_FLAG_PCT:.0%} 或超卖方高低）的年份：{flagged} → 报告必须写归因段" if flagged else "各年均在触发线内（可写'无预期差'）")
    # 7 T+0 桥
    if bridge:
        if bridge.get("error"):
            put("t0_bridge", "fail", bridge["error"])
        else:
            ls = bridge.get("locked_share_revenue")
            put("t0_bridge", "pass", f"T+0 收入已锁定 {ls:.0%}（YTD/全年）" if ls is not None else "已给 YTD")
    return checks


# ============================================================================
# 渲染
# ============================================================================
def _fmt(v: Any, kind: str = "money") -> str:
    if v is None:
        return "—"
    if isinstance(v, str):
        return v
    if kind == "pct":
        return f"{v:.1%}"
    if kind == "eps":
        return f"{v:,.4f}"
    if kind == "x":
        return f"{v:,.2f}"
    return f"{v:,.4f}"


def render_tables(data: dict, results: list[dict]) -> str:
    meta = data["meta"]
    unit = meta.get("unit", "亿元")
    hz = meta["horizon"]
    L: list[str] = []
    L.append(f"# {meta.get('ticker', '')}（{meta.get('company', '')}）盈利预测模型 · 表格附件\n")
    L.append(f"> 单位 {unit}；股本 亿股；EPS 元。基期 {meta['base'].get('year')}A"
             f"{'+' + str(meta['base'].get('last_period')) if meta['base'].get('last_period') else ''}；"
             f"显式期 {hz['explicit'][0]}–{hz['explicit'][-1]}E，延伸期 {hz.get('extended') or '无'}；"
             f"定价锚年 {hz.get('anchor_year')}，争议年 {hz.get('debate_year')}。数字由 earnings_engine.py 计算，假设见 earnings_inputs.yaml。\n")

    if (meta.get("consensus") or {}).get("source"):
        L.append(f"> 对照组来源：{meta['consensus']['source']}。\n")

    # ---- 跨叙事汇总 ----
    years = results[0]["years"]
    L.append("\n## 一、三情景汇总（归母净利润 / EPS）\n")
    L.append("| 情景 | 概率 | " + " | ".join(f"{y}E" for y in years) + " |")
    L.append("|---|---|" + "---|" * len(years))
    for r in results:
        L.append(f"| {r['label']} 归母 | {r['probability']:.0%} | " + " | ".join(_fmt(r['pnl']['net_parent'][y]) for y in years) + " |")
    cons = (meta.get("consensus") or {}).get("years") or {}
    if cons:
        L.append("| 卖方一致预期 归母（均值） | — | " + " | ".join(
            _fmt(((cons.get(y) or cons.get(str(y)) or {}).get("net_parent") or {}).get("mean")) for y in years) + " |")
    for r in results:
        L.append(f"| {r['label']} EPS | | " + " | ".join(_fmt(r['pnl']['eps'][y], 'eps') for y in years) + " |")
    if cons:
        L.append("| 卖方一致预期 EPS（均值） | | " + " | ".join(
            _fmt(((cons.get(y) or cons.get(str(y)) or {}).get("eps") or {}).get("mean"), 'eps') for y in years) + " |")

    # ---- 逐叙事 ----
    for r in results:
        P, B = r["pnl"], r["bs_cf"]
        ys = r["years"]
        L.append(f"\n## {r['label']}（{r['key']}）\n")
        arch = r.get("archetype") or {}
        L.append(f"- 原型：**{arch.get('primary')}**" + (f" + 叠加 {arch.get('overlays')}" if arch.get("overlays") else "")
                 + f"；成本模式 {r['cogs_mode']}；费用模式 {r['opex_modes']}\n")
        # 驱动/物理量
        L.append("### 驱动假设（物理量）\n")
        L.append("| 分部 · 驱动 | " + " | ".join(f"{y}E" for y in r["years_explicit"]) + " |")
        L.append("|---|" + "---|" * len(r["years_explicit"]))
        for s in r["segments"]:
            L.append(f"| **{s['name']}**（{s['model']}）收入 | " + " | ".join(_fmt(s['revenue'][y]) for y in r["years_explicit"]) + " |")
            for k, ser in s["physical"].items():
                if isinstance(ser, dict) and ser and not isinstance(next(iter(ser.values())), dict):
                    def _pf(v):
                        if isinstance(v, str):
                            return v
                        if k in ("utilization", "yield", "penetration", "share", "retention", "take_rate", "conversion_rate", "growth"):
                            return _fmt(v, "pct")
                        return _fmt(v, "x")
                    L.append(f"| 　{k} | " + " | ".join(_pf(ser.get(y)) for y in r["years_explicit"]) + " |")
        # P&L
        L.append("\n### 利润表\n")
        L.append(f"| 利润表（{unit}） | " + " | ".join(f"{y}E" for y in ys) + " |")
        L.append("|---|" + "---|" * len(ys))
        rows = [
            ("营业总收入", "revenue", "money"), ("　同比", "revenue_yoy", "pct"), ("减：营业成本", "cogs", "money"),
            ("毛利", "gross_profit", "money"), ("　毛利率", "gross_margin", "pct"),
            ("减：研发费用", "rd", "money"), ("减：销售费用", "selling", "money"), ("减：管理费用", "admin", "money"),
            ("减：税金及附加", "tax_surcharge", "money"), ("减：其他经营费用", "other_opex", "money"),
            ("减：折旧摊销（费用部分）", "da_in_opex", "money"),
            ("营业利润（经营）", "operating_profit", "money"), ("　营业利润率", "operating_margin", "pct"),
            ("　EBITDA", "ebitda", "money"), ("加：其他收益（经常）", "other_income", "money"),
            ("加：非经常性损益", "non_recurring", "money"), ("加：财务净收益", "finance_net", "money"),
            ("利润总额", "pretax", "money"), ("减：所得税", "tax", "money"), ("　有效税率", "tax_rate", "pct"),
            ("净利润", "net_profit", "money"), ("减：少数股东损益", "minority", "money"),
            ("**归母净利润**", "net_parent", "money"), ("　归母同比", "net_parent_yoy", "pct"), ("　净利率", "net_margin", "pct"),
            ("扣非归母", "net_parent_recurring", "money"), ("稀释股本（亿股）", "shares", "x"),
            ("**EPS（元）**", "eps", "eps"), ("扣非 EPS", "eps_recurring", "eps"), ("增量营业利润率", "incremental_margin", "pct"),
        ]
        for lbl, k, kind in rows:
            if k in ("other_opex", "da_in_opex", "non_recurring", "tax_surcharge") and all(abs(P[k][y] or 0) < 1e-9 for y in ys):
                continue
            L.append(f"| {lbl} | " + " | ".join(_fmt(P[k][y], kind) for y in ys) + " |")
        # BS/CF
        L.append("\n### 简化资产负债表与现金流\n")
        L.append(f"| 项目（{unit}） | " + " | ".join(f"{y}E" for y in ys) + " |")
        L.append("|---|" + "---|" * len(ys))
        for lbl, k, kind in (("经营现金流", "cfo", "money"), ("资本开支", "capex", "money"), ("自由现金流 FCF", "fcf", "money"),
                             ("FCFE", "fcfe", "money"), ("分红", "dividends", "money"), ("DPS（元）", "dps", "eps"),
                             ("现金", "cash", "money"), ("有息负债", "debt", "money"), ("净负债", "net_debt", "money"),
                             ("归母权益", "equity_parent", "money"), ("BVPS（元）", "bvps", "eps"),
                             ("ROIC（期初）", "roic", "pct"), ("ROE（期初）", "roe", "pct"), ("营运资本变动", "wc_change", "money"),
                             ("平衡校验", "balance_check", "money")):
            L.append(f"| {lbl} | " + " | ".join(_fmt(B[k][y], kind) for y in ys) + " |")
        # 置信带
        if r.get("bands"):
            bd = r["bands"]
            L.append(f"\n### 置信带（枢纽驱动 {[d['driver'] for d in bd['drivers']]} 低/中/高 同向联动；延伸期 {bd['extended_method']}）\n")
            L.append("| 指标 | " + " | ".join(f"{y}E" for y in ys) + " |")
            L.append("|---|" + "---|" * len(ys))
            for m, lbl, kind in (("revenue", "收入", "money"), ("net_parent", "归母", "money"), ("eps", "EPS", "eps")):
                for side, sl in (("high", "高"), ("mid", "中"), ("low", "低")):
                    L.append(f"| {lbl}·{sl} | " + " | ".join(_fmt(bd[m][side][y], kind) for y in ys) + " |")
        # 一致预期
        if r.get("consensus_diff"):
            stat_lbl = {"mean": "均值", "high": "最高", "low": "最低"}
            first = next(iter(r["consensus_diff"].values()))
            L.append(f"\n### 一致预期对照（归母；本叙事对标卖方**{stat_lbl.get(first.get('matched_stat'), '均值')}**）\n")
            L.append("| 年份 | 我们 | 卖方均值 | 卖方高/低 | 家数 | vs 均值 | vs 对标 | 落点 | 收入效应 | 净利率效应 | 需归因 |")
            L.append("|---|---|---|---|---|---|---|---|---|---|---|")
            for y, row in sorted(r["consensus_diff"].items()):
                npr = row.get("net_parent") or {}
                dec = row.get("decomposition") or {}
                note = f"（{npr['direction_note']}）" if npr.get("direction_note") else ""
                L.append(f"| {y}E | {_fmt(npr.get('ours'))} | {_fmt(npr.get('consensus'))} | {_fmt(npr.get('high'))}/{_fmt(npr.get('low'))} | {row.get('n') or '—'} | "
                         f"{_fmt(npr.get('diff_pct'), 'pct')} | {_fmt(npr.get('matched_diff_pct'), 'pct')} | {npr.get('position') or '—'} | {_fmt(dec.get('revenue_effect'))} | {_fmt(dec.get('margin_effect'))} | "
                         f"{'**是**' if npr.get('flag_explain_required') else '否'}{note} |")
        # 终局
        if r.get("terminal_state"):
            t = r["terminal_state"]
            L.append("\n### 终局状态\n")
            L.append(f"- 到达年 **{t['reached_year']}**（距延伸末年 {t['years_from_last_extended']} 年，隐含收入 CAGR {_fmt(t['cagr_from_last_extended'], 'pct')}）"
                     f"；稳态收入 {_fmt(t['revenue'])}，营业利润率 {_fmt(t['operating_margin'], 'pct')}，ROIC {_fmt(t['roic'], 'pct')}，"
                     f"再投资率 {_fmt(t['reinvestment_rate'], 'pct')}，之后增速 {_fmt(t['growth_after'], 'pct')}；稳态 NOPAT {_fmt(t['nopat'])}，稳态 FCFF {_fmt(t['fcff_steady'])}")
            if t.get("description"):
                L.append(f"- 描述：{t['description']}")
        # 估值指标
        vm = r.get("valuation_metrics") or {}
        if vm.get("mid_cycle_eps"):
            L.append("\n### 中枢 EPS（周期分部按中枢价格重算）\n")
            L.append("| 年份 | " + " | ".join(f"{y}E" for y in ys) + " |")
            L.append("|---|" + "---|" * len(ys))
            L.append("| 中枢 EPS | " + " | ".join(_fmt(vm['mid_cycle_eps'][y], 'eps') for y in ys) + " |")
        if vm.get("breakeven_year_net_parent") not in (None, "已盈利"):
            L.append(f"\n- 盈亏平衡年（归母）：**{vm['breakeven_year_net_parent']}**；（营业利润）{vm['breakeven_year_operating']}")
        # 检验
        L.append("\n### 合理性检验\n")
        L.append("| 检查项 | 结果 | 说明 |")
        L.append("|---|---|---|")
        for nm, c in (r.get("checks") or {}).items():
            L.append(f"| {nm} | {c['status']} | {c['detail']} |")
    # T+0
    for r in results:
        if r.get("t0_bridge"):
            b = r["t0_bridge"]
            L.append(f"\n## T+0 季度桥（{r['label']}）\n")
            L.append(f"- {b['year']} 已披露 {b['quarters_reported']} 个季度；收入 YTD {_fmt(b.get('revenue_ytd'))} / 模型全年 {_fmt(b.get('revenue_t0_model'))} → 已锁定 {_fmt(b.get('locked_share_revenue'), 'pct')}"
                     + (f"；季节性隐含全年 {_fmt(b.get('revenue_seasonality_implied_fy'))}（模型偏离 {_fmt(b.get('model_vs_seasonality_pct'), 'pct')}）" if b.get('revenue_seasonality_implied_fy') else "")
                     + (f"；剩余期隐含同比 {_fmt(b.get('remaining_period_implied_yoy'), 'pct')}" if b.get('remaining_period_implied_yoy') is not None else ""))
    return "\n".join(L) + "\n"


def to_yaml_dict(data: dict, results: list[dict]) -> dict:
    meta = data["meta"]
    out: dict[str, Any] = {
        "engine": "earnings_engine.py",
        "meta": {k: meta.get(k) for k in ("company", "ticker", "market", "currency", "unit", "analysis_date", "base", "balance_sheet_base", "horizon", "shares", "wacc_hint", "perpetual_g_cap")},
        "consensus": meta.get("consensus"),
        "narratives": {},
        "summary": {},
    }
    for r in results:
        segs = {}
        for s in r["segments"]:
            segs[s["name"]] = {
                "model": s["model"], "revenue": _round_series(s["revenue"], 4),
                "cogs": _round_series(s["cogs"], 4) if s["cogs"] else None,
                "physical": {k: (_round_series(v, 6) if isinstance(v, dict) and v and not isinstance(next(iter(v.values())), (dict, str)) else v)
                             for k, v in s["physical"].items()},
            }
            if s.get("assets"):
                segs[s["name"]]["assets"] = {a: {kk: (_round_series(vv, 4) if isinstance(vv, dict) else vv) for kk, vv in d.items()} for a, d in s["assets"].items()}
        entry = {
            "label": r["label"], "probability": r["probability"], "coordinate": r["coordinate"], "archetype": r["archetype"],
            "years": r["years"], "years_explicit": r["years_explicit"], "years_extended": r["years_extended"],
            "cogs_mode": r["cogs_mode"], "opex_modes": r["opex_modes"], "segments": segs,
            "pnl": {k: _round_series(v, 6) for k, v in r["pnl"].items()},
            "bs_cf": {k: _round_series(v, 6) for k, v in r["bs_cf"].items()},
            "bands": None, "consensus_diff": {}, "terminal_state": r.get("terminal_state"),
            "valuation_metrics": {}, "checks": r.get("checks"), "t0_bridge": r.get("t0_bridge"),
            "evidence_cards": r.get("evidence_cards"), "visibility": r.get("visibility"),
        }
        if r.get("bands"):
            entry["bands"] = {"drivers": r["bands"]["drivers"], "extended_method": r["bands"]["extended_method"]}
            for m in ("revenue", "net_parent", "eps", "operating_profit"):
                entry["bands"][m] = {side: _round_series(r["bands"][m][side], 6) for side in ("low", "mid", "high")}
        for y, row in (r.get("consensus_diff") or {}).items():
            def _rd(d):
                return {k: (_r(v, 6) if isinstance(v, (int, float)) and not isinstance(v, bool) else v) for k, v in d.items()} if isinstance(d, dict) else d
            entry["consensus_diff"][int(y)] = {k: _rd(v) for k, v in row.items()}
        vm = r.get("valuation_metrics") or {}
        entry["valuation_metrics"] = {k: (_round_series(v, 6) if isinstance(v, dict) and v and all(isinstance(kk, int) for kk in v) else v) for k, v in vm.items()}
        if entry["terminal_state"]:
            entry["terminal_state"] = {k: (_r(v, 6) if isinstance(v, float) else v) for k, v in entry["terminal_state"].items()}
        out["narratives"][r["key"]] = entry
    # 汇总
    years = results[0]["years"]
    out["summary"] = {
        "years": years,
        "net_parent_by_narrative": {r["key"]: _round_series(r["pnl"]["net_parent"], 4) for r in results},
        "eps_by_narrative": {r["key"]: _round_series(r["pnl"]["eps"], 4) for r in results},
        "probability_sum": _r(sum(r["probability"] for r in results), 4),
        "flags": {r["key"]: [n for n, c in (r.get("checks") or {}).items() if c["status"] in ("warn", "fail")] for r in results},
    }
    return out


# ============================================================================
# main
# ============================================================================
def run(data: dict) -> list[dict]:
    meta = data["meta"]
    narrs = data.get("narratives") or []
    if not narrs:
        raise InputError("narratives 为空")
    keys = [n.get("key") for n in narrs]
    if not all(keys) or len(keys) != len(set(keys)):
        raise InputError("情景 key 必填且不可重复")
    if any(n.get("probability") is not None for n in narrs):
        weights = [float(n.get("probability", 0)) for n in narrs]
        if any(not 0 <= w <= 1 for w in weights) or not math.isclose(sum(weights), 1, abs_tol=1e-6):
            raise InputError("情景概率必须在 0 到 1 之间，且合计为 1")
    results = []
    for narr in narrs:
        arch = narr.get("archetype") or {}
        prim = arch.get("primary", "simple")
        if prim not in ARCHETYPES:
            raise InputError(f"[{narr.get('key')}] archetype.primary={prim!r} 不在 {sorted(ARCHETYPES)}（I 金融型不内置，走 manual）")
        for ov in arch.get("overlays") or []:
            if ov not in OVERLAYS:
                raise InputError(f"[{narr.get('key')}] overlay {ov!r} 不支持")
        res = build_narrative(narr, meta)
        res["archetype"] = {"primary": prim, "overlays": arch.get("overlays") or []}
        res["bands"] = compute_bands(narr, meta, res)
        res["consensus_diff"] = consensus_diff(res, meta)
        res["t0_bridge"] = t0_bridge(meta, res)
        res["terminal_state"] = terminal_block(narr, meta, res)
        res["valuation_metrics"] = valuation_metrics(narr, meta, res)
        res["checks"] = run_checks(narr, meta, res, res["consensus_diff"], res["terminal_state"], res["t0_bridge"])
        res["evidence_cards"] = narr.get("evidence_cards")
        res["visibility"] = narr.get("visibility")
        results.append(res)
    return results


def main(argv: Optional[list[str]] = None) -> int:
    ap = argparse.ArgumentParser(description="earnings-model 引擎")
    ap.add_argument("--in", dest="inp", required=True, help="earnings_inputs.yaml 路径")
    ap.add_argument("--out", dest="out", required=True, help="产物目录（附件/）")
    ap.add_argument("--quiet", action="store_true")
    args = ap.parse_args(argv)
    logging.basicConfig(level=logging.WARNING if args.quiet else logging.INFO, format="%(levelname)s %(message)s", stream=sys.stdout)

    inp = Path(args.inp).expanduser()
    out_dir = Path(args.out).expanduser()
    out_dir.mkdir(parents=True, exist_ok=True)
    data = yaml.safe_load(inp.read_text(encoding="utf-8"))
    if not isinstance(data, dict) or "meta" not in data:
        raise InputError("输入顶层须含 meta / narratives")

    results = run(data)
    ydict = to_yaml_dict(data, results)
    md = render_tables(data, results)
    (out_dir / "earnings.yaml").write_text(yaml.safe_dump(ydict, allow_unicode=True, sort_keys=False, default_flow_style=False), encoding="utf-8")
    (out_dir / "earnings_tables.md").write_text(md, encoding="utf-8")
    logger.info("已写出 %s", out_dir / "earnings.yaml")
    logger.info("已写出 %s", out_dir / "earnings_tables.md")
    years = results[0]["years"]
    for r in results:
        eps = " ".join(f"{y}:{_fmt(r['pnl']['eps'][y], 'eps')}" for y in years)
        flags = [n for n, c in r["checks"].items() if c["status"] in ("warn", "fail")]
        logger.info("  [%s] %s | EPS %s | 检验提示: %s", r["key"], r["archetype"]["primary"], eps, ",".join(flags) or "无")
    return int(any(c["status"] == "fail" for r in results for c in r["checks"].values()))


if __name__ == "__main__":
    try:
        sys.exit(main())
    except InputError as e:
        logging.getLogger("earnings_engine").error("输入契约错误：%s", e)
        sys.exit(2)
