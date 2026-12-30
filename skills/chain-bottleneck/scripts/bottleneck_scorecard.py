#!/usr/bin/env python3
"""产业链卡点评分卡(Serenity 式 8 因子加权 + 8 项风险罚分,本地纯计算)。

Usage:
  python3 scripts/bottleneck_scorecard.py --template
  python3 scripts/bottleneck_scorecard.py scorecard.json --format md
  cat scorecard.json | python3 scripts/bottleneck_scorecard.py - --format both
"""
from __future__ import annotations

import argparse
import json
import sys
from typing import Any, Dict, Tuple

WEIGHTS = {
    "demand_inflection": 15,
    "architecture_coupling": 10,
    "chokepoint_severity": 15,
    "supplier_concentration": 12,
    "expansion_difficulty": 12,
    "evidence_quality": 15,
    "valuation_disconnect": 11,
    "catalyst_timing": 10,
}

PENALTY_MULTIPLIER = 2.0

TEMPLATE = {
    "ticker": "EXAMPLE",
    "company": "Example Co",
    "market": "US/HK/A-share/Taiwan/Japan/Korea/Europe",
    "factors": {key: 0 for key in WEIGHTS},
    "penalties": {
        "dilution_financing": 0,
        "governance": 0,
        "geopolitics": 0,
        "liquidity": 0,
        "hype_risk": 0,
        "accounting_quality": 0,
        "cyclicality": 0,
        "alternative_design_risk": 0,
    },
    "evidence": [
        {"claim": "", "source": "", "strength": "primary/media/analysis/social/rumor"}
    ],
    "what_could_weaken_view": ["", "", ""],
}


def _num_0_to_5(value: Any, label: str) -> float:
    if type(value) not in (int, float) or not 0 <= value <= 5:
        raise ValueError(f"{label} 须为 0 至 5 的有限数值")
    number = float(value)
    return number


def load_input(path: str) -> Dict[str, Any]:
    if path == "-":
        raw = sys.stdin.read()
    else:
        with open(path, "r", encoding="utf-8") as f:
            raw = f.read()
    try:
        data = json.loads(raw)
    except json.JSONDecodeError as exc:
        raise SystemExit(f"Invalid JSON: {exc}") from exc
    if not isinstance(data, dict):
        raise SystemExit("Input JSON must be an object")
    return data


def score(data: Dict[str, Any]) -> Tuple[Dict[str, Any], str]:
    factors = data.get("factors", {})
    penalties = data.get("penalties", {})
    for label, entries, required in (
        ("factors", factors, WEIGHTS),
        ("penalties", penalties, TEMPLATE["penalties"]),
    ):
        if not isinstance(entries, dict) or set(entries) != set(required):
            raise ValueError(f"{label} 必须完整填写模板所列的八项")
    factor_details = {}
    total = 0.0

    for key, weight in WEIGHTS.items():
        rating = _num_0_to_5(factors[key], f"factors.{key}")
        points = rating / 5.0 * weight
        factor_details[key] = {"rating": rating, "weight": weight, "points": round(points, 2)}
        total += points

    penalty_details = {}
    penalty_total = 0.0
    for key, value in penalties.items():
        rating = _num_0_to_5(value, f"penalties.{key}")
        points = rating * PENALTY_MULTIPLIER
        penalty_details[key] = {"rating": rating, "points": round(points, 2)}
        penalty_total += points

    final_score = max(0.0, min(100.0, total - penalty_total))

    if final_score >= 85:
        verdict = "Top research priority"
    elif final_score >= 70:
        verdict = "High research priority"
    elif final_score >= 55:
        verdict = "Worth tracking"
    else:
        verdict = "Early lead or low priority"

    result = {
        "ticker": data.get("ticker", ""),
        "company": data.get("company", ""),
        "market": data.get("market", ""),
        "raw_factor_points": round(total, 2),
        "penalty_points": round(penalty_total, 2),
        "final_score": round(final_score, 2),
        "verdict": verdict,
        "factor_details": factor_details,
        "penalty_details": penalty_details,
        "kill_switches": data.get("what_could_weaken_view", data.get("kill_switches", [])),
        "evidence": data.get("evidence", []),
    }
    return result, verdict


def to_markdown(result: Dict[str, Any]) -> str:
    title_bits = [result.get("ticker") or "Unknown"]
    if result.get("company"):
        title_bits.append(f"({result['company']})")
    title = " ".join(title_bits)

    lines = [
        f"# Bottleneck scorecard: {title}",
        "",
        f"Market: {result.get('market', '')}",
        f"Final score: **{result['final_score']} / 100**",
        f"Verdict: **{result['verdict']}**",
        f"Raw factor points: {result['raw_factor_points']}",
        f"Penalty points: {result['penalty_points']}",
        "",
        "## Factors",
        "| Factor | Rating | Weight | Points |",
        "|---|---:|---:|---:|",
    ]
    for key, detail in result["factor_details"].items():
        lines.append(f"| {key} | {detail['rating']} | {detail['weight']} | {detail['points']} |")

    lines.extend(["", "## Penalties", "| Penalty | Rating | Points |", "|---|---:|---:|"])
    for key, detail in result["penalty_details"].items():
        lines.append(f"| {key} | {detail['rating']} | {detail['points']} |")

    weakening_items = [str(item).strip() for item in result.get("kill_switches", []) if str(item).strip()]
    if weakening_items:
        lines.extend(["", "## What could weaken the view"])
        for item in weakening_items:
            lines.append(f"- {item}")

    evidence_lines = []
    if result.get("evidence"):
        for ev in result["evidence"]:
            if isinstance(ev, dict):
                claim = ev.get("claim", "").strip()
                source = ev.get("source", "").strip()
                strength = ev.get("strength", "").strip()
                if claim or source:
                    evidence_lines.append(f"- [{strength}] {claim} — {source}")

    if evidence_lines:
        lines.extend(["", "## Evidence notes"])
        lines.extend(evidence_lines)

    lines.append("")
    return "\n".join(lines)


def main() -> None:
    parser = argparse.ArgumentParser(description="Score a Serenity-style bottleneck thesis")
    parser.add_argument("input", nargs="?", help="JSON scorecard file, or '-' for stdin")
    parser.add_argument("--template", action="store_true", help="Print a JSON template")
    parser.add_argument("--format", choices=["json", "md", "both"], default="json")
    args = parser.parse_args()

    if args.template:
        print(json.dumps(TEMPLATE, ensure_ascii=False, indent=2))
        return

    if not args.input:
        parser.error("input is required unless --template is used")

    data = load_input(args.input)
    try:
        result, _ = score(data)
    except ValueError as exc:
        parser.error(str(exc))

    if args.format == "json":
        print(json.dumps(result, ensure_ascii=False, indent=2))
    elif args.format == "md":
        print(to_markdown(result))
    else:
        print(json.dumps(result, ensure_ascii=False, indent=2))
        print("\n---\n")
        print(to_markdown(result))


if __name__ == "__main__":
    main()
