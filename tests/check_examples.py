"""离线复算公开示例。加 --excel 可用 LibreOffice 校验 60 个公式结果。"""
import argparse
import json
import math
import os
from pathlib import Path
import subprocess
import sys
import tempfile

import openpyxl
import yaml


SKILLS = Path(__file__).resolve().parents[1] / "skills"
EARN = "earnings-model"
VAL = "valuation-analysis"
# 情景的示例基准：营业收入、目标市盈率、教学权重。
CASES = {
    "mainstream": (11.2, 16, 0.50),
    "bull_plausible": (12.2, 18, 0.25),
    "bear_plausible": (9.2, 13, 0.25),
}


STANDALONE_PE = {"mainstream": 16, "bull_plausible": 18, "bear_plausible": 14}


def read_yaml(path: Path) -> dict:
    return yaml.safe_load(path.read_text(encoding="utf-8"))


def close(actual: float, expected: float, label: str, tolerance: float = 1e-6) -> None:
    if not math.isclose(actual, expected, abs_tol=tolerance, rel_tol=0):
        raise AssertionError(f"{label}: {actual} != {expected}")


def run(skill: str, script: str, *args: str | Path) -> str:
    result = subprocess.run(
        [sys.executable, "-B", f"scripts/{script}.py", *args],
        cwd=SKILLS / skill, capture_output=True, text=True,
    )
    if result.returncode:
        raise RuntimeError(f"{script} 失败\n{result.stdout}\n{result.stderr}")
    return result.stdout


def check_tree_and_score(tmp: Path) -> None:
    png = tmp / "logic.png"
    run("first-principle", "draw_logic_map", "examples/logic-tree.json", png)
    assert png.read_bytes().startswith(b"\x89PNG\r\n\x1a\n")
    skill = "chain-bottleneck"
    source = "examples/haijia-scorecard.json"
    report = run(skill, "bottleneck_scorecard", source, "--format", "md")
    expected = (SKILLS / skill / "examples/haijia-expected.md").read_text(encoding="utf-8")
    assert report.rstrip() == expected.rstrip(), "瓶颈评分报告与预期不符"
    close(json.loads(run(skill, "bottleneck_scorecard", source))["final_score"], 61, "瓶颈评分")


def check_revenue(inputs: dict, output: dict) -> None:
    story = read_yaml(SKILLS / "story-analysis/examples/story.yaml")
    spectrum = story["narrative_spectrum"]
    equipment, service = story["value_drivers"]["revenue_tree"]
    new_revenue = equipment["new_orders"] * equipment["new_order_acceptance_rate"]
    base = inputs["meta"]["base"]["revenue"]
    close((base - new_revenue - service["revenue"]) / equipment["opening_orders"], 0.58, "增长临界值")
    scenarios = {n["key"]: n for n in inputs["narratives"]}
    assert set(spectrum) == set(scenarios) == set(output["narratives"]) == set(CASES)
    for key, (expected, _, weight) in CASES.items():
        narrative = spectrum[key]
        assert narrative["evidence"] and set(narrative["evidence"]) <= story["evidence"].keys()
        close(narrative["probability"], weight, key)
        close(scenarios[key]["probability"], weight, key)
        rate = narrative["opening_order_acceptance_rate"]
        close(equipment["opening_orders"] * rate + new_revenue + service["revenue"], expected, key)
        close(narrative["revenue"], expected, key)
        orders, support = scenarios[key]["revenue"]["segments"]
        close(orders["conversion_rate"], rate, key)
        implied = orders["backlog_base"] * rate + orders["new_orders"][0] * orders["inyear_rate"]
        close(implied + support["revenue"][0], expected, key)
        close(output["narratives"][key]["pnl"]["revenue"][2026], expected, key)
        flags = output["summary"]["flags"][key]
        assert flags == (["consensus_deviation"] if key == "bear_plausible" else []), (key, flags)
    assert output["narratives"]["bear_plausible"]["consensus_diff"][2026]["net_parent"]["flag_explain_required"]


def check_valuations(tmp: Path, earnings: dict, linked: bool) -> dict:
    kind = "linked" if linked else "standalone"
    source = "examples/valuation_inputs.yaml" if linked else "examples/forecast_inputs.yaml"
    args = ["--from-earnings", tmp / "earnings.yaml", "--val", source] if linked else ["--in", source]
    run(VAL, "forecast_engine", *args, "--out", tmp / kind)
    models = read_yaml(tmp / kind / "forecast_models.yaml")["narrative_valuation_map"]
    config = read_yaml(SKILLS / VAL / source)
    assert set(models) == set(CASES) == {n["key"] for n in config["narratives"]}
    for n in config["narratives"]:
        key = n["key"]
        m = models[key]
        multiple = CASES[key][1] if linked else STANDALONE_PE[key]
        close(n["targets"]["pe_exit"], multiple, f"{kind}/{key} PE")
        if linked:
            year = n["target_year"]
            eps = earnings["narratives"][key]["pnl"]["eps"][year]
        else:
            meta = config["meta"]
            base = meta["base_year"]
            years = n["horizon"]["pe"]
            year = base["year"] + years
            drivers = n["drivers"]
            revenue = base["revenue"] * math.prod(1 + g for g in drivers["revenue_growth"][:years])
            profit = revenue * drivers["operating_margin"][years - 1] * (1 - base["effective_tax"])
            eps = profit / meta["shares_out"]
        assert m["target_year"] == year == 2028, (kind, key, year)
        close(m["forecast"]["eps_2028e"], eps, key)
        close(m["forecast"]["pe_basis_eps"], eps, key)
        for price in (m["target"]["pe"], m["headline_value"]):
            close(price, eps * multiple, f"{kind}/{key} 目标价", 0.00501)
    return models


def check_workbook(tmp: Path, models: dict, excel: bool) -> None:
    file = tmp / "earnings.xlsx"
    run(EARN, "build_excel", "--in", "examples/earnings_inputs.yaml", "--out", file)
    book = openpyxl.load_workbook(file, read_only=True)
    original = book.sheetnames
    book.close()
    run(VAL, "append_valuation_sheet", "--xlsx", file, "--models", tmp / "linked/forecast_models.yaml",
        "--val", "examples/valuation_inputs.yaml")
    book = openpyxl.load_workbook(file, read_only=True)
    try:
        assert book.sheetnames == [*original, "估值"]
        rows = list(book["估值"].iter_rows(min_row=6, max_row=8, values_only=True))
        for row, model in zip(rows, models.values(), strict=True):
            assert row[2] == model["target_year"]
            close(row[3], model["headline_value"], "追加工作表目标价")
    finally:
        book.close()
    if excel:
        report = run(EARN, "excel_recalc_qa", "--xlsx", file)
        assert "60/60" in report, report


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--excel", action="store_true")
    args = parser.parse_args()
    with tempfile.TemporaryDirectory() as directory:
        tmp = Path(directory)
        os.environ["MPLCONFIGDIR"] = str(tmp / "matplotlib")
        check_tree_and_score(tmp)
        source = "examples/earnings_inputs.yaml"
        run(EARN, "earnings_engine", "--in", source, "--out", tmp)
        earnings = read_yaml(tmp / "earnings.yaml")
        check_revenue(read_yaml(SKILLS / EARN / source), earnings)
        check_valuations(tmp, earnings, linked=False)
        linked_models = check_valuations(tmp, earnings, linked=True)
        check_workbook(tmp, linked_models, args.excel)
    print("五个技能示例通过。" + ("Excel 重算 60/60。" if args.excel else ""))


if __name__ == "__main__":
    main()
