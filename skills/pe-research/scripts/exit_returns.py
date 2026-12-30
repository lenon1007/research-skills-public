"""计算单笔增资、一次退出的普通股毛回报，输入和输出均为 JSON。"""
import argparse
import json
import math
from pathlib import Path


def number(data: dict, key: str, *, positive: bool = False) -> float:
    value = data[key]
    if isinstance(value, bool) or not isinstance(value, (int, float)) or not math.isfinite(value):
        raise ValueError(f"{key} 必须为有限数值")
    if value < 0 or (positive and value == 0):
        raise ValueError(f"{key} 超出允许范围")
    return value


def calculate(data: dict) -> list[dict]:
    pre = number(data, "pre_money", positive=True)
    total = number(data, "round_new_cash", positive=True)
    check = number(data, "investment", positive=True)
    if check > total:
        raise ValueError("本笔投资不得超过整轮新增资金")
    ownership = check / (pre + total)
    rows = []
    for scenario in data["scenarios"]:
        share = ownership
        for dilution in scenario["dilution"]:
            fraction = number({"dilution": dilution}, "dilution")
            if fraction > 1:
                raise ValueError("每轮稀释比例应在 0 至 1")
            share *= 1 - fraction
        discount = number(scenario, "exit_discount")
        if discount > 1:
            raise ValueError("退出折价比例应在 0 至 1")
        years = number(scenario, "years_to_cash", positive=True)
        if "equity_value" in scenario:
            if "exit_pe" in scenario or "net_parent" in scenario:
                raise ValueError("股权价值与 PE 定价只能选一种")
            equity = number(scenario, "equity_value")
        else:
            equity = number(scenario, "net_parent", positive=True) * number(scenario, "exit_pe", positive=True)
        proceeds = equity * share * (1 - discount)
        moic = proceeds / check
        rows.append({"scenario": scenario["name"], "initial_share": ownership, "exit_share": share,
                     "equity_value": equity, "proceeds": proceeds, "moic": moic, "irr": moic ** (1 / years) - 1})
    if not rows:
        raise ValueError("至少需要一个退出情景")
    return rows


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("input", type=Path)
    args = parser.parse_args()
    try:
        data = json.loads(args.input.read_text(encoding="utf-8"))
        print(json.dumps(calculate(data), ensure_ascii=False, allow_nan=False, indent=2))
    except (OSError, ValueError, KeyError, TypeError, OverflowError) as exc:
        parser.exit(2, f"输入错误：{exc}\n")


if __name__ == "__main__":
    main()
