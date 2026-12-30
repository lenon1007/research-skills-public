"""离线复算单一普通股、正盈利公司的情景收入、前瞻 PE 及现价隐含验收率。"""
import argparse
import json
from decimal import Decimal, InvalidOperation
from pathlib import Path


def number(row: dict, key: str, *, rate: bool = False) -> Decimal:
    value = Decimal(str(row[key]))
    if not value.is_finite() or value < 0 or (rate and value > 1):
        raise ValueError(f"{key} 数值超出口径")
    return value


def calculate(data: dict) -> list[tuple]:
    price = number(data, "price_cny")
    shares = number(data, "shares_100m")
    anchor = number(data, "anchor_pe")
    orders = number(data, "opening_orders")
    if min(price, shares, anchor, orders) <= 0:
        raise ValueError("股价、股数、倍数及期初订单必须大于零")
    other = number(data, "service_revenue") + number(data, "new_orders") * number(
        data, "new_acceptance", rate=True
    )
    scenarios = data["scenarios"]
    if not isinstance(scenarios, dict) or not scenarios:
        raise ValueError("至少需要一个情景")
    output = []
    for name, case in scenarios.items():
        rate = number(case, "opening_acceptance", rate=True)
        margin = number(case, "net_margin", rate=True)
        revenue = orders * rate + other
        profit = revenue * margin
        if profit <= 0:
            raise ValueError(f"{name} 的利润不能用于正盈利 PE 分析")
        implied_rate = (price * shares / anchor / margin - other) / orders
        output.append((name, revenue, profit, price * shares / profit,
                       profit * anchor / shares, implied_rate))
    return output


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("case", type=Path, help="教学案例 JSON；金额和股本分别用亿元和亿股")
    args = parser.parse_args()
    try:
        data = json.loads(args.case.read_text(encoding="utf-8"), parse_float=Decimal)
        rows = calculate(data)
    except (OSError, KeyError, ValueError, InvalidOperation, TypeError) as err:
        parser.exit(2, f"输入错误：{err}\n")
    print("情景 | 收入亿元 | 归母亿元 | 现价前瞻PE | 锚定价值元/股 | 现价隐含期初验收率")
    for name, revenue, profit, pe, value, implied in rows:
        print(f"{name} | {revenue:.2f} | {profit:.3f} | {pe:.2f} | {value:.2f} | {implied:.1%}")


if __name__ == "__main__":
    main()
