"""单家公司归一化报表：按披露截止日选版本，复算利润率、同比与资产平衡差。"""
import argparse
import csv
import re
from datetime import date
from decimal import Decimal, InvalidOperation
from pathlib import Path

METRICS = ("revenue", "net_income_parent", "operating_cash_flow", "gross_profit",
           "assets", "liabilities", "equity_total")
FIELDS = ("period", "yoy_period", "period_end", "published_on", "currency", "unit",
          "source_id", *METRICS)
PERIOD = re.compile(r"(\d{4})-(FY|Q[1-4]|H[12])")


def amount(text: str) -> Decimal | None:
    if not text:
        return None
    value = Decimal(text)
    if not value.is_finite():
        raise ValueError("金额须为有限十进制数")
    return value


def read_versions(path: Path, cutoff: date) -> tuple[dict, int]:
    versions = {}
    skipped = 0
    with path.open(encoding="utf-8-sig", newline="") as handle:
        reader = csv.DictReader(handle, strict=True)
        if not reader.fieldnames or set(reader.fieldnames) != set(FIELDS) or len(reader.fieldnames) != len(FIELDS):
            raise ValueError("CSV 标题必须与样本字段一致")
        for line, row in enumerate(reader, 2):
            try:
                if None in row or None in row.values():
                    raise ValueError("列数与标题不符")
                row = {key: value.strip() for key, value in row.items()}
                disclosed = date.fromisoformat(row["published_on"])
                if disclosed > cutoff:
                    skipped += 1
                    continue
                match = PERIOD.fullmatch(row["period"])
                if not match:
                    raise ValueError("period 应为财年 YYYY-FY、单季 YYYY-Q1 至 YYYY-Q4 或半年 YYYY-H1、YYYY-H2")
                year, kind = match.groups()
                if row["yoy_period"] and row["yoy_period"] != f"{int(year)-1}-{kind}":
                    raise ValueError("同比期间须为上个财年同一类型期间")
                if date.fromisoformat(row["period_end"]) > disclosed:
                    raise ValueError("披露日早于期末日")
                if not (row["currency"] and row["unit"] and re.fullmatch(r"S[1-9]\d*(?:;S[1-9]\d*)*", row["source_id"])):
                    raise ValueError("币种、金额单位与来源编号必填")
                row.update({key: amount(row[key]) for key in METRICS})
                key = (row["period"], disclosed)
                if key in versions:
                    raise ValueError("同期间同披露日存在多个版本，请先核对")
                versions[key] = row
            except (ValueError, InvalidOperation) as exc:
                raise ValueError(f"第 {line} 行：{exc}") from exc
    selected = {}
    for (period, _), row in sorted(versions.items()):
        selected[period] = row
    if len({(row["currency"], row["unit"]) for row in selected.values()}) > 1:
        raise ValueError("请将金额统一到同一币种及单位后再运行")
    return selected, skipped


def percent(numerator, denominator):
    if numerator is None or denominator is None or denominator <= 0:
        return ""
    return f"{numerator / denominator:.1%}"


def growth(now, previous):
    if now is None or previous is None:
        return ""
    if previous <= 0:
        return "基数≤0"
    return percent(now - previous, previous)


def display(value):
    return "" if value is None else str(value)


def report(rows: dict, skipped: int, tolerance: Decimal) -> None:
    print(f"已排除截止日后记录 {skipped} 条；检查仅覆盖录入值的算术关系，原表及其来源仍需核对。")
    if not rows:
        print("截止日内无记录。")
        return
    first = next(iter(rows.values()))
    print(f"\n币种及单位：{first['currency']} {first['unit']}。资产平衡绝对容差 {tolerance}（同单位）。")
    print("\n| 财期 | 期末 | 披露日 | 来源 | 同比比较期 | 收入 | 收入同比 | 归母 | 归母同比 | 经营现金流 | 毛利 | 毛利率 | 资产−负债−总权益 | 平衡检查 |")
    print("|" + "---|" * 14)
    for row in sorted(rows.values(), key=lambda item: (item["period_end"], item["period"])):
        previous = rows.get(row["yoy_period"], {})
        balance = [row[key] for key in ("assets", "liabilities", "equity_total")]
        difference = None if None in balance else balance[0] - balance[1] - balance[2]
        status = "缺数据" if difference is None else ("容差内" if abs(difference) <= tolerance else "需复核")
        values = [row["period"], row["period_end"], row["published_on"], row["source_id"],
                  previous.get("period", ""), row["revenue"], growth(row["revenue"], previous.get("revenue")),
                  row["net_income_parent"], growth(row["net_income_parent"], previous.get("net_income_parent")),
                  row["operating_cash_flow"], row["gross_profit"], percent(row["gross_profit"], row["revenue"]),
                  difference, status]
        print("| " + " | ".join(display(value) for value in values) + " |")


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("csv", type=Path)
    parser.add_argument("--as-of", required=True, type=date.fromisoformat, help="披露截止日，含当日")
    parser.add_argument("--tolerance", default="0", help="资产平衡绝对容差，按 CSV 金额单位")
    args = parser.parse_args()
    try:
        tolerance = amount(args.tolerance)
        if tolerance is None or tolerance < 0:
            raise ValueError("绝对容差须为非负有限数")
        rows, skipped = read_versions(args.csv, args.as_of)
        report(rows, skipped, tolerance)
    except (OSError, csv.Error, ValueError, InvalidOperation) as exc:
        parser.exit(2, f"输入错误：{exc}\n")


if __name__ == "__main__":
    main()
