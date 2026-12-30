"""快研离线辅助。按同股类口径核算倍数，或检查五节简报结构。"""
from __future__ import annotations

import argparse
import csv
import re
import sys
from decimal import Decimal, InvalidOperation
from pathlib import Path

FIELDS = ["year", "market_cap", "revenue", "net_parent", "updated", "covered_180d"]


def multiple(cap: Decimal, result: Decimal) -> str:
    return f"{cap / result:.2f}" if result > 0 else "不适用"


def multiples(path: Path) -> None:
    lines = ["年度 | PE | PS | 样本状态（A 股财报后窗口）"]
    years = set()
    reference = None
    with path.open(encoding="utf-8-sig", newline="") as handle:
        rows = csv.DictReader(handle)
        if rows.fieldnames != FIELDS:
            raise ValueError("表头必须为 " + ",".join(FIELDS))
        for i, row in enumerate(rows, 2):
            if None in row or any(not (row[k] or "").strip() for k in FIELDS):
                raise ValueError(f"第 {i} 行缺少数据或多列，未知值不得填零")
            year = int(row["year"])
            if year in years or year < 1900 or year > 9999:
                raise ValueError(f"第 {i} 行预测年重复或无效")
            years.add(year)
            cap, rev, profit = (Decimal(row[k]) for k in FIELDS[1:4])
            n, base = int(row["updated"]), int(row["covered_180d"])
            if not all(x.is_finite() for x in (cap, rev, profit)) or cap <= 0 or not 0 <= n <= base:
                raise ValueError(f"第 {i} 行请核实金额、股本口径与样本数")
            if reference is not None and cap != reference:
                raise ValueError("各预测年必须使用同一估值时点的总市值")
            reference = cap
            if n == 0:
                lines.append(f"{year} | — | — | 无更新样本，不使用旧均值")
                continue
            flag = "已更新" if n >= 3 and n * 2 >= base else "更新中"
            lines.append(f"{year} | {multiple(cap, profit)} | {multiple(cap, rev)} | {flag} {n}/{base}")
    if not years:
        raise ValueError("文件中没有预测记录")
    print("\n".join(lines))


def brief(path: Path) -> None:
    text = path.read_text(encoding="utf-8-sig")
    parts = re.split(r"(?m)^## +(\d+)[.、 ]+[^\n]*\n", text)
    if parts[1::2] != list("12345") or not all(p.strip() for p in parts[2::2]):
        raise ValueError("简报须顺序包含非空的 ## 1. 至 ## 5. 五节")
    first, narrative, forecast, news, risks = parts[2::2]
    issues = []
    cjk = len(re.findall(r"[\u3400-\u9fff\uf900-\ufaff]", text))
    visible = len(re.sub(r"[\s|#*`>\-=\[\]()~_]", "", text))
    if cjk > 3000 or visible > 5400:
        issues.append("超出篇幅上限")
    if re.search(r"目标价|买入|增持|强烈推荐|卖出评级|升级深研|加入观察池", text):
        issues.append("检查投资动作或资源分配建议，移出简报")
    if any("|" not in p and not re.search("缺|未披露|无覆盖|未提供|未取得", p) for p in (first, forecast)):
        issues.append("财务或预测表缺失，需给出缺口说明")
    if not all(word in narrative for word in ("观察点", "证伪")) or not re.search(
        r"\d+月|20\d\d[-年]|年报|中报|季报|Q[1-4]|H[12]", narrative):
        issues.append("需写出带日期的观察点与证伪条件")
    if not re.search("定价|涨幅|跌幅|估值|市场行为|无法核实", narrative):
        issues.append("缺市场证据或缺口说明")
    if not re.search(r"\d+月|20\d\d[-年]|季报|年报|中报|尚缺|未披露", risks):
        issues.append("事件缺时间或缺口说明")
    lines = text.splitlines()
    for a, b in zip(lines, lines[1:]):
        if b.startswith("|") and a.strip() and not a.startswith("|"):
            issues.append("表格前需空行")
            break
    left, right = (re.sub(r"[\W_]", "", p) for p in (narrative, news))
    if any(left[i:i+25] in right for i in range(len(left)-24)):
        issues.append("叙事和资讯存在连续 25 字重复")
    if issues:
        raise ValueError("；".join(issues))
    print(f"五节简报格式通过，汉字 {cjk}，可见字符 {visible}。数字、口径和来源仍需人工复核。")


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("mode", choices=["multiples", "brief"])
    parser.add_argument("file", type=Path)
    args = parser.parse_args()
    try:
        (multiples if args.mode == "multiples" else brief)(args.file)
    except (ValueError, InvalidOperation, csv.Error, OSError) as exc:
        print(f"检查未通过：{exc}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
