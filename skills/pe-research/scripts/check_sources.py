"""只读检查来源分工及证据目录，不联网，不执行输入中的任何命令。"""
from __future__ import annotations

import argparse
import csv
import json
import sys
from datetime import date
from pathlib import Path

PLAN = Path(__file__).resolve().parents[1] / "references" / "source-plan.json"
COLUMNS = ["id", "kind", "source", "published", "period", "locator", "status"]
STATUSES = {"verified", "partial", "lead", "unavailable"}


def read_json(path: Path) -> dict:
    value = json.loads(path.read_text(encoding="utf-8-sig"))
    if not isinstance(value, dict):
        raise ValueError("需要 JSON 对象")
    return value


def check(config: dict, evidence: Path | None) -> dict:
    plan = read_json(PLAN)
    if set(config) != {"as_of", "routes"} or not isinstance(config["routes"], dict):
        raise ValueError("只接受 as_of 和 routes，请勿填写密钥或账户信息")
    cutoff = date.fromisoformat(config["as_of"])
    routes = config["routes"]
    if set(routes) - set(plan):
        raise ValueError("routes 含本技能未定义的来源类别")
    for names in routes.values():
        if not isinstance(names, list) or any(not isinstance(n, str) or not n.strip() for n in names):
            raise ValueError("各类来源请用名称列表，暂缺时填空列表")
    ids = set()
    verified = {k: [] for k in plan}
    limits = []
    if evidence is not None:
        with evidence.open(encoding="utf-8-sig", newline="") as handle:
            rows = csv.DictReader(handle)
            if rows.fieldnames != COLUMNS:
                raise ValueError("表头应为 " + ",".join(COLUMNS))
            for no, row in enumerate(rows, 2):
                if None in row or any(not (row[k] or "").strip() for k in COLUMNS):
                    raise ValueError(f"第 {no} 行列数不符或缺项")
                ident, kind, source, published, _, _, status = [row[k].strip() for k in COLUMNS]
                if ident in ids or kind not in plan or status not in STATUSES:
                    raise ValueError(f"第 {no} 行编号重复、类别或状态不符")
                ids.add(ident)
                if status == "unavailable":
                    limits.append({"id": ident, "kind": kind, "reason": status})
                    continue
                if source not in routes.get(kind, []):
                    raise ValueError(f"第 {no} 行未登记该类别的来源名称")
                if date.fromisoformat(published) > cutoff:
                    raise ValueError(f"第 {no} 行在研究截止日后才披露，不能用于本期")
                if status == "verified":
                    verified[kind].append(ident)
                else:
                    limits.append({"id": ident, "kind": kind, "reason": status})
    missing = [k for k, rows in verified.items() if not rows]
    return {
        "as_of": cutoff.isoformat(),
        "verified_ids": verified,
        "limits": limits,
        "need_source": [k for k in plan if not routes.get(k)],
        "need_evidence": missing,
        "next": {k: plan[k] for k in missing},
        "scope": "仅检查登记格式与证据类别。未连接供应商，未核实内容真伪、时效或报告完整度。",
    }


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("config", type=Path, help="来源分工 JSON，无任何凭据")
    parser.add_argument("evidence", nargs="?", type=Path, help="证据目录 CSV，省略时列全部任务")
    parser.add_argument("--strict", action="store_true", help="有任一类别尚无已核对证据时返回 1")
    args = parser.parse_args()
    try:
        result = check(read_json(args.config), args.evidence)
    except (ValueError, OSError, TypeError, csv.Error) as exc:
        reason = str(exc) if isinstance(exc, ValueError) and not isinstance(exc, UnicodeError) else "请检查输入格式、编码及路径"
        print(f"无法核对：{reason}", file=sys.stderr)
        return 2
    print(json.dumps(result, ensure_ascii=False, indent=2))
    return int(args.strict and bool(result["need_evidence"]))


if __name__ == "__main__":
    raise SystemExit(main())
