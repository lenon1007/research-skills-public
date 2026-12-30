#!/usr/bin/env python3
"""按指定截止日，从自备 CSV 生成行业指标跟踪表。"""
import argparse
import csv
from dataclasses import dataclass
from datetime import date
from decimal import Decimal, InvalidOperation
from html import escape
from pathlib import Path
import re
import sys
from tempfile import NamedTemporaryFile


@dataclass(frozen=True)
class Observation:
    metric: str
    unit: str
    period: date
    published: date
    value: Decimal
    source: str
    rule: str
    threshold: Decimal
    refresh_days: int


def numeric(raw: str) -> Decimal:
    value = Decimal(raw)
    if not value.is_finite():
        raise ValueError("数值必须有限")
    return value


def read_data(path: Path, cutoff: date) -> dict[str, list[Observation]]:
    history: dict[str, list[Observation]] = {}
    seen = set()
    with path.open(encoding="utf-8-sig", newline="") as stream:
        reader = csv.DictReader(stream)
        fields = set(Observation.__annotations__)
        if reader.fieldnames is None or set(reader.fieldnames) != fields or len(reader.fieldnames) != len(fields):
            raise ValueError("表头须包含样例的九个字段，每个字段恰好一次")
        for line, row in enumerate(reader, start=2):
            try:
                if None in row or any(v is None or not v.strip() for v in row.values()):
                    raise ValueError("字段缺失或多出列")
                entry = Observation(
                    row["metric"].strip(), row["unit"].strip(), date.fromisoformat(row["period"]),
                    date.fromisoformat(row["published"]), numeric(row["value"]), row["source"].strip(),
                    row["rule"].strip(), numeric(row["threshold"]), int(row["refresh_days"]),
                )
                if entry.published < entry.period or entry.refresh_days < 1:
                    raise ValueError("发布日期早于观察期末，或刷新间隔非正")
                if entry.rule not in ("ge", "le") or not re.fullmatch(r"S[1-9]\d*", entry.source):
                    raise ValueError("rule 应为 ge 或 le，source 应为 S 加正整数")
                key = (entry.metric, entry.period, entry.published)
                if key in seen:
                    raise ValueError("同一指标、观察期和发布日期重复")
                seen.add(key)
                if entry.published <= cutoff:
                    history.setdefault(entry.metric, []).append(entry)
            except (ValueError, InvalidOperation) as exc:
                raise ValueError(f"第 {line} 行：{exc}") from exc
    if not history:
        raise ValueError("截止日没有已发布的有效记录")
    for name, entries in history.items():
        if len({r.unit for r in entries}) > 1:
            raise ValueError(f"{name} 的单位不统一，请拆为独立序列")
    return history


COLUMNS = ["指标", "期末", "发布日", "读数", "单位", "较上期变化", "触发条件", "判断", "更新状态", "来源"]


def period_series(entries: list[Observation]) -> list[Observation]:
    """对已经过截止日筛选的记录，保留每个观察期的最后一次修订。"""
    by_period = {r.period: r for r in sorted(entries, key=lambda r: r.published)}
    return [by_period[period] for period in sorted(by_period)]


def table(history: dict[str, list[Observation]], cutoff: date) -> list[list[str]]:
    rows = []
    for name, entries in sorted(history.items()):
        series = period_series(entries)
        last = series[-1]
        change = str(last.value - series[-2].value) if len(series) > 1 else "无可比前值"
        triggered = last.value >= last.threshold if last.rule == "ge" else last.value <= last.threshold
        sign = "≥" if last.rule == "ge" else "≤"
        stale = (cutoff - last.published).days > last.refresh_days
        rows.append([name, str(last.period), str(last.published), str(last.value), last.unit, change,
                     f"{sign}{last.threshold}", "触发" if triggered else "未触发", "更新逾期" if stale else "更新期内", last.source])
    return rows


STYLE = """
*{box-sizing:border-box}body{margin:0;background:#f2f5f5;color:#172f37;
font:16px/1.55 system-ui,"PingFang SC","Microsoft YaHei",sans-serif;font-variant-numeric:tabular-nums}
main{max-width:78rem;margin:auto;padding:clamp(1rem,4vw,3rem)}h1,h2,h3,p{margin:0}
h1{font-size:clamp(1.7rem,4vw,2.65rem)}h2{font-size:1.2rem;margin:1.7rem 0 .7rem}
.intro{background:#143b45;color:white;padding:clamp(1.2rem,3vw,2.3rem);border-radius:.85rem}
.intro p{color:#d1e5e7}.summary,.cards{display:grid;gap:.85rem}
.summary{grid-template-columns:repeat(3,minmax(0,1fr));margin-top:1rem}
.summary div,article,.tablebox,.help{background:white;border:1px solid #cad9db;border-radius:.7rem}
.summary div{padding:.75rem 1rem}.summary strong{display:block;font-size:1.55rem}.summary span,.sub,small{font-size:.85rem;color:#48606a}
.cards{grid-template-columns:repeat(auto-fit,minmax(min(100%,20rem),1fr))}
article{padding:1rem;min-width:0;overflow-wrap:anywhere}h3{font-size:1.12rem}
.reading{margin:.4rem 0}.reading b{font-size:1.6rem}small{margin-left:.3rem}
.flags{display:flex;gap:.4rem;flex-wrap:wrap;margin:.4rem 0}.flag{padding:.1rem .5rem;font-size:.82rem;border-radius:.25rem;background:#edf1f2}
.hit{background:#fbe5b5;color:#634408}.late{background:#f6dce3;color:#782943}
figure{margin:.7rem 0}.chart{display:block;width:100%;height:auto;background:#f7fafa;border-radius:.4rem}
.axis{display:flex;justify-content:space-between;color:#48606a;font-size:.8rem}.sub{margin-top:.3rem}
.tablebox,.scroll{overflow-x:auto}table{border-collapse:collapse;width:100%;white-space:nowrap;font-size:.88rem}
td,th{padding:.55rem .75rem;border-bottom:1px solid #dfebec;text-align:left}th{background:#edf3f3}
details{margin-top:.6rem}summary{cursor:pointer;color:#245865;font-weight:600}.help{padding:1rem}
@media(max-width:520px){.summary{gap:.35rem}.summary div{padding:.55rem}.summary span{font-size:.76rem}}
@media print{body{background:white}main{padding:0}article{break-inside:avoid}.tablebox{overflow:visible}}
"""


def chart(series: list[Observation]) -> str:
    # 横轴按自然日展开；同一幅图的刻度只服务于本指标。
    first, last = series[0], series[-1]
    days = max(1, (last.period - first.period).days)
    values = [r.value for r in series]
    low, high = min(*values, last.threshold), max(*values, last.threshold)

    def y(value: Decimal) -> float:
        return 53.0 if low == high else 93.0 - 80.0 * float((value - low) / (high - low))

    points = []
    markers = []
    for r in series:
        x = 150.0 if len(series) == 1 else 12 + 276 * (r.period - first.period).days / days
        ordinate = y(r.value)
        points.append(f"{x:.3f},{ordinate:.3f}")
        tip = escape(f"{r.period} · {r.value} {r.unit} · 发布 {r.published} · {r.source}")
        markers.append(f'<circle cx="{x:.3f}" cy="{ordinate:.3f}" r="3" fill="#176576"><title>{tip}</title></circle>')
    threshold_y = y(last.threshold)
    description = escape(f"{last.metric}，实线为实际读数，虚线为末期阈值 {last.threshold}。下方可展开历史数据。")
    return (f'<figure><svg class="chart" viewBox="0 0 300 106" role="img" aria-label="{description}">'
            f'<line x1="8" x2="292" y1="{threshold_y:.3f}" y2="{threshold_y:.3f}" stroke="#926428" stroke-dasharray="4 4"/>'
            f'<polyline points="{" ".join(points)}" fill="none" stroke="#176576" stroke-width="2"/>'
            f'{"".join(markers)}</svg><figcaption class="axis"><span>{first.period}</span><span>{last.period}</span></figcaption>'
            f'<div class="sub">历史读数 {min(values)} 至 {max(values)} {escape(last.unit)} · 虚线为当前阈值</div></figure>')


def metric_card(row: list[str], series: list[Observation]) -> str:
    name, _, published, value, unit, delta, threshold, status, freshness, source = map(escape, row)
    history_rows = []
    for r in reversed(series):
        rule = "≥" if r.rule == "ge" else "≤"
        history_rows.append(f'<tr><td>{r.period}</td><td>{r.value}</td><td>{rule}{r.threshold}</td>'
                            f'<td>{r.published}</td><td>{escape(r.source)}</td></tr>')
    return (f'<article><h3>{name}</h3><p class="reading"><b>{value}</b><small>{unit}</small></p>'
            f'<div class="flags"><span class="flag {"hit" if status == "触发" else ""}">{status} · {threshold}</span>'
            f'<span class="flag {"late" if freshness == "更新逾期" else ""}">{freshness}</span></div>'
            f'<p class="sub">较上期变化 {delta} · 发布于 {published} · {source}</p>{chart(series)}'
            f'<details><summary>历史读数（{len(series)} 期）</summary><div class="scroll"><table><thead><tr>'
            '<th>观察期末</th><th>读数</th><th>当期条件</th><th>发布日期</th><th>来源</th></tr></thead>'
            f'<tbody>{"".join(history_rows)}</tbody></table></div></details></article>')


def save_html(path: Path, cutoff: date, rows: list[list[str]], history: dict[str, list[Observation]]) -> None:
    header = "".join(f"<th>{label}</th>" for label in COLUMNS)
    body = "".join("<tr>" + "".join(f"<td>{escape(v)}</td>" for v in row) + "</tr>" for row in rows)
    cards = "".join(metric_card(row, period_series(history[row[0]])) for row in rows)
    counts = [("跟踪指标", len(rows)), ("触发复核", sum(row[7] == "触发" for row in rows)),
              ("更新逾期", sum(row[8] == "更新逾期" for row in rows))]
    summary = "".join(f'<div><span>{label}</span><strong>{count}</strong></div>' for label, count in counts)
    page = (f'<!doctype html><html lang="zh-CN"><head><meta charset="utf-8">'
            '<meta name="viewport" content="width=device-width,initial-scale=1"><title>行业指标跟踪看板</title>'
            f'<style>{STYLE}</style></head><body><main><header class="intro"><h1>行业指标跟踪看板</h1>'
            f'<p>信息截止 {cutoff} · 按发布日还原当时可知的最新读数</p></header>'
            f'<section class="summary" aria-label="跟踪概览">{summary}</section>'
            f'<h2>指标走势</h2><section class="cards">{cards}</section>'
            f'<h2>本期对照表</h2><div class="tablebox"><table><thead><tr>{header}</tr></thead>'
            f'<tbody>{body}</tbody></table></div><details class="help"><summary>CSV 字段与读法</summary>'
            '<p>metric、unit 填指标及单位；period、published 填观察期末和发布日期；value 填原始读数；'
            'source 填来源编号；rule、threshold 填触发方向（ge ≥，le ≤）及阈值；refresh_days 填预计更新间隔天数。</p>'
            '<p>逾期按最新一期发布日期计算。触发只表示达到预定复核条件。折线连接已观察到的期末，'
            '每期采用截止日已发布的最后一次修订；历史表列出当期阈值。各图使用独立纵轴。</p>'
            '</details></main></body></html>')
    with NamedTemporaryFile("w", dir=path.parent, encoding="utf-8", delete=False) as stream:
        temp = Path(stream.name)
        try:
            stream.write(page)
            stream.close()
            temp.replace(path)
        finally:
            temp.unlink(missing_ok=True)


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("csv", type=Path)
    parser.add_argument("--as-of", required=True, type=date.fromisoformat, help="信息截止日 YYYY-MM-DD")
    parser.add_argument("--html", type=Path, help="可选，自包含看板输出路径")
    args = parser.parse_args()
    try:
        history = read_data(args.csv, args.as_of)
        rows = table(history, args.as_of)
        if args.html:
            if args.csv.resolve() == args.html.resolve():
                raise ValueError("看板与输入表不能使用同一路径")
            save_html(args.html, args.as_of, rows, history)
        else:
            writer = csv.writer(sys.stdout, lineterminator="\n")
            writer.writerows([COLUMNS, *rows])
    except (OSError, ValueError, csv.Error) as exc:
        parser.exit(1, f"无法生成跟踪表：{exc}\n")
    return 0


if __name__ == "__main__":
    sys.exit(main())
