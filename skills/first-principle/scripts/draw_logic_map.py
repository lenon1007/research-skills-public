#!/usr/bin/env python3
"""分层逻辑图：根在左、逐层向右展开的横向树，颜色区分主次，核心驱动因素加 ★。

用法：python3 scripts/draw_logic_map.py <树.json> <输出.png>
树的写法见 references/output-template.md「三、逻辑图」。
"""
from __future__ import annotations

import argparse
import json
import logging
import re
import unicodedata
from dataclasses import dataclass, field
from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt  # noqa: E402
from matplotlib import font_manager  # noqa: E402
from matplotlib.patches import FancyBboxPatch, PathPatch, Rectangle  # noqa: E402
from matplotlib.path import Path as MplPath  # noqa: E402

log = logging.getLogger(__name__)

FONT_CANDIDATES = ["PingFang SC", "Hiragino Sans GB", "STHeiti", "Heiti TC", "PingFang HK",
                   "Arial Unicode MS", "Noto Sans CJK SC", "Microsoft YaHei", "SimHei"]

# 版面尺寸一律用英寸。画布宽度固定：图按页宽缩放，画布越宽字越小。
CANVAS_W = 12.0
MARGIN_X = 0.18
PAD_X, PAD_Y = 0.14, 0.11
LINE_SPACING = 1.38
V_GAP = {1: 0.42, 2: 0.16, 3: 0.10}  # 同一父节点下相邻子树的竖向间距，按子节点所在层取
MAX_RATIO = 1.3  # 图高超过宽度的 1.3 倍，导出 PDF 时一页放不下

# 按树的层数（根以下几层）取列宽与字号
LAYOUTS = {
    1: {"widths": [3.2, 7.4], "fonts": [16.0, 15.0]},
    2: {"widths": [2.4, 3.7, 4.6], "fonts": [15.5, 14.5, 13.5]},
    3: {"widths": [2.15, 2.8, 2.95, 2.8], "fonts": [14.5, 14.0, 13.0, 12.5]},
}

NAVY, BLUE, SLATE, AMBER = "#1E3A8A", "#2563EB", "#64748B", "#F59E0B"
INK, MUTED_INK, SOFT_LINE = "#111827", "#334155", "#94A3B8"

TOKEN_RE = re.compile(r"[A-Za-z0-9.,%+\-/:~]+|.")
NO_LINE_START = "，。；：、！？）》」』”’％"
NO_LINE_END = "（《「『“‘"
BREAK_AFTER = frozenset("，。；：、！？）》」』”’")  # 这些标点之后最适合断行
BREAK_BEFORE = frozenset("＝＋－×÷≈→=+-")  # 等式在运算符之前断行
SHORT_LINE = 3.0  # 一行不足三个字宽算太短


@dataclass
class Node:
    text: str
    level: int
    rank: str = ""  # "主"或"次"：自己写了用自己的，没写跟上一层；根节点为空
    core: bool = False
    children: list[Node] = field(default_factory=list)
    lines: list[str] = field(default_factory=list)
    box_h: float = 0.0
    span: float = 0.0  # 整棵子树占用的竖向高度
    y: float = 0.0  # 框的竖向中心


def clean(text: str) -> str:
    """换掉字体里常缺的减号和上标 2，转义会被当成公式的美元符号。"""
    return text.replace("−", "－").replace("²", "的平方").replace("$", r"\$")


def text_units(text: str) -> float:
    """估算显示宽度：全角与中日韩字符记 1，半角字符记 0.62，空格记 0.33。"""
    total = 0.0
    for ch in text:
        if ch == " ":
            total += 0.33
        elif unicodedata.east_asian_width(ch) in ("W", "F", "A"):
            total += 1.0
        else:
            total += 0.62
    return total


def wrap(text: str, max_units: float) -> list[str]:
    """折行。想自己定断行处，就在文字里写换行符。"""
    lines: list[str] = []
    for para in text.split("\n"):
        lines.extend(wrap_para(para, max_units))
    return lines


def break_cost(prev: str, gap: str, nxt: str) -> float:
    """在 prev 和 nxt 之间断行有多别扭，越小越适合断：标点之后、运算符之前最好；空格、开括号之前、中英文交界其次；
    汉字之间可能把词拆开；数字不和后面的单位分开。"""
    if prev in BREAK_AFTER or nxt in BREAK_BEFORE:
        return 0.0
    if prev[-1].isdigit():
        return 6.0
    if gap or nxt in NO_LINE_END or prev.isascii() or nxt.isascii():
        return 1.0
    return 3.0


def wrap_para(para: str, max_units: float) -> list[str]:
    """把一段文字折成尽量少的行，行数相同时挑断得最不别扭的折法。
    英文与数字不从中间断开，标点不落在行首，开括号不留在行尾；末行或中间某行不足三个字宽也算别扭。"""
    toks: list[str] = []
    gaps: list[str] = []  # gaps[i] 是 toks[i] 前面的空白
    gap = ""
    for tok in TOKEN_RE.findall(para):
        if tok.isspace():
            gap += tok
        else:
            toks.append(tok)
            gaps.append(gap)
            gap = ""
    if not toks:
        return [""]
    n = len(toks)
    unit = [text_units(t) for t in toks]
    gapw = [text_units(g) for g in gaps]

    def span(i: int, j: int) -> float:
        """toks[i:j] 排成一行的宽度。"""
        return sum(unit[i:j]) + sum(gapw[i + 1:j])

    # best[j]：前 j 个词元折好之后的（越界与违例，行数，别扭程度，这一行从哪个词元起）
    best: list[tuple[float, int, float, int]] = [(0.0, 0, 0.0, 0)]
    for j in range(1, n + 1):
        last = j == n
        tail = j  # toks[tail:j] 是行尾连续的标点，可以略微出框，不计入越界
        while tail > 0 and toks[tail - 1] in NO_LINE_START:
            tail -= 1
        choice = (float("inf"), 0, 0.0, 0)
        for i in range(j - 1, -1, -1):
            full = span(i, j)
            over = max(0.0, span(i, max(tail, i + 1)) - max_units)
            awkward = 0.0
            if i > 0:
                if toks[i] in NO_LINE_START or toks[i - 1] in NO_LINE_END:
                    over += 1000.0
                awkward += break_cost(toks[i - 1], gaps[i], toks[i])
            if not last:
                awkward += 0.001 * max(0.0, max_units - full)  # 其余一样好时，前面的行尽量写满
            if full < SHORT_LINE and not (i == 0 and last):
                awkward += 5.0
            cand = (best[i][0] + over, best[i][1] + 1, best[i][2] + awkward, i)
            if cand[:3] < choice[:3]:
                choice = cand
        best.append(choice)

    lines: list[str] = []
    j = n
    while j > 0:
        i = best[j][3]
        lines.append(toks[i] + "".join(gaps[k] + toks[k] for k in range(i + 1, j)))
        j = i
    return lines[::-1]


def build(spec: dict) -> Node:
    """把 JSON 读成节点树，顺带检查写法。"""
    for key in ("root", "branches"):
        if key not in spec:
            raise ValueError(f"树缺少 {key} 字段")
    branches = spec["branches"]
    if not isinstance(branches, list) or not branches:
        raise ValueError("branches 至少要有一个一级分支")
    ranks = [b.get("rank") for b in branches]
    if any(r not in ("主", "次") for r in ranks):
        raise ValueError(f"每个一级分支都要写 rank，取值只能是 主 或 次；现在是 {ranks}")
    if "主" not in ranks:
        raise ValueError("至少要有一个一级分支的 rank 是 主")

    def make(item: dict, level: int, inherited: str) -> Node:
        if not isinstance(item, dict) or not str(item.get("text", "")).strip():
            raise ValueError(f"第 {level} 层有节点缺少 text：{item!r}")
        if level > 3:
            raise ValueError(f"最多画到根以下第三层，这个节点在第 {level} 层：{item['text']}。把它并进上一层的文字里")
        rank = item.get("rank", inherited)  # 下层节点可以自己标主次，不写就跟上一层
        if rank not in ("主", "次"):
            raise ValueError(f"rank 只能是 主 或 次，这个节点写的是 {rank!r}：{item['text']}")
        node = Node(text=clean(str(item["text"]).strip()), level=level, rank=rank, core=bool(item.get("core", False)))
        node.children = [make(child, level + 1, rank) for child in item.get("children", [])]
        return node

    root = Node(text=clean(str(spec["root"]).strip()), level=0)
    root.children = [make(b, 1, b["rank"]) for b in branches]
    return root


def depth(node: Node) -> int:
    return max([node.level] + [depth(c) for c in node.children])


def count(node: Node) -> int:
    return 1 + sum(count(c) for c in node.children)


def measure(node: Node, widths: list[float], fonts: list[float]) -> None:
    """算出每个框的折行与高度，以及每棵子树要占的竖向高度。"""
    font_in = fonts[node.level] / 72
    max_units = (widths[node.level] - 2 * PAD_X) / font_in
    node.lines = wrap(("★ " if node.core else "") + node.text, max_units)
    node.box_h = len(node.lines) * font_in * LINE_SPACING + 2 * PAD_Y
    for child in node.children:
        measure(child, widths, fonts)
    node.span = max(node.box_h, children_height(node))


def children_height(node: Node) -> float:
    if not node.children:
        return 0.0
    gap = V_GAP[node.level + 1]
    return sum(c.span for c in node.children) + gap * (len(node.children) - 1)


def place(node: Node, top: float) -> None:
    """自上而下安放：父节点居中于自己的子树。"""
    node.y = top - node.span / 2
    cursor = node.y + children_height(node) / 2
    for child in node.children:
        place(child, cursor)
        cursor -= child.span + V_GAP[child.level]


def box_style(node: Node) -> dict:
    """根深蓝；主枝蓝色，次枝灰色；核心驱动因素加橙色粗框，底色照样跟主次走。"""
    main = node.rank == "主"
    if node.level == 0:
        style = {"fc": NAVY, "ec": NAVY, "lw": 1.4, "tc": "white", "weight": "bold"}
    elif node.level == 1:
        style = ({"fc": BLUE, "ec": BLUE, "lw": 1.4, "tc": "white", "weight": "bold"} if main
                 else {"fc": "#E2E8F0", "ec": SLATE, "lw": 1.4, "tc": MUTED_INK, "weight": "bold"})
    else:
        style = ({"fc": "#EFF6FF", "ec": BLUE, "lw": 1.3, "tc": INK, "weight": "normal"} if main
                 else {"fc": "#F8FAFC", "ec": SOFT_LINE, "lw": 1.3, "tc": MUTED_INK, "weight": "normal"})
    if node.core:
        style.update({"ec": AMBER, "lw": 2.8, "weight": "bold"})
        if node.level >= 2:
            style.update({"fc": "#DBEAFE", "tc": INK} if main else {"fc": "#E2E8F0", "tc": MUTED_INK})
    return style


def pick_font() -> str:
    installed = {f.name for f in font_manager.fontManager.ttflist}
    for name in FONT_CANDIDATES:
        if name in installed:
            return name
    raise RuntimeError(f"找不到中文字体，试过：{'、'.join(FONT_CANDIDATES)}")


def draw_logic_map(spec: dict, out: Path) -> Path:
    """按 spec 画图并存到 out。spec = {title?, root, branches:[{text, rank, core?, children?}], note?}；下层节点也可以写 rank，不写就跟上一层。"""
    root = build(spec)
    levels = depth(root)
    widths, fonts = LAYOUTS[levels]["widths"], LAYOUTS[levels]["fonts"]
    gap_x = (CANVAS_W - 2 * MARGIN_X - sum(widths)) / levels
    xs = [MARGIN_X + sum(widths[:i]) + gap_x * i for i in range(levels + 1)]
    measure(root, widths, fonts)

    font = pick_font()
    plt.rcParams["font.family"] = "sans-serif"
    plt.rcParams["font.sans-serif"] = [font] + FONT_CANDIDATES
    plt.rcParams["axes.unicode_minus"] = False

    full_units = (CANVAS_W - 2 * MARGIN_X) * 72
    title_fs, note_fs, legend_fs = 20.0, 10.5, 11.5
    title_lines = wrap(clean(spec["title"]), full_units / title_fs) if spec.get("title") else []
    note_lines = wrap(clean(spec["note"]), full_units / note_fs) if spec.get("note") else []
    title_h = len(title_lines) * title_fs / 72 * 1.3
    note_h = len(note_lines) * note_fs / 72 * 1.45
    top_pad, tag_room, legend_h, bottom_pad = 0.22, 0.38, 0.5, 0.2
    canvas_h = top_pad + title_h + tag_room + root.span + legend_h + note_h + bottom_pad
    if canvas_h / CANVAS_W > MAX_RATIO:
        log.warning("图高是宽度的 %.2f 倍，超过 %.1f，导出 PDF 时一页放不下：合并次要节点，或把节点文字写短",
                    canvas_h / CANVAS_W, MAX_RATIO)

    fig = plt.figure(figsize=(CANVAS_W, canvas_h), dpi=150)
    fig.patch.set_facecolor("white")
    ax = fig.add_axes([0, 0, 1, 1])
    ax.set_xlim(0, CANVAS_W)
    ax.set_ylim(0, canvas_h)
    ax.axis("off")

    cursor = canvas_h - top_pad
    if title_lines:
        ax.text(MARGIN_X, cursor, "\n".join(title_lines), ha="left", va="top", fontsize=title_fs,
                fontweight="bold", color=INK, linespacing=1.3)
    cursor -= title_h + tag_room
    place(root, cursor)

    def draw(node: Node) -> None:
        x, w, fs = xs[node.level], widths[node.level], fonts[node.level]
        for child in node.children:
            main = child.rank == "主"
            x0, x1 = x + w, xs[child.level]
            mid = (x0 + x1) / 2
            curve = MplPath([(x0, node.y), (mid, node.y), (mid, child.y), (x1, child.y)],
                            [MplPath.MOVETO, MplPath.CURVE4, MplPath.CURVE4, MplPath.CURVE4])
            ax.add_patch(PathPatch(curve, fc="none", ec=BLUE if main else SOFT_LINE,
                                   lw=2.0 if main else 1.4, capstyle="round"))
            draw(child)
        style = box_style(node)
        ax.add_patch(FancyBboxPatch((x, node.y - node.box_h / 2), w, node.box_h,
                                    boxstyle="round,pad=0,rounding_size=0.08",
                                    fc=style["fc"], ec=style["ec"], lw=style["lw"], zorder=3))
        centered = node.level == 0
        ax.text(x + w / 2 if centered else x + PAD_X, node.y, "\n".join(node.lines),
                ha="center" if centered else "left", va="center", fontsize=fs, color=style["tc"],
                fontweight=style["weight"], linespacing=LINE_SPACING, zorder=4)
        if node.level == 1:
            main = node.rank == "主"
            ax.text(x + 0.04, node.y + node.box_h / 2 + 0.05, "主要矛盾" if main else "次要因素",
                    ha="left", va="bottom", fontsize=11.5, fontweight="bold", color=BLUE if main else SLATE)

    draw(root)

    cursor -= root.span + legend_h / 2 + 0.08
    legend = [(BLUE, BLUE, 1.2, "主要矛盾"), ("#E2E8F0", SLATE, 1.2, "次要因素"), ("white", AMBER, 2.4, "★ 核心驱动因素")]
    lx = MARGIN_X
    for fc, ec, lw, label in legend:
        ax.add_patch(Rectangle((lx, cursor - 0.08), 0.26, 0.16, fc=fc, ec=ec, lw=lw))
        ax.text(lx + 0.36, cursor, label, ha="left", va="center", fontsize=legend_fs, color=MUTED_INK)
        lx += 0.36 + text_units(label) * legend_fs / 72 + 0.45
    cursor -= legend_h / 2
    if note_lines:
        ax.text(MARGIN_X, cursor, "\n".join(note_lines), ha="left", va="top", fontsize=note_fs,
                color=SLATE, linespacing=1.45)

    out.parent.mkdir(parents=True, exist_ok=True)
    fig.savefig(out, dpi=150, facecolor="white")
    plt.close(fig)
    log.info("已保存 %s（%d 个节点，宽 %.0f × 高 %.1f 英寸，字体 %s）", out, count(root), CANVAS_W, canvas_h, font)
    return out


def main() -> None:
    parser = argparse.ArgumentParser(description="把一棵写成 JSON 的驱动树画成分层逻辑图")
    parser.add_argument("spec", type=Path, help="树的 JSON 文件")
    parser.add_argument("out", type=Path, help="输出图片路径，.png 或 .svg")
    args = parser.parse_args()
    logging.basicConfig(level=logging.INFO, format="%(levelname)s %(message)s")
    spec = json.loads(args.spec.read_text(encoding="utf-8"))
    draw_logic_map(spec, args.out)


if __name__ == "__main__":
    main()
