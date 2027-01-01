#!/usr/bin/env python3
"""earnings.xlsx 重算 QA：用 LibreOffice（默认，headless）或 Microsoft Excel（AppleScript）重算公式，
回读隐藏表 `_qa` 登记的关键格（三情景逐年 收入/归母/EPS/现金/平衡校验），与引擎期望值逐格对账。

金标准 = 打开即算、无 #REF!/#NAME?、关键格与引擎一致（相对误差 ≤1e-6 或绝对 ≤1e-6）。

用法：
    python3 excel_recalc_qa.py --xlsx {REPORT_DIR}/earnings.xlsx            # LibreOffice
    python3 excel_recalc_qa.py --xlsx {REPORT_DIR}/earnings.xlsx --engine excel
退出码：0 全对；1 有不一致/错误值；2 无可用重算引擎
"""

from __future__ import annotations

import argparse
import ctypes
import logging
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

from openpyxl import load_workbook

logger = logging.getLogger("excel_qa")
SOFFICE = "/Applications/LibreOffice.app/Contents/MacOS/soffice"
MACOS_SOFFICE_MACH_SERVICES = (
    "com.apple.coreservices.launchservicesd",
    "com.apple.windowserver.active",
)


def _ensure_macos_soffice_allowed() -> None:
    """macOS Seatbelt 沙箱预检：拦截会导致 LibreOffice HIServices SIGABRT 崩溃弹窗的受限环境。"""
    if sys.platform != "darwin":
        return
    libc = ctypes.CDLL("/usr/lib/libSystem.B.dylib")
    bootstrap_port = ctypes.c_uint.in_dll(libc, "bootstrap_port").value
    mach_task_self = ctypes.c_uint.in_dll(libc, "mach_task_self_").value
    bootstrap_look_up = libc.bootstrap_look_up
    bootstrap_look_up.argtypes = [ctypes.c_uint, ctypes.c_char_p, ctypes.POINTER(ctypes.c_uint)]
    bootstrap_look_up.restype = ctypes.c_int
    mach_port_deallocate = libc.mach_port_deallocate
    mach_port_deallocate.argtypes = [ctypes.c_uint, ctypes.c_uint]
    mach_port_deallocate.restype = ctypes.c_int

    blocked: list[str] = []
    for svc in MACOS_SOFFICE_MACH_SERVICES:
        port = ctypes.c_uint(0)
        kr = bootstrap_look_up(bootstrap_port, svc.encode("utf-8"), ctypes.byref(port))
        if kr == 0:
            if port.value:
                mach_port_deallocate(mach_task_self, port.value)
        else:
            blocked.append(f"{svc} (kr={kr})")
    if blocked:
        detail = ", ".join(blocked)
        raise RuntimeError(
            f"检测到受限 macOS 沙箱（Mach 服务不可达：{detail}）。"
            "在此环境下拉起 LibreOffice soffice 会触发 HIServices::_RegisterApplication SIGABRT 崩溃弹窗，已拦截执行。"
            '请在沙箱外执行（例如 Codex 传 sandbox_permissions="require_escalated"）。'
        )


def recalc_libreoffice(src: Path) -> Path:
    if not Path(SOFFICE).exists() and not shutil.which("soffice"):
        raise RuntimeError("未找到 LibreOffice（soffice）")
    _ensure_macos_soffice_allowed()
    exe = SOFFICE if Path(SOFFICE).exists() else "soffice"
    outdir = Path(tempfile.mkdtemp(prefix="em_qa_"))
    cmd = [exe, f"-env:UserInstallation={(outdir / 'profile').as_uri()}", "--headless", "--norestore", "--calc", "--convert-to", "xlsx:Calc MS Excel 2007 XML", "--outdir", str(outdir), str(src)]
    logger.info("LibreOffice 重算：%s", " ".join(cmd))
    p = subprocess.run(cmd, capture_output=True, text=True, timeout=300)
    if p.returncode != 0:
        raise RuntimeError(f"soffice 失败: {p.stderr[-500:]}")
    out = outdir / src.name
    if not out.exists():
        cands = list(outdir.glob("*.xlsx"))
        if not cands:
            raise RuntimeError(f"soffice 未产出文件: {p.stdout[-300:]} {p.stderr[-300:]}")
        out = cands[0]
    return out


def recalc_excel(src: Path) -> Path:
    # Excel AppleScript 对含中文/空格的 vault 路径不稳定（-50 参数错误）：先复制到 ASCII 临时路径再打开
    outdir = Path(tempfile.mkdtemp(prefix="em_qa_xl_"))
    ascii_src = outdir / "src.xlsx"
    shutil.copyfile(src, ascii_src)
    src = ascii_src
    out = outdir / "recalc.xlsx"
    script = f'''
set inPath to POSIX file "{src}"
set outHFS to (POSIX file "{out}") as text
tell application "Microsoft Excel"
    set wb to open workbook workbook file name (inPath as text)
    calculate
    save workbook as wb filename outHFS file format Excel XML file format with overwrite
    close wb saving no
end tell
'''
    p = subprocess.run(["osascript", "-e", script], capture_output=True, text=True, timeout=300)
    if p.returncode != 0 or not out.exists():
        raise RuntimeError(f"Excel AppleScript 失败: {p.stderr[-500:]}")
    return out


def compare(recalced: Path, tol: float) -> tuple[int, int, list[str]]:
    wb = load_workbook(recalced, data_only=True)
    if "_qa" not in wb.sheetnames:
        raise RuntimeError("工作簿无 _qa 表")
    qa = wb["_qa"]
    rows = list(qa.iter_rows(min_row=2, values_only=True))
    bad: list[str] = [] if rows else ["工作簿没有登记校验格"]
    n_ok = 0
    for label, sheet, cell, expected in rows:
        if sheet not in wb.sheetnames:
            bad.append(f"{label}: 缺表 {sheet}")
            continue
        v = wb[sheet][cell].value
        if v is None or isinstance(v, str):
            bad.append(f"{label} {sheet}!{cell}: 得到 {v!r}（未重算/错误值），期望 {expected}")
            continue
        try:
            v = float(v)
            e = float(expected)
        except (TypeError, ValueError):
            bad.append(f"{label}: 非数值 {v!r}")
            continue
        denom = max(abs(e), 1.0)
        if abs(v - e) / denom > tol and abs(v - e) > tol:
            bad.append(f"{label} {sheet}!{cell}: Excel {v:.6f} vs 引擎 {e:.6f}（差 {v - e:+.6f}）")
        else:
            n_ok += 1
    # 全表扫描错误值
    errs = 0
    for ws in wb.worksheets:
        if ws.title == "_qa":
            continue
        for row in ws.iter_rows(values_only=True):
            for v in row:
                if isinstance(v, str) and v.startswith("#") and v.endswith(("!", "?", "A")):
                    errs += 1
    if errs:
        bad.append(f"工作簿含 {errs} 个错误值（#REF!/#NAME?/#DIV/0!/#N/A 等）")
    return n_ok, len(rows), bad


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="earnings.xlsx 重算 QA")
    ap.add_argument("--xlsx", required=True)
    ap.add_argument("--engine", choices=["lo", "excel"], default="lo")
    ap.add_argument("--tol", type=float, default=1e-6)
    ap.add_argument("--keep", action="store_true", help="保留重算后的副本路径打印")
    args = ap.parse_args(argv)
    logging.basicConfig(level=logging.INFO, format="%(levelname)s %(message)s", stream=sys.stdout)
    src = Path(args.xlsx).expanduser().resolve()
    try:
        rec = recalc_excel(src) if args.engine == "excel" else recalc_libreoffice(src)
    except Exception as e:  # noqa: BLE001
        logger.error("重算失败：%s", e)
        return 2
    n_ok, n_all, bad = compare(rec, args.tol)
    logger.info("QA（%s）：%d/%d 关键格一致；重算副本 %s", args.engine, n_ok, n_all, rec if args.keep else "(临时)")
    for b in bad[:60]:
        logger.error("  ✗ %s", b)
    if len(bad) > 60:
        logger.error("  … 共 %d 条不一致", len(bad))
    if not args.keep:
        shutil.rmtree(rec.parent)
    return 0 if not bad else 1


if __name__ == "__main__":
    sys.exit(main())
