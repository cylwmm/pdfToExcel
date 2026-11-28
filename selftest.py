"""打包自检：确认 OCR、PDF 渲染、拖放、多进程在冻结环境里都可用。

用法：
    <exe> --selftest <某个回执.pdf>

检查项分两类：

- 硬性检查（FAIL 会让退出码为 1）：依赖能导入、数据文件在、能真的转换出 Excel。
  这些反映「打包是否完整」，与运行环境无关。
- 尽力而为（WARN 不影响退出码）：实际创建 Tk 窗口。
  在没有桌面会话的环境（CI、服务账户）里 Tk 可能直接崩溃，
  那是环境限制，不代表程序打包有问题。

任何一项 FAIL 都说明打包漏了对应依赖；WARN 只说明当前环境受限。
"""

from __future__ import annotations

import multiprocessing
import platform
import sys
import tempfile
from typing import Tuple
from pathlib import Path

from console import emit as _emit

# 判定结果
_PASS = "OK"
_FAIL = "FAIL"
_WARN = "WARN"


def _run(name: str, check, report) -> bool:
    """执行一项检查并输出一行结论；检查函数返回 (level, detail)。"""
    try:
        level, detail = check()
    except BaseException as exc:  # noqa: BLE001 - 任何异常都只让该项失败
        level, detail = _FAIL, _trace(exc)
    report(name, level, detail)
    return level != _FAIL


def _trace(exc: BaseException) -> str:
    """把异常转成一行文本，避免中文路径等导致再次编码失败。"""
    return f"{type(exc).__name__}: {exc}"


# --------------------------------------------------------------------------- #
# 各项检查
# --------------------------------------------------------------------------- #


def _check_platform() -> bool:
    system = platform.system()
    _emit(
        f"{'platform':<12} {'':4} {system} {platform.machine()}  "
        f"(python {platform.python_version()}, frozen={getattr(sys, 'frozen', False)})"
    )
    return True


def _check_batch():
    try:
        import os

        import extractor
        from batch import DEFAULT_WORKERS

        cores = os.cpu_count() or 1
        # 与 batch.convert_many 的算法保持一致，便于判断「为什么慢」
        intra_single = min(12, max(2, cores - 1))
        return _PASS, (f"cores={cores} workers={DEFAULT_WORKERS} "
                       f"single_intra={intra_single} "
                       f"render_scale={extractor.RENDER_SCALE}")
    except Exception as exc:  # noqa: BLE001
        return _FAIL, _trace(exc)


def _check_ocr():
    try:
        import extractor

        engine = extractor._get_ocr_engine()
        return _PASS, type(engine).__name__
    except Exception as exc:  # noqa: BLE001
        return _FAIL, _trace(exc)


def _check_pdfium(target: Path):
    try:
        import pypdfium2

        document = pypdfium2.PdfDocument(str(target))
        try:
            pages = len(document)
        finally:
            document.close()
        return _PASS, f"pages={pages}"
    except Exception as exc:  # noqa: BLE001
        return _FAIL, _trace(exc)


def _check_extract(target: Path):
    """跑一次真实提取，覆盖「渲染 → OCR → 取值」整条链路。"""
    try:
        from extractor import extract_fields

        fields = extract_fields(target)
        filled = sum(1 for value in fields.values() if value)
        return _PASS, f"{filled}/{len(fields)} fields"
    except Exception as exc:  # noqa: BLE001
        return _FAIL, _trace(exc)


def _check_tkdnd_data():
    """tkdnd 的二进制与 tcl 脚本是否随包带上了 —— 这才是打包完整性问题。"""
    try:
        import tkinterdnd2

        base = Path(tkinterdnd2.__file__).parent / "tkdnd"
        if not base.is_dir():
            return _FAIL, f"missing dir: {base}"
        system = platform.system()
        prefix = {"Windows": "win", "Darwin": "osx"}.get(system, "linux")
        candidates = [p for p in base.iterdir() if p.is_dir() and p.name.startswith(prefix)]
        if not candidates:
            return _FAIL, f"no {prefix}* payload under {base}"
        with_binary = [
            p for p in candidates
            if any(p.glob("*.dll")) or any(p.glob("*.dylib")) or any(p.glob("*.so"))
        ]
        if not with_binary:
            return _FAIL, f"no tkdnd binary in {[p.name for p in candidates]}"
        return _PASS, ", ".join(sorted(p.name for p in with_binary))
    except Exception as exc:  # noqa: BLE001
        return _FAIL, _trace(exc)


def _tk_probe_worker(result_path: str) -> None:
    """子进程里真正创建一次 Tk 窗口，把结论写文件。

    必须在独立进程做：无桌面会话时 Tk 可能让进程直接消失，
    `try/except` 拦不住，会连带把自检主进程带走。
    """
    level, detail = _FAIL, "tk init crashed"
    try:
        import gui

        klass = gui._base_tk_class()
        module = f"{klass.__module__}.{klass.__name__}"
        if "tkinterdnd2" not in module:
            level, detail = _FAIL, f"fallback to {module}, drag & drop unavailable"
        else:
            root = klass()
            try:
                root.withdraw()
            finally:
                root.destroy()
            level, detail = _PASS, module
    except BaseException as exc:  # noqa: BLE001 - 子进程里尽量把原因带出来
        level, detail = _FAIL, _trace(exc)
    try:
        Path(result_path).write_text(f"{level}\n{detail}", encoding="utf-8")
    except OSError:
        pass


def _check_window():
    """尽力而为：能否真的创建窗口。失败只 WARN，因为可能没有桌面会话。"""
    with tempfile.TemporaryDirectory() as tmp:
        result = Path(tmp) / "tk.txt"
        try:
            ctx = multiprocessing.get_context("spawn")
            proc = ctx.Process(target=_tk_probe_worker, args=(str(result),))
            proc.start()
        except Exception as exc:  # noqa: BLE001
            return _WARN, f"cannot spawn probe: {_trace(exc)}"

        proc.join(120)
        if proc.is_alive():
            proc.terminate()
            proc.join(5)
            return _WARN, "tk probe timed out (no desktop session?)"

        if not result.exists():
            return _WARN, (f"tk probe died (exitcode={proc.exitcode}); "
                           f"no display/session in this environment")

        try:
            level, detail = result.read_text(encoding="utf-8").split("\n", 1)
        except (OSError, ValueError) as exc:
            return _WARN, f"unreadable probe result: {exc}"

        if level == _PASS:
            return _PASS, detail
        # 有桌面会话却起不来，才是真的打包问题
        return _FAIL, detail


def _convert_in_temp(target: Path, workers: int, use_processes: bool) -> Tuple:
    """在临时目录里跑一次转换，返回 (结果, 生成的数据行数, 实际写出的文件是否存在)。

    行数与文件存在性必须在临时目录销毁前读出来。
    """
    from batch import convert_many

    with tempfile.TemporaryDirectory() as tmp:
        out = Path(tmp) / "汇总.xlsx"
        results = convert_many([target], out, workers=workers,
                               use_processes=use_processes)
        rows = 0
        if out.is_file():
            from openpyxl import load_workbook

            rows = load_workbook(out).active.max_row - 1
        return results, rows, out.is_file()


def _check_multiprocess(target: Path):
    """主进程内串行转换，验证各依赖能协同工作。"""
    try:
        results, rows, written = _convert_in_temp(target, workers=1, use_processes=False)
        ok = len(results) == 1 and results[0].status == "ok" and rows == 1 and written
        detail = results[0].message if results else "no result"
        return (_PASS if ok else _FAIL), f"{detail}, rows={rows}"
    except Exception as exc:  # noqa: BLE001
        return _FAIL, _trace(exc)


def _check_pool(target: Path):
    """进程池路径：冻结后 spawn 子进程要能独立导入模块。

    输出必须是**文件路径**（汇总成一个 Excel），不能传目录。
    """
    try:
        results, rows, written = _convert_in_temp(target, workers=2, use_processes=True)
        ok = len(results) == 1 and results[0].status == "ok" and rows == 1 and written
        return (_PASS if ok else _FAIL), f"{len(results)} results, rows={rows}"
    except Exception as exc:  # noqa: BLE001
        return _FAIL, _trace(exc)


# --------------------------------------------------------------------------- #
# 入口
# --------------------------------------------------------------------------- #


def run() -> int:
    args = [a for a in sys.argv[1:] if a != "--selftest"]
    if not args:
        _emit("usage: <program> --selftest <path-to-receipt.pdf> [--report <file>]")
        return 2

    target = Path(args[0])
    # 可选：把整份结果同时写进文件。窗口化 exe 从命令行启动时拿不到
    # 控制台输出（GUI 子系统），报告文件是唯一可靠的判据来源。
    report_path: Path | None = None
    if "--report" in args:
        index = args.index("--report")
        if index + 1 < len(args):
            report_path = Path(args[index + 1])

    if not target.is_file():
        _emit(f"PDF not found: {target}")
        return 2

    lines: list[str] = []
    _check_platform()

    def report(name: str, level: str, detail: str) -> None:
        line = f"{name:<12} {level:<4} {detail}"
        _emit(line)
        lines.append(line)

    checks = [
        _run("batch", lambda: _check_batch(), report),
        _run("ocr", lambda: _check_ocr(), report),
        _run("pdfium", lambda: _check_pdfium(target), report),
        _run("extract", lambda: _check_extract(target), report),
        _run("tkdnd-data", lambda: _check_tkdnd_data(), report),
        _run("convert", lambda: _check_multiprocess(target), report),
        _run("processpool", lambda: _check_pool(target), report),
        _run("window", lambda: _check_window(), report),
    ]
    ok = all(checks)
    verdict = "SELFTEST " + ("PASS" if ok else "FAIL")
    _emit(verdict)
    lines.append(verdict)

    if report_path is not None:
        try:
            report_path.write_text("\n".join(lines) + "\n", encoding="utf-8")
        except OSError as exc:
            _emit(f"WARN cannot write report {report_path}: {exc}")
    return 0 if ok else 1
