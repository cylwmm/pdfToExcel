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
from pathlib import Path

from console import emit as _emit

# 判定结果
_PASS = "OK"
_FAIL = "FAIL"
_WARN = "WARN"


def _report(name: str, level: str, detail: str) -> None:
    _emit(f"{name:<12} {level:<4} {detail}")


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


def _check_batch() -> bool:
    try:
        from batch import DEFAULT_WORKERS

        _report("batch", _PASS, f"workers={DEFAULT_WORKERS}")
        return True
    except Exception as exc:  # noqa: BLE001
        _report("batch", _FAIL, _trace(exc))
        return False


def _check_ocr() -> bool:
    try:
        import extractor

        engine = extractor._get_ocr_engine()
        _report("ocr", _PASS, type(engine).__name__)
        return True
    except Exception as exc:  # noqa: BLE001
        _report("ocr", _FAIL, _trace(exc))
        return False


def _check_pdfium(target: Path) -> bool:
    try:
        import pypdfium2

        document = pypdfium2.PdfDocument(str(target))
        try:
            pages = len(document)
        finally:
            document.close()
        _report("pdfium", _PASS, f"pages={pages}")
        return True
    except Exception as exc:  # noqa: BLE001
        _report("pdfium", _FAIL, _trace(exc))
        return False


def _check_extract(target: Path) -> bool:
    """跑一次真实提取，覆盖「渲染 → OCR → 取值」整条链路。"""
    try:
        from extractor import extract_fields

        fields = extract_fields(target)
        filled = sum(1 for value in fields.values() if value)
        _report("extract", _PASS, f"{filled}/{len(fields)} fields")
        return True
    except Exception as exc:  # noqa: BLE001
        _report("extract", _FAIL, _trace(exc))
        return False


def _check_tkdnd_data() -> bool:
    """tkdnd 的二进制与 tcl 脚本是否随包带上了 —— 这才是打包完整性问题。"""
    try:
        import tkinterdnd2

        base = Path(tkinterdnd2.__file__).parent / "tkdnd"
        if not base.is_dir():
            _report("tkdnd-data", _FAIL, f"missing dir: {base}")
            return False
        system = platform.system()
        prefix = {"Windows": "win", "Darwin": "osx"}.get(system, "linux")
        candidates = [p for p in base.iterdir() if p.is_dir() and p.name.startswith(prefix)]
        if not candidates:
            _report("tkdnd-data", _FAIL, f"no {prefix}* payload under {base}")
            return False
        with_binary = [
            p for p in candidates
            if any(p.glob("*.dll")) or any(p.glob("*.dylib")) or any(p.glob("*.so"))
        ]
        if not with_binary:
            _report("tkdnd-data", _FAIL, f"no tkdnd binary in {[p.name for p in candidates]}")
            return False
        _report("tkdnd-data", _PASS, ", ".join(sorted(p.name for p in with_binary)))
        return True
    except Exception as exc:  # noqa: BLE001
        _report("tkdnd-data", _FAIL, _trace(exc))
        return False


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


def _check_window() -> bool:
    """尽力而为：能否真的创建窗口。失败只 WARN，因为可能没有桌面会话。"""
    with tempfile.TemporaryDirectory() as tmp:
        result = Path(tmp) / "tk.txt"
        try:
            ctx = multiprocessing.get_context("spawn")
            proc = ctx.Process(target=_tk_probe_worker, args=(str(result),))
            proc.start()
        except Exception as exc:  # noqa: BLE001
            _report("window", _WARN, f"cannot spawn probe: {_trace(exc)}")
            return True

        proc.join(120)
        if proc.is_alive():
            proc.terminate()
            proc.join(5)
            _report("window", _WARN, "tk probe timed out (no desktop session?)")
            return True

        if not result.exists():
            _report("window", _WARN,
                    f"tk probe died (exitcode={proc.exitcode}); "
                    f"no display/session in this environment")
            return True

        try:
            level, detail = result.read_text(encoding="utf-8").split("\n", 1)
        except (OSError, ValueError) as exc:
            _report("window", _WARN, f"unreadable probe result: {exc}")
            return True

        if level == _PASS:
            _report("window", _PASS, detail)
            return True
        # 有桌面会话却起不来，才是真的打包问题
        _report("window", _FAIL, detail)
        return False


def _check_multiprocess(target: Path) -> bool:
    """单份转换（主进程内），验证各依赖能协同工作。"""
    try:
        from batch import _convert_one

        with tempfile.TemporaryDirectory() as tmp:
            raw = _convert_one(str(target), tmp, False)
            status, message = raw[1], raw[2]
            produced = list(Path(tmp).glob("*.xlsx"))
        ok = status == "ok" and bool(produced)
        _report("convert", _PASS if ok else _FAIL, f"{status}: {message}")
        return ok
    except Exception as exc:  # noqa: BLE001
        _report("convert", _FAIL, _trace(exc))
        return False


def _check_pool(target: Path) -> bool:
    """进程池路径：冻结后 spawn 子进程要能独立导入模块。"""
    try:
        from batch import convert_many

        with tempfile.TemporaryDirectory() as tmp:
            results = convert_many([target], Path(tmp), workers=2)
            produced = list(Path(tmp).glob("*.xlsx"))
        ok = len(results) == 1 and results[0].status == "ok" and bool(produced)
        _report("processpool", _PASS if ok else _FAIL,
                f"{len(results)} results, {len(produced)} files")
        return ok
    except Exception as exc:  # noqa: BLE001
        _report("processpool", _FAIL, _trace(exc))
        return False


# --------------------------------------------------------------------------- #
# 入口
# --------------------------------------------------------------------------- #


def run() -> int:
    args = [a for a in sys.argv[1:] if a != "--selftest"]
    if not args:
        _emit("usage: <program> --selftest <path-to-receipt.pdf>")
        return 2
    target = Path(args[0])
    if not target.is_file():
        _emit(f"PDF not found: {target}")
        return 2

    _check_platform()
    checks = [
        _check_batch(),
        _check_ocr(),
        _check_pdfium(target),
        _check_extract(target),
        _check_tkdnd_data(),
        _check_multiprocess(target),
        _check_pool(target),
        _check_window(),  # 放最后：最可能让进程消失，别影响前面结论
    ]
    ok = all(checks)
    _emit("SELFTEST " + ("PASS" if ok else "FAIL"))
    return 0 if ok else 1
