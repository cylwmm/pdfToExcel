"""打包自检：确认 OCR、PDF 渲染、拖放、多进程在冻结环境里都可用。

用法：
    <exe> --selftest <某个回执.pdf>

任何一项 FAIL 都说明打包漏了对应依赖或平台不匹配。
"""

from __future__ import annotations

import platform
import sys
import tempfile
from pathlib import Path

from console import emit as _emit


def _report(name: str, ok: bool, detail: str) -> bool:
    _emit(f"{name:<12} {'OK  ' if ok else 'FAIL'} {detail}")
    return ok


def _trace(exc: BaseException) -> str:
    """把异常转成字符串，避免 traceback 里有中文路径时再次编码失败。"""
    return f"{type(exc).__name__}: {exc}"


def _check_platform() -> bool:
    system = platform.system()
    machine = platform.machine()
    _emit(f"{'platform':<12} {'':4} {system} {machine}  (python {platform.python_version()})")
    return True


def _check_batch() -> bool:
    try:
        from batch import DEFAULT_WORKERS
        return _report("batch", True, f"workers={DEFAULT_WORKERS}")
    except Exception as exc:  # noqa: BLE001
        return _report("batch", False, _trace(exc))


def _check_ocr() -> bool:
    try:
        import extractor

        engine = extractor._get_ocr_engine()
        return _report("ocr", True, type(engine).__name__)
    except Exception as exc:  # noqa: BLE001
        return _report("ocr", False, _trace(exc))


def _check_pdfium(target: Path) -> bool:
    try:
        import pypdfium2

        document = pypdfium2.PdfDocument(str(target))
        try:
            pages = len(document)
        finally:
            document.close()
        return _report("pdfium", True, f"pages={pages}")
    except Exception as exc:  # noqa: BLE001
        return _report("pdfium", False, _trace(exc))


def _check_extract(target: Path) -> bool:
    """跑一次真实提取，覆盖「渲染 → OCR → 取值」整条链路。"""
    try:
        from extractor import extract_fields

        fields = extract_fields(target)
        filled = sum(1 for value in fields.values() if value)
        return _report("extract", True, f"{filled}/{len(fields)} fields")
    except Exception as exc:  # noqa: BLE001
        return _report("extract", False, _trace(exc))


def _check_dnd() -> bool:
    try:
        import gui

        klass = gui._base_tk_class()
        module = f"{klass.__module__}.{klass.__name__}"
        if "tkinterdnd2" not in module:
            return _report("dnd", False, f"fallback to {module}, drag & drop unavailable")
        root = klass()
        try:
            root.withdraw()
        finally:
            root.destroy()
        return _report("dnd", True, module)
    except Exception as exc:  # noqa: BLE001
        return _report("dnd", False, _trace(exc))


def _check_multiprocess(target: Path) -> bool:
    """单份转换（不走进程池），验证子进程里各依赖可用。"""
    try:
        from batch import _convert_one

        with tempfile.TemporaryDirectory() as tmp:
            raw = _convert_one(str(target), tmp, False)
            status, message = raw[1], raw[2]
            produced = list(Path(tmp).glob("*.xlsx"))
        ok = status == "ok" and bool(produced)
        return _report("multiproc", ok, f"{status}: {message}")
    except Exception as exc:  # noqa: BLE001
        return _report("multiproc", False, _trace(exc))


def _check_pool(target: Path) -> bool:
    """进程池路径：冻结后 spawn 子进程要能独立导入模块。"""
    try:
        from batch import convert_many

        with tempfile.TemporaryDirectory() as tmp:
            results = convert_many([target], Path(tmp), workers=2)
            produced = list(Path(tmp).glob("*.xlsx"))
        ok = len(results) == 1 and results[0].status == "ok" and bool(produced)
        return _report("processpool", ok, f"{len(results)} results, {len(produced)} files")
    except Exception as exc:  # noqa: BLE001
        return _report("processpool", False, _trace(exc))


def run() -> int:
    args = [a for a in sys.argv[1:] if a != "--selftest"]
    if not args:
        _emit("usage: <program> --selftest <path-to-receipt.pdf>")
        return 2
    target = Path(args[0])
    if not target.is_file():
        _emit(f"PDF not found: {target}")
        return 2

    _emit(f"frozen = {getattr(sys, 'frozen', False)}")
    checks = [
        _check_platform(),
        _check_batch(),
        _check_ocr(),
        _check_pdfium(target),
        _check_extract(target),
        _check_dnd(),
        _check_multiprocess(target),
        _check_pool(target),
    ]
    ok = all(checks)
    _emit("SELFTEST " + ("PASS" if ok else "FAIL"))
    return 0 if ok else 1
