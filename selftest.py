"""打包自检：确认 OCR、PDF 渲染、拖放、多进程在冻结环境里都可用。

用法：
    <exe> --selftest <某个回执.pdf>

任何一项 FAIL 都说明打包漏了对应依赖或平台不匹配。
"""

from __future__ import annotations

import platform
import sys
import tempfile
import traceback
from pathlib import Path


def _report(name: str, ok: bool, detail: str) -> bool:
    print(f"{name:<12} {'OK  ' if ok else 'FAIL'} {detail}", flush=True)
    return ok


def _check_platform() -> bool:
    system = platform.system()
    machine = platform.machine()
    print(f"{'platform':<12} {'':4} {system} {machine}  (python {platform.python_version()})",
          flush=True)
    if system == "Windows":
        return True
    # 不是 Windows 也不报警 —— 源码运行本来就该能跑；只是提示产物不能给 Windows 用。
    print(f"{'note':<12} {'':4} 当前不是 Windows，此处的可执行文件是 "
          f"{'macOS' if system == 'Darwin' else system} 产物，不能直接在 Windows 上运行。",
          flush=True)
    return True


def _check_batch() -> bool:
    try:
        from batch import DEFAULT_WORKERS
        return _report("batch", True, f"workers={DEFAULT_WORKERS}")
    except Exception as exc:  # noqa: BLE001
        return _report("batch", False, str(exc))


def _check_ocr() -> bool:
    try:
        import extractor

        engine = extractor._get_ocr_engine()
        return _report("ocr", True, type(engine).__name__)
    except Exception as exc:  # noqa: BLE001
        traceback.print_exc()
        return _report("ocr", False, str(exc))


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
        traceback.print_exc()
        return _report("pdfium", False, str(exc))


def _check_extract(target: Path) -> bool:
    """跑一次真实提取，覆盖「渲染 → OCR → 取值」整条链路。"""
    try:
        from extractor import extract_fields

        fields = extract_fields(target)
        filled = sum(1 for value in fields.values() if value)
        return _report("extract", True, f"{filled}/{len(fields)} 个字段")
    except Exception as exc:  # noqa: BLE001
        traceback.print_exc()
        return _report("extract", False, str(exc))


def _check_dnd() -> bool:
    try:
        import gui

        klass = gui._base_tk_class()
        if "tkinterdnd2" not in f"{klass.__module__}":
            return _report("dnd", False, f"回退到 {klass.__module__}.{klass.__name__}，拖放不可用")
        root = klass()
        try:
            root.withdraw()
        finally:
            root.destroy()
        return _report("dnd", True, f"{klass.__module__}.{klass.__name__}")
    except Exception as exc:  # noqa: BLE001
        traceback.print_exc()
        return _report("dnd", False, str(exc))


def _check_multiprocess(target: Path) -> bool:
    """真正起一个子进程跑一次转换 —— Windows 冻结环境下最容易坏的就是这里。"""
    try:
        from batch import _convert_one

        with tempfile.TemporaryDirectory() as tmp:
            raw = _convert_one(str(target), tmp, False)
            _, status, message = raw[0], raw[1], raw[2]
            produced = list(Path(tmp).glob("*.xlsx"))
        ok = status == "ok" and bool(produced)
        return _report("multiproc", ok, f"{status}: {message}")
    except Exception as exc:  # noqa: BLE001
        traceback.print_exc()
        return _report("multiproc", False, str(exc))


def _check_pool(target: Path) -> bool:
    """进程池路径：冻结后 spawn 子进程要能独立导入模块。"""
    try:
        from batch import convert_many

        with tempfile.TemporaryDirectory() as tmp:
            results = convert_many([target], Path(tmp), workers=2)
            produced = list(Path(tmp).glob("*.xlsx"))
        ok = len(results) == 1 and results[0].status == "ok" and bool(produced)
        return _report("processpool", ok, f"{len(results)} 个结果, {len(produced)} 个文件")
    except Exception as exc:  # noqa: BLE001
        traceback.print_exc()
        return _report("processpool", False, str(exc))


def run() -> int:
    args = [a for a in sys.argv[1:] if a != "--selftest"]
    if not args:
        print("用法：<程序> --selftest <某个回执.pdf>", file=sys.stderr)
        return 2
    target = Path(args[0])
    if not target.is_file():
        print(f"找不到 PDF：{target}", file=sys.stderr)
        return 2

    print(f"frozen = {getattr(sys, 'frozen', False)}", flush=True)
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
    print("SELFTEST", "PASS" if ok else "FAIL", flush=True)
    return 0 if ok else 1
