"""控制台输出：保证在 Windows 的 cp1252 / cp936 代码页下也不会因中文崩溃。

Windows 控制台（尤其 CI 里的 PowerShell）默认编码可能不是 UTF-8，
直接 print 中文会抛 UnicodeEncodeError 并中断整个流程。
这里统一走 `emit()`：优先尝试切到 UTF-8，切不动就把不可编码字符降级成 '?'。
"""

from __future__ import annotations

import sys

_reconfigured = False


def _reconfigure_streams() -> None:
    """尽量把 stdout/stderr 切到 UTF-8（Python 3.7+ 支持 reconfigure）。"""
    global _reconfigured
    if _reconfigured:
        return
    _reconfigured = True
    for stream in (sys.stdout, sys.stderr):
        reconfigure = getattr(stream, "reconfigure", None)
        if reconfigure is None:
            continue
        try:
            reconfigure(encoding="utf-8", errors="replace")
        except Exception:  # noqa: BLE001 - 某些被重定向的流不支持
            pass


def emit(text: str = "", *, end: str = "\n", stream=None) -> None:
    """安全打印：任何编码环境都不会抛异常。"""
    _reconfigure_streams()
    target = stream if stream is not None else sys.stdout
    try:
        print(text, end=end, file=target, flush=True)
    except UnicodeEncodeError:
        encoding = getattr(target, "encoding", None) or "ascii"
        safe = text.encode(encoding, "replace").decode(encoding, "replace")
        try:
            print(safe, end=end, file=target, flush=True)
        except Exception:  # noqa: BLE001 - 最后兜底：绝不因输出而失败
            pass
    except Exception:  # noqa: BLE001 - 管道已关闭等情况
        pass


def emit_err(text: str = "", *, end: str = "\n") -> None:
    emit(text, end=end, stream=sys.stderr)
