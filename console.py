"""控制台输出：保证在 Windows 下也能看到结果、且不因编码问题崩溃。

Windows 上有两个坑：

1. `--windowed` 打包出来的是 GUI 子系统程序，默认不连接控制台，
   从 cmd 运行时 `print` 没有任何输出。这里用 AttachConsole 挂到父进程
   的控制台；双击启动时没有父控制台，自然就跳过。
2. 控制台代码页可能是 cp1252 / cp936，直接 print 中文会抛
   UnicodeEncodeError 并打断流程。这里优先把流切到 UTF-8，
   切不动就把不可编码字符降级成 '?'。
"""

from __future__ import annotations

import sys

_prepared = False


def _attach_parent_console() -> None:
    """窗口化 exe 从命令行启动时，把输出接回父进程的控制台。"""
    if not sys.platform.startswith("win"):
        return
    if sys.stdout is not None and sys.stderr is not None:
        return
    try:
        import ctypes

        ATTACH_PARENT_PROCESS = -1
        if not ctypes.windll.kernel32.AttachConsole(ATTACH_PARENT_PROCESS):  # type: ignore[attr-defined]
            return
        for name in ("stdout", "stderr"):
            try:
                stream = open("CONOUT$", "w", encoding="utf-8", errors="replace", buffering=1)
            except OSError:
                continue
            setattr(sys, name, stream)
    except Exception:  # noqa: BLE001 - 拿不到控制台就算了，还有报告文件兜底
        pass


def _prepare() -> None:
    global _prepared
    if _prepared:
        return
    _prepared = True
    _attach_parent_console()
    for stream in (sys.stdout, sys.stderr):
        reconfigure = getattr(stream, "reconfigure", None)
        if reconfigure is None:
            continue
        try:
            reconfigure(encoding="utf-8", errors="replace")
        except Exception:  # noqa: BLE001 - 被重定向的流可能不支持
            pass


def emit(text: str = "", *, end: str = "\n", stream=None) -> None:
    """安全打印：任何编码环境都不会抛异常。"""
    _prepare()
    target = stream if stream is not None else sys.stdout
    if target is None:
        return  # 无控制台（双击启动），由调用方写报告文件
    try:
        print(text, end=end, file=target, flush=True)
    except UnicodeEncodeError:
        encoding = getattr(target, "encoding", None) or "ascii"
        safe = text.encode(encoding, "replace").decode(encoding, "replace")
        try:
            print(safe, end=end, file=target, flush=True)
        except Exception:  # noqa: BLE001
            pass
    except Exception:  # noqa: BLE001 - 管道已关闭等情况
        pass


def emit_err(text: str = "", *, end: str = "\n") -> None:
    emit(text, end=end, stream=sys.stderr)
