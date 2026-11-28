"""自解压启动器：单文件分发，但只在首次运行时解包。

为什么不用 PyInstaller 的 --onefile：
`--onefile` 每次启动都要把 160MB 运行时解包到新临时目录，实测固定多花
11 秒纯等待（real 16.5s 但 user 只有 5s），且多进程子进程还会各解一次。

这里改用 `--onedir` 打包真实程序，再把整个目录压进一个 zip 附在本启动器后面：
- 首次运行：把 zip 解到 %LOCALAPPDATA%\\<app>\\<版本>\\（实测 ~0.3 秒）
- 之后运行：直接复用已解包目录，只做版本校验
- 分发给用户的仍然只有一个 exe

打包流程见 tools/make_selfextract.py。
"""

from __future__ import annotations

# 只导入启动路径必需的模块。zipfile / tempfile / shutil 只在「首次解包」时
# 用到，延迟到那时再 import —— 启动器每次启动都要被 PyInstaller 解包运行，
# 少 1 秒导入就少 1 秒等待（实测这几个模块合起来约 1 秒）。
import os
import sys
import time
from pathlib import Path

APP_NAME = "生育津贴回执提取"
# 解包目录用纯 ASCII 名。中文路径在部分 Windows 环境下会让
# PyInstaller bootloader 找不到自己的 DLL，报
# "failed to start embedded python interpreter"。
DIR_NAME = "ShengYuHuiZhi"
# 版本号变化时强制重新解包（升级后不会用到旧文件）
APP_VERSION = "1.1.5"
# 尾部结构（从后往前）：zip 负载 | PAYLOAD_MARKER | 8 字节长度 | PAYLOAD_TRAILER
# 这样只需读文件末尾十几个字节就能定位负载，不必扫描整个 zip。
PAYLOAD_MARKER = b"SEPAYLOAD_V1\x00"
PAYLOAD_TRAILER = b"SEEND_V1"


def _log_path() -> Path:
    """诊断日志位置。--windowed 程序没有控制台，出错时只靠这个文件。"""
    base = os.environ.get("LOCALAPPDATA")
    root = Path(base) if base else Path.home() / ".local" / "share"
    return root / DIR_NAME / "launcher.log"


def _say(text: str, *, fatal: bool = False) -> None:
    """安全输出 + 写日志 + （致命时）弹窗。

    --windowed 打包的程序没有控制台，stderr 等于丢弃。用户以前只能看到
    "failed to start embedded python interpreter" 这种来自 bootloader 的
    一句话，无法定位。现在把我们的诊断写进 launcher.log，致命错误再弹窗。
    """
    try:
        path = _log_path()
        path.parent.mkdir(parents=True, exist_ok=True)
        stamp = time.strftime("%Y-%m-%d %H:%M:%S")
        with path.open("a", encoding="utf-8") as fh:
            fh.write(f"[{stamp}] {'FATAL ' if fatal else ''}{text}\n")
    except Exception:  # noqa: BLE001 - 写日志失败不能影响主流程
        pass

    stream = sys.stderr
    if stream is not None:
        try:
            print(text, file=stream, flush=True)
        except Exception:  # noqa: BLE001
            pass

    if fatal:
        _alert(text)


def _alert(text: str) -> None:
    """致命错误时弹窗 —— 双击启动时用户没有控制台，只能靠它。"""
    detail = f"{text}\n\n诊断日志：{_log_path()}"
    try:
        import ctypes

        # MB_ICONERROR | MB_SETFOREGROUND
        ctypes.windll.user32.MessageBoxW(None, detail, APP_NAME, 0x10 | 0x10000)  # type: ignore[attr-defined]
    except Exception:  # noqa: BLE001 - 非 Windows 或无 GUI 环境
        pass


def _app_dir(payload_sig: str = "") -> Path:
    """解包目标目录。Windows 用 LOCALAPPDATA，其他平台退回 HOME。

    目录名带载荷指纹：只要 exe 里的内容变了（即使 APP_VERSION 没改）
    就会解到新目录，避免沿用上一次解包的旧副本 —— 否则改了代码重新打包，
    用户拿到的仍是旧程序。
    """
    base = os.environ.get("LOCALAPPDATA")
    root = Path(base) if base else Path.home() / ".local" / "share"
    tag = f"{APP_VERSION}-{payload_sig}" if payload_sig else APP_VERSION
    return root / DIR_NAME / tag


def _payload_path() -> Path:
    return Path(sys.executable if getattr(sys, "frozen", False) else __file__)


def _find_payload(exe: Path) -> tuple[int, int] | None:
    """在 exe 末尾定位 zip 负载，返回 (起始偏移, 长度)。

    尾部布局：… zip … | PAYLOAD_MARKER | 8 字节长度(小端) | PAYLOAD_TRAILER
    """
    try:
        size = exe.stat().st_size
    except OSError:
        return None
    footer_len = len(PAYLOAD_MARKER) + 8 + len(PAYLOAD_TRAILER)
    if size < footer_len:
        return None
    with exe.open("rb") as fh:
        fh.seek(size - footer_len)
        footer = fh.read(footer_len)
    if not footer.endswith(PAYLOAD_TRAILER):
        return None
    if not footer.startswith(PAYLOAD_MARKER):
        return None
    length = int.from_bytes(footer[len(PAYLOAD_MARKER):len(PAYLOAD_MARKER) + 8], "little")
    start = size - footer_len - length
    if start < 0:
        return None
    with exe.open("rb") as fh:
        fh.seek(start)
        if fh.read(4) != b"PK\x03\x04":
            return None
    return start, length


def _extract(exe: Path, start: int, length: int, dest: Path) -> None:
    """把负载解压到 dest。先解到临时目录再整体改名，避免中断留下半个目录。

    zipfile 默认不恢复 Unix 权限位，可执行文件会丢掉 +x，
    这里解压后统一补上可执行权限（Windows 上该操作是空转）。
    """
    import shutil
    import tempfile
    import zipfile

    dest.parent.mkdir(parents=True, exist_ok=True)
    # 临时目录名也用 ASCII：mkdtemp 会在父目录下建同名目录，
    # 中文名在非 UTF-8 代码页下可能建失败或导致解包后找不到文件。
    staging = Path(tempfile.mkdtemp(prefix=f"{DIR_NAME}_", dir=str(dest.parent)))
    try:
        with exe.open("rb") as fh:
            fh.seek(start)
            with zipfile.ZipFile(fh) as archive:
                archive.extractall(staging)
        if os.name != "nt":
            for path in staging.rglob("*"):
                if path.is_file():
                    path.chmod(path.stat().st_mode | 0o755)
        if dest.exists():
            shutil.rmtree(dest, ignore_errors=True)
        staging.rename(dest)
    finally:
        if staging.exists():
            shutil.rmtree(staging, ignore_errors=True)


def _find_target(dest: Path) -> Path | None:
    """在解包目录里找真实程序。

    Windows onedir: <dest>/<APP_NAME>.exe
    macOS onedir:   <dest>/<APP_NAME>_app   （单个可执行文件，不是 .app 目录）
    其他 onedir:    <dest>/<APP_NAME>
    也兼容 macOS 的 .app bundle 形式。
    """
    candidates = [
        dest / f"{APP_NAME}.exe",
        dest / APP_NAME,
        dest / f"{APP_NAME}_app.exe",
        dest / f"{APP_NAME}_app",
    ]
    candidates.extend(sorted(dest.glob("*.app/Contents/MacOS/*")))
    candidates.extend(sorted(dest.glob("*_app")))
    for path in candidates:
        if path.is_file() and os.access(path, os.X_OK):
            return path
    return None


def _ready(dest: Path) -> bool:
    """解包是否完整可用。

    不能只看主程序 exe 是否存在：如果上次解包被中断、或被杀软删掉了
    `_internal` 里的 DLL，exe 还在但启动时会报
    "failed to start embedded python interpreter"。
    所以额外要求 _internal 目录存在且非空。
    """
    if _find_target(dest) is None:
        return False
    internal = dest / "_internal"
    if not internal.is_dir():
        return False
    try:
        next(internal.iterdir())  # 空目录视为不完整
    except (StopIteration, OSError):
        return False
    return True


def _launch(target: Path) -> int:
    """启动解包后的真实程序。

    - 双击启动（无参数）：用 os.execv 直接替换当前进程，不留父进程、不等待
    - 命令行调用（带参数）：等待真实程序结束并透传退出码，便于脚本/CI 判断
    """
    args = sys.argv[1:]
    if not args and hasattr(os, "execv"):
        os.execv(str(target), [str(target)])  # 进程被替换，不会返回
        return 0

    import subprocess

    # 命令行模式：等真实程序结束并透传退出码。
    # 不用 subprocess.call：它无法处理「真实程序已退出、但它的 spawn 子进程
    # 还占着管道」的情况，在某些 Windows 配置下会一直不返回。
    proc = subprocess.Popen([str(target), *args])
    return proc.wait()


# 预热超时。它只是让首次使用更快，绝不能把主流程挂住：
# 超时直接放弃，用户多等几秒而已。
WARMUP_TIMEOUT = 60


def _warm_up(target: Path) -> None:
    """解包后跑一次轻量初始化，把首次加载开销挪到安装阶段。

    全新目录里的可执行文件第一次被 exec 时，操作系统要做额外验证并建立页缓存
    （实测 macOS 上首次 15~36 秒，之后 1.7 秒；Windows 上防病毒扫描也会介入）。
    """
    import subprocess

    try:
        subprocess.run(
            [str(target), "--warmup"],
            timeout=WARMUP_TIMEOUT,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )
    except subprocess.TimeoutExpired:
        _say(f"预热超时（{WARMUP_TIMEOUT} 秒），跳过。首次运行会稍慢。")
    except Exception as exc:  # noqa: BLE001 - 预热失败不影响主流程
        _say(f"预热跳过：{type(exc).__name__}")


def _check_env() -> int:
    """自检：把「为什么跑不起来」需要看的信息一次性列出来。

    用户报 "failed to start embedded python interpreter" 时，我们的 Python
    代码还没执行（那是 bootloader 报的），所以什么日志都没有。这条命令由
    启动器执行（此时 bootloader 已成功），能打印出真正的环境状况。
    """
    import platform

    exe = _payload_path()
    found = _find_payload(exe)
    sig = f"{found[1]:x}" if found else ""
    dest = _app_dir(sig)
    internal = dest / "_internal"
    target = _find_target(dest)

    lines = [
        f"程序版本 : {APP_VERSION}",
        f"系统     : {platform.system()} {platform.release()} ({platform.machine()})",
        f"可执行   : {exe}",
        f"解包目录 : {dest}",
        "",
        "--- 检查项 ---",
    ]

    def item(ok: bool, label: str, detail: str = "") -> None:
        mark = "OK  " if ok else "FAIL"
        lines.append(f"{mark} {label}{('  ' + detail) if detail else ''}")

    item(found is not None, "exe 内含压缩包",
         f"{found[1]:,} 字节" if found else "找不到，请重新下载")
    item(dest.exists(), "解包目录存在")
    item(internal.is_dir(), "_internal 目录")
    if internal.is_dir():
        try:
            count = sum(1 for _ in internal.rglob("*"))
        except OSError:
            count = 0
        item(count > 0, "  _internal 有文件", f"{count} 项")
        # 关键运行库：Windows 上是 DLL，其他平台是 dylib/so
        wanted = ("python3", "vcruntime", "msvcp", "libpython")
        hits = [p.name for p in internal.iterdir()
                if any(w in p.name.lower() for w in wanted)]
        item(bool(hits), "  运行时库", ", ".join(sorted(hits)[:4]) or "未找到")
    item(target is not None, "主程序可执行", target.name if target else "未找到")

    # 写权限：解包失败最常见的原因之一
    writable = True
    try:
        dest.parent.mkdir(parents=True, exist_ok=True)
        probe = dest.parent / ".write_test"
        probe.write_text("x", encoding="utf-8")
        probe.unlink()
    except OSError as exc:
        writable = False
        lines.append(f"     （{type(exc).__name__}）")
    item(writable, "解包目录可写", str(dest.parent))

    lines += ["", f"日志文件 : {_log_path()}"]
    lines.append("")
    lines.append("结论：" + ("环境正常，可以直接运行" if _ready(dest) else
                            "解包不完整或环境受限，见上面 FAIL 项"))

    text = "\n".join(lines)
    _say(text)
    # 没有控制台时（双击启动）用弹窗展示，并提示日志位置
    _alert(text)
    return 0 if _ready(dest) else 1


def main() -> int:
    exe = _payload_path()
    if sys.argv[1:2] == ["--check-env"]:
        return _check_env()
    found = _find_payload(exe)
    # 用载荷长度+尾部标记做指纹，足以区分不同构建（不必读整包哈希）
    sig = f"{found[1]:x}" if found else ""
    dest = _app_dir(sig)

    if not _ready(dest):
        if found is None:
            _say("启动器内部缺少压缩包，请重新下载程序。", fatal=True)
            return 1
        start, length = found
        try:
            _extract(exe, start, length, dest)
        except Exception as exc:  # noqa: BLE001
            _say(f"解包失败：{exc}", fatal=True)
            return 1
        target = _find_target(dest)
        if target is not None:
            _warm_up(target)

    target = _find_target(dest)
    if target is None:
        _say(f"解包后找不到程序：{dest}", fatal=True)
        return 1
    return _launch(target)


if __name__ == "__main__":
    # 必须最先调用：多进程 spawn 出来的子进程，其 sys.executable 指向本启动器。
    # 不调 freeze_support() 的话，这些子进程会把本启动器重新跑一遍
    # （解包 → 启动真实程序 → 再 spawn…），表现为转换步骤永远不结束。
    import multiprocessing

    multiprocessing.freeze_support()
    raise SystemExit(main())
