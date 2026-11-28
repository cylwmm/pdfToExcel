"""打包成「单个 exe + 首次解包」的自解压程序。

做两件事：
1. 用 PyInstaller --onedir 打出真实程序（启动快，多进程不再重复解包）
2. 把这个目录压成 zip，附加到 launcher.py 打出的启动器 exe 末尾

输出的 exe 只有一个，拷到任何机器双击即可：
- 首次运行解包到 %LOCALAPPDATA%\\生育津贴回执提取\\<版本>\\（约 0.3 秒）
- 之后再启动直接复用，无解包开销

用法（在 Windows 上）：
    python tools/make_selfextract.py
产物：
    dist\\生育津贴回执提取.exe
"""

from __future__ import annotations

import os
import shutil
import subprocess
import sys
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
from console import emit  # noqa: E402  统一的安全输出（Windows cp1252 下也不会崩）

APP_NAME = "生育津贴回执提取"
DIST = ROOT / "dist"
WORK = ROOT / "build"


def run(cmd: list[str]) -> None:
    emit("+ " + " ".join(cmd))
    subprocess.run(cmd, cwd=ROOT, check=True)


def build_onedir() -> Path:
    """打包真实程序（onedir）。

    用内部名字避免与最终产物同名；并且强制 --noupx 保证解包后能直接运行。
    """
    inner = f"{APP_NAME}_app"
    run([
        sys.executable, "-m", "PyInstaller",
        "--noconfirm", "--clean", "--onedir", "--windowed",
        # UPX 压缩过的 DLL 常被 Windows 杀软/系统拦下，表现为
        # "failed to start embedded python interpreter"。CI runner 预装了 UPX，
        # PyInstaller 会自动启用，因此必须显式关掉。
        "--noupx",
        "--name", inner,
        "--collect-all", "rapidocr_onnxruntime",
        "--collect-all", "onnxruntime",
        "--collect-all", "pypdfium2",
        "--collect-all", "pypdfium2_raw",
        "--hidden-import", "openpyxl",
        "--hidden-import", "tkinterdnd2",
        "--hidden-import", "selftest",
        "--hidden-import", "console",
        str(ROOT / "main.py"),
    ])
    out = DIST / inner
    if not out.is_dir():
        raise SystemExit(f"打包失败：没有生成 {out}")
    return out


def binary_in(bundle: Path) -> Path:
    """定位 onedir 产物里的主程序可执行文件。

    Windows: <bundle>/<name>.exe
    macOS:   <bundle>.app/Contents/MacOS/<name>
    """
    exe_suffix = ".exe" if os.name == "nt" else ""
    direct = bundle / f"{bundle.name}{exe_suffix}"
    if direct.is_file():
        return direct
    macos_dir = bundle.with_suffix(".app") / "Contents" / "MacOS"
    if macos_dir.is_dir():
        candidates = sorted(p for p in macos_dir.iterdir() if p.is_file())
        if candidates:
            return candidates[0]
    raise SystemExit(f"找不到主程序：{bundle}")


def build_launcher() -> Path:
    """打包启动器（单文件，体积很小）。"""
    run([
        sys.executable, "-m", "PyInstaller",
        "--noconfirm", "--clean", "--onefile", "--windowed",
        "--noupx",  # 同上：启动器本身也不能被 UPX 压缩
        "--name", f"{APP_NAME}_launcher",
        "--distpath", str(DIST / "_launcher"),
        "--workpath", str(WORK / "launcher"),
        "--specpath", str(WORK),
        str(ROOT / "launcher.py"),
    ])
    exe = DIST / "_launcher" / (f"{APP_NAME}_launcher.exe" if os.name == "nt" else f"{APP_NAME}_launcher")
    if not exe.is_file():
        raise SystemExit(f"打包失败：没有生成启动器 {exe}")
    return exe


def attach_payload(launcher: Path, app_dir: Path) -> Path:
    """把 app_dir 压成 zip 附加到启动器末尾。

    尾部布局：… launcher | zip | PAYLOAD_MARKER | 8字节长度 | PAYLOAD_TRAILER
    """
    marker = b"SEPAYLOAD_V1\x00"
    trailer = b"SEEND_V1"
    target = DIST / (f"{APP_NAME}.exe" if os.name == "nt" else APP_NAME)

    zip_path = WORK / "payload.zip"
    emit(f"压缩 {app_dir} …")
    with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED, compresslevel=6) as archive:
        for path in sorted(app_dir.rglob("*")):
            if path.is_file():
                archive.write(path, path.relative_to(app_dir))
    payload_size = zip_path.stat().st_size
    emit(f"压缩包：{payload_size / 1024 / 1024:.0f} MB")

    shutil.copy2(launcher, target)
    with target.open("ab") as dst, zip_path.open("rb") as src:
        shutil.copyfileobj(src, dst)
        dst.write(marker)
        dst.write(payload_size.to_bytes(8, "little"))
        dst.write(trailer)
    size_mb = target.stat().st_size / 1024 / 1024
    emit(f"\n完成：{target}  ({size_mb:.0f} MB)")
    return target


def main() -> int:
    app_dir = build_onedir()
    launcher = build_launcher()
    target = attach_payload(launcher, app_dir)

    # 清理中间产物，只留下最终 exe
    for extra in (DIST / APP_NAME, DIST / "_launcher", WORK / "launcher"):
        shutil.rmtree(extra, ignore_errors=True)

    # 生成校验值：用户下载后可自行核对，也是应对浏览器「危险文件」提示的依据
    import hashlib

    digest = hashlib.sha256()
    with target.open("rb") as fh:
        for chunk in iter(lambda: fh.read(1024 * 1024), b""):
            digest.update(chunk)
    sha = digest.hexdigest()
    (DIST / "SHA256.txt").write_text(
        f"{sha}  {target.name}\n", encoding="utf-8")

    emit(f"\n分发给用户的文件：{target}")
    emit(f"SHA256: {sha}")
    emit("把说明文档一起放到 pkg/ 后压成 zip 即可。")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
