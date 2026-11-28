"""生育津贴回执 PDF → Excel。GUI 入口，也可命令行批量转换。

用法：
    python main.py                            # 打开界面
    python main.py pdf/                       # 汇总到桌面上的一个 Excel
    python main.py pdf/ -o 汇总.xlsx           # 指定输出文件
    python main.py pdf/ -o 汇总.xlsx -j 8      # 指定并发进程数

多个 PDF 的数据会写进同一个 Excel 的同一个工作表，一行一个 PDF。
"""

from __future__ import annotations

import multiprocessing
import sys
from pathlib import Path

from console import emit, emit_err


def collect_pdfs(inputs: list[Path]) -> list[Path]:
    """展开目录、过滤非 PDF、按路径去重。"""
    seen: set[Path] = set()
    paths: list[Path] = []
    for item in inputs:
        candidates = sorted(item.glob("*.pdf")) if item.is_dir() else [item]
        for path in candidates:
            if path.suffix.lower() != ".pdf":
                if item.is_file():
                    emit_err(f"跳过（不是 PDF）：{path}")
                continue
            resolved = path.resolve()
            if resolved in seen:
                continue
            seen.add(resolved)
            paths.append(path)
    return paths


def _run_cli(argv: list[str]) -> int:
    import argparse
    import time

    from batch import DEFAULT_WORKERS, Progress, convert_many
    from gui import default_output_file

    parser = argparse.ArgumentParser(
        description="把多个 PDF 首页的字段汇总到一个 Excel（一行一个 PDF）"
    )
    parser.add_argument("pdfs", nargs="+", type=Path, help="PDF 文件或目录")
    parser.add_argument(
        "-o", "--output", type=Path, default=None,
        help="汇总 Excel 的输出路径，默认 桌面/生育津贴回执汇总.xlsx",
    )
    parser.add_argument(
        "-j", "--jobs", type=int, default=DEFAULT_WORKERS,
        help=f"并行进程数，默认 {DEFAULT_WORKERS}（按 CPU 核数）",
    )
    args = parser.parse_args(argv)

    paths = collect_pdfs(args.pdfs)
    if not paths:
        emit_err("没有可转换的 PDF。")
        return 2

    output = args.output or default_output_file()
    total = len(paths)
    emit(f"共 {total} 个 PDF，并发 {args.jobs}，输出到 {output}")

    def on_progress(progress: Progress) -> None:
        emit(
            f"\r[{progress.done}/{progress.total}] {progress.percent:5.1f}% "
            f"ok={progress.ok} fail={progress.failed} {progress.current:<28}",
            end="",
        )

    started = time.perf_counter()
    results = convert_many(paths, output, workers=args.jobs, on_progress=on_progress)
    elapsed = time.perf_counter() - started
    emit()

    failed = [item for item in results if item.status != "ok"]
    for item in failed:
        emit_err(f"失败 {item.pdf.name}: {item.message}")
    ok = len(results) - len(failed)
    emit(f"完成：成功 {ok}，失败 {len(failed)}，耗时 {elapsed:.1f} 秒")
    saved = next((item.output for item in results if item.output), output)
    emit(f"汇总文件：{saved.resolve()}")
    return 0 if ok else 1


def _warm_up() -> int:
    """预热：加载 OCR 引擎与常用模块，让后续启动不用再付首次加载开销。

    由自解压启动器在解包后自动调用一次，也可手动执行。
    """
    from console import emit

    try:
        import extractor

        extractor._get_ocr_engine()
        emit("warmup OK")
        return 0
    except Exception as exc:  # noqa: BLE001 - 预热失败不该阻塞用户
        emit(f"warmup skipped: {type(exc).__name__}: {exc}")
        return 0


def main() -> int:
    multiprocessing.freeze_support()  # Windows / PyInstaller 打包后必须
    if len(sys.argv) > 1 and sys.argv[1] == "--warmup":
        return _warm_up()
    if len(sys.argv) > 1 and sys.argv[1] == "--selftest":
        import selftest

        return selftest.run()
    if len(sys.argv) > 1:
        return _run_cli(sys.argv[1:])
    from gui import run

    run()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
