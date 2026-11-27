"""生育津贴回执 PDF → Excel。GUI 入口，也可命令行批量转换。

用法：
    python main.py                          # 打开界面
    python main.py a.pdf b.pdf -o 输出目录   # 命令行转换
    python main.py pdf/ -o 输出目录 -j 8     # 指定并发进程数
"""

from __future__ import annotations

import multiprocessing
import sys
from pathlib import Path


def collect_pdfs(inputs: list[Path]) -> list[Path]:
    """展开目录、过滤非 PDF、按路径去重。"""
    seen: set[Path] = set()
    paths: list[Path] = []
    for item in inputs:
        candidates = sorted(item.glob("*.pdf")) if item.is_dir() else [item]
        for path in candidates:
            if path.suffix.lower() != ".pdf":
                if item.is_file():
                    print(f"跳过（不是 PDF）：{path}", file=sys.stderr)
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
    from gui import default_output_dir

    parser = argparse.ArgumentParser(
        description="每个 PDF 生成一个 Excel（文件名沿用 PDF 名，内容为首页字段）"
    )
    parser.add_argument("pdfs", nargs="+", type=Path, help="PDF 文件或目录")
    parser.add_argument(
        "-o", "--output-dir", type=Path, default=None,
        help="Excel 输出目录，默认 ~/Desktop/生育津贴回执_excel",
    )
    parser.add_argument(
        "-j", "--jobs", type=int, default=DEFAULT_WORKERS,
        help=f"并行进程数，默认 {DEFAULT_WORKERS}（按 CPU 核数）",
    )
    args = parser.parse_args(argv)

    paths = collect_pdfs(args.pdfs)
    if not paths:
        print("没有可转换的 PDF。", file=sys.stderr)
        return 2

    output_dir = args.output_dir or default_output_dir()
    total = len(paths)
    print(f"共 {total} 个 PDF，并发 {args.jobs}，输出到 {output_dir}", flush=True)

    def on_progress(progress: Progress) -> None:
        print(
            f"\r[{progress.done}/{progress.total}] {progress.percent:5.1f}% "
            f"ok={progress.ok} fail={progress.failed} {progress.current:<28}",
            end="", flush=True,
        )

    started = time.perf_counter()
    results = convert_many(paths, output_dir, workers=args.jobs, on_progress=on_progress)
    elapsed = time.perf_counter() - started
    print()

    failed = [item for item in results if item.status != "ok"]
    for item in failed:
        print(f"失败 {item.pdf.name}: {item.message}", file=sys.stderr)
    ok = len(results) - len(failed)
    print(f"完成：成功 {ok}，失败 {len(failed)}，耗时 {elapsed:.1f} 秒")
    print(f"输出目录：{output_dir.resolve()}")
    return 0 if ok else 1


def main() -> int:
    multiprocessing.freeze_support()  # Windows / PyInstaller 打包后必须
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
