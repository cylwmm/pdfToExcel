"""批量转换：进程池并行 OCR + 逐份写出 Excel。

并行方式的选择（实测依据）：
- pdfium 在没有 isolate 时不是线程安全的：多线程渲染到 300 份左右会 SIGSEGV。
  因此并行必须用**进程**，每个进程自己初始化 pdfium 与 OCR 引擎。
- PDF 有文本层的直接读文本（毫秒级），只有扫描件才渲染 + OCR。

其它要点：
- 结果边算边落盘，1000 份不需要把 1000 个工作簿留在内存里。
- 进度按完成数回调，UI 始终能显示 ETA。
"""

from __future__ import annotations

import multiprocessing
import os
import threading
import time
from concurrent.futures import FIRST_COMPLETED, ProcessPoolExecutor, wait
from dataclasses import dataclass
from pathlib import Path
from typing import Callable, List, Optional, Sequence, Tuple

import extractor
from extractor import PdfFieldError, extract_fields, has_text_layer

# OCR 是 CPU 密集的。每份扫描件约 3 秒单核算力，只能靠多进程摊开：
# 实测 12 进程在本机把 1000 份压到约 9 分钟（见 README 的实测数据）。
DEFAULT_WORKERS = max(2, min(12, (os.cpu_count() or 4) - 2))


@dataclass
class Result:
    pdf: Path
    status: str  # "ok" | "failed"
    message: str
    output: Optional[Path] = None
    fields_filled: int = 0
    fields_total: int = 0


@dataclass
class Progress:
    done: int
    total: int
    current: str
    elapsed: float
    ok: int = 0
    failed: int = 0

    @property
    def percent(self) -> float:
        return 0.0 if self.total <= 0 else self.done * 100.0 / self.total

    @property
    def eta_seconds(self) -> Optional[float]:
        if self.done <= 0:
            return None
        return max(0.0, self.elapsed / self.done * (self.total - self.done))


ProgressCallback = Callable[[Progress], None]
ResultCallback = Callable[[Result], None]


def unique_output_path(path: Path) -> Path:
    """同名 Excel 已存在时加序号，绝不覆盖已有文件。"""
    if not path.exists():
        return path
    index = 2
    while True:
        candidate = path.with_name(f"{path.stem}_{index}{path.suffix}")
        if not candidate.exists():
            return candidate
        index += 1


def _convert_one(pdf: str, output_dir: str, prefer_text: bool,
                 intra_threads: int = 0) -> Tuple:
    """子进程内执行：提取字段并写出 Excel。异常收成结果，不抛出。

    `intra_threads` 由父进程按「总核数 / 并发进程数」算好传进来，
    避免每个子进程各自猜导致 CPU 争抢。
    """
    from excel_writer import build_workbook

    if intra_threads > 0:
        extractor.set_ocr_parallelism(intra_threads)

    path = Path(pdf)
    try:
        fields = extract_fields(path, prefer_text=prefer_text)
    except PdfFieldError as exc:
        return (pdf, "failed", str(exc), None, 0, 0)
    except Exception as exc:  # noqa: BLE001 - 单个文件失败不能中断整批
        return (pdf, "failed", f"{type(exc).__name__}: {exc}", None, 0, 0)

    filled = sum(1 for value in fields.values() if value)
    total = len(fields)
    target = unique_output_path(Path(output_dir) / f"{path.stem}.xlsx")
    try:
        build_workbook(fields, path.stem).save(target)
    except OSError as exc:
        return (pdf, "failed", f"写入 {target.name} 失败：{exc}", None, filled, total)
    return (pdf, "ok", f"{filled}/{total} 个字段 → {target.name}", str(target), filled, total)


def _to_result(raw: Tuple) -> Result:
    pdf, status, message, output, filled, total = raw
    return Result(Path(pdf), status, message,
                  Path(output) if output else None, filled, total)


def _safe_convert(pdf: str, output_dir: str, prefer_text: bool,
                  intra: int = 0) -> Result:
    """调用 _convert_one 并兜住一切异常，保证单份失败不影响整批。"""
    try:
        return _to_result(_convert_one(pdf, output_dir, prefer_text, intra))
    except Exception as exc:  # noqa: BLE001 - 任何单份异常都不能中断整批
        return Result(Path(pdf), "failed", f"处理异常：{type(exc).__name__}: {exc}")


def convert_many(
    paths: Sequence[Path],
    output_dir: Path,
    *,
    workers: int = DEFAULT_WORKERS,
    on_progress: Optional[ProgressCallback] = None,
    on_result: Optional[ResultCallback] = None,
    cancel: Optional[threading.Event] = None,
    use_processes: bool = True,
) -> List[Result]:
    """批量转换，返回按完成顺序排列的结果。

    结果通过 `on_result` 即时回调（UI 逐个更新列表），进度通过 `on_progress`。
    `use_processes=False` 时串行执行（单核环境或打包后进程池不可用的兜底）。
    """
    output_dir.mkdir(parents=True, exist_ok=True)
    total = len(paths)
    started = time.monotonic()
    results: List[Result] = []
    ok = failed = 0

    def emit(result: Result) -> None:
        nonlocal ok, failed
        results.append(result)
        if result.status == "ok":
            ok += 1
        else:
            failed += 1
        if on_result is not None:
            on_result(result)

    def report(current: str) -> None:
        if on_progress is not None:
            on_progress(Progress(done=len(results), total=total, current=current,
                                 elapsed=time.monotonic() - started, ok=ok, failed=failed))

    # 先快速分流：有文本层的直接读，不占 OCR 进程。
    text_paths: List[str] = []
    scan_paths: List[str] = []
    for path in paths:
        if cancel is not None and cancel.is_set():
            break
        text_paths.append(str(path)) if has_text_layer(path) else scan_paths.append(str(path))

    report("准备中…")

    for pdf in text_paths:
        if cancel is not None and cancel.is_set():
            break
        emit(_safe_convert(pdf, str(output_dir), True))
        report(Path(pdf).name)

    remaining = len(scan_paths)
    processes = min(max(1, workers), remaining) if remaining else 0
    # 单引擎线程数 = 总核数 / 并发进程数。实测单份扫描件在 8~12 线程最快
    # （1 线程 3480ms / 4 线程 1693ms / 8 线程 1409ms / 12 线程 1321ms /
    #   15 线程 1463ms —— 超过 12 个线程反而因调度开销变慢）。
    # 大批量时进程已占满核数，单实例只留少量线程，避免抢核。
    cores = os.cpu_count() or 4
    if processes > 1:
        intra = max(1, cores // processes)
    else:
        intra = min(12, max(2, cores - 1))
    extractor.set_ocr_parallelism(intra)
    if processes > 1 and use_processes:
        unprocessed = _run_pool(scan_paths, str(output_dir), processes, emit, report,
                                cancel, intra)
        # 进程池不可用（打包成 exe、或子进程崩溃）时，剩下的退回本进程串行处理。
        for pdf in unprocessed:
            if cancel is not None and cancel.is_set():
                break
            emit(_safe_convert(pdf, str(output_dir), False, intra))
            report(Path(pdf).name)
    else:
        for pdf in scan_paths:
            if cancel is not None and cancel.is_set():
                break
            emit(_safe_convert(pdf, str(output_dir), False, intra))
            report(Path(pdf).name)

    report("完成")
    return results


def _run_pool(
    scan_paths: List[str],
    output_dir: str,
    processes: int,
    emit: Callable[[Result], None],
    report: Callable[[str], None],
    cancel: Optional[threading.Event],
    intra: int = 0,
) -> List[str]:
    """用进程池处理，返回**没有拿到结果**的路径（由调用方串行补齐）。

    两点必须小心：
    1. futures 乱序完成，不能用"完成个数"当下标去切片，否则会重做已完成、
       漏掉未完成的文件。所以按路径求差集。
    2. `pending.pop(future)` 之后若 `future.result()` 抛异常，该路径已不在
       pending 里也不会被交付 —— 同样靠"已交付集合"求差集兜回来。
    """
    delivered: set = set()

    def deliver(pdf: str, raw: Tuple) -> None:
        emit(_to_result(raw))
        delivered.add(pdf)
        report(Path(pdf).name)

    pending: dict = {}
    queue: List[str] = list(scan_paths)
    try:
        ctx = multiprocessing.get_context("spawn")
        with ProcessPoolExecutor(max_workers=processes, mp_context=ctx) as pool:
            window = processes * 2
            while queue and len(pending) < window:
                pdf = queue.pop(0)
                pending[pool.submit(_convert_one, pdf, output_dir, False, intra)] = pdf

            while pending:
                done, _ = wait(list(pending), return_when=FIRST_COMPLETED, timeout=0.5)
                if cancel is not None and cancel.is_set():
                    for future in pending:
                        future.cancel()
                    pool.shutdown(wait=False, cancel_futures=True)
                    return []
                for future in done:
                    pdf = pending.pop(future)
                    deliver(pdf, future.result())  # 池级故障由外层兜住
                    if queue:
                        nxt = queue.pop(0)
                        pending[pool.submit(_convert_one, nxt, output_dir, False, intra)] = nxt
    except Exception as exc:  # noqa: BLE001
        # 进程池整体不可用：环境限制（Windows 打包场景）、子进程崩溃、pickle 失败等。
        # 已交付的不重做，其余（含"已 pop 但没交付"的那个）交给串行兜底。
        report(f"并行不可用（{type(exc).__name__}），改为逐个处理")
    return [pdf for pdf in scan_paths if pdf not in delivered]
