"""批量转换：进程池并行 OCR + 汇总写出一个 Excel。

并行方式的选择（实测依据）：
- pdfium 在没有 isolate 时不是线程安全的：多线程渲染到 300 份左右会 SIGSEGV。
  因此并行必须用**进程**，每个进程自己初始化 pdfium 与 OCR 引擎。
- PDF 有文本层的直接读文本（毫秒级），只有扫描件才渲染 + OCR。

输出方式：
- 所有 PDF 的数据汇总到一个 Excel 的同一个工作表里，一行一个 PDF。
- 子进程只负责「提取字段」并回传字典，写 Excel 在父进程统一完成，
  避免多个进程同时写同一个文件。

其它要点：
- 进度按完成数回调，UI 始终能显示 ETA。
"""

from __future__ import annotations

import multiprocessing
import os
import tempfile
import threading
import time
from concurrent.futures import FIRST_COMPLETED, ProcessPoolExecutor, wait
from dataclasses import dataclass, field
from pathlib import Path
from typing import Callable, Dict, List, Optional, Sequence, Tuple

import extractor
from extractor import PdfFieldError, extract_fields, has_text_layer

# OCR 是 CPU 密集的。每份扫描件约 3 秒单核算力，只能靠多进程摊开：
# 实测 12 进程在本机把 1000 份压到约 9 分钟（见 README 的实测数据）。
DEFAULT_WORKERS = max(2, min(12, (os.cpu_count() or 4) - 2))

SUMMARY_FILENAME = "生育津贴回执汇总.xlsx"


@dataclass
class Result:
    pdf: Path
    status: str  # "ok" | "failed"
    message: str
    output: Optional[Path] = None
    fields_filled: int = 0
    fields_total: int = 0
    fields: Dict[str, str] = field(default_factory=dict)


@dataclass
class Progress:
    done: int
    total: int
    current: str
    elapsed: float
    ok: int = 0
    failed: int = 0
    eta_seconds: Optional[float] = None

    @property
    def percent(self) -> float:
        return 0.0 if self.total <= 0 else self.done * 100.0 / self.total


ProgressCallback = Callable[[Progress], None]
ResultCallback = Callable[[Result], None]


def unique_output_path(path: Path) -> Path:
    """同名文件已存在时加序号，绝不覆盖已有文件。"""
    if not path.exists():
        return path
    index = 2
    while True:
        candidate = path.with_name(f"{path.stem}_{index}{path.suffix}")
        if not candidate.exists():
            return candidate
        index += 1


def _save_over_existing(workbook, target: Path) -> None:
    """保存到指定路径，覆盖同名文件。

    用户明确了输出文件名（GUI 里填的、或 -o 指定的），
    这时覆盖是它期望的行为；自动加 _2/_3 只会让文件夹堆满重复文件。
    覆盖前先写临时文件再替换，避免写到一半失败把原文件弄坏。
    """
    target.parent.mkdir(parents=True, exist_ok=True)
    # 临时文件名必须唯一：如果两个实例同时写同一个目标，固定名会让
    # 一方的 os.replace 把另一方正在写的临时文件搬走，
    # 对方随后抛 FileNotFoundError，表现为「转换失败」。
    fd, tmp_name = tempfile.mkstemp(
        prefix=target.stem + ".", suffix=".tmp", dir=str(target.parent))
    os.close(fd)
    tmp = Path(tmp_name)
    try:
        workbook.save(tmp)
        os.replace(tmp, target)
    finally:
        if tmp.exists():
            try:
                tmp.unlink()
            except OSError:
                pass


def _extract_one(pdf: str, prefer_text: bool, intra_threads: int = 0) -> Tuple:
    """子进程内执行：只做字段提取，回传可 pickle 的简单结构。

    写 Excel 交给父进程统一处理，避免并发写同一文件。
    """
    if intra_threads > 0:
        extractor.set_ocr_parallelism(intra_threads)

    try:
        fields = extract_fields(Path(pdf), prefer_text=prefer_text)
    except PdfFieldError as exc:
        return (pdf, "failed", str(exc), {})
    except Exception as exc:  # noqa: BLE001 - 单个文件失败不能中断整批
        return (pdf, "failed", f"{type(exc).__name__}: {exc}", {})
    return (pdf, "ok", "", fields)


def _to_result(raw: Tuple) -> Result:
    pdf, status, message, fields = raw
    filled = sum(1 for value in fields.values() if value)
    total = len(fields) if fields else 0
    if status == "ok":
        message = f"{filled}/{total} 个字段"
    return Result(Path(pdf), status, message, fields_filled=filled,
                  fields_total=total, fields=fields)


def _safe_extract(pdf: str, prefer_text: bool, intra: int = 0) -> Result:
    """调用 _extract_one 并兜住一切异常，保证单份失败不影响整批。"""
    try:
        return _to_result(_extract_one(pdf, prefer_text, intra))
    except Exception as exc:  # noqa: BLE001 - 任何单份异常都不能中断整批
        return Result(Path(pdf), "failed", f"处理异常：{type(exc).__name__}: {exc}")


def convert_many(
    paths: Sequence[Path],
    output_path: Path,
    *,
    workers: int = DEFAULT_WORKERS,
    on_progress: Optional[ProgressCallback] = None,
    on_result: Optional[ResultCallback] = None,
    cancel: Optional[threading.Event] = None,
    use_processes: bool = True,
) -> List[Result]:
    """批量提取并汇总写入一个 Excel（一行一个 PDF），返回每个文件的结果。

    `output_path` 是汇总 Excel 的完整路径。结果按**输入顺序**返回并写入表格。
    `use_processes=False` 时串行执行（单核环境或打包后进程池不可用的兜底）。
    """
    output_path.parent.mkdir(parents=True, exist_ok=True)
    total = len(paths)
    started = time.monotonic()
    by_path: Dict[str, Result] = {}
    ok = failed = 0

    def emit(result: Result) -> None:
        nonlocal ok, failed
        by_path[str(result.pdf)] = result
        if result.status == "ok":
            ok += 1
        else:
            failed += 1
        if on_result is not None:
            on_result(result)

    def report(current: str) -> None:
        if on_progress is None:
            return
        done = len(by_path)
        elapsed = time.monotonic() - started
        eta = None
        if done > 0:
            eta = max(0.0, elapsed / done * (total - done))
        on_progress(Progress(done=done, total=total, current=current,
                             elapsed=elapsed, ok=ok, failed=failed, eta_seconds=eta))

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
        emit(_safe_extract(pdf, True))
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
        unprocessed = _run_pool(scan_paths, processes, emit, report, cancel, intra)
        # 进程池不可用（打包成 exe、或子进程崩溃）时，剩下的退回本进程串行处理。
        for pdf in unprocessed:
            if cancel is not None and cancel.is_set():
                break
            emit(_safe_extract(pdf, False, intra))
            report(Path(pdf).name)
    else:
        for pdf in scan_paths:
            if cancel is not None and cancel.is_set():
                break
            emit(_safe_extract(pdf, False, intra))
            report(Path(pdf).name)

    # 汇总写出：严格按输入顺序，保证表格行序与用户选择的文件顺序一致
    _write_summary(paths, by_path, output_path, on_progress_report=report)
    report("完成")

    return [by_path[str(path)] for path in paths if str(path) in by_path]


def _write_summary(paths: Sequence[Path], by_path: Dict[str, Result],
                   output_path: Path, on_progress_report: Callable[[str], None]) -> None:
    """把成功提取的记录按输入顺序写进一个 Excel。"""
    from excel_writer import build_workbook

    on_progress_report("正在写出 Excel…")
    records = [by_path[str(path)].fields for path in paths
               if str(path) in by_path and by_path[str(path)].status == "ok"]
    workbook = build_workbook(records)
    _save_over_existing(workbook, output_path)
    for result in by_path.values():
        if result.status == "ok":
            result.output = output_path


def _run_pool(
    scan_paths: List[str],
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
                pending[pool.submit(_extract_one, pdf, False, intra)] = pdf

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
                        pending[pool.submit(_extract_one, nxt, False, intra)] = nxt
    except Exception as exc:  # noqa: BLE001
        # 进程池整体不可用：环境限制（Windows 打包场景）、子进程崩溃、pickle 失败等。
        # 已交付的不重做，其余（含"已 pop 但没交付"的那个）交给串行兜底。
        report(f"并行不可用（{type(exc).__name__}），改为逐个处理")
    return [pdf for pdf in scan_paths if pdf not in delivered]
