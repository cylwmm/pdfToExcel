"""界面：拖入或选择一批 PDF → 汇总成一个 Excel，一行一个 PDF。

设计要点：
- 拖放区 + 选择按钮，支持多选、支持整个文件夹，一次加 1000 份也不卡。
- 转换在后台线程池跑，UI 只消费事件队列，进度/ETA 每 100ms 刷新一次。
- 列表逐行更新状态（成功/失败着色），可随时取消。
"""

from __future__ import annotations

import os
import queue
import subprocess
import sys
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from typing import Dict, List, Optional

from batch import DEFAULT_WORKERS, Progress, Result, convert_many

APP_TITLE = "生育津贴回执 PDF → Excel"
APP_SUBTITLE = "拖入 PDF，汇总成一个 Excel（一行一个），自动识别首页字段"
PAD = 14
# 文件列表最小高度：窗口很矮时列表压到这个高度，其余内容靠整页滚动查看
LIST_MIN_HEIGHT = 120

# 配色
BG = "#FFFFFF"
CARD = "#F8FAFC"
BORDER = "#E2E8F0"
ACCENT = "#2563EB"
ACCENT_DARK = "#1D4ED8"
TEXT = "#0F172A"
MUTED = "#64748B"
OK = "#15803D"
FAIL = "#B91C1C"
RUNNING = "#1D4ED8"
WAIT = "#64748B"

UI_FONT = "PingFang SC" if sys.platform == "darwin" else "Microsoft YaHei UI"


def default_output_file() -> Path:
    """默认的汇总 Excel 路径：桌面。"""
    return Path.home() / "Desktop" / "生育津贴回执汇总.xlsx"


def format_size(num_bytes: int) -> str:
    if num_bytes < 1024:
        return f"{num_bytes} B"
    if num_bytes < 1024 * 1024:
        return f"{num_bytes / 1024:.0f} KB"
    return f"{num_bytes / 1024 / 1024:.1f} MB"


def format_duration(seconds: Optional[float]) -> str:
    if seconds is None or seconds <= 0:
        return "—"
    seconds = int(round(seconds))
    if seconds < 60:
        return f"{seconds} 秒"
    minutes, sec = divmod(seconds, 60)
    if minutes < 60:
        return f"{minutes} 分 {sec:02d} 秒"
    hours, minutes = divmod(minutes, 60)
    return f"{hours} 小时 {minutes:02d} 分"


def open_in_explorer(path: Path) -> None:
    if sys.platform.startswith("win"):
        os.startfile(str(path))  # type: ignore[attr-defined]
    elif sys.platform == "darwin":
        subprocess.run(["open", str(path)], check=False)
    else:
        subprocess.run(["xdg-open", str(path)], check=False)


def _enable_dpi_awareness() -> None:
    """Windows 高分屏下避免界面发虚。"""
    if not sys.platform.startswith("win"):
        return
    try:
        import ctypes

        ctypes.windll.shcore.SetProcessDpiAwareness(1)  # type: ignore[attr-defined]
    except Exception:  # noqa: BLE001 - 老系统没有 shcore
        pass


def _base_tk_class():
    """取支持拖放的 Tk 基类；装不上时退回普通 Tk。

    必须直接把它当基类：如果继承 tk.Tk 再在 __init__ 里另建根窗口，
    拖放扩展不会挂到窗口上，拖进来没反应。
    """
    try:
        from tkinterdnd2 import TkinterDnD

        return TkinterDnD.Tk
    except Exception:  # noqa: BLE001 - 可选依赖，缺失不影响主流程
        return tk.Tk


class App(_base_tk_class()):
    def __init__(self) -> None:
        _enable_dpi_awareness()
        super().__init__()
        self.title(APP_TITLE)
        self.geometry("1000x760")
        # 允许窗口缩到很小；内容放不下时用滚动条查看，而不是把按钮挤出屏幕
        self.minsize(520, 360)
        self.configure(bg=BG)

        self.files: List[Path] = []
        self._sizes: Dict[str, int] = {}
        self.output_file = tk.StringVar(value=str(default_output_file()))
        self.status_text = tk.StringVar(value="等待添加 PDF")
        self.summary_text = tk.StringVar(value="")
        self._events: "queue.Queue[tuple]" = queue.Queue()
        self._worker: Optional[threading.Thread] = None
        self._cancel = threading.Event()
        self._last_progress: Optional[Progress] = None
        self._drop_ready = False
        self._alive = True
        self._last_output: Optional[Path] = None
        self._list_height = LIST_MIN_HEIGHT
        self._sync_pending = False

        self._configure_styles()
        self._build_widgets()
        self._register_dnd()
        self.after(100, self._drain_events)

    # ------------------------------------------------------------------ 样式
    def _configure_styles(self) -> None:
        style = ttk.Style(self)
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass
        style.configure(".", font=(UI_FONT, 11), background=BG, foreground=TEXT)
        style.configure("TFrame", background=BG)
        style.configure("TLabel", background=BG, foreground=TEXT)
        style.configure("Muted.TLabel", background=BG, foreground=MUTED, font=(UI_FONT, 10))
        style.configure("Title.TLabel", background=BG, foreground=TEXT, font=(UI_FONT, 19, "bold"))
        style.configure("Sub.TLabel", background=BG, foreground=MUTED, font=(UI_FONT, 11))
        style.configure("TButton", padding=(12, 7), font=(UI_FONT, 11))
        style.configure("Accent.TButton", background=ACCENT, foreground="#FFFFFF",
                        borderwidth=0, focusthickness=0, padding=(18, 9),
                        font=(UI_FONT, 11, "bold"))
        style.map("Accent.TButton",
                  background=[("active", ACCENT_DARK), ("disabled", "#BFDBFE")],
                  foreground=[("disabled", "#FFFFFF")])
        style.configure("Treeview", font=(UI_FONT, 11), rowheight=28,
                        background=BG, fieldbackground=BG, borderwidth=0)
        style.configure("Treeview.Heading", font=(UI_FONT, 10, "bold"),
                        background=CARD, foreground=MUTED, relief="flat", padding=(8, 6))
        style.map("Treeview.Heading", background=[("active", CARD)])
        style.map("Treeview", background=[("selected", "#DBEAFE")],
                  foreground=[("selected", TEXT)])
        style.configure("TEntry", padding=6, fieldbackground=BG)
        style.configure("Thin.Horizontal.TProgressbar", troughcolor="#E2E8F0",
                        background=ACCENT, borderwidth=0, thickness=8)

    # ------------------------------------------------------------------ 布局
    def _build_widgets(self) -> None:
        # 窗口很矮时，底部按钮会被挤出可视区。用一个可滚动的容器包住全部内容：
        # 高度够时滚动条自动隐藏、表现和普通布局一样；不够时可滚动（含鼠标滚轮）。
        self.viewport = tk.Canvas(self, bg=BG, highlightthickness=0, bd=0)
        self.vscroll = ttk.Scrollbar(self, orient="vertical", command=self.viewport.yview)
        self.viewport.configure(yscrollcommand=self._on_scroll)

        self.viewport.pack(side="left", fill="both", expand=True)
        self.vscroll.pack(side="right", fill="y")

        outer = self.outer = ttk.Frame(self.viewport, padding=(PAD, PAD, PAD, PAD))
        self._content_window = self.viewport.create_window(
            (0, 0), window=outer, anchor="nw", tags=("content",)
        )
        outer.bind(
            "<Configure>",
            lambda _event: self.viewport.configure(scrollregion=self.viewport.bbox("all")),
        )
        self.viewport.bind("<Configure>", self._on_viewport_resize)
        self._bind_wheel()

        header = ttk.Frame(outer)
        header.pack(fill="x")
        ttk.Label(header, text=APP_TITLE, style="Title.TLabel").pack(anchor="w")
        ttk.Label(header, text=APP_SUBTITLE, style="Sub.TLabel").pack(anchor="w", pady=(2, 0))

        # ---- 拖放区 ----
        self.drop = tk.Canvas(outer, height=132, bg=BG, highlightthickness=0, cursor="hand2")
        self.drop.pack(fill="x", pady=(PAD, 0))
        self.drop.bind("<Configure>", lambda _event: self._draw_drop_zone())
        self.drop.bind("<Button-1>", lambda _event: self._add_files())
        self.drop.bind("<Enter>", lambda _event: self._set_drop_hover(True))
        self.drop.bind("<Leave>", lambda _event: self._set_drop_hover(False))
        self._drop_hover = False

        # ---- 工具栏 ----
        toolbar = ttk.Frame(outer)
        toolbar.pack(fill="x", pady=(PAD, 6))
        self.add_button = ttk.Button(toolbar, text="添加 PDF", command=self._add_files)
        self.add_button.pack(side="left")
        self.folder_button = ttk.Button(toolbar, text="添加文件夹", command=self._add_folder)
        self.folder_button.pack(side="left", padx=(8, 0))
        self.remove_button = ttk.Button(toolbar, text="移除选中", command=self._remove_selected)
        self.remove_button.pack(side="left", padx=(8, 0))
        self.clear_button = ttk.Button(toolbar, text="清空", command=self._clear)
        self.clear_button.pack(side="left", padx=(8, 0))
        self.count_label = ttk.Label(toolbar, text="未添加文件", style="Muted.TLabel")
        self.count_label.pack(side="right")

        # ---- 文件列表 ----
        self.list_card = list_card = tk.Frame(outer, bg=BORDER, bd=0)
        # 不用 expand：高度由 _sync_layout 统一分配，避免与窗口高度互相牵制
        list_card.pack(fill="x", pady=(0, PAD))
        list_card.configure(height=LIST_MIN_HEIGHT)
        list_card.pack_propagate(False)
        inner = tk.Frame(list_card, bg=BG)
        inner.pack(fill="both", expand=True, padx=1, pady=1)
        self.tree = ttk.Treeview(inner, columns=("no", "name", "size", "status"),
                                 show="headings", selectmode="extended")
        self.tree.heading("no", text="#")
        self.tree.heading("name", text="PDF 文件")
        self.tree.heading("size", text="大小")
        self.tree.heading("status", text="状态")
        self.tree.column("no", width=56, anchor="center", stretch=False)
        self.tree.column("name", width=520, anchor="w")
        self.tree.column("size", width=90, anchor="e", stretch=False)
        self.tree.column("status", width=280, anchor="w")
        scroll = ttk.Scrollbar(inner, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=scroll.set)
        self.tree.pack(side="left", fill="both", expand=True)
        scroll.pack(side="right", fill="y")
        self.tree.configure(selectmode="extended")
        self.tree.bind("<Delete>", lambda _event: self._remove_selected())
        self.tree.tag_configure("odd", background="#FCFDFE")
        self.tree.tag_configure("even", background=BG)
        self.tree.tag_configure("st_wait", foreground=WAIT)
        self.tree.tag_configure("st_run", foreground=RUNNING)
        self.tree.tag_configure("st_ok", foreground=OK)
        self.tree.tag_configure("st_fail", foreground=FAIL)
        self.placeholder = tk.Label(inner, text="还没有文件\n把 PDF 拖到上面的虚线框里，或点「添加 PDF」",
                                    bg=BG, fg=MUTED, font=(UI_FONT, 11), justify="center")
        self.placeholder.place(relx=0.5, rely=0.45, anchor="center")

        # ---- 输出目录 ----
        out_row = ttk.Frame(outer)
        out_row.pack(fill="x")
        ttk.Label(out_row, text="输出 Excel", style="Muted.TLabel").pack(side="left")
        ttk.Entry(out_row, textvariable=self.output_file).pack(
            side="left", fill="x", expand=True, padx=(10, 8)
        )
        ttk.Button(out_row, text="另存为…", command=self._choose_output).pack(side="left")

        # ---- 进度 ----
        progress_row = ttk.Frame(outer)
        progress_row.pack(fill="x", pady=(PAD, 0))
        self.progress = ttk.Progressbar(progress_row, mode="determinate",
                                        style="Thin.Horizontal.TProgressbar")
        self.progress.pack(fill="x")
        meta = ttk.Frame(outer)
        meta.pack(fill="x", pady=(6, 0))
        ttk.Label(meta, textvariable=self.status_text, style="Muted.TLabel").pack(side="left")
        ttk.Label(meta, textvariable=self.summary_text, style="Muted.TLabel").pack(side="right")

        # ---- 操作 ----
        actions = ttk.Frame(outer)
        actions.pack(fill="x", pady=(PAD, 0))
        self.start_button = ttk.Button(actions, text="开始转换", style="Accent.TButton",
                                       command=self._start)
        self.start_button.pack(side="left")
        self.cancel_button = ttk.Button(actions, text="取消", command=self._cancel_run,
                                        state="disabled")
        self.cancel_button.pack(side="left", padx=(8, 0))
        self.open_button = ttk.Button(actions, text="打开输出 Excel", command=self._open_output,
                                      state="disabled")
        self.open_button.pack(side="left", padx=(8, 0))

    # ------------------------------------------------------------ 滚动容器
    def _on_scroll(self, first: str, last: str) -> None:
        """内容超出视口时才显示滚动条；够高时隐藏，观感与普通布局一致。"""
        if not hasattr(self, "vscroll"):
            return
        self.vscroll.set(first, last)
        overflow = not (float(first) <= 0.0 and float(last) >= 1.0)
        if overflow and not self.vscroll.winfo_ismapped():
            self.vscroll.pack(side="right", fill="y")
        elif not overflow and self.vscroll.winfo_ismapped():
            self.vscroll.pack_forget()
            self.viewport.yview_moveto(0.0)

    def _on_viewport_resize(self, event) -> None:
        self.viewport.itemconfigure(self._content_window, width=event.width)
        self._schedule_sync()

    def _schedule_sync(self) -> None:
        """合并多次 <Configure>，避免列表高度改动又触发新的 <Configure> 造成抖动。"""
        if self._sync_pending or not hasattr(self, "list_card"):
            return  # 控件还没建好（启动阶段的 <Configure>）
        self._sync_pending = True
        self.after_idle(self._sync_layout)

    def _sync_layout(self) -> None:
        """窗口够高就让列表吃掉多余空间；不够高则列表压到最小，整页可滚动。"""
        self._sync_pending = False
        if not self._alive:
            return
        viewport_height = self.viewport.winfo_height()
        fixed = self._fixed_height()
        height = max(LIST_MIN_HEIGHT, viewport_height - fixed)
        if height != self._list_height:
            self._list_height = height
            self.list_card.configure(height=height)
            # 列表高度变了，内容总高随之变化，需要再同步一次 scrollregion
            self.after_idle(lambda: self.viewport.configure(
                scrollregion=self.viewport.bbox("all")))
        else:
            self.viewport.configure(scrollregion=self.viewport.bbox("all"))

    def _fixed_height(self) -> int:
        """除列表外所有内容的高度，用 outer 的请求高度减去列表高度得出。

        直接累加子控件会漏掉/重复计算 padding 与 pady，用整体减去列表更可靠。
        """
        return max(0, self.outer.winfo_reqheight() - self.list_card.winfo_reqheight())

    def _bind_wheel(self) -> None:
        """鼠标滚轮 / 触控板滚动。Windows 的 delta 是 ±120 的倍数，macOS 是小数。"""
        for widget in (self.viewport, self.outer):
            widget.bind("<MouseWheel>", self._on_wheel)
            widget.bind("<Button-4>", lambda _e: self._scroll_by(-3))
            widget.bind("<Button-5>", lambda _e: self._scroll_by(3))

    def _on_wheel(self, event) -> None:
        if not self.vscroll.winfo_ismapped():
            return  # 没有溢出，不拦截滚轮
        delta = event.delta
        if abs(delta) >= 120:  # Windows
            steps = -int(delta / 120) * 3
        else:                   # macOS
            steps = -3 if delta > 0 else 3
        self._scroll_by(steps)

    def _scroll_by(self, units: int) -> None:
        if self.vscroll.winfo_ismapped():
            self.viewport.yview_scroll(units, "units")

    # ------------------------------------------------------------ 拖放区绘制
    def _draw_drop_zone(self) -> None:
        canvas = self.drop
        canvas.delete("all")
        width = max(canvas.winfo_width(), 100)
        height = max(canvas.winfo_height(), 100)
        color = ACCENT if self._drop_hover else "#94A3B8"
        canvas.create_rectangle(2, 2, width - 2, height - 2, outline=color, width=2,
                                dash=(6, 4))
        count = len(self.files)
        if count:
            title = f"已添加 {count} 个 PDF，可继续拖入或点击追加"
            hint = "点击重新选择文件"
        else:
            title = "把 PDF 拖到这里"
            hint = "或点击选择文件（支持多选、支持整个文件夹）"
        canvas.create_text(width / 2, height / 2 - 14, text=title,
                           font=(UI_FONT, 13, "bold"), fill=ACCENT if self._drop_hover else TEXT)
        canvas.create_text(width / 2, height / 2 + 14, text=hint,
                           font=(UI_FONT, 10), fill=MUTED)

    def _set_drop_hover(self, hover: bool) -> None:
        if hover == self._drop_hover:
            return
        self._drop_hover = hover
        self._draw_drop_zone()

    def _register_dnd(self) -> None:
        try:
            from tkinterdnd2 import DND_FILES

            for widget in (self.drop, self.tree):
                widget.drop_target_register(DND_FILES)
                widget.dnd_bind("<<Drop>>", self._on_drop)
            self._drop_ready = True
        except Exception:  # noqa: BLE001 - 没有拖放能力时用按钮选择
            self._drop_ready = False

    def _on_drop(self, event) -> None:
        paths = [Path(item) for item in self.tk.splitlist(event.data)]
        self._set_drop_hover(False)
        expanded: List[Path] = []
        for path in paths:
            if path.is_dir():
                expanded.extend(sorted(path.glob("*.pdf")))
            else:
                expanded.append(path)
        added = self._add_paths(expanded)
        self.status_text.set(f"已添加 {added} 个 PDF" if added else "没有新增 PDF（重复或非 PDF 已忽略）")

    # -------------------------------------------------------------- 文件管理
    def _add_paths(self, paths: List[Path]) -> int:
        """批量加入文件。1000 份也只在最后重排一次序号。"""
        known = set(self.files)
        fresh: List[Path] = []
        for path in paths:
            if path.suffix.lower() != ".pdf" or path in known:
                continue
            known.add(path)
            fresh.append(path)
        if not fresh:
            return 0

        start = len(self.files)
        items = []
        for offset, path in enumerate(fresh):
            index = start + offset
            try:
                size = path.stat().st_size
            except OSError:
                size = 0
            self._sizes[str(path)] = size
            items.append((str(path), index, path, size))
        self.files.extend(fresh)
        # 一次性插入，避免 1000 次逐条刷新
        for iid, index, path, size in items:
            self.tree.insert("", "end", iid=iid,
                             values=(index + 1, path.name, format_size(size), "待转换"),
                             tags=(self._stripe_tag(index), "st_wait"))
        if self.files:
            self.placeholder.place_forget()
        self._update_count()
        self._draw_drop_zone()
        if self.tree.get_children():
            self.tree.see(str(fresh[-1]))
        return len(fresh)

    @staticmethod
    def _stripe_tag(index: int) -> str:
        return "odd" if index % 2 else "even"

    def _update_count(self) -> None:
        total = len(self.files)
        if total:
            size = sum(self._sizes.get(str(path), 0) for path in self.files)
            self.count_label.configure(text=f"共 {total} 个文件 · {format_size(size)}")
        else:
            self.count_label.configure(text="未添加文件")

    def _add_files(self) -> None:
        if self._busy:
            return
        chosen = filedialog.askopenfilenames(
            title="选择 PDF（可多选）", filetypes=[("PDF 文件", "*.pdf")]
        )
        if not chosen:
            return
        added = self._add_paths([Path(item) for item in chosen])
        self.status_text.set(f"已添加 {added} 个 PDF" if added else "没有新增 PDF")

    def _add_folder(self) -> None:
        if self._busy:
            return
        folder = filedialog.askdirectory(title="选择包含 PDF 的文件夹")
        if not folder:
            return
        added = self._add_paths(sorted(Path(folder).glob("*.pdf")))
        self.status_text.set(f"从文件夹添加了 {added} 个 PDF" if added else "该文件夹没有 PDF")

    def _remove_selected(self) -> None:
        if self._busy:
            return
        selected = set(self.tree.selection())
        if not selected:
            return
        for iid in selected:
            self.tree.delete(iid)
        self.files = [path for path in self.files if str(path) not in selected]
        self._restripe()
        self._update_count()
        self._draw_drop_zone()

    def _clear(self) -> None:
        if self._busy:
            return
        self.tree.delete(*self.tree.get_children())
        self.files.clear()
        self._sizes.clear()
        self._update_count()
        self._draw_drop_zone()
        self.placeholder.place(relx=0.5, rely=0.45, anchor="center")
        self.status_text.set("等待添加 PDF")
        self.summary_text.set("")
        self.progress.configure(value=0)

    def _restripe(self) -> None:
        """重新编号并交替底色（删除中间项后调用）。"""
        for index, iid in enumerate(self.tree.get_children()):
            self.tree.set(iid, "no", index + 1)
            state = [t for t in self.tree.item(iid, "tags") if t not in ("odd", "even")]
            self.tree.item(iid, tags=[self._stripe_tag(index), *state])

    def _choose_output(self) -> None:
        chosen = filedialog.asksaveasfilename(
            title="保存汇总 Excel",
            defaultextension=".xlsx",
            initialfile=Path(self.output_file.get()).name,
            filetypes=[("Excel 工作簿", "*.xlsx")],
        )
        if chosen:
            self.output_file.set(chosen)

    def _open_output(self) -> None:
        target = self._last_output or Path(
            self.output_file.get().strip() or str(default_output_file()))
        if target.exists():
            open_in_explorer(target)

    # ---------------------------------------------------------------- 转换
    @property
    def _busy(self) -> bool:
        return self._worker is not None and self._worker.is_alive()

    def _set_running(self, running: bool) -> None:
        state = "disabled" if running else "normal"
        for button in (self.start_button, self.add_button, self.folder_button,
                       self.remove_button, self.clear_button):
            button.configure(state=state)
        self.cancel_button.configure(state="normal" if running else "disabled")

    def _start(self) -> None:
        if self._busy:
            return
        if not self.files:
            messagebox.showinfo(APP_TITLE, "请先添加 PDF 文件。")
            return
        self._cancel.clear()
        self._set_running(True)
        self.open_button.configure(state="disabled")
        self.progress.configure(maximum=100, value=0)
        self.summary_text.set("")
        for iid in self.tree.get_children():
            self._set_status(iid, "排队中", "st_wait")
        self.status_text.set(f"开始处理 {len(self.files)} 个 PDF…")

        files = list(self.files)
        # 相对路径要基于确定的目录解析：双击启动时 cwd 不确定，
        # 直接用 Path("out/汇总.xlsx") 可能落到意料之外的位置。
        # 这里统一解析成绝对路径，并把结果显示在输入框里，用户能一眼看到写到哪。
        output = self._resolve_output()
        self.output_file.set(str(output))
        self._worker = threading.Thread(target=self._run, args=(files, output), daemon=True)
        self._worker.start()

    def _resolve_output(self) -> Path:
        """把输入框里的路径解析成绝对路径。

        - 空 → 桌面默认文件
        - 相对路径 → 相对于桌面（用户直觉上最容易找到的位置）
        - 绝对路径 → 原样（补上 .xlsx 后缀）
        - 指向已存在的目录 → 目录下用默认文件名
        """
        raw = self.output_file.get().strip()
        path = Path(raw).expanduser() if raw else default_output_file()

        # 先判断"是否已存在的目录"：要在补后缀之前判断，
        # 否则 /tmp 会被当成 tmp.xlsx
        if path.is_dir():
            return (path / default_output_file().name).resolve()

        if not path.is_absolute():
            path = Path.home() / "Desktop" / path

        if path.suffix.lower() != ".xlsx":
            path = path.with_name(path.name + ".xlsx")
        return path.resolve()

    def _run(self, files: List[Path], output: Path) -> None:
        try:
            results = convert_many(
                files,
                output,
                workers=DEFAULT_WORKERS,
                on_progress=lambda progress: self._events.put(("progress", progress)),
                on_result=lambda result: self._events.put(("result", result)),
                cancel=self._cancel,
            )
        except Exception as exc:  # noqa: BLE001 - 交给 UI 报错，不静默
            self._events.put(("error", f"{type(exc).__name__}: {exc}"))
            return
        saved = next((item.output for item in results if item.output), output)
        self._events.put(("done", results, saved))

    def _set_status(self, iid: str, text: str, tag: str) -> None:
        if not self.tree.exists(iid):
            return
        self.tree.set(iid, "status", text)
        base = [t for t in self.tree.item(iid, "tags") if not str(t).startswith("st_")]
        self.tree.item(iid, tags=[*base, tag])

    def destroy(self) -> None:
        """关窗时停掉轮询，避免后台线程收尾时操作已销毁的控件。"""
        self._alive = False
        super().destroy()

    def _drain_events(self) -> None:
        """每 100ms 消费一次事件队列，1000 份文件也不会淹没 UI 线程。

        关闭窗口后转换线程可能还在收尾（会继续往队列里塞结果），
        必须在这里就停下，否则 `after` 轮询会去 configure 已销毁的控件并抛 TclError。
        """
        if not self._alive:
            return
        dirty = False
        try:
            while True:
                event = self._events.get_nowait()
                kind = event[0]
                if kind == "progress":
                    self._last_progress = event[1]
                    dirty = True
                elif kind == "result":
                    result: Result = event[1]
                    tag = "st_ok" if result.status == "ok" else "st_fail"
                    self._set_status(str(result.pdf), result.message, tag)
                elif kind == "done":
                    self._on_done(event[1], event[2])
                elif kind == "error":
                    self._on_error(event[1])
                if not self._alive:  # 处理事件时窗口可能已被关掉
                    return
        except queue.Empty:
            pass
        except tk.TclError:
            return  # 控件已销毁，静默停止
        if dirty:
            try:
                self._render_progress(self._last_progress)
            except tk.TclError:
                return
        if self._alive:
            self.after(100, self._drain_events)

    def _render_progress(self, progress: Optional[Progress]) -> None:
        if progress is None:
            return
        self.progress.configure(value=progress.percent)
        self.status_text.set(
            f"{progress.done}/{progress.total} · {progress.current}"
        )
        self.summary_text.set(
            f"成功 {progress.ok} · 失败 {progress.failed} · 已用 {format_duration(progress.elapsed)}"
            f" · 剩余约 {format_duration(progress.eta_seconds)}"
        )

    def _on_done(self, results: List[Result], output: Path) -> None:
        self._set_running(False)
        self._last_output = output
        ok = sum(1 for item in results if item.status == "ok")
        failed = len(results) - ok
        progress = self._last_progress
        elapsed = progress.elapsed if progress else 0.0
        self.progress.configure(value=100 if results else 0)
        self.status_text.set(
            f"完成 {len(results)} 个：成功 {ok}，失败 {failed}，耗时 {format_duration(elapsed)}"
        )
        self.summary_text.set(f"输出：{output}")
        if ok:
            self.open_button.configure(state="normal")
        if failed:
            messagebox.showwarning(
                APP_TITLE,
                f"成功 {ok} 个，失败 {failed} 个。\n失败原因见列表中的状态列。\n\n输出：{output}",
            )
        else:
            messagebox.showinfo(APP_TITLE, f"已汇总 {ok} 个 PDF。\n\n输出：{output}")

    def _on_error(self, message: str) -> None:
        self._set_running(False)
        self.status_text.set("转换失败")
        messagebox.showerror(APP_TITLE, message)

    def _cancel_run(self) -> None:
        if not self._busy:
            return
        self._cancel.set()
        self.status_text.set("正在取消…（已开始的文件会处理完）")


def run() -> None:
    app = App()
    app.mainloop()
