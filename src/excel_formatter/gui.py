"""图形界面：选文件/文件夹、设置选项、显示进度与日志。

对应参考项目 App/MainWindow.xaml 的交互，用 tkinter 实现，不引入额外依赖。
所有耗时的排版工作放在后台线程，通过队列回传进度，避免界面卡死。
"""

from __future__ import annotations

import os
import queue
import sys
import threading
import traceback
from typing import List, Optional, Sequence

import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from . import __version__
from .formatter import FormattingError, run_batch
from .planner import (
    BatchPlanningError,
    BatchRequest,
    InputMode,
    ProcessingMode,
    find_skipped_legacy_files,
    plan_batch,
)

APP_TITLE = "Excel 报表排版工具"
WINDOW_WIDTH = 900
WINDOW_HEIGHT = 720
MIN_WIDTH = 760
MIN_HEIGHT = 640

FONT_FAMILY = "Microsoft YaHei UI"
LOG_FONT_FAMILY = "Consolas"

# 自检模式下不弹模态框，否则会阻塞进程。
_SILENT = bool(os.environ.get("XLFMT_AUTOTEST_INPUT"))


def _notify(title: str, text: str, warning: bool = False) -> None:
    if _SILENT:
        return
    if warning:
        messagebox.showwarning(title, text)
    else:
        messagebox.showinfo(title, text)


DESCRIPTION = (
    "纯白底纯黑字，统一已有边框。全表数字和英文用新罗马，中文用宋体。\n"
    "金额按千分位、两位小数右对齐，自动避开序号、年份、日期等非金额列。\n"
    "按内容自动选择 A4 横向或纵向，页边距上 2 cm、下 3 cm、左右各 1.5 cm。\n"
    "打印一页宽，识别表头并设置跨页重复；按文字换行数自动调高行高。"
)


def _resource_path(relative: str) -> str:
    """打包后从临时解包目录取资源，开发时从包目录取。"""
    base = getattr(sys, "_MEIPASS", None)
    if base is None:
        base = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, relative)


def _enable_dpi_awareness() -> None:
    """避免高分屏下界面模糊。"""
    if sys.platform != "win32":
        return
    try:
        import ctypes

        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        try:
            import ctypes

            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:
            pass


class _Selection:
    """当前输入选择：一批文件，或一个目录。"""

    __slots__ = ("mode", "files", "folder")

    def __init__(self) -> None:
        self.mode: Optional[InputMode] = None
        self.files: List[str] = []
        self.folder: Optional[str] = None

    def clear(self) -> None:
        self.mode = None
        self.files = []
        self.folder = None

    @property
    def is_empty(self) -> bool:
        return self.mode is None

    def describe(self) -> str:
        if self.mode is InputMode.FILES:
            return "已选 %d 个文件" % len(self.files)
        if self.mode is InputMode.FOLDER:
            return "已选目录：%s" % self.folder
        return "尚未选择输入"


class MainWindow:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.selection = _Selection()
        self.output_directory: Optional[str] = None
        self.worker: Optional[threading.Thread] = None
        self.messages: "queue.Queue[tuple]" = queue.Queue()

        self.format_numbers = tk.BooleanVar(value=True)
        self.uniform_border = tk.BooleanVar(value=True)
        self.recursive = tk.BooleanVar(value=False)
        self.status_text = tk.StringVar(value="就绪")

        self._configure_window()
        self._build_widgets()
        self._poll_messages()

    # ------------------------------------------------------------ 窗口
    def _configure_window(self) -> None:
        self.root.title("%s %s" % (APP_TITLE, __version__))
        self.root.geometry("%dx%d" % (WINDOW_WIDTH, WINDOW_HEIGHT))
        self.root.minsize(MIN_WIDTH, MIN_HEIGHT)

        icon_path = _resource_path(os.path.join("icon", "icon.ico"))
        if os.path.exists(icon_path):
            try:
                self.root.iconbitmap(icon_path)
            except tk.TclError:
                pass

        style = ttk.Style()
        try:
            style.theme_use("vista")
        except tk.TclError:
            pass
        style.configure(".", font=(FONT_FAMILY, 9))
        style.configure("Title.TLabel", font=(FONT_FAMILY, 12, "bold"))
        style.configure("Hint.TLabel", foreground="#555555")
        style.configure("Go.TButton", font=(FONT_FAMILY, 10, "bold"))

    def _build_widgets(self) -> None:
        outer = ttk.Frame(self.root, padding=14)
        outer.pack(fill="both", expand=True)

        header = ttk.Frame(outer)
        header.pack(fill="x")
        ttk.Label(header, text=APP_TITLE, style="Title.TLabel").pack(side="left")
        ttk.Label(
            header, text="  版本 %s" % __version__, style="Hint.TLabel"
        ).pack(side="left", pady=(4, 0))

        ttk.Label(
            outer, text=DESCRIPTION, style="Hint.TLabel", justify="left"
        ).pack(fill="x", pady=(6, 12))

        self._build_input_section(outer)
        self._build_option_section(outer)
        self._build_action_section(outer)
        self._build_log_section(outer)
        self._apply_geometry()

    def _apply_geometry(self) -> None:
        """按控件实际需要的高度定窗口尺寸，避免日志区被裁掉。"""
        self.root.update_idletasks()
        width = max(WINDOW_WIDTH, self.root.winfo_reqwidth())
        height = max(WINDOW_HEIGHT, self.root.winfo_reqheight())
        self.root.geometry("%dx%d" % (width, height))
        self.root.minsize(
            max(MIN_WIDTH, min(width, self.root.winfo_reqwidth())),
            max(MIN_HEIGHT, min(height, self.root.winfo_reqheight())),
        )

    def _build_input_section(self, parent: ttk.Frame) -> None:
        box = ttk.LabelFrame(parent, text="输入与输出", padding=10)
        box.pack(fill="x")

        row = ttk.Frame(box)
        row.pack(fill="x")
        ttk.Button(row, text="选择文件…", command=self._choose_files, width=14).pack(side="left")
        ttk.Button(row, text="选择文件夹…", command=self._choose_folder, width=14).pack(
            side="left", padx=(8, 0)
        )
        ttk.Button(row, text="清空", command=self._clear_selection, width=8).pack(
            side="left", padx=(8, 0)
        )
        self.selection_label = ttk.Label(row, text="尚未选择输入", style="Hint.TLabel")
        self.selection_label.pack(side="left", padx=(12, 0))

        output_row = ttk.Frame(box)
        output_row.pack(fill="x", pady=(8, 0))
        ttk.Button(
            output_row, text="输出目录…", command=self._choose_output, width=14
        ).pack(side="left")
        self.output_label = ttk.Label(
            output_row, text="与原文件同目录（文件名追加 _已排版）", style="Hint.TLabel"
        )
        self.output_label.pack(side="left", padx=(12, 0))

        list_row = ttk.Frame(box)
        list_row.pack(fill="both", expand=True, pady=(8, 0))
        self.file_list = tk.Listbox(
            list_row, height=5, font=(FONT_FAMILY, 9), activestyle="none"
        )
        scroll = ttk.Scrollbar(list_row, orient="vertical", command=self.file_list.yview)
        self.file_list.configure(yscrollcommand=scroll.set)
        self.file_list.pack(side="left", fill="both", expand=True)
        scroll.pack(side="right", fill="y")

    def _build_option_section(self, parent: ttk.Frame) -> None:
        box = ttk.LabelFrame(parent, text="处理选项", padding=10)
        box.pack(fill="x", pady=(10, 0))

        ttk.Checkbutton(
            box, text="数字格式（千分位、两位小数）", variable=self.format_numbers
        ).pack(side="left")
        ttk.Checkbutton(
            box, text="统一边框", variable=self.uniform_border
        ).pack(side="left", padx=(18, 0))
        self.recursive_check = ttk.Checkbutton(
            box, text="包含子目录", variable=self.recursive
        )
        self.recursive_check.pack(side="left", padx=(18, 0))
        self.recursive_check.state(["disabled"])

    def _build_action_section(self, parent: ttk.Frame) -> None:
        box = ttk.Frame(parent)
        box.pack(fill="x", pady=(10, 0))

        self.start_button = ttk.Button(
            box, text="开始排版", command=self._start, style="Go.TButton", width=16
        )
        self.start_button.pack(side="left")
        self.open_output_button = ttk.Button(
            box, text="打开输出目录", command=self._open_output, width=14
        )
        self.open_output_button.pack(side="left", padx=(8, 0))
        self.open_output_button.state(["disabled"])

        ttk.Label(box, textvariable=self.status_text, style="Hint.TLabel").pack(
            side="left", padx=(14, 0)
        )

        self.progress = ttk.Progressbar(parent, mode="determinate", maximum=100)
        self.progress.pack(fill="x", pady=(8, 0))

    def _build_log_section(self, parent: ttk.Frame) -> None:
        box = ttk.LabelFrame(parent, text="日志", padding=8)
        box.pack(fill="both", expand=True, pady=(10, 0))

        self.log = tk.Text(
            box,
            height=8,
            wrap="word",
            font=(LOG_FONT_FAMILY, 9),
            background="#fbfbfb",
            relief="flat",
            borderwidth=1,
        )
        scroll = ttk.Scrollbar(box, orient="vertical", command=self.log.yview)
        self.log.configure(yscrollcommand=scroll.set, state="disabled")
        self.log.pack(side="left", fill="both", expand=True)
        scroll.pack(side="right", fill="y")

    # ------------------------------------------------------------ 日志
    def _append_log(self, message: str) -> None:
        self.log.configure(state="normal")
        self.log.insert("end", message.rstrip() + "\n")
        self.log.see("end")
        self.log.configure(state="disabled")

    # ------------------------------------------------------------ 选择
    def _choose_files(self) -> None:
        paths = filedialog.askopenfilenames(
            title="选择要排版的 Excel 文件",
            filetypes=[
                ("Excel 工作簿", "*.xlsx *.xls"),
                ("所有文件", "*.*"),
            ],
        )
        if not paths:
            return
        self.selection.clear()
        self.selection.mode = InputMode.FILES
        self.selection.files = list(paths)
        self._refresh_selection()

    def _choose_folder(self) -> None:
        folder = filedialog.askdirectory(title="选择包含 Excel 文件的目录")
        if not folder:
            return
        self.selection.clear()
        self.selection.mode = InputMode.FOLDER
        self.selection.folder = folder
        self._refresh_selection()

    def _clear_selection(self) -> None:
        self.selection.clear()
        self._refresh_selection()

    def _choose_output(self) -> None:
        folder = filedialog.askdirectory(title="选择输出目录")
        if not folder:
            return
        self.output_directory = folder
        self.output_label.configure(text=folder)
        self.open_output_button.state(["!disabled"])

    def _refresh_selection(self) -> None:
        self.file_list.delete(0, "end")
        if self.selection.mode is InputMode.FILES:
            for path in self.selection.files:
                self.file_list.insert("end", os.path.basename(path))
            self.recursive_check.state(["disabled"])
        elif self.selection.mode is InputMode.FOLDER:
            self.file_list.insert("end", self.selection.folder or "")
            self.recursive_check.state(["!disabled"])
        else:
            self.recursive_check.state(["disabled"])

        self.selection_label.configure(text=self.selection.describe())
        if self.selection.is_empty:
            self.status_text.set("就绪")

    # ------------------------------------------------------------ 执行
    def _current_modes(self) -> int:
        modes = ProcessingMode.NONE.value
        if self.format_numbers.get():
            modes |= ProcessingMode.NUMBER_FORMAT.value
        if self.uniform_border.get():
            modes |= ProcessingMode.BORDER_UNIFORM.value
        return modes

    def _start(self) -> None:
        if self.worker is not None and self.worker.is_alive():
            return
        if self.selection.is_empty:
            _notify(APP_TITLE, "请先选择要排版的文件或文件夹。")
            return

        modes = self._current_modes()
        if modes == ProcessingMode.NONE.value:
            _notify(APP_TITLE, "至少要选择一种处理类型。")
            return

        request = BatchRequest(
            mode=self.selection.mode,
            selected_files=tuple(self.selection.files),
            selected_folder=self.selection.folder,
            include_subfolders=bool(self.recursive.get()),
            output_root_directory=self.output_directory,
            processing_modes=modes,
        )

        self.start_button.state(["disabled"])
        self.progress.configure(value=0)
        self.status_text.set("正在准备…")
        self._append_log("—" * 46)

        self.worker = threading.Thread(
            target=self._run_batch, args=(request,), daemon=True
        )
        self.worker.start()

    def _run_batch(self, request: BatchRequest) -> None:
        """后台线程：只做计算，一切界面更新都通过队列回传。"""
        try:
            operations = plan_batch(request)
            if not operations:
                self.messages.put(("done", None, "没有找到可处理的 xlsx / xls 文件。", True))
                return

            self.messages.put(("status", "待处理 %d 个文件…" % len(operations)))
            self.messages.put(("total", len(operations)))

            def progress(index: int, total: int, message: str) -> None:
                self.messages.put(("progress", index, total, message))

            summary = run_batch(operations, request.processing_modes, progress=progress)

            skipped = find_skipped_legacy_files(request)
            if skipped:
                self.messages.put(
                    ("log", "已跳过 %d 个暂不支持的文件（支持 .xlsx / .xls）。" % len(skipped))
                )

            for message in summary.failed_messages:
                self.messages.put(("log", message))
            for warning in summary.warnings:
                self.messages.put(("log", "提示：" + warning))

            self.messages.put(
                ("done", summary, summary.completion_message, summary.failure_count > 0)
            )
        except BatchPlanningError as error:
            self.messages.put(("done", None, "规划失败：%s" % error, True))
        except FormattingError as error:
            self.messages.put(("done", None, "排版失败：%s" % error, True))
        except Exception:  # noqa: BLE001 - 界面必须兜住所有异常
            self.messages.put(("log", traceback.format_exc()))
            self.messages.put(("done", None, "发生未预期的错误，详见日志。", True))

    # ------------------------------------------------------------ 消息泵
    def _poll_messages(self) -> None:
        try:
            while True:
                message = self.messages.get_nowait()
                kind = message[0]
                if kind == "log":
                    self._append_log(message[1])
                elif kind == "status":
                    self.status_text.set(message[1])
                elif kind == "total":
                    self.progress.configure(maximum=max(1, message[1]), value=0)
                elif kind == "progress":
                    _, index, total, text = message
                    self.progress.configure(maximum=max(1, total), value=index)
                    self.status_text.set("%d/%d" % (index, total))
                    self._append_log("[%d/%d] %s" % (index, total, text))
                elif kind == "done":
                    self._finish(message[1], message[2], message[3])
        except queue.Empty:
            pass
        self.root.after(80, self._poll_messages)

    def _finish(self, summary, text: str, failed: bool) -> None:
        self.start_button.state(["!disabled"])
        self.status_text.set("完成" if not failed else "有失败项")
        self._append_log(text)
        if summary is not None and summary.success_count:
            self.open_output_button.state(["!disabled"])
            if self.output_directory:
                self.progress.configure(value=self.progress.cget("maximum"))
        if failed:
            _notify(APP_TITLE, text, warning=True)
        else:
            _notify(APP_TITLE, text)

    def _open_output(self) -> None:
        folder = self.output_directory
        if not folder:
            if self.selection.mode is InputMode.FOLDER and self.selection.folder:
                folder = self.selection.folder
            elif self.selection.files:
                folder = os.path.dirname(self.selection.files[0])
        if not folder or not os.path.isdir(folder):
            return
        try:
            if sys.platform == "win32":
                os.startfile(folder)  # type: ignore[attr-defined]
            else:
                import subprocess

                subprocess.Popen(["xdg-open", folder])
        except Exception as error:  # noqa: BLE001
            _notify(APP_TITLE, "无法打开目录：%s" % error, warning=True)


def _run_autotest(root: tk.Tk, window: "MainWindow") -> None:
    """无头自检：按环境变量指定的输入/输出跑一遍，然后退出。

    只在设置了 XLFMT_AUTOTEST_INPUT 时触发，正常使用完全不受影响。
    用于打包后验证 exe 内的排版链路是否完好。
    """
    source = os.environ.get("XLFMT_AUTOTEST_INPUT")
    target = os.environ.get("XLFMT_AUTOTEST_OUTPUT")
    if not source or not target:
        return

    window.selection.clear()
    window.selection.mode = InputMode.FOLDER
    window.selection.folder = source
    window.output_directory = target
    window._refresh_selection()
    window._start()

    def check() -> None:
        if window.worker is not None and window.worker.is_alive():
            root.after(120, check)
            return
        # 等消息泵把 done 处理完
        root.after(400, finish)

    def finish() -> None:
        window._append_log("自检结束")
        root.after(200, root.destroy)

    root.after(300, check)


def main(argv: Optional[Sequence[str]] = None) -> int:
    _enable_dpi_awareness()
    root = tk.Tk()
    window = MainWindow(root)
    _run_autotest(root, window)
    root.mainloop()
    return 0


if __name__ == "__main__":  # pragma: no cover
    raise SystemExit(main())
