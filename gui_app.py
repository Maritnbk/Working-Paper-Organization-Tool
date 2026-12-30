"""底稿资料整理工具的 Windows 图形界面入口（也用于 PyInstaller 打包）。"""

from __future__ import annotations

import os
import sys
import time

_STARTUP_TRACE = os.environ.get("WPO_STARTUP_TRACE") == "1"
_STARTUP_T0 = time.perf_counter()
_STARTUP_MARKS: list[tuple[str, float]] = []


def _startup_mark(stage: str) -> None:
    """启动计时：仅在 WPO_STARTUP_TRACE=1 时记录，正常启动无额外行为。"""
    if _STARTUP_TRACE:
        _STARTUP_MARKS.append((stage, time.perf_counter() - _STARTUP_T0))


def _startup_flush() -> None:
    """把启动计时写入 WPO_STARTUP_TRACE_FILE（默认 %TEMP%\\wpo-startup.log）。"""
    if not _STARTUP_TRACE:
        return
    _startup_mark("flush")
    path = os.environ.get("WPO_STARTUP_TRACE_FILE") or os.path.join(
        os.environ.get("TEMP", "."), "wpo-startup.log"
    )
    try:
        with open(path, "w", encoding="utf-8") as handle:
            handle.write(
                f"python={sys.version.split()[0]} frozen={getattr(sys, 'frozen', False)}\n"
            )
            handle.write(f"executable={sys.executable}\n")
            handle.write(f"argv={sys.argv!r}\n")
            heavy = [
                name
                for name in ("lxml", "xlrd", "xlwt", "PIL", "ssl")
                if name in sys.modules
            ]
            lazy = [
                name
                for name in ("organizer.cli", "organizer.updater")
                if name in sys.modules
            ]
            handle.write(f"heavy_modules_before_idle={heavy}\n")
            handle.write(f"lazy_modules_before_idle={lazy}\n")
            for stage, seconds in _STARTUP_MARKS:
                handle.write(f"{seconds * 1000:8.1f} ms  {stage}\n")
    except OSError:
        pass


_startup_mark("module_top")

import ctypes
import queue
import subprocess
import threading
import traceback
import webbrowser
from contextlib import redirect_stderr, redirect_stdout
from pathlib import Path
from types import ModuleType
from typing import TYPE_CHECKING


def _bootstrap_source_paths() -> None:
    """源码运行时把 src 与本地依赖目录加入搜索路径；打包后无需处理。"""
    if getattr(sys, "frozen", False):
        return
    root = Path(__file__).resolve().parent
    src = root / "src"
    if src.is_dir():
        text = str(src)
        if text not in sys.path:
            sys.path.insert(0, text)
    libs = root / ".pylibs"
    if libs.is_dir() and not (
        os.name == "nt" and not any(libs.rglob("*.pyd"))
    ):
        text = str(libs)
        if text not in sys.path:
            sys.path.insert(0, text)


_bootstrap_source_paths()
_startup_mark("source_paths")

import tkinter as tk
import tkinter.font as tkfont
from tkinter import filedialog, messagebox, scrolledtext, ttk

try:
    from PIL import Image, ImageDraw, ImageTk
except Exception:  # pragma: no cover - 仅在缺少 Pillow 时回退
    Image = None  # type: ignore[assignment]
    ImageDraw = None  # type: ignore[assignment]
    ImageTk = None  # type: ignore[assignment]

from organizer.scanner import default_output_root
from organizer.version import APP_VERSION
_startup_mark("imports_done")

if TYPE_CHECKING:
    from organizer.updater import UpdateCheckResult

_UPDATER_MODULE: ModuleType | None = None


def _updater() -> ModuleType:
    """首次检查/下载更新时才加载 updater（其内部会导入 ssl）。"""
    global _UPDATER_MODULE
    if _UPDATER_MODULE is None:
        from organizer import updater as module

        _UPDATER_MODULE = module
    return _UPDATER_MODULE


def _releases_page_url() -> str:
    return str(_updater().RELEASES_PAGE_URL)


APP_TITLE = "底稿资料整理"

FONT = "Microsoft YaHei UI"
MONO_FONT = "Consolas"


def _format_bytes(size: int) -> str:
    value = float(max(0, size))
    for unit in ("B", "KB", "MB", "GB"):
        if value < 1024 or unit == "GB":
            return f"{int(value)} B" if unit == "B" else f"{value:.1f} {unit}"
        value /= 1024
    return f"{value:.1f} GB"

SIDEBAR_BG = "#0b2a49"
SIDEBAR_ACTIVE = "#173f66"
SIDEBAR_HOVER = "#123657"
SIDEBAR_ACTIVE_HOVER = "#1b466f"
SIDEBAR_TEXT = "#ffffff"
SIDEBAR_MUTED = "#a9c3dd"

MAIN_BG = "#f4f7fb"
CARD_BG = "#ffffff"
CARD_BORDER = "#e2e9f2"
TEXT_DARK = "#17314c"
TEXT_MUTED = "#74859a"
ACCENT = "#2563eb"
ACCENT_HOVER = "#1d4fd8"

SUPPORTED_FILETYPES = [
    (
        "支持的文件",
        "*.xlsx *.xls *.pdf *.jpg *.jpeg *.png *.bmp *.tif *.tiff *.webp *.gif "
        "*.doc *.docx *.docm *.dot *.dotx *.rtf *.odt",
    ),
    ("所有文件", "*.*"),
]


def _resource_path(name: str) -> Path | None:
    """打包后从 PyInstaller 解包目录取资源，源码运行时从项目目录取。"""
    base = getattr(sys, "_MEIPASS", None)
    if base is not None:
        candidate = Path(base) / name
        if candidate.exists():
            return candidate
    root = Path(__file__).resolve().parent
    for candidate in (root / name, root / "icon" / name):
        if candidate.exists():
            return candidate
    return None


def _enable_dpi_awareness() -> None:
    if sys.platform != "win32":
        return
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        try:
            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:
            pass


def _round_rect(
    canvas: tk.Canvas,
    x1: float,
    y1: float,
    x2: float,
    y2: float,
    radius: float,
    **kwargs: object,
) -> int:
    """在 Canvas 上画圆角矩形（用平滑多边形近似）。"""
    radius = max(0.0, min(float(radius), (x2 - x1) / 2.0, (y2 - y1) / 2.0))
    points = [
        x1 + radius,
        y1,
        x2 - radius,
        y1,
        x2,
        y1,
        x2,
        y1 + radius,
        x2,
        y2 - radius,
        x2,
        y2,
        x2 - radius,
        y2,
        x1 + radius,
        y2,
        x1,
        y2,
        x1,
        y2 - radius,
        x1,
        y1 + radius,
        x1,
        y1,
    ]
    return canvas.create_polygon(
        points, smooth=True, splinesteps=24, **kwargs
    )


_ROUND_IMAGE_CACHE: dict[tuple[object, ...], object] = {}


def _round_image(
    width: int,
    height: int,
    radius: float,
    fill: str,
    outline: str = "",
    border_width: float = 1.0,
) -> object | None:
    """生成抗锯齿圆角图片；Pillow 不可用时返回 None 走 Canvas 回退。"""
    if Image is None or ImageDraw is None or ImageTk is None:
        return None
    width = max(1, int(round(width)))
    height = max(1, int(round(height)))
    key = (
        width,
        height,
        round(float(radius), 2),
        fill,
        outline or "",
        round(float(border_width), 2),
    )
    cached = _ROUND_IMAGE_CACHE.get(key)
    if cached is not None:
        return cached
    scale = 3
    image = Image.new("RGBA", (width * scale, height * scale), (0, 0, 0, 0))
    draw = ImageDraw.Draw(image)
    border = max(1, int(round(border_width * scale))) if outline else 0
    corner = max(
        0,
        min(
            int(round(radius * scale)),
            (width * scale) // 2,
            (height * scale) // 2,
        ),
    )
    inset = border / 2.0
    draw.rounded_rectangle(
        (
            inset,
            inset,
            width * scale - 1 - inset,
            height * scale - 1 - inset,
        ),
        radius=corner,
        fill=fill,
        outline=outline or None,
        width=border,
    )
    resampling = getattr(Image, "Resampling", Image)
    image = image.resize((width, height), resampling.LANCZOS)
    photo = ImageTk.PhotoImage(image)
    if len(_ROUND_IMAGE_CACHE) > 256:
        _ROUND_IMAGE_CACHE.clear()
    _ROUND_IMAGE_CACHE[key] = photo
    return photo


class _RoundedCard(tk.Canvas):
    """带圆角背景和边框的卡片容器，内部可放普通 Frame 子控件。"""

    def __init__(
        self,
        parent: tk.Misc,
        *,
        bg: str = CARD_BG,
        border: str = CARD_BORDER,
        parent_bg: str = MAIN_BG,
        radius: float = 12,
        padding: tuple[int, int] = (16, 13),
        expand: bool = False,
        width: int = 1,
    ) -> None:
        super().__init__(
            parent,
            bg=parent_bg,
            highlightthickness=0,
            bd=0,
            width=width,
            height=1,
        )
        self._bg = bg
        self._border = border
        self._radius = radius
        self._padx, self._pady = padding
        self._expand = expand
        self.inner = tk.Frame(self, bg=bg)
        self._window = self.create_window(
            self._padx, self._pady, window=self.inner, anchor="nw"
        )
        self.bind("<Configure>", self._on_canvas_configure)
        self.inner.bind("<Configure>", self._on_inner_configure)
        self.after_idle(self._sync_height)

    def _on_canvas_configure(self, event: tk.Event) -> None:
        if event.width <= 1:
            return
        self.itemconfigure(
            self._window, width=max(1, event.width - 2 * self._padx)
        )
        if self._expand:
            self.itemconfigure(
                self._window,
                height=max(1, event.height - 2 * self._pady),
            )
        else:
            self._sync_height()
        self._redraw(event.width, event.height)

    def _on_inner_configure(self, event: tk.Event) -> None:
        self._sync_height()

    def _sync_height(self) -> None:
        if self._expand:
            return
        req_height = max(1, self.inner.winfo_reqheight())
        needed = req_height + 2 * self._pady
        try:
            current_item_height = int(
                float(self.itemcget(self._window, "height") or 0)
            )
        except (TypeError, ValueError, tk.TclError):
            current_item_height = 0
        if current_item_height != req_height:
            self.itemconfigure(self._window, height=req_height)
        if abs(self.winfo_reqheight() - needed) > 1:
            self.configure(height=needed)

    def _redraw(self, width: int, height: int) -> None:
        self.delete("shape")
        if width <= 1 or height <= 1:
            return
        photo = _round_image(
            width,
            height,
            self._radius,
            self._bg,
            self._border,
            1,
        )
        if photo is not None:
            self.create_image(
                0, 0, image=photo, anchor="nw", tags=("shape",)
            )
        else:
            _round_rect(
                self,
                0.5,
                0.5,
                width - 0.5,
                height - 0.5,
                self._radius,
                fill=self._bg,
                outline=self._border,
                width=1,
                tags=("shape",),
            )
        self.tag_lower("shape")


class _RoundedButton(tk.Canvas):
    """自绘圆角按钮，支持主按钮、次按钮、文字按钮和侧栏导航样式。"""

    _STYLES: dict[str, dict[str, object]] = {
        "primary": {
            "fill": ACCENT,
            "hover": ACCENT_HOVER,
            "disabled_fill": "#a9c1ee",
            "fg": "#ffffff",
            "disabled_fg": "#ffffff",
            "border": ACCENT,
            "hover_border": ACCENT_HOVER,
            "disabled_border": "#a9c1ee",
            "font": (FONT, 10, "bold"),
            "padx": 16,
            "pady": 8,
            "radius": 9,
            "anchor": "center",
        },
        "secondary": {
            "fill": "#ffffff",
            "hover": "#f6f9fc",
            "disabled_fill": "#f7f9fc",
            "fg": "#284663",
            "disabled_fg": "#a9b6c5",
            "border": "#d5dfeb",
            "hover_border": "#b9c9dc",
            "disabled_border": "#e7edf4",
            "font": (FONT, 9),
            "padx": 13,
            "pady": 7,
            "radius": 9,
            "anchor": "center",
        },
        "text": {
            "fill": MAIN_BG,
            "hover": "#e8eff8",
            "disabled_fill": MAIN_BG,
            "fg": "#6b7d93",
            "disabled_fg": "#a9b6c5",
            "border": MAIN_BG,
            "hover_border": "#e8eff8",
            "disabled_border": MAIN_BG,
            "font": (FONT, 9),
            "padx": 10,
            "pady": 7,
            "radius": 8,
            "anchor": "center",
        },
        "nav": {
            "fill": SIDEBAR_BG,
            "hover": SIDEBAR_HOVER,
            "disabled_fill": SIDEBAR_BG,
            "fg": SIDEBAR_MUTED,
            "disabled_fg": SIDEBAR_MUTED,
            "border": SIDEBAR_BG,
            "hover_border": SIDEBAR_HOVER,
            "disabled_border": SIDEBAR_BG,
            "font": (FONT, 9),
            "padx": 17,
            "pady": 10,
            "radius": 8,
            "anchor": "w",
        },
        "nav_active": {
            "fill": SIDEBAR_ACTIVE,
            "hover": SIDEBAR_ACTIVE_HOVER,
            "disabled_fill": SIDEBAR_ACTIVE,
            "fg": "#ffffff",
            "disabled_fg": "#ffffff",
            "border": SIDEBAR_ACTIVE,
            "hover_border": SIDEBAR_ACTIVE_HOVER,
            "disabled_border": SIDEBAR_ACTIVE,
            "font": (FONT, 9, "bold"),
            "padx": 17,
            "pady": 10,
            "radius": 8,
            "anchor": "w",
            "accent": "#63b3ff",
        },
    }

    def __init__(
        self,
        parent: tk.Misc,
        text: str,
        command: object | None = None,
        *,
        style: str = "secondary",
        parent_bg: str | None = None,
        height: int | None = None,
        width: int | None = None,
        state: str = "normal",
    ) -> None:
        cfg = self._STYLES[style]
        self._cfg = cfg
        self._text = text
        self._command = command
        self._state = state
        self._hover = False
        self._font = tkfont.Font(font=cfg["font"])
        self._req_width = (
            width
            if width is not None
            else self._font.measure(text) + 2 * int(cfg["padx"])
        )
        self._req_height = (
            height
            if height is not None
            else self._font.metrics("linespace") + 2 * int(cfg["pady"])
        )
        if parent_bg is None:
            try:
                parent_bg = str(parent.cget("bg"))
            except Exception:
                parent_bg = MAIN_BG
        self._parent_bg = parent_bg
        super().__init__(
            parent,
            width=self._req_width,
            height=self._req_height,
            bg=parent_bg,
            highlightthickness=0,
            bd=0,
            cursor="hand2" if command and state != "disabled" else "arrow",
        )
        self.bind("<Configure>", lambda _e: self._draw())
        self.bind("<Button-1>", self._on_click)
        self.bind("<Enter>", self._on_enter)
        self.bind("<Leave>", self._on_leave)
        self._draw()

    def _on_click(self, _event: tk.Event | None = None) -> None:
        if self._state != "disabled" and callable(self._command):
            self._command()

    def _on_enter(self, _event: tk.Event | None = None) -> None:
        if self._state != "disabled" and callable(self._command):
            self._hover = True
            self._draw()

    def _on_leave(self, _event: tk.Event | None = None) -> None:
        if self._hover:
            self._hover = False
            self._draw()

    def _set_state(self, state: str) -> None:
        self._state = state
        self._hover = False
        try:
            super().configure(
                cursor="hand2"
                if callable(self._command) and state != "disabled"
                else "arrow"
            )
        except Exception:
            pass
        self._draw()

    def configure(self, cnf: object = None, **kw: object) -> object:
        if isinstance(cnf, dict):
            cnf = dict(cnf)
            if "state" in cnf:
                self._set_state(str(cnf.pop("state")))
        if "state" in kw:
            self._set_state(str(kw.pop("state")))
        if cnf is not None and kw:
            return super().configure(cnf, **kw)
        if cnf is not None:
            return super().configure(cnf) if cnf else None
        if kw:
            return super().configure(**kw)
        return None

    config = configure

    def _draw(self) -> None:
        width = self.winfo_width()
        height = self.winfo_height()
        if width <= 1:
            width = self._req_width
        if height <= 1:
            height = self._req_height
        self.delete("all")
        cfg = self._cfg
        if self._state == "disabled":
            fill = str(cfg["disabled_fill"])
            fg = str(cfg["disabled_fg"])
            border = str(cfg["disabled_border"])
        elif self._hover:
            fill = str(cfg["hover"])
            fg = str(cfg["fg"])
            border = str(cfg["hover_border"])
        else:
            fill = str(cfg["fill"])
            fg = str(cfg["fg"])
            border = str(cfg["border"])
        photo = _round_image(
            width,
            height,
            float(cfg["radius"]),
            fill,
            border,
            1,
        )
        if photo is not None:
            self.create_image(0, 0, image=photo, anchor="nw")
        else:
            _round_rect(
                self,
                0.5,
                0.5,
                width - 0.5,
                height - 0.5,
                float(cfg["radius"]),
                fill=fill,
                outline=border,
                width=1,
            )
        accent = cfg.get("accent")
        if accent:
            bar_photo = _round_image(
                3,
                max(2, height - 16),
                1.5,
                str(accent),
                "",
                0,
            )
            if bar_photo is not None:
                self.create_image(4, 8, image=bar_photo, anchor="nw")
            else:
                _round_rect(
                    self,
                    4,
                    8,
                    7,
                    height - 8,
                    1.5,
                    fill=str(accent),
                    outline=str(accent),
                )
        anchor = str(cfg["anchor"])
        text_x = int(cfg["padx"]) if anchor == "w" else width / 2
        self.create_text(
            text_x,
            height / 2,
            text=self._text,
            fill=fg,
            font=self._font,
            anchor=anchor,
        )


class _RoundedBadge(tk.Canvas):
    """圆角标签：用于编号、文件类型提示和状态胶囊。"""

    def __init__(
        self,
        parent: tk.Misc,
        text: str,
        *,
        bg: str,
        fg: str,
        font: tuple[object, ...],
        padx: int = 10,
        pady: int = 4,
        radius: float = 8,
        border: str = "",
        parent_bg: str = CARD_BG,
    ) -> None:
        self._font = tkfont.Font(font=font)
        width = self._font.measure(text) + 2 * padx
        height = self._font.metrics("linespace") + 2 * pady
        super().__init__(
            parent,
            width=width,
            height=height,
            bg=parent_bg,
            highlightthickness=0,
            bd=0,
        )
        photo = _round_image(
            width,
            height,
            radius,
            bg,
            border or bg,
            1,
        )
        if photo is not None:
            self.create_image(0, 0, image=photo, anchor="nw")
        else:
            _round_rect(
                self,
                0.5,
                0.5,
                width - 0.5,
                height - 0.5,
                radius,
                fill=bg,
                outline=border or bg,
                width=1,
            )
        self.create_text(
            width / 2,
            height / 2,
            text=text,
            fill=fg,
            font=self._font,
            anchor="center",
        )


class _RoundedEntry(tk.Canvas):
    """圆角输入框，内部嵌入无边框 Entry。"""

    def __init__(
        self,
        parent: tk.Misc,
        textvariable: tk.StringVar,
        *,
        parent_bg: str = CARD_BG,
        height: int = 34,
        radius: float = 9,
    ) -> None:
        super().__init__(
            parent,
            width=200,
            height=height,
            bg=parent_bg,
            highlightthickness=0,
            bd=0,
        )
        self._parent_bg = parent_bg
        self._height = height
        self._radius = radius
        self._state = "normal"
        self._focused = False
        self.entry = tk.Entry(
            self,
            textvariable=textvariable,
            relief="flat",
            bd=0,
            highlightthickness=0,
            bg="#fbfcfe",
            fg="#253f5b",
            insertbackground="#253f5b",
            disabledbackground="#f1f4f8",
            disabledforeground="#9aa9ba",
            font=(FONT, 9),
        )
        self._window = self.create_window(
            12, height / 2, window=self.entry, anchor="w"
        )
        self.bind("<Configure>", self._on_configure)
        self.entry.bind(
            "<FocusIn>", lambda _e: self._set_focus(True)
        )
        self.entry.bind(
            "<FocusOut>", lambda _e: self._set_focus(False)
        )
        self._draw()

    def _on_configure(self, event: tk.Event) -> None:
        if event.width > 1:
            self.itemconfigure(
                self._window,
                width=max(1, event.width - 24),
                height=max(1, event.height - 4),
            )
        self._draw(event.width, event.height)

    def _set_focus(self, focused: bool) -> None:
        self._focused = focused
        self._draw()

    def _draw(self, width: int | None = None, height: int | None = None) -> None:
        width = width if width is not None else self.winfo_width()
        height = height if height is not None else self.winfo_height()
        if width <= 1:
            width = 200
        if height <= 1:
            height = self._height
        self.delete("shape")
        bg = "#f1f4f8" if self._state == "disabled" else "#fbfcfe"
        border = (
            ACCENT
            if self._focused and self._state != "disabled"
            else "#d5dfeb"
        )
        photo = _round_image(
            width,
            height,
            self._radius,
            bg,
            border,
            1,
        )
        if photo is not None:
            self.create_image(
                0, 0, image=photo, anchor="nw", tags=("shape",)
            )
        else:
            _round_rect(
                self,
                0.5,
                0.5,
                width - 0.5,
                height - 0.5,
                self._radius,
                fill=bg,
                outline=border,
                width=1,
                tags=("shape",),
            )
        self.tag_lower("shape")
        self.entry.configure(bg=bg)

    def configure(self, cnf: object = None, **kw: object) -> object:
        if isinstance(cnf, dict):
            cnf = dict(cnf)
            if "state" in cnf:
                self._state = str(cnf.pop("state"))
                self.entry.configure(state=self._state)
                self._draw()
        if "state" in kw:
            self._state = str(kw.pop("state"))
            self.entry.configure(state=self._state)
            self._draw()
        if cnf is not None and kw:
            return super().configure(cnf, **kw)
        if cnf is not None:
            return super().configure(cnf) if cnf else None
        if kw:
            return super().configure(**kw)
        return None

    config = configure


class _RoundedProgress(tk.Canvas):
    """圆角进度条，支持确定进度和不确定进度动画。"""

    def __init__(
        self,
        parent: tk.Misc,
        *,
        length: int = 130,
        height: int = 8,
        parent_bg: str = MAIN_BG,
        track: str = "#dfe7f1",
        fill: str = ACCENT,
    ) -> None:
        super().__init__(
            parent,
            width=length,
            height=height,
            bg=parent_bg,
            highlightthickness=0,
            bd=0,
        )
        self._length = length
        self._height = height
        self._track = track
        self._fill = fill
        self._value = 0.0
        self._maximum = 100.0
        self._mode = "determinate"
        self._phase = 0.0
        self._after_id: str | None = None
        self.bind("<Configure>", lambda _e: self._draw())
        self._draw()

    def configure(self, cnf: object = None, **kw: object) -> object:
        options: dict[str, object] = {}
        if isinstance(cnf, dict):
            options.update(cnf)
        elif cnf is not None:
            return super().configure(cnf)
        options.update(kw)
        changed = False
        for key in ("mode", "value", "maximum"):
            if key in options:
                value = options.pop(key)
                if key == "mode":
                    self._mode = str(value)
                elif key == "value":
                    self._value = float(value)
                else:
                    self._maximum = float(value)
                changed = True
        if changed:
            self._draw()
        if options:
            return super().configure(**options)
        return None

    config = configure

    def start(self, interval: int = 10) -> None:
        self._mode = "indeterminate"
        self._phase = 0.0
        if self._after_id is not None:
            try:
                self.after_cancel(self._after_id)
            except Exception:
                pass
            self._after_id = None
        self._after_id = self.after(max(20, int(interval)), self._tick)

    def stop(self) -> None:
        if self._after_id is not None:
            try:
                self.after_cancel(self._after_id)
            except Exception:
                pass
            self._after_id = None
        self._mode = "determinate"
        self._draw()

    def _tick(self) -> None:
        self._after_id = None
        if self._mode != "indeterminate":
            return
        self._phase = (self._phase + 0.08) % 1.0
        self._draw()
        self._after_id = self.after(50, self._tick)

    def _draw(self) -> None:
        width = self.winfo_width()
        height = self.winfo_height()
        if width <= 1:
            width = self._length
        if height <= 1:
            height = self._height
        self.delete("all")
        _round_rect(
            self,
            0,
            0,
            width,
            height,
            height / 2,
            fill=self._track,
            outline="",
        )
        if self._mode == "indeterminate":
            segment = max(height * 3.0, width * 0.35)
            x = (width + segment) * self._phase - segment
            x1 = max(0.0, x)
            x2 = min(float(width), x + segment)
            if x2 > x1:
                _round_rect(
                    self,
                    x1,
                    0,
                    x2,
                    height,
                    min(height / 2, (x2 - x1) / 2),
                    fill=self._fill,
                    outline="",
                )
        else:
            ratio = (
                max(0.0, min(1.0, self._value / self._maximum))
                if self._maximum
                else 0.0
            )
            fill_width = width * ratio
            if fill_width > 0:
                _round_rect(
                    self,
                    0,
                    0,
                    fill_width,
                    height,
                    min(height / 2, fill_width / 2),
                    fill=self._fill,
                    outline="",
                )


class _FlatCheck(tk.Frame):
    """与方案 A 视觉一致的自绘复选框。"""

    def __init__(
        self,
        parent: tk.Misc,
        text: str,
        variable: tk.BooleanVar,
        *,
        bg: str = CARD_BG,
        fg: str = "#3c526a",
    ) -> None:
        super().__init__(parent, bg=bg)
        self.variable = variable
        self._bg = bg
        self._fg = fg
        self._enabled = True
        self.canvas = tk.Canvas(
            self,
            width=18,
            height=18,
            bg=bg,
            highlightthickness=0,
            bd=0,
            cursor="hand2",
        )
        self.canvas.pack(side="left")
        self.label = tk.Label(
            self,
            text=text,
            bg=bg,
            fg=fg,
            font=(FONT, 9),
            cursor="hand2",
            anchor="w",
        )
        self.label.pack(side="left", padx=(8, 0))
        self.canvas.bind("<Button-1>", self._on_click)
        self.label.bind("<Button-1>", self._on_click)
        self._trace = self.variable.trace_add("write", self._on_var_change)
        self._draw()

    def _on_click(self, _event: tk.Event | None = None) -> None:
        if self._enabled:
            self.variable.set(not self.variable.get())

    def _on_var_change(self, *_args: object) -> None:
        self._draw()

    def _draw(self) -> None:
        self.canvas.delete("all")
        if self.variable.get():
            photo = _round_image(
                18,
                18,
                4,
                ACCENT,
                ACCENT,
                1.5,
            )
            if photo is not None:
                self.canvas.create_image(0, 0, image=photo, anchor="nw")
            else:
                _round_rect(
                    self.canvas,
                    2,
                    2,
                    16,
                    16,
                    4,
                    fill=ACCENT,
                    outline=ACCENT,
                )
            self.canvas.create_line(
                5,
                9,
                8,
                12,
                13,
                6,
                fill="#ffffff",
                width=2,
                capstyle=tk.ROUND,
                joinstyle=tk.ROUND,
            )
        else:
            outline = "#c3d0de" if self._enabled else "#e1e8f0"
            photo = _round_image(
                18,
                18,
                4,
                "#ffffff",
                outline,
                1.5,
            )
            if photo is not None:
                self.canvas.create_image(0, 0, image=photo, anchor="nw")
            else:
                _round_rect(
                    self.canvas,
                    2,
                    2,
                    16,
                    16,
                    4,
                    fill="#ffffff",
                    outline=outline,
                    width=1.5,
                )

    def set_enabled(self, enabled: bool) -> None:
        self._enabled = enabled
        cursor = "hand2" if enabled else "arrow"
        self.canvas.configure(cursor=cursor)
        self.label.configure(
            cursor=cursor, fg=self._fg if enabled else "#a9b6c5"
        )
        self._draw()

    def destroy(self) -> None:
        try:
            self.variable.trace_remove("write", self._trace)
        except Exception:
            pass
        super().destroy()


class _QueueWriter:
    """把 CLI 的 print 输出送到界面线程。"""

    def __init__(self, target_queue: queue.Queue) -> None:
        self._queue = target_queue

    def write(self, text: str) -> int:
        if text:
            self._queue.put(("out", text))
        return len(text)

    def flush(self) -> None:
        return None


class OrganizerApp:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self._queue: queue.Queue = queue.Queue()
        self._worker: threading.Thread | None = None
        self._running = False
        self._last_output: Path | None = None
        self._icon_image: tk.PhotoImage | None = None
        self._brand_image: object | None = None
        self._controls: list[tk.Widget] = []
        self._check_controls: list[_FlatCheck] = []
        self._dialog: tk.Toplevel | None = None
        self._checking_update = False
        self._update_queue: queue.Queue = queue.Queue()
        self._downloading_update = False
        self._download_queue: queue.Queue = queue.Queue()
        self._download_cancel_event: threading.Event | None = None
        self._download_dialog: tk.Toplevel | None = None
        self._download_progress: _RoundedProgress | None = None
        self._download_status_var: tk.StringVar | None = None
        self._download_result: UpdateCheckResult | None = None
        self._download_dest_path: Path | None = None
        self._download_started_at: float | None = None
        self._download_thread_count = 0

        root.title(f"{APP_TITLE} v{APP_VERSION}")
        root.configure(bg=MAIN_BG)
        root.geometry("1080x720")
        root.minsize(960, 640)
        self._configure_style()
        self._build_ui()
        self._set_window_icon()
        self._center_window()
        root.protocol("WM_DELETE_WINDOW", self._on_close)

        if len(sys.argv) > 1 and not sys.argv[1].startswith("--"):
            self.input_var.set(sys.argv[1])
            self._update_output_hint()
        self.root.after(2000, lambda: self._start_update_check(manual=False))

    # ---------- 样式 ----------
    def _configure_style(self) -> None:
        style = ttk.Style(self.root)
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass

        style.configure("Card.TEntry", fieldbackground="#fbfcfe", foreground="#253f5b", bordercolor="#d5dfeb", lightcolor="#d5dfeb", darkcolor="#d5dfeb", insertcolor="#253f5b", padding=(10, 7), borderwidth=1, relief="flat")
        style.map("Card.TEntry", bordercolor=[("focus", ACCENT)], lightcolor=[("focus", ACCENT)], darkcolor=[("focus", ACCENT)], fieldbackground=[("disabled", "#f1f4f8")], foreground=[("disabled", "#9aa9ba")])

        style.configure("Primary.TButton", background=ACCENT, foreground="#ffffff", bordercolor=ACCENT, lightcolor=ACCENT, darkcolor=ACCENT, padding=(16, 8), font=(FONT, 10, "bold"), relief="flat", borderwidth=0, focusthickness=0)
        style.map("Primary.TButton", background=[("active", ACCENT_HOVER), ("disabled", "#a9c1ee")], bordercolor=[("active", ACCENT_HOVER), ("disabled", "#a9c1ee")], lightcolor=[("active", ACCENT_HOVER), ("disabled", "#a9c1ee")], darkcolor=[("active", ACCENT_HOVER), ("disabled", "#a9c1ee")], foreground=[("disabled", "#ffffff")])

        style.configure("Secondary.TButton", background="#ffffff", foreground="#284663", bordercolor="#d5dfeb", lightcolor="#d5dfeb", darkcolor="#d5dfeb", padding=(13, 7), font=(FONT, 9), relief="solid", borderwidth=1, focusthickness=0)
        style.map("Secondary.TButton", background=[("active", "#f6f9fc"), ("disabled", "#f7f9fc")], foreground=[("disabled", "#a9b6c5")], bordercolor=[("active", "#b9c9dc"), ("disabled", "#e7edf4")])

        style.configure("Text.TButton", background=MAIN_BG, foreground="#6b7d93", bordercolor=MAIN_BG, lightcolor=MAIN_BG, darkcolor=MAIN_BG, padding=(10, 7), font=(FONT, 9), relief="flat", borderwidth=0, focusthickness=0)
        style.map("Text.TButton", background=[("active", "#e8eff8")], foreground=[("active", "#284663")])

        style.configure("Card.Horizontal.TProgressbar", troughcolor="#dfe7f1", background=ACCENT, bordercolor="#dfe7f1", lightcolor=ACCENT, darkcolor=ACCENT, thickness=6)

    # ---------- 界面 ----------
    def _build_ui(self) -> None:
        self.input_var = tk.StringVar()
        self.output_var = tk.StringVar()
        self.hint_var = tk.StringVar(
            value="留空时自动输出到输入目录同级的“-已排版”目录。"
        )
        self.rotate_var = tk.BooleanVar(value=True)
        self.dry_var = tk.BooleanVar(value=False)
        self.status_var = tk.StringVar(value="就绪")

        self._build_sidebar()
        self._build_main()

        self.input_var.trace_add("write", lambda *_: self._update_output_hint())
        self.output_var.trace_add("write", lambda *_: self._update_output_hint())
        self.root.bind("<Configure>", self._on_root_configure, add="+")
        self._update_output_hint()

    def _build_sidebar(self) -> None:
        sidebar = tk.Frame(self.root, bg=SIDEBAR_BG, width=220)
        sidebar.pack(side="left", fill="y")
        sidebar.pack_propagate(False)
        self.sidebar = sidebar

        brand = tk.Frame(sidebar, bg=SIDEBAR_BG)
        brand.pack(fill="x", padx=18, pady=(24, 0))
        logo = self._make_brand_logo(brand)
        logo.pack(side="left")
        brand_text = tk.Frame(brand, bg=SIDEBAR_BG)
        brand_text.pack(side="left", padx=(10, 0))
        tk.Label(
            brand_text,
            text=APP_TITLE,
            bg=SIDEBAR_BG,
            fg=SIDEBAR_TEXT,
            font=(FONT, 14, "bold"),
        ).pack(anchor="w")
        tk.Label(
            brand_text,
            text="AUDIT TOOLKIT",
            bg=SIDEBAR_BG,
            fg="#8fb4d8",
            font=(FONT, 7),
        ).pack(anchor="w", pady=(2, 0))

        nav = tk.Frame(sidebar, bg=SIDEBAR_BG)
        nav.pack(fill="x", padx=12, pady=(34, 0))
        self._sidebar_nav_item(nav, "▦  整理工作台", True, None)
        self._sidebar_nav_item(nav, "≡  转换规则", False, self._show_rules)
        self.update_btn = self._sidebar_nav_item(
            nav,
            "⟳  检查更新",
            False,
            lambda: self._start_update_check(manual=True),
        )
        self._sidebar_nav_item(nav, "ⓘ  关于工具", False, self._show_about)

        version = tk.Label(
            sidebar,
            text=f"v{APP_VERSION} · Windows 桌面版",
            bg=SIDEBAR_BG,
            fg="#6f96bc",
            font=(FONT, 7),
        )
        version.pack(side="bottom", anchor="w", padx=22, pady=(0, 16))

        note_card = _RoundedCard(
            sidebar,
            bg="#123657",
            border="#21486d",
            parent_bg=SIDEBAR_BG,
            radius=10,
            padding=(12, 10),
        )
        note_card.pack(side="bottom", fill="x", padx=16, pady=(0, 12))
        note = note_card.inner
        tk.Label(
            note,
            text="●  本地离线处理",
            bg="#123657",
            fg="#ffffff",
            font=(FONT, 9, "bold"),
        ).pack(anchor="w", padx=12, pady=(10, 2))
        tk.Label(
            note,
            text="原文件只读，结果另存\n文件不会上传到网络",
            bg="#123657",
            fg=SIDEBAR_MUTED,
            font=(FONT, 8),
            justify="left",
            anchor="w",
        ).pack(anchor="w", padx=12, pady=(0, 10))

    def _make_brand_logo(self, parent: tk.Misc) -> tk.Widget:
        brand_path = _resource_path("brand.png")
        if brand_path is not None:
            try:
                self._brand_image = tk.PhotoImage(file=str(brand_path))
                return tk.Label(
                    parent,
                    image=self._brand_image,
                    bg=SIDEBAR_BG,
                    bd=0,
                )
            except Exception:
                pass

        canvas = tk.Canvas(
            parent,
            width=42,
            height=42,
            bg=SIDEBAR_BG,
            highlightthickness=0,
        )
        _round_rect(
            canvas,
            1,
            1,
            41,
            41,
            10,
            fill="#163b60",
            outline="#2b5681",
        )
        canvas.create_polygon(
            11,
            15,
            20,
            15,
            23,
            18,
            32,
            18,
            32,
            29,
            11,
            29,
            fill="#0b2a49",
            outline="#8ec5ff",
            width=2,
        )
        canvas.create_line(11, 19, 32, 19, fill="#8ec5ff", width=2)
        canvas.create_line(16, 23, 27, 23, fill="#d9efff", width=2)
        canvas.create_line(16, 26, 23, 26, fill="#d9efff", width=2)
        return canvas

    def _sidebar_nav_item(
        self,
        parent: tk.Misc,
        text: str,
        active: bool,
        command: object | None,
    ) -> _RoundedButton:
        button = _RoundedButton(
            parent,
            text=text,
            command=command,
            style="nav_active" if active else "nav",
            parent_bg=SIDEBAR_BG,
            height=40,
        )
        button.pack(fill="x", pady=3)
        return button

    def _build_main(self) -> None:
        main = tk.Frame(self.root, bg=MAIN_BG)
        main.pack(side="left", fill="both", expand=True)
        content = tk.Frame(main, bg=MAIN_BG)
        content.pack(fill="both", expand=True, padx=24, pady=20)

        header = tk.Frame(content, bg=MAIN_BG)
        header.pack(fill="x")
        title_area = tk.Frame(header, bg=MAIN_BG)
        title_area.pack(side="left", fill="x", expand=True)
        tk.Label(
            title_area,
            text="整理工作台",
            bg=MAIN_BG,
            fg="#102a44",
            font=(FONT, 18, "bold"),
        ).pack(anchor="w")
        tk.Label(
            title_area,
            text="Excel、PDF、图片自动转换排版；Word 原样复制，保持原文件夹层级与自然顺序。",
            bg=MAIN_BG,
            fg=TEXT_MUTED,
            font=(FONT, 9),
        ).pack(anchor="w", pady=(4, 0))
        _RoundedBadge(
            header,
            "●  本地运行",
            bg="#e7f2ff",
            fg="#1d5f9f",
            border="#cfe3fa",
            font=(FONT, 9, "bold"),
            padx=12,
            pady=5,
            radius=12,
            parent_bg=MAIN_BG,
        ).pack(side="right", anchor="n")

        self._build_input_card(content)
        self._build_output_card(content)
        self._build_actions(content)
        self._build_log_card(content)

    def _card(
        self,
        parent: tk.Misc,
        *,
        expand: bool = False,
        bg: str = CARD_BG,
        border: str = CARD_BORDER,
        parent_bg: str = MAIN_BG,
        radius: float = 12,
        padding: tuple[int, int] = (16, 13),
    ) -> tuple[_RoundedCard, tk.Frame]:
        card = _RoundedCard(
            parent,
            bg=bg,
            border=border,
            parent_bg=parent_bg,
            radius=radius,
            padding=padding,
            expand=expand,
        )
        return card, card.inner

    def _card_title(self, parent: tk.Misc, number: str, text: str) -> None:
        row = tk.Frame(parent, bg=CARD_BG)
        row.pack(fill="x")
        _RoundedBadge(
            row,
            number,
            bg="#eaf2fd",
            fg=ACCENT,
            font=(FONT, 8, "bold"),
            padx=9,
            pady=3,
            radius=6,
            parent_bg=CARD_BG,
        ).pack(side="left")
        tk.Label(
            row,
            text=text,
            bg=CARD_BG,
            fg=TEXT_DARK,
            font=(FONT, 10, "bold"),
        ).pack(side="left", padx=(8, 0))

    def _build_input_card(self, parent: tk.Misc) -> None:
        card, inner = self._card(parent)
        card.pack(fill="x", pady=(14, 0))
        self._card_title(inner, "01", "选择输入")

        row = tk.Frame(inner, bg=CARD_BG)
        row.pack(fill="x", pady=(10, 0))
        self.input_entry = _RoundedEntry(
            row,
            self.input_var,
            parent_bg=CARD_BG,
        )
        self.input_entry.pack(side="left", fill="x", expand=True)
        self._controls.append(self.input_entry)
        file_btn = _RoundedButton(
            row,
            text="选择文件",
            style="secondary",
            parent_bg=CARD_BG,
            command=self._choose_file,
        )
        file_btn.pack(side="left", padx=(8, 0))
        self._controls.append(file_btn)
        folder_btn = _RoundedButton(
            row,
            text="选择文件夹",
            style="secondary",
            parent_bg=CARD_BG,
            command=self._choose_folder,
        )
        folder_btn.pack(side="left", padx=(6, 0))
        self._controls.append(folder_btn)

        chips = tk.Frame(inner, bg=CARD_BG)
        chips.pack(fill="x", pady=(9, 0))
        for text in (
            "Excel · 自动排版",
            "PDF · 转 A4",
            "图片 · 转 A4",
            "Word · 原样复制",
        ):
            _RoundedBadge(
                chips,
                text,
                bg="#f0f4fa",
                fg="#5b6f86",
                font=(FONT, 8),
                padx=8,
                pady=3,
                radius=7,
                parent_bg=CARD_BG,
            ).pack(side="left", padx=(0, 6))

    def _build_output_card(self, parent: tk.Misc) -> None:
        card, inner = self._card(parent)
        card.pack(fill="x", pady=(12, 0))
        self._card_title(inner, "02", "输出与选项")

        label_row = tk.Frame(inner, bg=CARD_BG)
        label_row.pack(fill="x", pady=(9, 0))
        tk.Label(
            label_row,
            text="输出目录",
            bg=CARD_BG,
            fg="#687b91",
            font=(FONT, 8),
        ).pack(side="left")
        tk.Label(
            label_row,
            text="可留空",
            bg=CARD_BG,
            fg="#9aa9ba",
            font=(FONT, 8),
        ).pack(side="left", padx=(6, 0))

        row = tk.Frame(inner, bg=CARD_BG)
        row.pack(fill="x", pady=(6, 0))
        self.output_entry = _RoundedEntry(
            row,
            self.output_var,
            parent_bg=CARD_BG,
        )
        self.output_entry.pack(side="left", fill="x", expand=True)
        self._controls.append(self.output_entry)
        out_btn = _RoundedButton(
            row,
            text="选择",
            style="secondary",
            parent_bg=CARD_BG,
            command=self._choose_output,
        )
        out_btn.pack(side="left", padx=(8, 0))
        self._controls.append(out_btn)

        self.hint_label = tk.Label(
            inner,
            textvariable=self.hint_var,
            bg=CARD_BG,
            fg="#8998aa",
            font=(FONT, 8),
            anchor="w",
            justify="left",
            wraplength=640,
        )
        self.hint_label.pack(fill="x", anchor="w", pady=(6, 0))
        tk.Frame(inner, bg="#edf1f6", height=1).pack(fill="x", pady=(10, 0))

        options = tk.Frame(inner, bg=CARD_BG)
        options.pack(fill="x", pady=(10, 0))
        self.rotate_check = _FlatCheck(
            options,
            "横向图片 / PDF 顺时针旋转 90°",
            self.rotate_var,
        )
        self.rotate_check.pack(side="left", padx=(0, 24))
        self.dry_check = _FlatCheck(
            options,
            "仅预览（不写入文件）",
            self.dry_var,
        )
        self.dry_check.pack(side="left")
        self._check_controls.extend([self.rotate_check, self.dry_check])

    def _build_actions(self, parent: tk.Misc) -> None:
        actions = tk.Frame(parent, bg=MAIN_BG)
        actions.pack(fill="x", pady=(12, 0))
        self.start_btn = _RoundedButton(
            actions,
            text="开始整理",
            style="primary",
            parent_bg=MAIN_BG,
            command=self._start,
        )
        self.start_btn.pack(side="left")
        self.open_btn = _RoundedButton(
            actions,
            text="打开输出目录",
            style="secondary",
            parent_bg=MAIN_BG,
            command=self._open_output,
            state="disabled",
        )
        self.open_btn.pack(side="left", padx=(8, 0))
        self.clear_btn = _RoundedButton(
            actions,
            text="清空日志",
            style="text",
            parent_bg=MAIN_BG,
            command=self._clear_log,
        )
        self.clear_btn.pack(side="left", padx=(6, 0))

        progress_box = tk.Frame(actions, bg=MAIN_BG)
        progress_box.pack(side="right")
        self.progress = _RoundedProgress(
            progress_box,
            length=130,
            height=8,
            parent_bg=MAIN_BG,
        )
        self.progress.pack(side="left")
        self.status_label = tk.Label(
            progress_box,
            textvariable=self.status_var,
            bg=MAIN_BG,
            fg="#7b8da3",
            font=(FONT, 8),
        )
        self.status_label.pack(side="left", padx=(8, 0))

    def _build_log_card(self, parent: tk.Misc) -> None:
        card, inner = self._card(parent, expand=True)
        card.pack(fill="both", expand=True, pady=(12, 0))
        header = tk.Frame(inner, bg=CARD_BG)
        header.pack(fill="x")
        tk.Label(
            header,
            text="处理日志",
            bg=CARD_BG,
            fg=TEXT_DARK,
            font=(FONT, 10, "bold"),
        ).pack(side="left")
        tk.Label(
            header,
            text="实时输出",
            bg=CARD_BG,
            fg="#8b9aab",
            font=(FONT, 8),
        ).pack(side="right")

        self.log_text = scrolledtext.ScrolledText(
            inner,
            height=10,
            wrap="word",
            font=(MONO_FONT, 9),
            state="disabled",
            background=CARD_BG,
            foreground="#52657c",
            relief="flat",
            borderwidth=0,
            highlightthickness=0,
            padx=0,
            pady=0,
            insertbackground="#52657c",
            selectbackground="#cfe3fa",
        )
        self.log_text.pack(fill="both", expand=True, pady=(8, 0))

    def _on_root_configure(self, event: tk.Event) -> None:
        if event.widget is not self.root or not hasattr(self, "hint_label"):
            return
        width = max(300, event.width - 220 - 48 - 34)
        self.hint_label.configure(wraplength=width)

    def _center_window(self) -> None:
        self.root.update_idletasks()
        width = self.root.winfo_width()
        height = self.root.winfo_height()
        screen_width = self.root.winfo_screenwidth()
        screen_height = self.root.winfo_screenheight()
        x = max(0, (screen_width - width) // 2)
        y = max(0, (screen_height - height) // 2)
        self.root.geometry(f"{width}x{height}+{x}+{y}")

    def _set_window_icon(self) -> None:
        icon_path = _resource_path("icon.png")
        if icon_path is None:
            return
        try:
            self._icon_image = tk.PhotoImage(file=str(icon_path))
            self.root.iconphoto(True, self._icon_image)
        except Exception:
            pass

    # ---------- 侧栏说明 ----------
    def _show_rules(self) -> None:
        self._show_dialog(
            "转换规则",
            "转换规则",
            "支持的文件类型：\n\n"
            "• Excel：.xlsx / .xls（自动排版）\n"
            "• PDF：.pdf（转 A4 排版）\n"
            "• 图片：.jpg / .jpeg / .png / .bmp / .tif / .tiff / .webp / .gif（转 A4）\n"
            "• Word：.doc / .docx / .docm / .dot / .dotx / .rtf / .odt（原样复制）\n\n"
            "输出命名：原名称-已排版\n"
            "默认输出目录：输入目录-已排版\n"
            "保持原文件夹层级与自然顺序。",
        )

    def _show_about(self) -> None:
        self._show_dialog(
            "关于工具",
            f"关于 {APP_TITLE}",
            f"{APP_TITLE} v{APP_VERSION}\n\n"
            "Excel、PDF、图片自动转换排版；Word 原样复制。\n"
            "本地离线处理，原文件只读，结果另存。\n\n"
            "输出命名：原名称-已排版",
        )

    # ---------- 检查更新 ----------
    def _start_update_check(self, manual: bool) -> None:
        if self._checking_update:
            return
        if not manual:
            updater = _updater()
            if not updater.should_auto_check(updater.load_state()):
                return
        self._checking_update = True
        if manual and not self._running:
            self.status_var.set("正在检查更新…")
        try:
            self.update_btn.configure(state="disabled")
        except Exception:
            pass
        threading.Thread(
            target=self._run_update_check,
            args=(manual,),
            daemon=True,
        ).start()
        self.root.after(100, self._poll_update)

    def _run_update_check(self, manual: bool) -> None:
        try:
            result = _updater().check_for_update(APP_VERSION)
        except BaseException:
            result = _updater().UpdateCheckResult(
                status="error",
                current_version=APP_VERSION,
                error="检查更新时发生未知错误。",
            )
        self._update_queue.put((manual, result))

    def _poll_update(self) -> None:
        try:
            manual, result = self._update_queue.get_nowait()
        except queue.Empty:
            self.root.after(100, self._poll_update)
            return
        self._checking_update = False
        try:
            self.update_btn.configure(state="normal")
        except Exception:
            pass
        if manual and not self._running:
            self.status_var.set("就绪")

        updater = _updater()
        if result.status in ("update_available", "up_to_date"):
            updater.save_state(updater.mark_checked(updater.load_state()))

        if result.status == "error":
            if manual:
                self._show_update_error(result.error or "检查更新失败。")
            return
        if result.status == "up_to_date":
            if manual:
                messagebox.showinfo(
                    APP_TITLE,
                    f"当前已是最新版本（v{result.current_version}）。",
                )
            return
        if result.status == "update_available":
            if not manual and updater.is_version_skipped(
                updater.load_state(), result.latest_version or ""
            ):
                return
            self._show_update_dialog(result, manual)

    def _show_update_error(self, message: str) -> None:
        open_page = messagebox.askyesno(
            APP_TITLE,
            f"{message}\n\n是否打开 GitHub Releases 页面手动查看？",
        )
        if open_page:
            self._open_update_url(_releases_page_url())

    def _open_update_url(self, url: str) -> None:
        try:
            webbrowser.open(url)
        except Exception as exc:
            messagebox.showerror(
                APP_TITLE,
                f"无法打开下载链接：\n{exc}\n\n链接：{url}",
            )

    def _show_update_dialog(self, result: UpdateCheckResult, manual: bool) -> None:
        """显示“发现新版本”弹窗，支持前往下载与跳过版本。"""
        if self._dialog is not None and self._dialog.winfo_exists():
            if messagebox.askyesno(
                APP_TITLE,
                f"发现新版本 v{result.latest_version}，是否前往下载？",
            ):
                self._open_update_url(
                    result.download_url
                    or result.release_url
                    or _releases_page_url()
                )
            return
        dialog = tk.Toplevel(self.root)
        dialog.withdraw()
        dialog.title("发现新版本")
        dialog.configure(bg=MAIN_BG)
        dialog.resizable(False, False)
        dialog.transient(self.root)
        if self._icon_image is not None:
            try:
                dialog.iconphoto(False, self._icon_image)
            except Exception:
                pass

        card = _RoundedCard(
            dialog,
            bg=CARD_BG,
            border=CARD_BORDER,
            parent_bg=MAIN_BG,
            radius=14,
            padding=(20, 18),
            width=560,
        )
        card.pack(fill="both", expand=True, padx=18, pady=18)
        inner = card.inner
        tk.Label(
            inner,
            text="发现新版本",
            bg=CARD_BG,
            fg=TEXT_DARK,
            font=(FONT, 14, "bold"),
        ).pack(anchor="w")
        tk.Label(
            inner,
            text=(
                f"当前版本：v{result.current_version}    →    "
                f"最新版本：v{result.latest_version}"
            ),
            bg=CARD_BG,
            fg=ACCENT,
            font=(FONT, 9, "bold"),
        ).pack(anchor="w", pady=(8, 0))

        notes = result.release_notes.strip()
        if len(notes) > 1500:
            notes = notes[:1500].rstrip() + "\n…"
        if not notes:
            notes = "（该版本没有提供更新说明）"
        if result.published_at:
            tk.Label(
                inner,
                text=f"发布时间：{result.published_at[:10]}",
                bg=CARD_BG,
                fg=TEXT_MUTED,
                font=(FONT, 8),
            ).pack(anchor="w", pady=(8, 0))
        tk.Label(
            inner,
            text="更新说明",
            bg=CARD_BG,
            fg=TEXT_DARK,
            font=(FONT, 10, "bold"),
        ).pack(anchor="w", pady=(10, 0))
        tk.Label(
            inner,
            text=notes,
            bg=CARD_BG,
            fg="#52657c",
            font=(FONT, 9),
            justify="left",
            anchor="w",
            wraplength=520,
        ).pack(fill="x", anchor="w", pady=(6, 0))

        def close() -> None:
            self._dialog = None
            try:
                dialog.grab_release()
            except Exception:
                pass
            if dialog.winfo_exists():
                dialog.destroy()

        def open_download() -> None:
            url = (
                result.download_url
                or result.release_url
                or _releases_page_url()
            )
            close()
            self._open_update_url(url)

        thread_var: tk.StringVar | None = None

        def start_install() -> None:
            threads = _updater().DOWNLOAD_MAX_THREADS
            if thread_var is not None:
                try:
                    threads = int(thread_var.get().strip())
                except (TypeError, ValueError):
                    pass
            threads = max(1, min(_updater().DOWNLOAD_MAX_THREADS, threads))
            close()
            self.root.after(
                0, lambda: self._start_update_download(result, threads)
            )

        def skip_version() -> None:
            updater = _updater()
            updater.save_state(
                updater.mark_checked(
                    updater.load_state(),
                    skipped_version=result.latest_version,
                )
            )
            close()

        can_install = (
            _updater().is_self_update_supported()
            and bool(result.asset_name)
            and result.download_url.lower().endswith(".exe")
        )
        if can_install:
            tk.Label(
                inner,
                text=(
                    "下载默认使用多线程分片（最多 "
                    f"{_updater().DOWNLOAD_MAX_THREADS} 线程），服务器不支持时"
                    "自动回退单线程；完成后校验大小与 SHA256（若发布提供），"
                    "安装前会再次确认。"
                ),
                bg=CARD_BG,
                fg=TEXT_MUTED,
                font=(FONT, 8),
                justify="left",
                anchor="w",
                wraplength=520,
            ).pack(fill="x", anchor="w", pady=(10, 0))
            thread_row = tk.Frame(inner, bg=CARD_BG)
            thread_row.pack(fill="x", pady=(8, 0))
            tk.Label(
                thread_row,
                text=(
                    f"下载线程数（1-{_updater().DOWNLOAD_MAX_THREADS}）："
                ),
                bg=CARD_BG,
                fg=TEXT_MUTED,
                font=(FONT, 8),
            ).pack(side="left")
            thread_var = tk.StringVar(
                value=str(_updater().DOWNLOAD_MAX_THREADS)
            )
            tk.Spinbox(
                thread_row,
                from_=1,
                to=_updater().DOWNLOAD_MAX_THREADS,
                width=4,
                textvariable=thread_var,
                font=(FONT, 9),
                justify="center",
            ).pack(side="left", padx=(6, 0))

        button_row = tk.Frame(inner, bg=CARD_BG)
        button_row.pack(fill="x", pady=(16, 0))
        if can_install:
            _RoundedButton(
                button_row,
                text="下载并安装",
                style="primary",
                parent_bg=CARD_BG,
                command=start_install,
            ).pack(side="right")
            _RoundedButton(
                button_row,
                text="前往下载",
                style="secondary",
                parent_bg=CARD_BG,
                command=open_download,
            ).pack(side="right", padx=(0, 8))
        else:
            _RoundedButton(
                button_row,
                text="前往下载",
                style="primary",
                parent_bg=CARD_BG,
                command=open_download,
            ).pack(side="right")
        _RoundedButton(
            button_row,
            text="稍后再说",
            style="secondary",
            parent_bg=CARD_BG,
            command=close,
        ).pack(side="right", padx=(0, 8))
        if not manual:
            _RoundedButton(
                button_row,
                text="跳过此版本",
                style="text",
                parent_bg=CARD_BG,
                command=skip_version,
            ).pack(side="right", padx=(0, 8))

        self._dialog = dialog
        dialog.protocol("WM_DELETE_WINDOW", close)
        dialog.bind("<Escape>", lambda _e: close())
        dialog.update_idletasks()
        width = dialog.winfo_reqwidth()
        height = dialog.winfo_reqheight()
        root_x = self.root.winfo_rootx()
        root_y = self.root.winfo_rooty()
        root_w = self.root.winfo_width()
        root_h = self.root.winfo_height()
        x = root_x + max(0, (root_w - width) // 2)
        y = root_y + max(0, (root_h - height) // 2)
        dialog.geometry(f"+{x}+{y}")
        dialog.deiconify()
        dialog.lift()
        try:
            dialog.grab_set()
        except tk.TclError:
            pass
        dialog.focus_set()
        self.root.wait_window(dialog)

    # ---------- 应用内下载与安装 ----------
    def _start_update_download(
        self,
        result: UpdateCheckResult,
        threads: int | None = None,
    ) -> None:
        if self._downloading_update:
            messagebox.showinfo(APP_TITLE, "正在下载更新，请稍候。")
            return
        if not _updater().is_self_update_supported():
            self._open_update_url(
                result.download_url
                or result.release_url
                or _releases_page_url()
            )
            return
        if not result.asset_name or not result.download_url.lower().endswith(".exe"):
            self._open_update_url(result.release_url or _releases_page_url())
            return

        dest_path: Path | None = None
        if not _updater().can_write_install_dir():
            choice = messagebox.askyesnocancel(
                APP_TITLE,
                "当前程序所在目录不可写（可能在 Program Files 下）。\n\n"
                "选择“是”：另存更新文件到其他位置；\n"
                "选择“否”：打开当前程序所在目录；\n"
                "选择“取消”：放弃更新。",
            )
            if choice is None:
                return
            if choice:
                default_name = (
                    result.asset_name
                    or f"Working-Paper-Organization-Tool-v{result.latest_version}.exe"
                )
                save_path = filedialog.asksaveasfilename(
                    title="另存更新文件",
                    defaultextension=".exe",
                    initialfile=default_name,
                    filetypes=[
                        ("Windows 可执行文件", "*.exe"),
                        ("所有文件", "*.*"),
                    ],
                )
                if not save_path:
                    return
                dest_path = Path(save_path)
            else:
                self._open_install_directory()
                return

        self._downloading_update = True
        self._download_cancel_event = threading.Event()
        self._download_result = result
        self._download_dest_path = dest_path
        self._show_download_dialog(result, dest_path, threads)
        cancel_event = self._download_cancel_event
        threading.Thread(
            target=self._run_update_download,
            args=(result, dest_path, cancel_event, threads),
            daemon=True,
        ).start()
        self.root.after(100, self._poll_download)

    def _run_update_download(
        self,
        result: UpdateCheckResult,
        dest_path: Path | None,
        cancel_event: threading.Event,
        threads: int | None = None,
    ) -> None:
        updater = _updater()
        asset = updater.ReleaseAsset(
            name=result.asset_name,
            download_url=result.download_url,
            size=result.asset_size,
            sha256=result.asset_sha256,
        )

        def on_progress(downloaded: int, total: int) -> None:
            self._download_queue.put(("progress", downloaded, total))

        try:
            download_result = updater.download_update(
                asset,
                dest_path=dest_path,
                checksums_url=result.checksums_url,
                progress_callback=on_progress,
                cancel_event=cancel_event,
                user_agent=f"WorkingPaperTool/{APP_VERSION}",
                threads=threads,
            )
        except updater.UpdateDownloadCancelled:
            self._download_queue.put(("cancelled",))
        except updater.UpdateDownloadError as exc:
            self._download_queue.put(("error", str(exc)))
        except BaseException:
            self._download_queue.put(("error", "下载更新时发生未知错误。"))
        else:
            self._download_queue.put(("done", download_result))

    def _show_download_dialog(
        self,
        result: UpdateCheckResult,
        dest_path: Path | None,
        threads: int | None = None,
    ) -> None:
        dialog = tk.Toplevel(self.root)
        dialog.withdraw()
        dialog.title("下载更新")
        dialog.configure(bg=MAIN_BG)
        dialog.resizable(False, False)
        dialog.transient(self.root)
        if self._icon_image is not None:
            try:
                dialog.iconphoto(False, self._icon_image)
            except Exception:
                pass

        card = _RoundedCard(
            dialog,
            bg=CARD_BG,
            border=CARD_BORDER,
            parent_bg=MAIN_BG,
            radius=14,
            padding=(20, 18),
            width=520,
        )
        card.pack(fill="both", expand=True, padx=18, pady=18)
        inner = card.inner
        tk.Label(
            inner,
            text="正在下载更新",
            bg=CARD_BG,
            fg=TEXT_DARK,
            font=(FONT, 14, "bold"),
        ).pack(anchor="w")
        tk.Label(
            inner,
            text=f"v{result.current_version}  →  v{result.latest_version}",
            bg=CARD_BG,
            fg=ACCENT,
            font=(FONT, 9, "bold"),
        ).pack(anchor="w", pady=(6, 0))
        thread_count = (
            _updater().DOWNLOAD_MAX_THREADS if threads is None else threads
        )
        thread_count = max(
            1, min(_updater().DOWNLOAD_MAX_THREADS, thread_count)
        )
        self._download_thread_count = thread_count
        self._download_started_at = time.monotonic()
        self._download_status_var = tk.StringVar(
            value=f"正在准备下载（最多 {thread_count} 线程）…"
        )
        tk.Label(
            inner,
            textvariable=self._download_status_var,
            bg=CARD_BG,
            fg="#52657c",
            font=(FONT, 9),
            anchor="w",
        ).pack(fill="x", anchor="w", pady=(10, 0))
        progress = _RoundedProgress(
            inner,
            length=470,
            height=10,
            parent_bg=CARD_BG,
        )
        progress.pack(fill="x", pady=(8, 0))
        self._download_progress = progress
        note = (
            "下载完成后会保存到你选择的位置。"
            if dest_path is not None
            else "下载完成后会再次确认是否立即安装并重启。"
        )
        tk.Label(
            inner,
            text=note,
            bg=CARD_BG,
            fg=TEXT_MUTED,
            font=(FONT, 8),
            anchor="w",
        ).pack(fill="x", anchor="w", pady=(8, 0))

        button_row = tk.Frame(inner, bg=CARD_BG)
        button_row.pack(fill="x", pady=(14, 0))
        _RoundedButton(
            button_row,
            text="取消下载",
            style="secondary",
            parent_bg=CARD_BG,
            command=self._cancel_update_download,
        ).pack(side="right")

        self._download_dialog = dialog
        dialog.protocol("WM_DELETE_WINDOW", self._cancel_update_download)
        dialog.bind("<Escape>", lambda _e: self._cancel_update_download())
        dialog.update_idletasks()
        width = dialog.winfo_reqwidth()
        height = dialog.winfo_reqheight()
        root_x = self.root.winfo_rootx()
        root_y = self.root.winfo_rooty()
        root_w = self.root.winfo_width()
        root_h = self.root.winfo_height()
        x = root_x + max(0, (root_w - width) // 2)
        y = root_y + max(0, (root_h - height) // 2)
        dialog.geometry(f"+{x}+{y}")
        dialog.deiconify()
        dialog.lift()
        try:
            dialog.grab_set()
        except tk.TclError:
            pass
        dialog.focus_set()

    def _poll_download(self) -> None:
        final_message: tuple[object, ...] | None = None
        while True:
            try:
                message = self._download_queue.get_nowait()
            except queue.Empty:
                break
            if message[0] == "progress":
                self._update_download_progress(message[1], message[2])
                continue
            final_message = message
            break

        if final_message is None:
            self.root.after(100, self._poll_download)
            return

        kind = final_message[0]
        self._downloading_update = False
        self._download_cancel_event = None
        self._close_download_dialog()
        result = self._download_result
        dest_path = self._download_dest_path
        self._download_result = None
        self._download_dest_path = None

        if kind == "cancelled":
            self.status_var.set("已取消更新下载")
            return
        if kind == "error":
            self.status_var.set("更新下载失败")
            messagebox.showerror(
                APP_TITLE,
                f"{final_message[1]}\n\n你也可以打开 GitHub Releases 页面手动下载。",
            )
            if messagebox.askyesno(
                APP_TITLE,
                "是否打开 GitHub Releases 页面手动下载？",
            ):
                self._open_update_url(_releases_page_url())
            return

        download_result = final_message[1]
        self.status_var.set("更新下载完成")
        if result is None:
            return
        if dest_path is not None:
            messagebox.showinfo(
                APP_TITLE,
                f"更新文件已保存到：\n{download_result.path}",
            )
            if messagebox.askyesno(APP_TITLE, "是否打开文件所在目录？"):
                self._open_directory(download_result.path.parent)
            return
        if self._running and not messagebox.askyesno(
            APP_TITLE,
            "任务仍在运行，安装更新将退出当前程序，确定继续吗？",
        ):
            messagebox.showinfo(
                APP_TITLE,
                f"更新文件已保存在：\n{download_result.path}",
            )
            return
        verified = (
            "大小与 SHA256" if download_result.checksum_verified else "大小"
        )
        if not messagebox.askyesno(
            APP_TITLE,
            f"更新文件已下载并完成{verified}校验。\n\n"
            f"是否立即安装 v{result.latest_version}？\n"
            "安装将关闭当前程序并重新启动。",
        ):
            messagebox.showinfo(
                APP_TITLE,
                f"更新文件已保存在：\n{download_result.path}\n\n可稍后手动运行该文件。",
            )
            return
        try:
            _updater().launch_update_installer(download_result.path)
        except _updater().UpdateInstallError as exc:
            messagebox.showerror(
                APP_TITLE,
                f"{exc}\n\n更新文件已保存在：\n{download_result.path}",
            )
            return
        self.status_var.set("正在安装更新…")
        self.root.destroy()

    def _update_download_progress(self, downloaded: int, total: int) -> None:
        if self._download_status_var is None:
            return
        elapsed = 0.0
        if self._download_started_at is not None:
            elapsed = time.monotonic() - self._download_started_at
        speed_text = ""
        if downloaded > 0 and elapsed >= 0.2:
            speed_text = f" · {_format_bytes(int(downloaded / elapsed))}/s"
        thread_text = (
            f"（最多 {self._download_thread_count} 线程）"
            if self._download_thread_count > 1
            else ""
        )
        if total > 0:
            percent = max(0.0, min(100.0, downloaded * 100.0 / total))
            if self._download_progress is not None:
                self._download_progress.configure(mode="determinate", value=percent)
            self._download_status_var.set(
                f"正在下载{thread_text}… {_format_bytes(downloaded)} / "
                f"{_format_bytes(total)}（{percent:.0f}%）{speed_text}"
            )
        else:
            if self._download_progress is not None:
                self._download_progress.configure(mode="indeterminate")
                self._download_progress.start(10)
            self._download_status_var.set(
                f"正在下载{thread_text}… {_format_bytes(downloaded)}{speed_text}"
            )

    def _cancel_update_download(self) -> None:
        if self._download_cancel_event is not None:
            self._download_cancel_event.set()
        if self._download_status_var is not None:
            self._download_status_var.set("正在取消下载…")

    def _close_download_dialog(self) -> None:
        if self._download_progress is not None:
            try:
                self._download_progress.stop()
            except Exception:
                pass
        self._download_progress = None
        self._download_status_var = None
        dialog = self._download_dialog
        self._download_dialog = None
        if dialog is not None:
            try:
                dialog.grab_release()
            except Exception:
                pass
            try:
                if dialog.winfo_exists():
                    dialog.destroy()
            except Exception:
                pass

    def _open_install_directory(self) -> None:
        try:
            target = (
                Path(sys.executable)
                if getattr(sys, "frozen", False)
                else Path(__file__)
            )
            self._open_directory(target.resolve().parent)
        except Exception as exc:
            messagebox.showerror(APP_TITLE, f"无法打开程序目录：\n{exc}")

    def _show_dialog(self, title: str, heading: str, body: str) -> None:
        """显示圆角说明弹窗，不切换主工作台界面。"""
        if self._dialog is not None and self._dialog.winfo_exists():
            self._dialog.lift()
            self._dialog.focus_force()
            return
        dialog = tk.Toplevel(self.root)
        dialog.withdraw()
        dialog.title(title)
        dialog.configure(bg=MAIN_BG)
        dialog.resizable(False, False)
        dialog.transient(self.root)
        if self._icon_image is not None:
            try:
                dialog.iconphoto(False, self._icon_image)
            except Exception:
                pass

        card = _RoundedCard(
            dialog,
            bg=CARD_BG,
            border=CARD_BORDER,
            parent_bg=MAIN_BG,
            radius=14,
            padding=(20, 18),
            width=500,
        )
        card.pack(fill="both", expand=True, padx=18, pady=18)
        inner = card.inner
        tk.Label(
            inner,
            text=heading,
            bg=CARD_BG,
            fg=TEXT_DARK,
            font=(FONT, 14, "bold"),
        ).pack(anchor="w")
        tk.Label(
            inner,
            text=body,
            bg=CARD_BG,
            fg="#52657c",
            font=(FONT, 9),
            justify="left",
            anchor="w",
            wraplength=460,
        ).pack(fill="x", anchor="w", pady=(10, 0))

        def close() -> None:
            self._dialog = None
            try:
                dialog.grab_release()
            except Exception:
                pass
            if dialog.winfo_exists():
                dialog.destroy()

        button_row = tk.Frame(inner, bg=CARD_BG)
        button_row.pack(fill="x", pady=(16, 0))
        _RoundedButton(
            button_row,
            text="关闭",
            style="primary",
            parent_bg=CARD_BG,
            command=close,
        ).pack(side="right")
        self._dialog = dialog
        dialog.protocol("WM_DELETE_WINDOW", close)
        dialog.bind("<Escape>", lambda _e: close())
        dialog.update_idletasks()
        width = dialog.winfo_reqwidth()
        height = dialog.winfo_reqheight()
        root_x = self.root.winfo_rootx()
        root_y = self.root.winfo_rooty()
        root_w = self.root.winfo_width()
        root_h = self.root.winfo_height()
        x = root_x + max(0, (root_w - width) // 2)
        y = root_y + max(0, (root_h - height) // 2)
        dialog.geometry(f"+{x}+{y}")
        dialog.deiconify()
        dialog.lift()
        try:
            dialog.grab_set()
        except tk.TclError:
            pass
        dialog.focus_set()
        self.root.wait_window(dialog)

    # ---------- 路径选择 ----------
    def _initial_dir(self) -> str:
        raw = self.input_var.get().strip().strip('"')
        if raw:
            path = Path(raw).expanduser()
            if path.is_file():
                return str(path.parent)
            if path.is_dir():
                return str(path)
        return str(Path.home())

    def _choose_file(self) -> None:
        path = filedialog.askopenfilename(
            title="选择要整理的文件",
            initialdir=self._initial_dir(),
            filetypes=SUPPORTED_FILETYPES,
        )
        if path:
            self.input_var.set(path)

    def _choose_folder(self) -> None:
        path = filedialog.askdirectory(
            title="选择要整理的文件夹", initialdir=self._initial_dir()
        )
        if path:
            self.input_var.set(path)

    def _choose_output(self) -> None:
        raw = self.output_var.get().strip().strip('"')
        initial = raw if raw else self._initial_dir()
        path = filedialog.askdirectory(title="选择输出目录", initialdir=initial)
        if path:
            self.output_var.set(path)

    def _expected_output(self, target: Path, output: str) -> Path:
        if output:
            return Path(output).expanduser().resolve()
        input_root = target.parent if target.is_file() else target
        return default_output_root(input_root)

    def _update_output_hint(self) -> None:
        raw = self.input_var.get().strip().strip('"')
        if not raw:
            self.hint_var.set("留空时自动输出到输入目录同级的“-已排版”目录。")
            return
        target = Path(raw).expanduser()
        if not target.exists():
            self.hint_var.set(f"路径不存在：{target}")
            return
        output = self.output_var.get().strip().strip('"')
        try:
            expected = self._expected_output(target, output)
        except Exception as exc:
            self.hint_var.set(f"输出目录无效：{exc}")
            return
        prefix = "输出到" if output else "留空时输出到"
        self.hint_var.set(f"{prefix}：{expected}")

    # ---------- 运行 ----------
    def _start(self) -> None:
        if self._running:
            return
        raw_target = self.input_var.get().strip().strip('"')
        if not raw_target:
            messagebox.showwarning(APP_TITLE, "请先选择要整理的文件或文件夹。")
            return
        target = Path(raw_target).expanduser()
        if not target.exists():
            messagebox.showerror(APP_TITLE, f"输入路径不存在：\n{target}")
            return

        output = self.output_var.get().strip().strip('"')
        try:
            self._last_output = self._expected_output(target, output)
        except Exception as exc:
            messagebox.showerror(APP_TITLE, f"输出目录无效：{exc}")
            return

        args = [str(target)]
        if output:
            args += ["-o", str(Path(output).expanduser().resolve())]
        if not self.rotate_var.get():
            args.append("--no-rotate")
        if self.dry_var.get():
            args.append("--dry-run")

        self._clear_log()
        self._append_log(
            f"输入：{target}\n输出：{self._last_output}\n" + "-" * 64 + "\n"
        )
        self._set_running(True)
        self._worker = threading.Thread(
            target=self._run_cli, args=(args,), daemon=True
        )
        self._worker.start()
        self.root.after(80, self._poll)

    def _run_cli(self, args: list[str]) -> None:
        writer = _QueueWriter(self._queue)
        try:
            from organizer.cli import main as cli_main

            with redirect_stdout(writer), redirect_stderr(writer):
                rc = cli_main(args)
        except BaseException:
            self._queue.put(("out", traceback.format_exc()))
            rc = 1
        self._queue.put(("done", rc))

    def _poll(self) -> None:
        done = False
        rc = 1
        try:
            while True:
                kind, payload = self._queue.get_nowait()
                if kind == "out":
                    self._append_log(payload)
                elif kind == "done":
                    done = True
                    rc = payload
        except queue.Empty:
            pass

        if done:
            self._set_running(False)
            if rc == 0:
                self._append_log("\n整理完成。\n")
                messagebox.showinfo(APP_TITLE, "整理完成。")
            else:
                self._append_log(f"\n整理结束，退出码 {rc}。\n")
                messagebox.showerror(APP_TITLE, "整理过程中出现错误，请查看日志。")
            return
        self.root.after(80, self._poll)

    def _set_running(self, running: bool) -> None:
        self._running = running
        state = "disabled" if running else "normal"
        for widget in self._controls:
            widget.configure(state=state)
        for check in self._check_controls:
            check.set_enabled(not running)
        self.start_btn.configure(state="disabled" if running else "normal")
        self.open_btn.configure(
            state="normal"
            if (not running and self._last_output is not None and self._last_output.exists())
            else "disabled"
        )
        self.status_var.set("处理中…" if running else "就绪")
        if running:
            self.progress.configure(mode="indeterminate", value=0)
            self.progress.start(10)
        else:
            self.progress.stop()
            self.progress.configure(mode="determinate", value=0)

    def _append_log(self, text: str) -> None:
        self.log_text.configure(state="normal")
        self.log_text.insert("end", text)
        self.log_text.see("end")
        self.log_text.configure(state="disabled")

    def _clear_log(self) -> None:
        self.log_text.configure(state="normal")
        self.log_text.delete("1.0", "end")
        self.log_text.configure(state="disabled")

    def _open_output(self) -> None:
        if self._last_output is None or not self._last_output.exists():
            messagebox.showwarning(APP_TITLE, "输出目录尚未生成。")
            return
        self._open_directory(self._last_output)

    def _open_directory(self, path: Path) -> None:
        try:
            if sys.platform == "win32":
                os.startfile(str(path))  # type: ignore[attr-defined]
            elif sys.platform == "darwin":
                subprocess.Popen(["open", str(path)])
            else:
                subprocess.Popen(["xdg-open", str(path)])
        except Exception as exc:
            messagebox.showerror(APP_TITLE, f"无法打开目录：\n{exc}")

    def _on_close(self) -> None:
        if self._running and not messagebox.askyesno(
            APP_TITLE, "任务仍在运行，确定要退出吗？"
        ):
            return
        self.root.destroy()


def _selftest(argv: list[str]) -> int:
    """无界面自检：--selftest <输入> <输出目录> <日志文件>。"""
    if len(argv) < 4:
        return 2
    target, output, logfile = argv[1], argv[2], argv[3]
    args = [target, "-o", output]
    with open(logfile, "w", encoding="utf-8") as handle:
        with redirect_stdout(handle), redirect_stderr(handle):
            try:
                from organizer.cli import main as cli_main

                rc = cli_main(args)
            except BaseException:
                traceback.print_exc(file=handle)
                rc = 1
    return rc


def main() -> None:
    if "--selftest" in sys.argv:
        index = sys.argv.index("--selftest")
        raise SystemExit(_selftest(sys.argv[index:]))
    _startup_mark("main_enter")
    _enable_dpi_awareness()
    root = tk.Tk()
    _startup_mark("tk_created")
    OrganizerApp(root)
    _startup_mark("app_built")

    def _first_idle() -> None:
        _startup_mark("first_idle")
        _startup_flush()

    root.after_idle(_first_idle)
    root.mainloop()


if __name__ == "__main__":
    main()
