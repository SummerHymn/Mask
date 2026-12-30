"""应用壳：Mask01App(tk.Tk)（V2 §6，含实施中修订 R1 的默认窗口与内容区纵向滚动）。

只负责窗口外观、自绘双页签、内容区滚动、任务轮询分发与跨页带入；业务调用统一经
``GuiService``，两个页面由各自模块实现，App 不触碰它们的表单变量。
"""

from __future__ import annotations

import os
import subprocess
import sys
import tkinter as tk
from collections.abc import Callable
from pathlib import Path
from tkinter import messagebox, ttk

from gui import APP_VERSION, theme
from gui.models import (
    JobEvent,
    JobFailed,
    JobKind,
    JobSucceeded,
    MaskOutcome,
    RestoreOutcome,
    RestorePrefill,
)
from gui.services import GuiService
from gui.tasks import TaskRunner
from gui.views.mask_tab import MaskTab
from gui.views.restore_tab import RestoreTab

__all__ = ["Mask01App", "main"]

_POLL_INTERVAL_MS = 80
_PREFERRED_W = 900
_PREFERRED_H = 900
_MIN_W = 800
_MIN_H = 620
_WHEEL_UNIT_PX = 20
_WHEEL_UNITS_PER_NOTCH = 3

_TITLE = "离线表格脱敏工作台"
_SUBTITLE = "脱敏 → 导出 LLM 安全表与体检报告 → 一键干跑预览并还原"
_BADGE = "纯本地 · 零联网"
_TAB_TEXTS = ("文件脱敏", "逆脱敏还原")
_STATUS_READY = "就绪"
_STATUS_BUSY = "正在处理..."
_STATUS_PREFILLED = "已带入脱敏结果，请添加待还原文件"
_MISMATCH_MESSAGE = "核心返回结果类型与界面预期不一致。"
_OPEN_MISSING_MESSAGE = "目标不存在或尚未生成。"
_OPEN_FAILED_MESSAGE = "无法打开，请手动前往该路径。"
_CLOSE_BUSY_MESSAGE = "当前任务尚未完成，请等待处理结束后再关闭窗口。"


class Mask01App(tk.Tk):
    """离线表格脱敏工作台主窗口。"""

    def __init__(self, service: GuiService | None = None) -> None:
        super().__init__()
        self._service = service if service is not None else GuiService()
        self._runner = TaskRunner()
        self._active_job_id: int | None = None
        self._poll_after_id: str | None = None
        self._closed = False
        self._current_tab = 0
        self._scrollbar_shown = False

        self.title(_TITLE)
        self.configure(bg=theme.THEME["bg"])
        self.minsize(_MIN_W, _MIN_H)
        theme.configure_ttk_styles(self)

        self._font_9 = theme.ui_font(self, 9)
        self._font_10_bold = theme.ui_font(self, 10, "bold")
        self._font_15_bold = theme.ui_font(self, 15, "bold")

        self._status_var = tk.StringVar(master=self, value=_STATUS_READY)

        self._build_header()
        self._build_tabs()
        self._build_content()
        self._build_status_bar()
        self._apply_tab_styles()
        self._place_window()

        # 滚轮只在指针位于内容区且内容确实超出时生效（见 _on_mousewheel）；
        # 页眉/页签/状态栏上的滚轮不被劫持。
        self.bind_all("<MouseWheel>", self._on_mousewheel, add="+")
        self.protocol("WM_DELETE_WINDOW", self._on_close)

        self._update_scroll_region()
        self._poll_after_id = self.after(_POLL_INTERVAL_MS, self._poll_events)

    # ------------------------------------------------------------------ 外观

    def _build_header(self) -> None:
        palette = theme.THEME
        header = tk.Frame(self, bg=palette["bg"])
        header.pack(fill="x", padx=24, pady=(10, 0))
        header.grid_columnconfigure(0, weight=1)

        tk.Label(
            header,
            text=f"● {_TITLE}",
            bg=palette["bg"],
            fg=palette["text_primary"],
            font=self._font_15_bold,
            anchor="w",
            justify="left",
        ).grid(row=0, column=0, sticky="w")
        tk.Label(
            header,
            text=_SUBTITLE,
            bg=palette["bg"],
            fg=palette["text_secondary"],
            font=self._font_9,
            anchor="w",
            justify="left",
        ).grid(row=1, column=0, sticky="w", pady=(1, 0))

        self._badge_label = tk.Label(
            header,
            text=_BADGE,
            bg=palette["green_bg"],
            fg=palette["green_fg"],
            font=self._font_9,
            anchor="center",
            justify="center",
            padx=12,
            pady=4,
            bd=0,
            highlightthickness=1,
            highlightbackground=palette["green_bd"],
            highlightcolor=palette["green_bd"],
        )
        self._badge_label.grid(row=0, column=1, sticky="e", padx=(12, 0))

    def _build_tabs(self) -> None:
        """自绘双页签：扁平按钮 + 2px 激活条；支持点击、Tab 聚焦与 Enter 切换。"""
        palette = theme.THEME
        self._tabs_bar = tk.Frame(self, bg=palette["bg"])
        self._tabs_bar.pack(fill="x", padx=24, pady=(6, 0))

        self._tab_buttons: list[tk.Button] = []
        self._tab_underlines: list[tk.Frame] = []
        for index, text in enumerate(_TAB_TEXTS):
            holder = tk.Frame(self._tabs_bar, bg=palette["bg"])
            holder.pack(side="left", padx=(0, 10) if index == 0 else 0)
            button = tk.Button(
                holder,
                text=text,
                command=lambda i=index: self._select_tab(i),
                font=self._font_10_bold,
                relief="flat",
                bd=0,
                highlightthickness=2,
                highlightbackground=palette["bg"],
                highlightcolor=palette["accent"],
                bg=palette["bg"],
                activebackground=palette["bg"],
                fg=palette["text_secondary"],
                activeforeground=palette["text_secondary"],
                padx=14,
                pady=6,
                cursor="hand2",
                takefocus=True,
            )
            button.pack(fill="x")
            underline = tk.Frame(
                holder, bg=palette["bg"], height=2, bd=0, highlightthickness=0
            )
            underline.pack(fill="x")
            button.bind("<Return>", lambda _event, i=index: self._on_tab_key(i))
            button.bind("<KP_Enter>", lambda _event, i=index: self._on_tab_key(i))
            self._tab_buttons.append(button)
            self._tab_underlines.append(underline)

    def _build_content(self) -> None:
        """内容区纵向滚动容器：Canvas + 内层 Frame + 按需显示的纵向 Scrollbar。"""
        palette = theme.THEME
        self._content_area = tk.Frame(self, bg=palette["bg"])
        self._content_area.pack(fill="both", expand=True)
        self._content_area.grid_rowconfigure(0, weight=1)
        self._content_area.grid_columnconfigure(0, weight=1)

        self._canvas = tk.Canvas(
            self._content_area,
            bg=palette["bg"],
            bd=0,
            highlightthickness=0,
            relief="flat",
            takefocus=0,
            yscrollincrement=_WHEEL_UNIT_PX,
        )
        self._canvas.grid(row=0, column=0, sticky="nsew")

        self._vscroll = ttk.Scrollbar(
            self._content_area, orient="vertical", command=self._canvas.yview
        )
        self._canvas.configure(yscrollcommand=self._vscroll.set)

        self._scroll_inner = tk.Frame(
            self._canvas, bg=palette["bg"], bd=0, highlightthickness=0
        )
        self._scroll_inner.grid_columnconfigure(0, weight=1)
        self._scroll_window_id = self._canvas.create_window(
            (0, 0), window=self._scroll_inner, anchor="nw"
        )

        self._mask_tab = MaskTab(
            self._scroll_inner,
            service=self._service,
            submit=self._submit,
            open_path=self._open_path,
            on_goto_restore=self.show_restore_prefill,
        )
        self._restore_tab = RestoreTab(
            self._scroll_inner,
            service=self._service,
            submit=self._submit,
            open_path=self._open_path,
        )
        # 两页占据内层同一单元，只显示当前页；切换只改显示，不清表单。
        self._mask_tab.grid(row=0, column=0, sticky="nsew")
        self._restore_tab.grid(row=0, column=0, sticky="nsew")
        self._restore_tab.grid_remove()

        self._canvas.bind("<Configure>", self._on_canvas_configure)
        self._scroll_inner.bind("<Configure>", self._on_inner_configure)

    def _build_status_bar(self) -> None:
        palette = theme.THEME
        self._status_bar = tk.Frame(self, bg=palette["bg"])
        self._status_bar.pack(fill="x", side="bottom")
        tk.Frame(
            self._status_bar,
            bg=palette["border"],
            height=1,
            bd=0,
            highlightthickness=0,
        ).pack(fill="x")

        row = tk.Frame(self._status_bar, bg=palette["bg"])
        row.pack(fill="x", padx=24, pady=(4, 6))
        tk.Label(
            row,
            text="●",
            bg=palette["bg"],
            fg=palette["accent"],
            font=self._font_9,
            bd=0,
            padx=0,
            pady=0,
        ).pack(side="left")
        self._status_label = tk.Label(
            row,
            textvariable=self._status_var,
            bg=palette["bg"],
            fg=palette["text_muted"],
            font=self._font_9,
            anchor="w",
        )
        self._status_label.pack(side="left", padx=(4, 0))
        # 版本号唯一来源是 gui.__init__.APP_VERSION，不在 app/views 里硬编码。
        self._version_label = tk.Label(
            row,
            text=f"V{APP_VERSION} · Offline",
            bg=palette["bg"],
            fg=palette["text_muted"],
            font=self._font_9,
            anchor="e",
        )
        self._version_label.pack(side="right")

    def _apply_tab_styles(self) -> None:
        palette = theme.THEME
        for index, (button, underline) in enumerate(
            zip(self._tab_buttons, self._tab_underlines)
        ):
            active = index == self._current_tab
            fg = palette["accent"] if active else palette["text_secondary"]
            button.configure(fg=fg, activeforeground=fg)
            underline.configure(bg=palette["accent"] if active else palette["bg"])

    def _select_tab(self, index: int) -> None:
        """切换页签：只改变两页显隐与激活样式，不清空表单，并滚回顶部。"""
        if index not in (0, 1):
            return
        self._current_tab = index
        if index == 0:
            self._restore_tab.grid_remove()
            self._mask_tab.grid()
        else:
            self._mask_tab.grid_remove()
            self._restore_tab.grid()
        self._apply_tab_styles()
        try:
            self.update_idletasks()
        except tk.TclError:
            return
        self._update_scroll_region()
        try:
            self._canvas.yview_moveto(0.0)
        except tk.TclError:
            pass

    def _on_tab_key(self, index: int) -> str:
        self._select_tab(index)
        return "break"

    # ------------------------------------------------------------- 窗口与滚动

    def _place_window(self) -> None:
        """按屏幕尺寸自适应（首选 900×900，最小 800×620）并居中。"""
        self.update_idletasks()
        screen_w = self.winfo_screenwidth()
        screen_h = self.winfo_screenheight()
        w = min(_PREFERRED_W, max(_MIN_W, screen_w - 80))
        h = min(_PREFERRED_H, max(_MIN_H, screen_h - 100))
        x = max(0, (screen_w - w) // 2)
        y = max(0, (screen_h - h) // 2)
        self.geometry(f"{w}x{h}+{x}+{y}")
        self.update_idletasks()

    def _on_canvas_configure(self, event: tk.Event) -> None:
        if self._closed:
            return
        try:
            self._canvas.itemconfigure(
                self._scroll_window_id, width=max(int(event.width), 1)
            )
        except tk.TclError:
            return
        self._update_scroll_region()

    def _on_inner_configure(self, event: tk.Event) -> None:
        if self._closed:
            return
        self._update_scroll_region()

    def _update_scroll_region(self) -> None:
        """内层自然高度超出视口时显示滚动条并更新 scrollregion，否则隐藏。"""
        if self._closed:
            return
        canvas = getattr(self, "_canvas", None)
        inner = getattr(self, "_scroll_inner", None)
        scrollbar = getattr(self, "_vscroll", None)
        if canvas is None or inner is None or scrollbar is None:
            return
        try:
            view_w = canvas.winfo_width()
            view_h = canvas.winfo_height()
            content_h = inner.winfo_reqheight()
        except tk.TclError:
            return
        if view_h <= 1:
            return

        need = content_h > view_h + 1
        if need != self._scrollbar_shown:
            self._scrollbar_shown = need
            try:
                if need:
                    scrollbar.grid(row=0, column=1, sticky="ns")
                else:
                    scrollbar.grid_remove()
                    canvas.yview_moveto(0.0)
            except tk.TclError:
                return

        try:
            canvas.configure(
                scrollregion=(0, 0, max(view_w, 1), max(content_h, view_h))
            )
        except tk.TclError:
            return

    def _is_in_content(self, widget: object) -> bool:
        if isinstance(widget, str):
            try:
                widget = self.nametowidget(widget)
            except (KeyError, tk.TclError):
                return False
        node = widget
        while node is not None:
            if (
                node is self._canvas
                or node is self._scroll_inner
                or node is self._content_area
            ):
                return True
            if node is self:
                return False
            node = getattr(node, "master", None)
        return False

    def _on_mousewheel(self, event: tk.Event) -> str | None:
        """仅当指针位于内容区且内容超出时滚动；其余位置不干预滚轮事件。"""
        if self._closed or not self._scrollbar_shown:
            return None
        if not self._is_in_content(getattr(event, "widget", None)):
            return None
        try:
            delta = int(getattr(event, "delta", 0) or 0)
        except (TypeError, ValueError):
            return None
        if delta == 0:
            return None
        step = -1 if delta > 0 else 1
        try:
            self._canvas.yview_scroll(step * _WHEEL_UNITS_PER_NOTCH, "units")
        except tk.TclError:
            return None
        return "break"

    def _cancel_poll(self) -> None:
        poll_id, self._poll_after_id = self._poll_after_id, None
        if poll_id is None:
            return
        try:
            self.after_cancel(poll_id)
        except tk.TclError:
            pass

    def _on_close(self) -> None:
        if self._runner.is_busy:
            messagebox.showinfo("任务进行中", _CLOSE_BUSY_MESSAGE)
            return
        self._cancel_poll()
        self.destroy()

    def destroy(self) -> None:
        self._closed = True
        self._cancel_poll()
        super().destroy()

    # ------------------------------------------------------------- 公开动作

    def set_status(self, text: str) -> None:
        self._status_var.set(text)

    def show_restore_prefill(self, prefill: RestorePrefill) -> None:
        """由脱敏页“一键带入还原页”：预填还原页 → 切页 → 状态提示。"""
        self._restore_tab.apply_prefill(prefill)
        self._select_tab(1)
        self.set_status(_STATUS_PREFILLED)

    def _open_path(self, path: Path) -> None:
        """用系统默认程序打开目录或安全指引文件；失败只弹受控提示。"""
        p = Path(path)
        if not p.exists():
            messagebox.showwarning("无法打开", _OPEN_MISSING_MESSAGE)
            return
        try:
            if os.name == "nt":
                os.startfile(str(p))  # type: ignore[attr-defined]
            else:
                opener = "open" if sys.platform == "darwin" else "xdg-open"
                subprocess.Popen([opener, str(p)])
        except OSError:
            messagebox.showwarning("无法打开", _OPEN_FAILED_MESSAGE)

    # ------------------------------------------------------------- 任务调度

    def _submit(self, kind: JobKind, work: Callable[[], object]) -> bool:
        """页面调用：忙时拒绝且不弹窗；否则先置忙态，再交给 TaskRunner。"""
        if self._runner.is_busy:
            return False
        self._mask_tab.set_busy(True)
        self._restore_tab.set_busy(True)
        self.set_status(_STATUS_BUSY)
        try:
            job_id = self._runner.submit(kind, work)
        except RuntimeError:
            self._mask_tab.set_busy(False)
            self._restore_tab.set_busy(False)
            self.set_status(_STATUS_READY)
            return False
        self._active_job_id = job_id
        return True

    def _poll_events(self) -> None:
        """轮询终态事件：只接受当前 job_id；先回调页面，再解除忙态，再回状态。"""
        self._cancel_poll()
        if self._closed:
            return

        handled = False
        for event in self._runner.poll():
            if self._active_job_id is None or event.job_id != self._active_job_id:
                continue
            handled = True
            self._dispatch_event(event)

        if handled:
            self._active_job_id = None
            self._mask_tab.set_busy(False)
            self._restore_tab.set_busy(False)
            self.set_status(_STATUS_READY)

        if self._closed:
            return
        try:
            self._poll_after_id = self.after(_POLL_INTERVAL_MS, self._poll_events)
        except tk.TclError:
            self._poll_after_id = None

    def _dispatch_event(self, event: JobEvent) -> None:
        if isinstance(event, JobFailed):
            if event.kind is JobKind.MASK:
                self._mask_tab.on_job_failed(event.message)
            else:
                self._restore_tab.on_job_failed(event.message)
            return
        if not isinstance(event, JobSucceeded):
            return

        kind = event.kind
        payload = event.payload
        if kind is JobKind.MASK:
            if isinstance(payload, MaskOutcome):
                self._mask_tab.on_mask_succeeded(payload)
            else:
                self._mask_tab.on_job_failed(_MISMATCH_MESSAGE)
        elif kind is JobKind.RESTORE_PREVIEW or kind is JobKind.RESTORE_WRITE:
            if isinstance(payload, RestoreOutcome):
                self._restore_tab.on_restore_succeeded(kind, payload)
            else:
                self._restore_tab.on_job_failed(_MISMATCH_MESSAGE)
        else:
            # 未知 kind 没有对应页，按失败交给还原页（与 JobFailed 的“否则 → 还原页”一致）。
            self._restore_tab.on_job_failed(_MISMATCH_MESSAGE)


def main() -> None:
    """启动入口：先启用 DPI 感知，再创建主窗口并进入事件循环。"""
    theme.enable_dpi_awareness()
    app = Mask01App()
    app.mainloop()
