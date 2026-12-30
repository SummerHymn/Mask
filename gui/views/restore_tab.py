"""逆脱敏还原页（GUI V2 §8.2）。

只负责还原页的表单、提交编排与结果渲染：后台任务由 App 注入的
``submit`` 调度，业务调用统一走 ``service``，不直接接触 core。
"""

from __future__ import annotations

import os
import tkinter as tk
from collections.abc import Callable
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from typing import TYPE_CHECKING

from gui.models import (
    GuiError,
    JobKind,
    RestoreOutcome,
    RestorePrefill,
    RestoreRequest,
    RestoreTotals,
    SubmitFn,
)
from gui.theme import THEME, ui_font
from gui.widgets import Card, KpiTile, SectionHeader

if TYPE_CHECKING:
    from gui.services import GuiService

__all__ = ["RestoreTab"]

# KPI 顺序固定（V2 §8.2）：(RestoreTotals 字段名, 显示标签)
_KPI_SPECS: tuple[tuple[str, str], ...] = (
    ("new_sheets", "新增工作表"),
    ("header_restorations", "表头还原"),
    ("token_replacements", "Token 替换"),
    ("numeric_restorations", "数值逆还原"),
    ("unknown_tokens", "残余未知"),
)

_UNKNOWN_HINT = "检测到未识别残余 Token，请确认 LLM 未改动代号拼写。"
_CONSISTENCY_ERROR = "核心返回结果类型与界面预期不一致。"
_PARTIAL_WRITE_NOTE = (
    "\n\n注意：批量写入中途失败时，部分文件可能已经写入输出目录，请检查后再决定是否重试。"
)
_RESTORE_FILETYPES = [
    ("支持的文件", "*.xlsx *.md *.txt *.csv"),
    ("Excel 工作簿", "*.xlsx"),
    ("文本报告（Markdown/TXT/CSV）", "*.md *.txt *.csv"),
]
_VAULT_FILETYPES = [("SQLite 映射库", "*.db"), ("所有文件", "*.*")]


def _kind_matches_outcome(kind: JobKind, outcome: RestoreOutcome) -> bool:
    """kind 与 outcome.dry_run 必须一致（V2 §8.2）。"""
    if kind is JobKind.RESTORE_PREVIEW:
        expected = True
    elif kind is JobKind.RESTORE_WRITE:
        expected = False
    else:
        return False
    return bool(outcome.dry_run) == expected


class RestoreTab(tk.Frame):
    """逆脱敏还原页：选择待还原文件 → 干跑预览 / 正式写入 → KPI 与明细。"""

    def __init__(
        self,
        parent: tk.Misc,
        *,
        service: GuiService,
        submit: SubmitFn,
        open_path: Callable[[Path], None],
    ) -> None:
        super().__init__(parent, bg=THEME["bg"])
        self._service = service
        self._submit = submit
        self._open_path = open_path

        # 表单与结果状态
        self._files: list[Path] = []
        self._active_request: RestoreRequest | None = None
        self._active_is_write: bool = False
        self._last_outcome: RestoreOutcome | None = None

        self._font_ui_10 = ui_font(self, 10)
        self._font_ui_9 = ui_font(self, 9)

        self.vault_var = tk.StringVar(master=self, value="")
        self.out_dir_var = tk.StringVar(master=self, value="")
        self.restore_numbers_var = tk.BooleanVar(master=self, value=True)

        content = tk.Frame(self, bg=THEME["bg"])
        content.pack(fill="both", expand=True, padx=24, pady=(18, 12))

        self._build_form_card(content)
        self._build_action_row(content)
        self._build_result_card(content)
        self._reset_results()

    # ------------------------------------------------------------------ 布局

    def _build_form_card(self, parent: tk.Misc) -> None:
        surface = THEME["surface"]
        card = Card(parent)
        card.pack(fill="x", pady=(0, 12))
        body = card.body
        SectionHeader(body, index="1", title="选择待还原文件与映射表").pack(
            anchor="w", fill="x", pady=(0, 6)
        )

        form = tk.Frame(body, bg=surface)
        form.pack(fill="x")
        form.grid_columnconfigure(1, weight=1)

        # ---- 待还原文件：数量提示 + 操作按钮 + 白底多选列表 ----
        self._make_field_label(form, "待还原文件").grid(
            row=0, column=0, sticky="nw", padx=(0, 12), pady=(6, 6)
        )
        files_frame = tk.Frame(form, bg=surface)
        files_frame.grid(row=0, column=1, columnspan=2, sticky="ew", pady=(0, 6))
        files_frame.grid_columnconfigure(0, weight=1)

        head = tk.Frame(files_frame, bg=surface)
        head.grid(row=0, column=0, columnspan=2, sticky="ew")
        self._file_count_label = tk.Label(
            head,
            text="已选 0 个文件",
            bg=surface,
            fg=THEME["text_secondary"],
            font=self._font_ui_9,
            anchor="w",
        )
        self._file_count_label.pack(side="left")

        self._clear_btn = ttk.Button(
            head, text="清空", style="Secondary.TButton", command=self._on_clear_files
        )
        self._clear_btn.pack(side="right")
        self._remove_btn = ttk.Button(
            head,
            text="移除选中",
            style="Secondary.TButton",
            command=self._on_remove_selected,
        )
        self._remove_btn.pack(side="right", padx=(0, 6))
        self._add_btn = ttk.Button(
            head, text="添加文件...", style="Secondary.TButton", command=self._on_add_files
        )
        self._add_btn.pack(side="right", padx=(0, 6))

        self._file_list = tk.Listbox(
            files_frame,
            height=3,
            selectmode=tk.EXTENDED,
            exportselection=False,
            activestyle="none",
            bg=THEME["surface"],
            fg=THEME["text_primary"],
            font=self._font_ui_10,
            selectbackground=THEME["accent"],
            selectforeground=THEME["accent_text"],
            relief="flat",
            bd=0,
            highlightthickness=1,
            highlightbackground=THEME["border"],
            highlightcolor=THEME["border_focus"],
        )
        self._file_list.grid(row=1, column=0, sticky="nsew", pady=(4, 0))
        self._file_scroll = ttk.Scrollbar(
            files_frame, orient="vertical", command=self._file_list.yview
        )
        self._file_scroll.grid(row=1, column=1, sticky="ns", pady=(4, 0))
        self._file_list.configure(yscrollcommand=self._file_scroll.set)

        # ---- 映射表库 ----
        self._make_field_label(form, "映射表库").grid(
            row=1, column=0, sticky="w", padx=(0, 12), pady=(0, 6)
        )
        self._vault_entry = self._make_entry(form, self.vault_var)
        self._vault_entry.grid(row=1, column=1, sticky="ew", ipady=3, pady=(0, 6))
        self._vault_btn = ttk.Button(
            form, text="浏览...", style="Secondary.TButton", command=self._on_browse_vault
        )
        self._vault_btn.grid(row=1, column=2, sticky="w", padx=(8, 0), pady=(0, 6))

        # ---- 输出目录 + 留空说明 ----
        self._make_field_label(form, "输出目录").grid(
            row=2, column=0, sticky="w", padx=(0, 12)
        )
        self._out_dir_entry = self._make_entry(form, self.out_dir_var)
        self._out_dir_entry.grid(row=2, column=1, sticky="ew", ipady=3)
        self._out_dir_btn = ttk.Button(
            form,
            text="浏览...",
            style="Secondary.TButton",
            command=self._on_browse_output_dir,
        )
        self._out_dir_btn.grid(row=2, column=2, sticky="w", padx=(8, 0))

        tk.Label(
            form,
            text="留空则输出到各源文件同目录，文件名加 _restored",
            bg=surface,
            fg=THEME["text_secondary"],
            font=self._font_ui_9,
            anchor="w",
            justify="left",
        ).grid(row=3, column=1, columnspan=2, sticky="w", pady=(2, 0))

        # ---- 数值逆向还原（默认勾选） ----
        self._restore_numbers_check = ttk.Checkbutton(
            form,
            text="同时执行数值逆向还原（关闭则仅还原文字 Token）",
            variable=self.restore_numbers_var,
            style="Subtle.TCheckbutton",
        )
        self._restore_numbers_check.grid(
            row=4, column=1, columnspan=2, sticky="w", pady=(4, 0)
        )

    def _build_action_row(self, parent: tk.Misc) -> None:
        """动作行位于两张卡片之间；进度条初始不显示。"""
        actions = tk.Frame(parent, bg=THEME["bg"])
        actions.pack(fill="x", pady=(0, 12))

        row = tk.Frame(actions, bg=THEME["bg"])
        row.pack(anchor="center")
        self._preview_btn = ttk.Button(
            row,
            text="干跑预览（推荐）",
            style="Secondary.TButton",
            command=self._on_preview,
        )
        self._preview_btn.pack(side="left", padx=(0, 6))
        self._write_btn = ttk.Button(
            row,
            text="确认并写入还原文件",
            style="Accent.TButton",
            command=self._on_write,
        )
        self._write_btn.pack(side="left", padx=(6, 0))

        self._progress = ttk.Progressbar(
            actions, mode="indeterminate", style="Accent.Horizontal.TProgressbar"
        )

    def _build_result_card(self, parent: tk.Misc) -> None:
        surface = THEME["surface"]
        card = Card(parent)
        card.pack(fill="both", expand=True)
        body = card.body
        body.grid_columnconfigure(0, weight=1)
        body.grid_rowconfigure(2, weight=1)

        SectionHeader(body, index="2", title="干跑预览 / 还原结果").grid(
            row=0, column=0, sticky="ew", pady=(0, 10)
        )

        # ---- 五个 KPI（顺序固定、等宽一行） ----
        kpi_row = tk.Frame(body, bg=surface)
        kpi_row.grid(row=1, column=0, sticky="ew")
        self._kpi_tiles: list[KpiTile] = []
        for col, (_field, label) in enumerate(_KPI_SPECS):
            kpi_row.grid_columnconfigure(col, weight=1, uniform="restore_kpi")
            tile = KpiTile(kpi_row, label=label)
            tile.grid(
                row=0,
                column=col,
                sticky="nsew",
                padx=(0, 8) if col < len(_KPI_SPECS) - 1 else 0,
            )
            self._kpi_tiles.append(tile)

        # ---- 只读明细：输入文件 / 状态 / 输出路径 ----
        table_frame = tk.Frame(body, bg=surface)
        table_frame.grid(row=2, column=0, sticky="nsew", pady=(10, 0))
        table_frame.grid_columnconfigure(0, weight=1)
        table_frame.grid_rowconfigure(0, weight=1)

        self._tree = ttk.Treeview(
            table_frame,
            columns=("file", "status", "output"),
            show="headings",
            height=4,
        )
        self._tree.heading("file", text="输入文件", anchor="w")
        self._tree.heading("status", text="状态", anchor="center")
        self._tree.heading("output", text="输出路径", anchor="w")
        self._tree.column("file", width=236, minwidth=120, anchor="w", stretch=True)
        self._tree.column("status", width=112, minwidth=96, anchor="center", stretch=False)
        self._tree.column("output", width=320, minwidth=160, anchor="w", stretch=True)
        self._tree.grid(row=0, column=0, sticky="nsew")
        self._tree_scroll = ttk.Scrollbar(
            table_frame, orient="vertical", command=self._tree.yview
        )
        self._tree_scroll.grid(row=0, column=1, sticky="ns")
        self._tree.configure(yscrollcommand=self._tree_scroll.set)

        # ---- 黄色残余未知提示（初始隐藏） ----
        self._unknown_warning = tk.Label(
            body,
            text=_UNKNOWN_HINT,
            bg=THEME["yellow_bg"],
            fg=THEME["yellow_fg"],
            font=self._font_ui_9,
            anchor="w",
            justify="left",
            padx=10,
            pady=6,
            highlightthickness=1,
            highlightbackground=THEME["yellow_bd"],
            highlightcolor=THEME["yellow_bd"],
        )

        # ---- 底部操作行（初始禁用） ----
        open_row = tk.Frame(body, bg=surface)
        open_row.grid(row=4, column=0, sticky="ew", pady=(10, 0))
        self._open_output_btn = ttk.Button(
            open_row,
            text="打开输出目录",
            style="Secondary.TButton",
            command=self._on_open_output,
            state="disabled",
        )
        self._open_output_btn.pack(side="left")

    def _make_field_label(self, parent: tk.Misc, text: str) -> tk.Label:
        return tk.Label(
            parent,
            text=text,
            bg=THEME["surface"],
            fg=THEME["text_secondary"],
            font=self._font_ui_10,
            anchor="w",
        )

    def _make_entry(self, parent: tk.Misc, variable: tk.StringVar) -> tk.Entry:
        return tk.Entry(
            parent,
            textvariable=variable,
            font=self._font_ui_10,
            bg=THEME["surface"],
            fg=THEME["text_primary"],
            insertbackground=THEME["text_primary"],
            selectbackground=THEME["accent"],
            selectforeground=THEME["accent_text"],
            relief="flat",
            bd=0,
            highlightthickness=1,
            highlightbackground=THEME["border"],
            highlightcolor=THEME["border_focus"],
        )

    # ------------------------------------------------------------ 公开接口

    def set_busy(self, busy: bool) -> None:
        """幂等禁用/恢复两个动作按钮；打开目录按钮由结果态决定。"""
        state = "disabled" if busy else "normal"
        self._preview_btn.configure(state=state)
        self._write_btn.configure(state=state)

    def apply_prefill(self, prefill: RestorePrefill) -> None:
        """带入映射表库与输出目录；不动已选文件列表。"""
        self.vault_var.set(str(prefill.vault_path))
        if prefill.output_dir is not None:
            self.out_dir_var.set(str(prefill.output_dir))
        self._active_request = None
        self._active_is_write = False
        self._reset_results()

    def on_restore_succeeded(self, kind: JobKind, outcome: RestoreOutcome) -> None:
        self._stop_progress()
        if not _kind_matches_outcome(kind, outcome):
            self.on_job_failed(_CONSISTENCY_ERROR)
            return
        self._active_request = None
        self._active_is_write = False

        self._reset_results()
        self._render_kpis(outcome.totals)

        status = "已写入" if not outcome.dry_run else "预览（未写入）"
        for row in outcome.files:
            self._tree.insert(
                "",
                "end",
                values=(str(row.input_path), status, str(row.output_path)),
            )

        if outcome.totals.unknown_tokens > 0:
            self._unknown_warning.grid(row=3, column=0, sticky="ew", pady=(10, 0))
        else:
            self._hide_unknown_warning()

        if not outcome.dry_run:
            self._last_outcome = outcome
            self._set_open_enabled(bool(outcome.files))
        else:
            # 纯干跑预览没有写盘，不启用“打开输出目录”，也不算可打开的正式结果
            self._last_outcome = None
            self._set_open_enabled(False)

    def on_job_failed(self, message: str) -> None:
        self._stop_progress()
        was_write = self._active_is_write
        self._active_request = None
        self._active_is_write = False
        if was_write:
            message = message + _PARTIAL_WRITE_NOTE
        messagebox.showerror("还原失败", message)

    # ------------------------------------------------------------ 结果状态

    def _reset_results(self) -> None:
        for tile in self._kpi_tiles:
            tile.set_value("—", alert=False)
        self._clear_tree()
        self._hide_unknown_warning()
        self._set_open_enabled(False)
        self._last_outcome = None

    def _clear_tree(self) -> None:
        children = self._tree.get_children()
        if children:
            self._tree.delete(*children)

    def _hide_unknown_warning(self) -> None:
        if self._unknown_warning.winfo_manager():
            self._unknown_warning.grid_remove()

    def _set_open_enabled(self, enabled: bool) -> None:
        self._open_output_btn.configure(state="normal" if enabled else "disabled")

    def _render_kpis(self, totals: RestoreTotals) -> None:
        for (field, _label), tile in zip(_KPI_SPECS, self._kpi_tiles):
            value = getattr(totals, field)
            tile.set_value(value, alert=(field == "unknown_tokens" and value > 0))

    def _show_progress(self) -> None:
        if not self._progress.winfo_manager():
            self._progress.pack(fill="x", pady=(8, 0))
        self._progress.start(12)

    def _stop_progress(self) -> None:
        self._progress.stop()
        self._progress.pack_forget()

    def _start_running(self, req: RestoreRequest) -> None:
        """submit 已被接受：记录请求、清旧结果、显示进度条。"""
        self._active_request = req
        self._active_is_write = not req.dry_run
        self._reset_results()
        self._show_progress()

    # ------------------------------------------------------------ 表单动作

    def _refresh_file_list(self) -> None:
        self._file_list.delete(0, tk.END)
        for path in self._files:
            self._file_list.insert(tk.END, str(path))
        self._file_count_label.configure(text=f"已选 {len(self._files)} 个文件")

    @staticmethod
    def _norm_key(path: Path) -> str:
        """与 V2 §4.2.5 一致的规范化绝对路径比较键。"""
        return os.path.normcase(os.path.abspath(str(path)))

    def _on_add_files(self) -> None:
        chosen = filedialog.askopenfilenames(
            title="选择待还原文件", filetypes=_RESTORE_FILETYPES
        )
        if not chosen:
            return
        if isinstance(chosen, str):
            chosen = (chosen,)
        known = {self._norm_key(p) for p in self._files}
        added = False
        for raw in chosen:
            cleaned = self._service.clean_path(str(raw))
            if not cleaned:
                continue
            path = Path(cleaned)
            key = self._norm_key(path)
            if key in known:
                continue
            known.add(key)
            self._files.append(path)
            added = True
        if added:
            self._refresh_file_list()

    def _on_remove_selected(self) -> None:
        selection = self._file_list.curselection()
        if not selection:
            return
        removed = False
        for index in sorted(selection, reverse=True):
            if 0 <= index < len(self._files):
                del self._files[index]
                removed = True
        if removed:
            self._refresh_file_list()

    def _on_clear_files(self) -> None:
        if not self._files:
            return
        self._files.clear()
        self._refresh_file_list()

    def _on_browse_vault(self) -> None:
        chosen = filedialog.askopenfilename(
            title="选择映射表库", filetypes=_VAULT_FILETYPES
        )
        if chosen:
            self.vault_var.set(str(chosen))

    def _on_browse_output_dir(self) -> None:
        chosen = filedialog.askdirectory(title="选择输出目录")
        if chosen:
            self.out_dir_var.set(str(chosen))

    # ------------------------------------------------------------ 提交编排

    def _on_preview(self) -> None:
        self._start(dry_run=True)

    def _on_write(self) -> None:
        self._start(dry_run=False)

    def _start(self, *, dry_run: bool) -> None:
        vault_raw = self._service.clean_path(self.vault_var.get())
        if not vault_raw:
            messagebox.showwarning("无法执行", "请选择映射表 vault.db")
            return
        out_raw = self._service.clean_path(self.out_dir_var.get())
        try:
            vault = Path(vault_raw)
            out_dir = Path(out_raw) if out_raw else None
        except (OSError, ValueError):
            messagebox.showwarning("无法执行", "路径格式不正确")
            return

        req = RestoreRequest(
            input_paths=tuple(self._files),
            vault_path=vault,
            output_dir=out_dir,
            restore_numbers=bool(self.restore_numbers_var.get()),
            dry_run=dry_run,
        )
        try:
            self._service.validate_restore_request(req)
        except GuiError as exc:
            messagebox.showwarning("无法执行", str(exc))
            return

        # 只有正式写入才确认覆盖；干跑预览只读，不弹确认也不写盘
        if not dry_run and not self._confirm_overwrite(req):
            return

        kind = JobKind.RESTORE_PREVIEW if dry_run else JobKind.RESTORE_WRITE
        service = self._service
        accepted = self._submit(kind, lambda: service.run_restore(req))
        if not accepted:
            # 提交被拒：保持原状，不进入运行态
            return
        self._start_running(req)

    def _confirm_overwrite(self, req: RestoreRequest) -> bool:
        existing = [
            p for p in self._service.planned_restore_outputs(req) if Path(p).exists()
        ]
        if not existing:
            return True
        names = "\n".join(Path(p).name for p in existing[:4])
        message = (
            "以下还原结果文件已存在，继续写入将覆盖它们：\n"
            + names
            + "\n\n是否继续？"
        )
        return bool(
            messagebox.askyesno("输出文件已存在", message, icon="warning")
        )

    # ------------------------------------------------------------ 结果动作

    def _on_open_output(self) -> None:
        outcome = self._last_outcome
        if outcome is None or outcome.dry_run or not outcome.files:
            return
        self._open_path(Path(outcome.files[0].output_path).parent)
