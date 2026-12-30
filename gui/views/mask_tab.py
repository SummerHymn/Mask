"""文件脱敏页（GUI V2 §8.1）。

只负责脱敏页的表单、提交编排与结果渲染：后台任务由 App 注入的 ``submit``
调度，业务调用统一走 ``service``，不直接接触 core。
"""

from __future__ import annotations

import math
import tkinter as tk
from collections.abc import Callable
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from typing import TYPE_CHECKING

from gui.models import (
    GuiError,
    HealthLight,
    JobKind,
    MaskOutcome,
    MaskRequest,
    RestorePrefill,
    SubmitFn,
)
from gui.theme import THEME, mono_font, ui_font
from gui.widgets import Card, HealthLightCard, SectionHeader

if TYPE_CHECKING:
    from gui.services import GuiService

__all__ = ["MaskTab"]

# ---- 文案（V2 §8.1）----------------------------------------------------------
_ADVANCED_TITLE = "高级选项（固定缩放系数 / 附带通用列义）"
_ADVANCED_CLOSED = "▸ " + _ADVANCED_TITLE
_ADVANCED_OPEN = "▾ " + _ADVANCED_TITLE
_FIXED_FACTOR_ERROR = "固定缩放系数必须是大于 0 的有限数字"
_FIXED_HINT_OFF = "多组随机已开启，固定系数不生效"
_FIXED_HINT_ON = "仅取消随机时生效，填 > 0 的数字，如 1.37"
_MEANING_WARNING = "开启后指引将包含原始表头名称，请确认外发边界。"
_SHEET_PLACEHOLDER = "选择 .xlsx 后加载工作表"
_NO_SHEETS_MESSAGE = "请至少勾选 1 个工作表"
_RESULT_PLACEHOLDER = "完成脱敏后，将在此显示体检结果与摘要。"
_EMPTY_HEALTH_TITLE = "体检"
_EMPTY_HEALTH_MESSAGE = "未返回体检结果"
_LOAD_FAILED_GENERIC = "无法读取该文件的工作表，请确认文件有效后重试。"

_SHEETS_PER_ROW = 3
_SHEET_DISPLAY_MAX_CHARS = 18


class MaskTab(tk.Frame):
    """文件脱敏页：三张卡片 + 独立动作区，动态工作表网格与动态体检卡。"""

    def __init__(
        self,
        parent: tk.Misc,
        *,
        service: GuiService,
        submit: SubmitFn,
        open_path: Callable[[Path], None],
        on_goto_restore: Callable[[RestorePrefill], None],
    ) -> None:
        super().__init__(parent, bg=THEME["bg"])
        self._service = service
        self._submit = submit
        self._open_path = open_path
        self._on_goto_restore = on_goto_restore

        # ---- 状态 ------------------------------------------------------------
        self.advanced_open: bool = False
        self._busy: bool = False
        self._active_request: MaskRequest | None = None
        self._last_success: tuple[MaskRequest, MaskOutcome] | None = None
        self._last_outcome: MaskOutcome | None = None
        self._result_present: bool = False
        self._health_cards: list[HealthLightCard] = []

        # 输入路径的加载/自动建议状态
        self._last_source_raw: str | None = None
        self._auto_out_dir: str | None = None
        self._auto_vault: str | None = None
        self._out_dir_manual: bool = False
        self._vault_manual: bool = False
        # (原始工作表名, 勾选变量, 复选控件)；显示文本可以截断，原名绝不丢
        self._sheet_items: list[tuple[str, tk.BooleanVar, ttk.Checkbutton]] = []

        # ---- 字体与变量（全部只在主线程读写）--------------------------------
        self._font_ui_10 = ui_font(self, 10)
        self._font_ui_9 = ui_font(self, 9)
        self._font_mono_9 = mono_font(self, 9)

        self.src_var = tk.StringVar(master=self, value="")
        self.out_dir_var = tk.StringVar(master=self, value="")
        self.vault_var = tk.StringVar(master=self, value="")
        self.export_vv_var = tk.BooleanVar(master=self, value=True)
        self.multi_random_var = tk.BooleanVar(master=self, value=True)
        self.round_on_var = tk.BooleanVar(master=self, value=False)
        self.round_mode_var = tk.StringVar(master=self, value="3")
        self.fixed_factor_var = tk.StringVar(master=self, value="")
        self.inc_meaning_var = tk.BooleanVar(master=self, value=False)

        self._configure_round_combo_style()

        content = tk.Frame(self, bg=THEME["bg"])
        content.pack(fill="both", expand=True, padx=24, pady=(18, 12))
        self._build_form_card(content)
        self._build_options_card(content)
        self._build_action_area(content)
        self._build_result_card(content)

        # 初始态：结果区占位、结果按钮禁用；高级区收起、固定系数禁用、舍入关闭
        self._reset_results()
        self._sync_fixed_factor_state()
        self._sync_round_state()
        self._sync_meaning_warning()

        # 选项联动：变量驱动，用户点击与代码改值都能同步控件状态
        self.multi_random_var.trace_add("write", self._on_multi_random_var_changed)
        self.round_on_var.trace_add("write", self._on_round_on_var_changed)
        self.inc_meaning_var.trace_add("write", self._on_inc_meaning_var_changed)

    # ------------------------------------------------------------------ 布局

    def _configure_round_combo_style(self) -> None:
        """本页舍入下拉框的紧凑配色；只配置本页专用样式，不切主题。"""
        style = ttk.Style(self)
        style.configure(
            "MaskRound.TCombobox",
            background=THEME["surface"],
            fieldbackground=THEME["surface"],
            foreground=THEME["text_primary"],
            arrowcolor=THEME["text_secondary"],
            bordercolor=THEME["border"],
            lightcolor=THEME["surface"],
            darkcolor=THEME["border"],
            selectbackground=THEME["accent_soft"],
            selectforeground=THEME["text_primary"],
            padding=(4, 2),
            arrowsize=11,
            relief="flat",
            borderwidth=1,
        )
        style.map(
            "MaskRound.TCombobox",
            fieldbackground=[
                ("disabled", THEME["surface_subtle"]),
                ("readonly", THEME["surface"]),
            ],
            foreground=[
                ("disabled", THEME["text_muted"]),
                ("readonly", THEME["text_primary"]),
            ],
            background=[
                ("disabled", THEME["surface_subtle"]),
                ("active", THEME["btn_secondary_hover"]),
                ("readonly", THEME["surface"]),
            ],
            selectbackground=[("readonly", THEME["accent_soft"])],
            selectforeground=[("readonly", THEME["text_primary"])],
            arrowcolor=[
                ("disabled", THEME["text_muted"]),
                ("readonly", THEME["text_secondary"]),
            ],
            bordercolor=[
                ("disabled", THEME["border"]),
                ("focus", THEME["border_focus"]),
            ],
            lightcolor=[("disabled", THEME["surface_subtle"])],
            darkcolor=[("disabled", THEME["border"])],
        )

    def _build_form_card(self, parent: tk.Misc) -> None:
        surface = THEME["surface"]
        card = Card(parent)
        card.pack(fill="x", pady=(0, 12))
        body = card.body
        SectionHeader(body, index="1", title="选择文件").pack(
            anchor="w", fill="x", pady=(0, 10)
        )

        form = tk.Frame(body, bg=surface)
        form.pack(fill="x")
        form.grid_columnconfigure(1, weight=1)

        # ---- 待脱敏表格 ----
        self._make_field_label(form, "待脱敏表格").grid(
            row=0, column=0, sticky="w", padx=(0, 12), pady=(0, 8)
        )
        self._src_entry = self._make_entry(form, self.src_var)
        self._src_entry.grid(row=0, column=1, sticky="ew", ipady=3, pady=(0, 8))
        self._src_btn = ttk.Button(
            form,
            text="浏览...",
            style="Secondary.TButton",
            command=self._on_browse_source,
        )
        self._src_btn.grid(row=0, column=2, sticky="w", padx=(8, 0), pady=(0, 8))

        # ---- 输出目录 ----
        self._make_field_label(form, "输出目录").grid(
            row=1, column=0, sticky="w", padx=(0, 12), pady=(0, 8)
        )
        self._out_dir_entry = self._make_entry(form, self.out_dir_var)
        self._out_dir_entry.grid(row=1, column=1, sticky="ew", ipady=3, pady=(0, 8))
        self._out_dir_btn = ttk.Button(
            form,
            text="浏览...",
            style="Secondary.TButton",
            command=self._on_browse_output_dir,
        )
        self._out_dir_btn.grid(row=1, column=2, sticky="w", padx=(8, 0), pady=(0, 8))

        # ---- 映射表保存 ----
        self._make_field_label(form, "映射表保存").grid(
            row=2, column=0, sticky="w", padx=(0, 12)
        )
        self._vault_entry = self._make_entry(form, self.vault_var)
        self._vault_entry.grid(row=2, column=1, sticky="ew", ipady=3)
        self._vault_btn = ttk.Button(
            form,
            text="浏览...",
            style="Secondary.TButton",
            command=self._on_browse_vault,
        )
        self._vault_btn.grid(row=2, column=2, sticky="w", padx=(8, 0))

        self._src_entry.bind("<FocusOut>", self._on_source_commit)
        self._src_entry.bind("<Return>", self._on_source_commit)
        self._out_dir_entry.bind("<FocusOut>", self._on_output_dir_commit)
        self._out_dir_entry.bind("<Return>", self._on_output_dir_commit)
        self._vault_entry.bind("<FocusOut>", self._on_vault_commit)
        self._vault_entry.bind("<Return>", self._on_vault_commit)

    def _build_options_card(self, parent: tk.Misc) -> None:
        surface = THEME["surface"]
        card = Card(parent)
        card.pack(fill="x", pady=(0, 12))
        body = card.body
        SectionHeader(body, index="2", title="导出范围与安全选项").pack(
            anchor="w", fill="x", pady=(0, 10)
        )

        # ---- 工作表首行：标签 + 全选/全不选 ----
        sheets_head = tk.Frame(body, bg=surface)
        sheets_head.pack(fill="x")
        tk.Label(
            sheets_head,
            text="导出工作表",
            bg=surface,
            fg=THEME["text_secondary"],
            font=self._font_ui_10,
            anchor="w",
        ).pack(side="left")
        self._select_none_btn = ttk.Button(
            sheets_head,
            text="全不选",
            style="Secondary.TButton",
            width=6,
            command=self._select_no_sheets,
        )
        self._select_none_btn.pack(side="right")
        self._select_all_btn = ttk.Button(
            sheets_head,
            text="全选",
            style="Secondary.TButton",
            width=6,
            command=self._select_all_sheets,
        )
        self._select_all_btn.pack(side="right", padx=(0, 6))

        # ---- 动态工作表网格：每行最多 3 个，默认全选 ----
        self._sheets_host = tk.Frame(body, bg=surface)
        self._sheets_host.pack(fill="x", pady=(8, 0))
        self._sheets_placeholder = tk.Label(
            self._sheets_host,
            text=_SHEET_PLACEHOLDER,
            bg=surface,
            fg=THEME["text_muted"],
            font=self._font_ui_10,
            anchor="w",
            justify="left",
        )
        self._sheets_placeholder.pack(anchor="w")
        self._sheets_grid = tk.Frame(self._sheets_host, bg=surface)
        for col in range(_SHEETS_PER_ROW):
            self._sheets_grid.grid_columnconfigure(col, weight=1, uniform="mask_sheet_col")

        tk.Frame(
            body, bg=THEME["border"], height=1, width=1, bd=0, highlightthickness=0
        ).pack(fill="x", pady=(10, 10))

        # ---- 安全选项 ----
        self._export_vv_check = ttk.Checkbutton(
            body,
            text="生成 LLM 值视图（*_values_for_llm.xlsx，推荐外发）",
            variable=self.export_vv_var,
            style="Subtle.TCheckbutton",
        )
        self._export_vv_check.pack(anchor="w", pady=(0, 4))

        self._multi_random_check = ttk.Checkbutton(
            body,
            text="多缩放组独立随机系数（防跨组推算真实规模）",
            variable=self.multi_random_var,
            style="Subtle.TCheckbutton",
        )
        self._multi_random_check.pack(anchor="w", pady=(0, 4))

        self._round_row = tk.Frame(body, bg=surface)
        self._round_row.pack(fill="x", pady=(0, 4))
        self._round_check = ttk.Checkbutton(
            self._round_row,
            text="高敏防指纹：比率列轻度舍入至",
            variable=self.round_on_var,
            style="Subtle.TCheckbutton",
        )
        self._round_check.pack(side="left")
        self._round_combo = ttk.Combobox(
            self._round_row,
            values=("2", "3", "4"),
            state="readonly",
            width=3,
            textvariable=self.round_mode_var,
            font=self._font_ui_10,
            style="MaskRound.TCombobox",
        )
        self._round_combo.pack(side="left", padx=(2, 4))
        tk.Label(
            self._round_row,
            text="位小数",
            bg=surface,
            fg=THEME["text_primary"],
            font=self._font_ui_10,
            anchor="w",
        ).pack(side="left")

        # ---- 高级选项折叠标题（默认收起）----
        self._advanced_toggle = tk.Button(
            body,
            text=_ADVANCED_CLOSED,
            command=self._toggle_advanced,
            font=self._font_ui_10,
            bg=surface,
            fg=THEME["text_secondary"],
            activebackground=surface,
            activeforeground=THEME["accent"],
            relief="flat",
            bd=0,
            highlightthickness=0,
            padx=0,
            pady=0,
            anchor="w",
            justify="left",
            cursor="hand2",
        )
        self._advanced_toggle.pack(anchor="w", pady=(4, 0))

        # ---- 高级区域：缩进 + 左侧细线；初始不显示（保留已填值）----
        self._advanced_panel = tk.Frame(body, bg=surface, bd=0, highlightthickness=0)
        tk.Frame(self._advanced_panel, bg=THEME["border"], width=2, bd=0).pack(
            side="left", fill="y"
        )
        advanced = tk.Frame(self._advanced_panel, bg=surface)
        advanced.pack(side="left", fill="x", expand=True, padx=(12, 0), pady=2)

        factor_row = tk.Frame(advanced, bg=surface)
        factor_row.pack(fill="x")
        self._fixed_label = tk.Label(
            factor_row,
            text="固定缩放系数",
            bg=surface,
            fg=THEME["text_muted"],
            font=self._font_ui_10,
            anchor="w",
        )
        self._fixed_label.pack(side="left")
        self._fixed_entry = tk.Entry(
            factor_row,
            textvariable=self.fixed_factor_var,
            width=24,
            font=self._font_ui_10,
            bg=surface,
            fg=THEME["text_primary"],
            insertbackground=THEME["text_primary"],
            selectbackground=THEME["accent"],
            selectforeground=THEME["accent_text"],
            disabledbackground=THEME["surface_subtle"],
            disabledforeground=THEME["text_muted"],
            relief="flat",
            bd=0,
            highlightthickness=1,
            highlightbackground=THEME["border"],
            highlightcolor=THEME["border_focus"],
            state="disabled",
        )
        self._fixed_entry.pack(side="left", padx=(10, 0), ipady=3)
        self._fixed_hint = tk.Label(
            advanced,
            text=_FIXED_HINT_OFF,
            bg=surface,
            fg=THEME["text_muted"],
            font=self._font_ui_9,
            anchor="w",
            justify="left",
        )
        self._fixed_hint.pack(anchor="w", pady=(5, 0))

        self._meaning_check = ttk.Checkbutton(
            advanced,
            text="在 howtoread_llm.md 中附带通用列义",
            variable=self.inc_meaning_var,
            style="Subtle.TCheckbutton",
        )
        self._meaning_check.pack(anchor="w", pady=(8, 0))

        self._meaning_warning = tk.Label(
            advanced,
            text=_MEANING_WARNING,
            bg=THEME["yellow_bg"],
            fg=THEME["yellow_fg"],
            font=self._font_ui_9,
            anchor="w",
            justify="left",
            padx=8,
            pady=5,
            highlightthickness=1,
            highlightbackground=THEME["yellow_bd"],
            highlightcolor=THEME["yellow_bd"],
        )

    def _build_action_area(self, parent: tk.Misc) -> None:
        """动作区位于 Card 2 与 Card 3 之间，独立于任何卡片。"""
        actions = tk.Frame(parent, bg=THEME["bg"])
        actions.pack(fill="x", pady=(0, 12))
        row = tk.Frame(actions, bg=THEME["bg"])
        row.pack(anchor="center")
        self._start_btn = ttk.Button(
            row,
            text="开始脱敏",
            style="Accent.TButton",
            width=12,
            command=self._on_start,
        )
        self._start_btn.pack()
        self._progress = ttk.Progressbar(
            actions, mode="indeterminate", style="Accent.Horizontal.TProgressbar"
        )

    def _build_result_card(self, parent: tk.Misc) -> None:
        surface = THEME["surface"]
        card = Card(parent)
        card.pack(fill="both", expand=True)
        body = card.body
        body.grid_columnconfigure(0, weight=1)

        SectionHeader(body, index="3", title="导出前自动体检").grid(
            row=0, column=0, sticky="ew", pady=(0, 8)
        )
        self._result_placeholder = tk.Label(
            body,
            text=_RESULT_PLACEHOLDER,
            bg=surface,
            fg=THEME["text_muted"],
            font=self._font_ui_9,
            anchor="w",
            justify="left",
        )
        self._result_placeholder.grid(row=1, column=0, sticky="w", pady=(2, 0))

        # 摘要行 / 体检卡容器 / 结果操作行：初始隐藏，成功后按顺序 grid 出来
        self._summary_frame = tk.Frame(body, bg=surface)
        self._health_container = tk.Frame(body, bg=surface)
        self._result_actions = tk.Frame(body, bg=surface)

        self._open_output_btn = ttk.Button(
            self._result_actions,
            text="打开输出目录",
            style="Secondary.TButton",
            command=self._on_open_output_dir,
            state="disabled",
        )
        self._open_output_btn.pack(side="left", padx=(0, 8))
        self._open_llm_btn = ttk.Button(
            self._result_actions,
            text="打开 LLM 指引",
            style="Secondary.TButton",
            command=self._on_open_llm_guide,
            state="disabled",
        )
        self._open_llm_btn.pack(side="left", padx=(0, 8))
        self._goto_restore_btn = ttk.Button(
            self._result_actions,
            text="一键带入还原页 →",
            style="Accent.TButton",
            command=self._on_goto_restore_page,
            state="disabled",
        )
        self._goto_restore_btn.pack(side="left")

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
        """幂等禁用/恢复动作按钮；结果按钮可用性由结果态与当前忙态决定。"""
        self._busy = bool(busy)
        self._start_btn.configure(state="disabled" if self._busy else "normal")
        if self._busy:
            self._open_output_btn.configure(state="disabled")
            self._open_llm_btn.configure(state="disabled")
            self._goto_restore_btn.configure(state="disabled")
            return
        has_result = self._result_present
        self._open_output_btn.configure(state="normal" if has_result else "disabled")
        self._open_llm_btn.configure(state="normal" if has_result else "disabled")
        self._goto_restore_btn.configure(
            state="normal" if (has_result and self._last_success is not None) else "disabled"
        )

    def on_mask_succeeded(self, outcome: MaskOutcome) -> None:
        """任务成功：停止进度条，保存上次成功请求快照并渲染摘要、体检卡与操作行。"""
        self._stop_progress()
        active_request = self._active_request
        self._active_request = None
        self._reset_results()

        self._last_outcome = outcome
        if active_request is not None:
            self._last_success = (active_request, outcome)
        self._result_present = True

        self._render_summary(outcome)
        self._render_health_cards(outcome.health_checks)

        self._result_placeholder.grid_remove()
        self._summary_frame.grid(row=1, column=0, sticky="w", pady=(2, 8))
        self._health_container.grid(row=2, column=0, sticky="ew")
        self._result_actions.grid(row=3, column=0, sticky="ew", pady=(10, 0))

        self._open_output_btn.configure(state="normal")
        self._open_llm_btn.configure(state="normal")
        self._goto_restore_btn.configure(
            state="normal" if self._last_success is not None else "disabled"
        )

    def on_job_failed(self, message: str) -> None:
        """任务失败：停止进度条、清活跃请求与旧结果，显示受控错误文案。"""
        self._stop_progress()
        self._active_request = None
        self._reset_results()
        messagebox.showerror("脱敏失败", message)

    # ------------------------------------------------------------ 工作表区域

    def _truncate_sheet_name(self, name: str) -> str:
        """显示用截断：最多 18 个字符 + “…” 且像素宽度适配三列布局；原名另存。"""
        ellipsis = "…"
        if len(name) <= _SHEET_DISPLAY_MAX_CHARS:
            budget = self._font_ui_10.measure("表") * 14 + self._font_ui_10.measure(ellipsis)
            if self._font_ui_10.measure(name) <= budget:
                return name
        budget = self._font_ui_10.measure("表") * 14 + self._font_ui_10.measure(ellipsis)
        cut = name[:_SHEET_DISPLAY_MAX_CHARS]
        while cut and self._font_ui_10.measure(cut + ellipsis) > budget:
            cut = cut[:-1]
        return cut + ellipsis

    def _set_sheet_names(self, names: tuple[str, ...]) -> None:
        """重建工作表复选框：默认全选、每行最多 3 个、保存原始名。"""
        for child in self._sheets_grid.winfo_children():
            child.destroy()
        self._sheet_items.clear()
        if not names:
            if self._sheets_grid.winfo_manager():
                self._sheets_grid.pack_forget()
            if not self._sheets_placeholder.winfo_manager():
                self._sheets_placeholder.pack(anchor="w")
            return

        self._sheets_placeholder.pack_forget()
        for col in range(_SHEETS_PER_ROW):
            self._sheets_grid.grid_columnconfigure(col, weight=1, uniform="mask_sheet_col")
        for idx, name in enumerate(names):
            var = tk.BooleanVar(master=self, value=True)
            check = ttk.Checkbutton(
                self._sheets_grid,
                text=self._truncate_sheet_name(name),
                variable=var,
                style="Subtle.TCheckbutton",
            )
            check.grid(
                row=idx // _SHEETS_PER_ROW,
                column=idx % _SHEETS_PER_ROW,
                sticky="w",
                padx=(0, 6),
                pady=1,
            )
            self._sheet_items.append((name, var, check))
        if not self._sheets_grid.winfo_manager():
            self._sheets_grid.pack(fill="x")

    def _select_all_sheets(self) -> None:
        for _name, var, _check in self._sheet_items:
            var.set(True)

    def _select_no_sheets(self) -> None:
        for _name, var, _check in self._sheet_items:
            var.set(False)

    # ------------------------------------------------------------ 路径联动

    def _on_source_commit(self, _event: tk.Event | None = None) -> None:
        self._load_source_from_entry()

    def _on_browse_source(self) -> None:
        chosen = filedialog.askopenfilename(
            title="选择待脱敏表格",
            filetypes=[("Excel 工作簿", "*.xlsx"), ("所有文件", "*.*")],
        )
        if not chosen:
            return
        self.src_var.set(str(chosen))
        # 文件对话框是显式动作：即使路径字符没变也重新读取一次
        self._load_source_from_entry(force=True)

    def _load_source_from_entry(self, force: bool = False) -> None:
        """读取路径输入框并加载工作表；相同路径不重复请求，失败只给受控文案。"""
        cleaned = self._service.clean_path(self.src_var.get())
        if not cleaned:
            # 清空路径：清空 sheet 区与未手改的建议默认值（手改值保留）
            self._last_source_raw = None
            self._set_sheet_names(())
            if not self._out_dir_manual:
                self._auto_out_dir = None
                self.out_dir_var.set("")
            self._sync_vault_from_out_dir(self._service.clean_path(self.out_dir_var.get()))
            return
        if not force and cleaned == self._last_source_raw:
            return
        # 只缓存成功加载的路径：失败后用户修正文件/路径再次触发时应当重试
        self._last_source_raw = None

        try:
            path = Path(cleaned)
        except (OSError, ValueError):
            self._set_sheet_names(())
            messagebox.showwarning("无法加载工作表", "路径格式不正确")
            return

        try:
            names = tuple(self._service.discover_sheet_names(path))
        except GuiError as exc:
            self._set_sheet_names(())
            messagebox.showwarning("无法加载工作表", str(exc))
            return
        except Exception:
            # 未预期异常不展示原文，避免把底层细节带给用户
            self._set_sheet_names(())
            messagebox.showwarning("无法加载工作表", _LOAD_FAILED_GENERIC)
            return

        self._last_source_raw = cleaned
        self._set_sheet_names(names)
        self._apply_source_defaults(path)

    def _apply_source_defaults(self, input_path: Path) -> None:
        """新文件加载成功：未手改的输出目录/映射表跟随新建议，手改值不覆盖。"""
        suggested_out = str(self._service.suggest_output_dir(input_path))
        current_out = self._service.clean_path(self.out_dir_var.get())
        should_follow = (
            not self._out_dir_manual
            or not current_out
            or (self._auto_out_dir is not None and current_out == self._auto_out_dir)
        )
        if should_follow:
            self._auto_out_dir = suggested_out
            self._out_dir_manual = False
            self.out_dir_var.set(suggested_out)
        self._sync_vault_from_out_dir(self._service.clean_path(self.out_dir_var.get()))

    def _on_output_dir_commit(self, _event: tk.Event | None = None) -> None:
        cleaned_out = self._service.clean_path(self.out_dir_var.get())
        self._out_dir_manual = cleaned_out != (self._auto_out_dir or "")
        self._sync_vault_from_out_dir(cleaned_out)

    def _on_browse_output_dir(self) -> None:
        chosen = filedialog.askdirectory(title="选择输出目录")
        if not chosen:
            return
        self.out_dir_var.set(str(chosen))
        self._out_dir_manual = True
        self._sync_vault_from_out_dir(self._service.clean_path(self.out_dir_var.get()))

    def _sync_vault_from_out_dir(self, cleaned_out: str) -> None:
        """映射表未手改时跟随输出目录；用户清空输出目录则同时清空自动映射表。"""
        if self._vault_manual:
            return
        if not cleaned_out:
            self._auto_vault = None
            self.vault_var.set("")
            return
        try:
            suggestion = str(self._service.suggest_vault_path(Path(cleaned_out)))
        except (OSError, ValueError):
            return
        self._auto_vault = suggestion
        self.vault_var.set(suggestion)

    def _on_vault_commit(self, _event: tk.Event | None = None) -> None:
        cleaned = self._service.clean_path(self.vault_var.get())
        self._vault_manual = cleaned != (self._auto_vault or "")

    def _on_browse_vault(self) -> None:
        chosen = filedialog.asksaveasfilename(
            title="选择映射表保存位置",
            defaultextension=".db",
            filetypes=[("SQLite 映射库", "*.db"), ("所有文件", "*.*")],
            initialfile="vault.db",
        )
        if not chosen:
            return
        self.vault_var.set(str(chosen))
        self._vault_manual = True

    # ------------------------------------------------------------ 选项联动

    def _toggle_advanced(self) -> None:
        self._set_advanced_open(not self.advanced_open)

    def _set_advanced_open(self, open_: bool) -> None:
        """只改变高级区可见性，不丢任何输入值。"""
        self.advanced_open = bool(open_)
        self._advanced_toggle.configure(
            text=_ADVANCED_OPEN if self.advanced_open else _ADVANCED_CLOSED
        )
        if self.advanced_open:
            if not self._advanced_panel.winfo_manager():
                self._advanced_panel.pack(fill="x", pady=(8, 0))
        else:
            if self._advanced_panel.winfo_manager():
                self._advanced_panel.pack_forget()

    def _on_multi_random_var_changed(self, *_args: object) -> None:
        self._sync_fixed_factor_state()

    def _sync_fixed_factor_state(self) -> None:
        """随机模式开：固定系数禁用置灰；取消随机：启用、展开高级区并聚焦输入框。"""
        random_on = bool(self.multi_random_var.get())
        if random_on:
            self._fixed_entry.configure(state="disabled")
            self._fixed_label.configure(fg=THEME["text_muted"])
            self._fixed_hint.configure(text=_FIXED_HINT_OFF, fg=THEME["text_muted"])
            return
        self._fixed_entry.configure(state="normal")
        self._fixed_label.configure(fg=THEME["text_secondary"])
        self._fixed_hint.configure(text=_FIXED_HINT_ON, fg=THEME["text_secondary"])
        if not self.advanced_open:
            self._set_advanced_open(True)
        self._fixed_entry.focus_set()

    def _on_round_on_var_changed(self, *_args: object) -> None:
        self._sync_round_state()

    def _sync_round_state(self) -> None:
        state = "readonly" if bool(self.round_on_var.get()) else "disabled"
        self._round_combo.configure(state=state)

    def _on_inc_meaning_var_changed(self, *_args: object) -> None:
        self._sync_meaning_warning()

    def _sync_meaning_warning(self) -> None:
        if bool(self.inc_meaning_var.get()):
            if not self._meaning_warning.winfo_manager():
                self._meaning_warning.pack(fill="x", pady=(6, 0))
        else:
            if self._meaning_warning.winfo_manager():
                self._meaning_warning.pack_forget()

    # ------------------------------------------------------------ 提交编排

    def _on_start(self) -> None:
        """提交前本地校验 → 覆盖确认 → 注入回调提交；返回 True 才进入运行态。"""
        raw_src = self._service.clean_path(self.src_var.get())
        if not raw_src:
            messagebox.showwarning("提示", "请选择待脱敏表格")
            return
        raw_out = self._service.clean_path(self.out_dir_var.get())
        if not raw_out:
            messagebox.showwarning("提示", "请选择输出目录")
            return
        raw_vault = self._service.clean_path(self.vault_var.get())
        if not raw_vault:
            messagebox.showwarning("提示", "请选择映射表保存位置")
            return
        try:
            input_path = Path(raw_src)
            output_dir = Path(raw_out)
            vault_path = Path(raw_vault)
        except (OSError, ValueError):
            messagebox.showwarning("提示", "路径格式不正确")
            return

        selected = tuple(name for name, var, _check in self._sheet_items if bool(var.get()))
        if not selected:
            messagebox.showwarning("提示", _NO_SHEETS_MESSAGE)
            return

        export_values_view = bool(self.export_vv_var.get())
        multi_group_random = bool(self.multi_random_var.get())
        fixed_scale_factor: float | None = None
        if not multi_group_random:
            try:
                fixed_value = float(self.fixed_factor_var.get().strip())
            except (TypeError, ValueError):
                messagebox.showwarning("提示", _FIXED_FACTOR_ERROR)
                return
            if not math.isfinite(fixed_value) or fixed_value <= 0:
                messagebox.showwarning("提示", _FIXED_FACTOR_ERROR)
                return
            fixed_scale_factor = fixed_value
        include_column_meaning = bool(self.inc_meaning_var.get())
        round_ratios = int(self._round_combo.get()) if bool(self.round_on_var.get()) else None

        req = MaskRequest(
            input_path=input_path,
            output_dir=output_dir,
            vault_path=vault_path,
            selected_sheets=selected,
            export_values_view=export_values_view,
            multi_group_random=multi_group_random,
            fixed_scale_factor=fixed_scale_factor,
            include_column_meaning=include_column_meaning,
            round_ratios=round_ratios,
        )
        try:
            self._service.validate_mask_request(req)
        except GuiError as exc:
            messagebox.showwarning("无法开始", str(exc))
            return

        if not self._confirm_overwrite(req):
            return

        service = self._service
        accepted = self._submit(JobKind.MASK, lambda: service.run_mask(req))
        if not accepted:
            # 当前已有任务：不进入运行态、不动已有结果
            return
        self._start_running(req)

    def _confirm_overwrite(self, req: MaskRequest) -> bool:
        existing = [
            p for p in self._service.planned_mask_outputs(req) if Path(p).exists()
        ]
        if not existing:
            return True
        names = "\n".join(Path(p).name for p in existing[:4])
        if len(existing) > 4:
            names += "\n…"
        message = (
            "以下文件已存在，继续将沿用或覆盖它们：\n"
            + names
            + "\n\n是否继续？"
        )
        return bool(messagebox.askyesno("文件已存在", message, icon="warning"))

    def _start_running(self, req: MaskRequest) -> None:
        """submit 已被接受：记录请求快照、作废旧结果、进入运行态。"""
        self._active_request = req
        self._reset_results()
        self.set_busy(True)
        self._show_progress()

    # ------------------------------------------------------------ 运行态与结果

    def _reset_results(self) -> None:
        """清空结果区到初始占位态，并禁用结果按钮；不动表单与输入变量。"""
        self._last_outcome = None
        self._last_success = None
        self._result_present = False
        for card in self._health_cards:
            card.destroy()
        self._health_cards.clear()
        for child in self._summary_frame.winfo_children():
            child.destroy()
        for frame in (self._summary_frame, self._health_container, self._result_actions):
            if frame.winfo_manager():
                frame.grid_remove()
        if not self._result_placeholder.winfo_manager():
            self._result_placeholder.grid(row=1, column=0, sticky="w", pady=(2, 0))
        self._open_output_btn.configure(state="disabled")
        self._open_llm_btn.configure(state="disabled")
        self._goto_restore_btn.configure(state="disabled")

    def _render_summary(self, outcome: MaskOutcome) -> None:
        """摘要只显示三个计数；数字用等宽 9pt，文字用 UI 9pt，颜色 text_secondary。"""
        for child in self._summary_frame.winfo_children():
            child.destroy()
        segments: tuple[tuple[str, bool], ...] = (
            ("脱敏完成：有效脱敏列 ", False),
            (str(outcome.columns), True),
            (" 列 · 疑似相似实体警示 ", False),
            (str(outcome.fuzzy_alert_count), True),
            (" 对 · 告警 ", False),
            (str(outcome.warning_count), True),
            (" 条", False),
        )
        for text, is_number in segments:
            tk.Label(
                self._summary_frame,
                text=text,
                bg=THEME["surface"],
                fg=THEME["text_secondary"],
                font=self._font_mono_9 if is_number else self._font_ui_9,
                anchor="w",
                justify="left",
                bd=0,
                highlightthickness=0,
            ).pack(side="left")

    def _render_health_cards(self, health_checks: tuple[HealthLight, ...]) -> None:
        """按返回顺序动态生成 N 张体检卡；空列表给一张中性占位卡。"""
        items = tuple(health_checks)
        if items:
            specs = [(item.level, item.name, item.message) for item in items]
        else:
            specs = [("NEUTRAL", _EMPTY_HEALTH_TITLE, _EMPTY_HEALTH_MESSAGE)]
        last = len(specs) - 1
        for idx, (level, title, message) in enumerate(specs):
            card = HealthLightCard(
                self._health_container, level=level, title=title, message=message
            )
            card.pack(fill="x", pady=(0, 0 if idx == last else 8))
            self._health_cards.append(card)

    def _show_progress(self) -> None:
        if not self._progress.winfo_manager():
            self._progress.pack(fill="x", pady=(8, 0))
        self._progress.start(12)

    def _stop_progress(self) -> None:
        self._progress.stop()
        if self._progress.winfo_manager():
            self._progress.pack_forget()

    # ------------------------------------------------------------ 结果动作

    def _on_open_output_dir(self) -> None:
        outcome = self._last_outcome
        if outcome is None:
            return
        self._open_path(outcome.output_dir)

    def _on_open_llm_guide(self) -> None:
        outcome = self._last_outcome
        if outcome is None:
            return
        # 只打开安全版 LLM 指引，不是本地阅读版
        self._open_path(outcome.howtoread_llm_path)

    def _on_goto_restore_page(self) -> None:
        last = self._last_success
        if last is None:
            return
        request, outcome = last
        # 用上一次成功任务的请求快照里的 vault，而不是当前输入框里可能被改过的文本
        self._on_goto_restore(
            RestorePrefill(vault_path=request.vault_path, output_dir=outcome.output_dir)
        )
