"""GUI Tk 冒烟测试（V2 §10.1）：真实 Tk、不启动 mainloop、不触发真实 core 写盘。

无显示环境时整组 skip；不点击任何会弹模态对话框的按钮，只用真实控件构造、
状态查询与安全的页签点击（Button.invoke / show_restore_prefill）。
"""

from __future__ import annotations

import sys
import tkinter as tk
from pathlib import Path
from tkinter import ttk

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from gui import APP_VERSION, theme
from gui.app import Mask01App
from gui.models import RestorePrefill
from gui.widgets import Card, HealthLightCard, KpiTile, SectionHeader

_REQUIRED_STYLES = (
    "Accent.TButton",
    "Secondary.TButton",
    "Subtle.TCheckbutton",
    "Accent.Horizontal.TProgressbar",
)
_TITLE = "离线表格脱敏工作台"


class FakeGuiService:
    """冒烟用纯内存假服务：与 GuiService 同名方法，不读盘、不写盘、不触碰 core/openpyxl/vault。"""

    def clean_path(self, raw: str) -> str:
        text = raw.strip()
        while len(text) >= 2 and text[0] == text[-1] and text[0] in ("'", '"'):
            text = text[1:-1].strip()
        return text

    def suggest_output_dir(self, input_path: Path) -> Path:
        path = Path(input_path)
        return path.parent / f"output_{path.stem}"

    def suggest_vault_path(self, output_dir: Path) -> Path:
        return Path(output_dir) / "vault.db"

    def discover_sheet_names(self, input_path: Path | str) -> tuple[str, ...]:
        return ("示例表一", "示例表二")

    def planned_mask_outputs(self, request: object) -> tuple[Path, ...]:
        return ()

    def validate_mask_request(self, request: object) -> None:
        return None

    def run_mask(self, request: object) -> object:
        raise AssertionError("冒烟测试不应执行真实脱敏")

    def planned_restore_outputs(self, request: object) -> tuple[Path, ...]:
        return ()

    def validate_restore_request(self, request: object) -> None:
        return None

    def run_restore(self, request: object) -> object:
        raise AssertionError("冒烟测试不应执行真实还原")


# ------------------------------------------------------------------ 小工具


def _iter_widgets(widget: tk.Misc):
    """深度优先遍历 Tk 子控件（只走 winfo_children，不含内部实现）。"""
    for child in widget.winfo_children():
        yield child
        yield from _iter_widgets(child)


def _buttons_by_text(widget: tk.Misc) -> dict[str, tk.Widget]:
    """按可见文案索引 tk.Button / ttk.Button；同名取第一个。"""
    found: dict[str, tk.Widget] = {}
    for child in _iter_widgets(widget):
        if isinstance(child, (tk.Button, ttk.Button)):
            found.setdefault(str(child.cget("text")), child)
    return found


def _button_state(button: tk.Widget) -> str:
    return str(button.cget("state"))


def _label_texts(widget: tk.Misc) -> list[str]:
    return [
        str(child.cget("text"))
        for child in _iter_widgets(widget)
        if isinstance(child, tk.Label) and str(child.cget("text"))
    ]


def _destroy_tk(root: tk.Misc) -> None:
    """安全清理：destroy 后允许 update 抛 TclError（V2 §10.1）。"""
    try:
        root.destroy()
    except tk.TclError:
        pass
    try:
        root.update()
    except tk.TclError:
        pass


@pytest.fixture(scope="module")
def tk_app():
    """本模块唯一一次创建真实 Tk 根（隐藏主窗口），所有用例复用，结尾安全 destroy。

    重复创建/销毁多个 Tk() 根在部分 Windows Tk 8.6 分发上会让 Tcl 库路径失效，
    因此整个模块只建一个根；theme/widgets 的冒烟也复用这个隐藏根。
    无显示环境：Mask01App 构造时的 Tk 失败，再用裸 Tk 确认真的是环境问题后 skip。
    """
    try:
        app = Mask01App(service=FakeGuiService())
    except tk.TclError as exc:
        try:
            probe = tk.Tk()
        except tk.TclError:
            pytest.skip(f"无可用显示环境，跳过 GUI 冒烟：{exc}")
        else:
            probe.withdraw()
            probe.destroy()
            raise
    app.withdraw()
    app.update_idletasks()
    app.update()
    try:
        yield app
    finally:
        _destroy_tk(app)


# ------------------------------------------------------------------ 1) theme + widgets


def _run_widgets_on_withdrawn_root(root):
    """在已隐藏的真实 Tk 根上跑 theme + 四个控件的冒烟（根由 tk_app 统一管理）。"""
    # 主题：clam；四个冻结样式名均存在且可查；重复调用不抛异常
    theme.configure_ttk_styles(root)
    style = ttk.Style(root)
    assert style.theme_use() == "clam"
    for name in _REQUIRED_STYLES:
        assert style.lookup(name, "background")
    assert style.lookup("Accent.TButton", "background") == theme.THEME["accent"]
    assert style.lookup("Secondary.TButton", "background") == theme.THEME["btn_secondary_bg"]
    assert style.lookup("Subtle.TCheckbutton", "background") == theme.THEME["surface"]
    assert (
        style.lookup("Accent.Horizontal.TProgressbar", "troughcolor")
        == theme.THEME["accent_soft"]
    )
    theme.configure_ttk_styles(root)  # 幂等，可重复配置

    # Card：tk.Frame 子类；不自行 pack/grid 自己；body 是卡片内的子 Frame
    card = Card(root)
    assert isinstance(card, tk.Frame)
    assert card.winfo_manager() == ""  # 由调用方负责布局
    assert isinstance(card.body, tk.Frame)
    assert card.body.master is card
    card.pack(fill="x")

    header = SectionHeader(card.body, index="1", title="选择文件")
    assert isinstance(header, tk.Frame)
    header.pack(anchor="w")

    # HealthLightCard：三色 + 未知 level 不抛异常，只读属性可读
    for level, token in (
        ("GREEN", "green_bg"),
        ("YELLOW", "yellow_bg"),
        ("RED", "red_bg"),
    ):
        light = HealthLightCard(
            card.body,
            level=level,
            title=f"{level} 体检项",
            message="体检详情文案" * 20,
        )
        assert isinstance(light, tk.Frame)
        assert light.level == level
        assert light.title == f"{level} 体检项"
        assert light.message == "体检详情文案" * 20
        assert str(light.cget("bg")) == theme.THEME[token]
        light.pack(fill="x")

    unknown = HealthLightCard(
        card.body,
        level="UNKNOWN_FROM_CORE",
        title="未知体检项",
        message="未知 level 用中性色兜底，不得抛异常",
    )
    assert isinstance(unknown, tk.Frame)
    assert unknown.level == "UNKNOWN_FROM_CORE"  # 原文保留，不参与配色键
    assert str(unknown.cget("bg")) == theme.THEME["surface_subtle"]
    assert str(unknown.cget("highlightbackground")) == theme.THEME["border"]
    unknown.pack(fill="x")

    # KpiTile：初始 “—”；set_value(alert=True/False) 不抛异常并切换正常/琥珀态
    tile = KpiTile(card.body, label="残余未知")
    assert isinstance(tile, tk.Frame)
    assert tile.winfo_manager() == ""
    assert "—" in _label_texts(tile)
    assert "残余未知" in _label_texts(tile)
    tile.pack(fill="x")

    root.update_idletasks()
    root.update()

    tile.set_value(3, alert=True)
    assert str(tile.cget("bg")) == theme.THEME["yellow_bg"]
    value_label = next(
        label
        for label in _iter_widgets(tile)
        if isinstance(label, tk.Label) and str(label.cget("text")) == "3"
    )
    assert str(value_label.cget("fg")) == theme.THEME["yellow_fg"]

    tile.set_value(0, alert=False)
    assert str(tile.cget("bg")) == theme.THEME["surface"]
    assert str(tile.cget("highlightbackground")) == theme.THEME["border"]
    assert str(value_label.cget("fg")) == theme.THEME["text_primary"]
    root.update_idletasks()
    card.destroy()
    root.update_idletasks()


def test_theme_and_widgets_on_withdrawn_root(tk_app):
    assert tk_app.winfo_exists()
    _run_widgets_on_withdrawn_root(tk_app)


# ------------------------------------------------------------------ 2) App 构造与初始态


def test_app_constructs_with_fake_service(tk_app):
    app = tk_app
    assert isinstance(app, tk.Tk)
    assert app.title() == _TITLE
    assert app._runner.is_busy is False

    mask_tab = app._mask_tab
    restore_tab = app._restore_tab
    assert isinstance(mask_tab, tk.Frame)
    assert isinstance(restore_tab, tk.Frame)
    assert mask_tab.winfo_exists()
    assert restore_tab.winfo_exists()
    assert mask_tab.master is restore_tab.master
    assert isinstance(mask_tab.master, tk.Frame)

    # 首屏显示脱敏页，还原页已创建但隐藏（同一内层容器）
    assert app._current_tab == 0
    assert mask_tab.winfo_manager() == "grid"
    assert restore_tab.winfo_manager() == ""
    assert app._status_var.get() == "就绪"

    # 页眉、徽章、版本号（版本号来自 gui.APP_VERSION）
    texts = _label_texts(app)
    assert any(_TITLE in text for text in texts)
    assert "纯本地 · 零联网" in texts
    assert f"V{APP_VERSION} · Offline" in texts

    # 自绘双页签按钮存在
    app_buttons = _buttons_by_text(app)
    assert "文件脱敏" in app_buttons
    assert "逆脱敏还原" in app_buttons

    # 初始动作按钮：可用的可用，结果/打开类按钮初始禁用
    mask_buttons = _buttons_by_text(mask_tab)
    assert "开始脱敏" in mask_buttons
    assert _button_state(mask_buttons["开始脱敏"]) == "normal"
    for text in ("打开输出目录", "打开 LLM 指引", "一键带入还原页 →"):
        assert text in mask_buttons
        assert _button_state(mask_buttons[text]) == "disabled"

    restore_buttons = _buttons_by_text(restore_tab)
    for text in ("干跑预览（推荐）", "确认并写入还原文件"):
        assert text in restore_buttons
        assert _button_state(restore_buttons[text]) == "normal"
    assert "打开输出目录" in restore_buttons
    assert _button_state(restore_buttons["打开输出目录"]) == "disabled"

    # 两条不确定进度条初始不显示
    for tab in (mask_tab, restore_tab):
        bars = [w for w in _iter_widgets(tab) if isinstance(w, ttk.Progressbar)]
        assert bars
        assert all(str(bar.winfo_manager()) == "" for bar in bars)

    # R1 滚动容器：Canvas + 内层 Frame + 纵向 Scrollbar；两页都在内层里
    assert isinstance(app._canvas, tk.Canvas)
    assert isinstance(app._scroll_inner, tk.Frame)
    assert isinstance(app._vscroll, ttk.Scrollbar)
    assert mask_tab.master is app._scroll_inner
    assert restore_tab.master is app._scroll_inner


# ------------------------------------------------------------------ 3) 页签切换 / 公开带入


def test_tab_buttons_switch_and_keep_form_state(tk_app):
    app = tk_app
    mask_tab = app._mask_tab
    restore_tab = app._restore_tab
    buttons = _buttons_by_text(app)
    assert "文件脱敏" in buttons and "逆脱敏还原" in buttons

    # 初始激活指示条
    assert str(app._tab_underlines[0].cget("bg")) == theme.THEME["accent"]
    assert str(app._tab_underlines[1].cget("bg")) == theme.THEME["bg"]
    mask_tab.src_var.set("保留的输入.xlsx")

    # 点击“逆脱敏还原”：只切显示，不清表单
    buttons["逆脱敏还原"].invoke()
    app.update_idletasks()
    app.update()
    assert app._current_tab == 1
    assert mask_tab.winfo_manager() == ""
    assert restore_tab.winfo_manager() == "grid"
    assert str(app._tab_underlines[1].cget("bg")) == theme.THEME["accent"]
    assert str(app._tab_underlines[0].cget("bg")) == theme.THEME["bg"]

    # 点击“文件脱敏”：切回，输入值仍在
    buttons["文件脱敏"].invoke()
    app.update_idletasks()
    app.update()
    assert app._current_tab == 0
    assert mask_tab.winfo_manager() == "grid"
    assert restore_tab.winfo_manager() == ""
    assert str(app._tab_underlines[0].cget("bg")) == theme.THEME["accent"]
    assert str(app._tab_underlines[1].cget("bg")) == theme.THEME["bg"]
    assert mask_tab.src_var.get() == "保留的输入.xlsx"

    # 公开的带入接口：预填还原页并切到还原页（无模态框，不写盘）
    prefill = RestorePrefill(
        vault_path=Path(r"E:\smoke_demo\vault.db"),
        output_dir=Path(r"E:\smoke_demo\output_demo"),
    )
    app.show_restore_prefill(prefill)
    app.update_idletasks()
    app.update()
    assert app._current_tab == 1
    assert mask_tab.winfo_manager() == ""
    assert restore_tab.winfo_manager() == "grid"
    assert restore_tab.vault_var.get() == str(prefill.vault_path)
    assert restore_tab.out_dir_var.get() == str(prefill.output_dir)
    assert app._status_var.get() == "已带入脱敏结果，请添加待还原文件"

    # 再切回脱敏页，表单仍保留
    buttons["文件脱敏"].invoke()
    app.update_idletasks()
    app.update()
    assert app._current_tab == 0
    assert mask_tab.winfo_manager() == "grid"
    assert restore_tab.winfo_manager() == ""
    assert mask_tab.src_var.get() == "保留的输入.xlsx"


# ------------------------------------------------------------------ 4) set_busy 幂等


def test_set_busy_is_idempotent_and_buttons_follow_result_state(tk_app):
    app = tk_app
    mask_tab = app._mask_tab
    restore_tab = app._restore_tab
    mask_buttons = _buttons_by_text(mask_tab)
    restore_buttons = _buttons_by_text(restore_tab)

    for _repeat in range(2):
        mask_tab.set_busy(True)
        restore_tab.set_busy(True)
        app.update_idletasks()
        app.update()
        assert _button_state(mask_buttons["开始脱敏"]) == "disabled"
        for text in ("打开输出目录", "打开 LLM 指引", "一键带入还原页 →"):
            assert _button_state(mask_buttons[text]) == "disabled"
        for text in ("干跑预览（推荐）", "确认并写入还原文件"):
            assert _button_state(restore_buttons[text]) == "disabled"
        assert _button_state(restore_buttons["打开输出目录"]) == "disabled"

    # 恢复：主/预览/写入按钮恢复 normal；无结果时结果按钮保持 disabled
    for _repeat in range(2):
        mask_tab.set_busy(False)
        restore_tab.set_busy(False)
        app.update_idletasks()
        app.update()
        assert _button_state(mask_buttons["开始脱敏"]) == "normal"
        for text in ("干跑预览（推荐）", "确认并写入还原文件"):
            assert _button_state(restore_buttons[text]) == "normal"
        for text in ("打开输出目录", "打开 LLM 指引", "一键带入还原页 →"):
            assert _button_state(mask_buttons[text]) == "disabled"
        assert _button_state(restore_buttons["打开输出目录"]) == "disabled"

    assert app._runner.is_busy is False


# ------------------------------------------------------------------ 5) R1 滚动容器（默认 / 最小尺寸）


def test_scroll_container_updates_at_default_and_minimum_size(tk_app):
    app = tk_app
    try:
        # 透明映射（仍是真实布局几何），不显示可见窗口；无 mainloop
        try:
            app.attributes("-alpha", 0.0)
        except tk.TclError:
            pass
        app.deiconify()
        app.update_idletasks()
        app.update()

        screen_w = app.winfo_screenwidth()
        screen_h = app.winfo_screenheight()
        expected_w = min(900, max(800, screen_w - 80))
        expected_h = min(900, max(620, screen_h - 100))
        assert (app.winfo_width(), app.winfo_height()) == (expected_w, expected_h)
        assert tuple(int(v) for v in app.minsize()) == (800, 620)

        canvas = app._canvas
        inner = app._scroll_inner
        scrollbar = app._vscroll
        assert isinstance(canvas, tk.Canvas)
        assert isinstance(inner, tk.Frame)
        assert isinstance(scrollbar, ttk.Scrollbar)
        assert app._mask_tab.master is inner
        assert app._restore_tab.master is inner

        def scroll_region() -> list[int]:
            parts = str(canvas.cget("scrollregion")).split()
            assert len(parts) == 4
            return [int(float(part)) for part in parts]

        # 默认尺寸：宽度跟随 Canvas，scrollregion 覆盖内容高度；滚动条按需显隐
        region = scroll_region()
        assert region[0] == 0 and region[1] == 0
        assert region[2] == canvas.winfo_width()
        assert region[3] >= inner.winfo_reqheight()
        assert region[3] >= canvas.winfo_height()
        assert inner.winfo_width() == canvas.winfo_width()
        need_default = inner.winfo_reqheight() > canvas.winfo_height() + 1
        assert (str(scrollbar.winfo_manager()) == "grid") is need_default

        # 最小尺寸：内容超出视口，出现纵向滚动条且可以真实滚动
        app.geometry("800x620")
        app.update_idletasks()
        app.update()
        assert (app.winfo_width(), app.winfo_height()) == (800, 620)
        assert inner.winfo_width() == canvas.winfo_width()
        region_min = scroll_region()
        assert region_min[2] == canvas.winfo_width()
        assert region_min[3] >= inner.winfo_reqheight()
        assert region_min[3] > canvas.winfo_height()
        assert str(scrollbar.winfo_manager()) == "grid"

        top, bottom = canvas.yview()
        assert 0.0 <= top < bottom <= 1.0
        assert bottom - top < 1.0 - 1e-6  # 视口只覆盖部分内容
        canvas.yview_moveto(1.0)
        app.update_idletasks()
        app.update()
        top2, bottom2 = canvas.yview()
        assert bottom2 >= 1.0 - 1e-6
        assert top2 > top

        # 最小尺寸下切到还原页：scrollregion 按还原页高度更新、回到顶部、可滚动
        buttons = _buttons_by_text(app)
        buttons["逆脱敏还原"].invoke()
        app.update_idletasks()
        app.update()
        assert app._current_tab == 1
        assert app._restore_tab.winfo_manager() == "grid"
        assert app._mask_tab.winfo_manager() == ""
        assert str(scrollbar.winfo_manager()) == "grid"
        region_restore = scroll_region()
        assert region_restore[2] == canvas.winfo_width()
        assert region_restore[3] >= app._restore_tab.winfo_reqheight() - 1
        assert region_restore[3] > canvas.winfo_height()
        top3, bottom3 = canvas.yview()
        assert abs(top3) <= 1e-6
        assert bottom3 - top3 < 1.0

        # 切回脱敏页：滚回顶部，仍可滚动到所有内容
        buttons["文件脱敏"].invoke()
        app.update_idletasks()
        app.update()
        assert app._current_tab == 0
        assert app._mask_tab.winfo_manager() == "grid"
        assert app._restore_tab.winfo_manager() == ""
        assert abs(canvas.yview()[0]) <= 1e-6
        assert str(scrollbar.winfo_manager()) == "grid"

        # 拉回默认尺寸后 scrollregion 仍可更新
        app.geometry(f"{expected_w}x{expected_h}")
        app.update_idletasks()
        app.update()
        region_back = scroll_region()
        assert region_back[2] == canvas.winfo_width()
        assert region_back[3] >= canvas.winfo_height()
        need_back = inner.winfo_reqheight() > canvas.winfo_height() + 1
        assert (str(scrollbar.winfo_manager()) == "grid") is need_back
        assert app._runner.is_busy is False
    finally:
        try:
            app.withdraw()
        except tk.TclError:
            pass
