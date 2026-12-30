"""GUI 主题契约：颜色 token、字体与 ttk 样式（V2 §7.1）。

本模块 import 时只定义常量和函数，不创建 Tk 根窗口、不触碰 ttk 样式库。
"""

import ctypes
import tkinter as tk
from tkinter import font as tkfont
from tkinter import ttk

__all__ = [
    "THEME",
    "FONT_UI_CANDIDATES",
    "FONT_MONO_CANDIDATES",
    "enable_dpi_awareness",
    "pick_font",
    "ui_font",
    "mono_font",
    "configure_ttk_styles",
]

# “Calm Paper” 中性调色板：键名与色值集中定义，全部为字符串。
THEME: dict[str, str] = {
    "bg": "#F4F6F8",
    "surface": "#FFFFFF",
    "surface_subtle": "#F8FAFC",
    "border": "#E2E8F0",
    "border_focus": "#0F766E",
    "text_primary": "#0F172A",
    "text_secondary": "#475569",
    "text_muted": "#94A3B8",
    "accent": "#0F766E",
    "accent_hover": "#0D9488",
    "accent_soft": "#F0FDFA",
    "accent_text": "#FFFFFF",
    "btn_secondary_bg": "#FFFFFF",
    "btn_secondary_hover": "#F1F5F9",
    "green_bg": "#ECFDF5",
    "green_fg": "#065F46",
    "green_bd": "#A7F3D0",
    "yellow_bg": "#FFFBEB",
    "yellow_fg": "#92400E",
    "yellow_bd": "#FDE68A",
    "red_bg": "#FEF2F2",
    "red_fg": "#991B1B",
    "red_bd": "#FECACA",
}

FONT_UI_CANDIDATES: tuple[str, ...] = ("Microsoft YaHei UI", "Microsoft YaHei", "Segoe UI")
FONT_MONO_CANDIDATES: tuple[str, ...] = ("Consolas", "Courier New")


def enable_dpi_awareness() -> None:
    """Windows 上启用系统 DPI 感知；非 Windows 或调用失败时静默跳过。"""
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        # 非 Windows 没有 windll；旧系统没有 shcore；重复设置也可能报错。
        # DPI 感知只是清晰度优化，失败不应阻断启动。
        pass


def pick_font(
    root: tk.Misc,
    candidates: tuple[str, ...] | list[str],
    fallback: str = "TkDefaultFont",
) -> str:
    """按候选顺序返回第一个系统可用的字体族；都不可用时返回 fallback。"""
    available = tkfont.families(root)
    for family in candidates:
        if family in available:
            return family
    return fallback


def ui_font(root: tk.Misc, size: int = 10, weight: str = "normal") -> tkfont.Font:
    """返回绑定到 root 的 UI 正文字体；size 为整数点。"""
    return tkfont.Font(
        root=root,
        family=pick_font(root, FONT_UI_CANDIDATES),
        size=size,
        weight=weight,
    )


def mono_font(root: tk.Misc, size: int = 10) -> tkfont.Font:
    """返回绑定到 root 的等宽字体；size 为整数点。"""
    return tkfont.Font(
        root=root,
        family=pick_font(root, FONT_MONO_CANDIDATES),
        size=size,
    )


def configure_ttk_styles(root: tk.Misc) -> None:
    """以 clam 为基底配置本应用的扁平 ttk 样式（在 Tk 根创建后调用）。"""
    style = ttk.Style(root)
    style.theme_use("clam")

    # ttk 样式的 font 选项用 Tk 字体描述（列表）表达，避免依赖临时 Font 对象的生命周期。
    ui_10 = (pick_font(root, FONT_UI_CANDIDATES), 10)

# ---- 主按钮：主题青底、白字、扁平 ----
    style.configure(
        "Accent.TButton",
        background=THEME["accent"],
        foreground=THEME["accent_text"],
        bordercolor=THEME["accent"],
        lightcolor=THEME["accent"],
        darkcolor=THEME["accent"],
        focuscolor=THEME["accent_text"],
        focusthickness=1,
        focussolid=False,
        relief="flat",
        borderwidth=1,
        padding=(18, 8),
        font=ui_10,
        anchor="center",
    )
    style.map(
        "Accent.TButton",
        background=[
            ("disabled", THEME["border"]),
            ("pressed", THEME["accent"]),
            ("active", THEME["accent_hover"]),
        ],
        foreground=[("disabled", THEME["text_secondary"])],
        bordercolor=[
            ("disabled", THEME["border"]),
            ("pressed", THEME["accent"]),
            ("active", THEME["accent_hover"]),
        ],
        lightcolor=[
            ("disabled", THEME["border"]),
            ("pressed", THEME["accent"]),
            ("active", THEME["accent_hover"]),
        ],
        darkcolor=[
            ("disabled", THEME["border"]),
            ("pressed", THEME["accent"]),
            ("active", THEME["accent_hover"]),
        ],
        focuscolor=[("disabled", THEME["border"])],
    )

    # ---- 次按钮：白底、深石板字、1px 细边 ----
    style.configure(
        "Secondary.TButton",
        background=THEME["btn_secondary_bg"],
        foreground=THEME["text_primary"],
        bordercolor=THEME["border"],
        lightcolor=THEME["border"],
        darkcolor=THEME["border"],
        focuscolor=THEME["border_focus"],
        focusthickness=1,
        focussolid=False,
        # clam 在 relief="flat" 时不会绘制边框；用 raised 但把
        # border/light/dark 三个颜色设为同一描边色，得到无凸起渐变的 1px 细边框。
        relief="raised",
        borderwidth=1,
        padding=(14, 6),
        font=ui_10,
        anchor="center",
    )
    style.map(
        "Secondary.TButton",
        background=[
            ("disabled", THEME["surface_subtle"]),
            ("pressed", THEME["accent_soft"]),
            ("active", THEME["btn_secondary_hover"]),
        ],
        foreground=[("disabled", THEME["text_muted"])],
        bordercolor=[
            ("disabled", THEME["border"]),
            ("pressed", THEME["border_focus"]),
            ("active", THEME["border"]),
        ],
        lightcolor=[
            ("disabled", THEME["border"]),
            ("pressed", THEME["border_focus"]),
            ("active", THEME["border"]),
        ],
        darkcolor=[
            ("disabled", THEME["border"]),
            ("pressed", THEME["border_focus"]),
            ("active", THEME["border"]),
        ],
        focuscolor=[("disabled", THEME["border"])],
    )

# ---- 勾选项：surface 底、10pt UI 字，指示器用主题青选中态 ----
    style.configure(
        "Subtle.TCheckbutton",
        background=THEME["surface"],
        foreground=THEME["text_primary"],
        font=ui_10,
        focuscolor=THEME["surface"],
        indicatorbackground=THEME["surface"],
        indicatorforeground=THEME["accent_text"],
        upperbordercolor=THEME["border"],
        lowerbordercolor=THEME["border"],
        padding=(0, 2),
    )
    style.map(
        "Subtle.TCheckbutton",
        background=[("disabled", THEME["surface"]), ("active", THEME["surface"])],
        foreground=[("disabled", THEME["text_muted"])],
        indicatorbackground=[
            ("disabled", THEME["surface_subtle"]),
            ("selected", THEME["accent"]),
            ("alternate", THEME["accent"]),
            ("pressed", THEME["border"]),
        ],
        indicatorforeground=[
            ("disabled", THEME["surface"]),
            ("selected", THEME["accent_text"]),
            ("alternate", THEME["accent_text"]),
        ],
        upperbordercolor=[
            ("disabled", THEME["border"]),
            ("selected", THEME["accent"]),
            ("alternate", THEME["accent"]),
        ],
        lowerbordercolor=[
            ("disabled", THEME["border"]),
            ("selected", THEME["accent"]),
            ("alternate", THEME["accent"]),
        ],
    )

# ---- 不确定进度条：7px 细条、浅青轨道、主题青滑块 ----
    style.configure(
        "Accent.Horizontal.TProgressbar",
        background=THEME["accent"],
        troughcolor=THEME["accent_soft"],
        bordercolor=THEME["border"],
        lightcolor=THEME["accent"],
        darkcolor=THEME["accent"],
        thickness=7,
        borderwidth=1,
    )
