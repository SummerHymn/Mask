"""可复用视觉控件：Card / SectionHeader / HealthLightCard / KpiTile（V2 §7.2）。

四个控件都是 tk.Frame 子类，只负责自己的内部外观；绝不自行 pack/grid 自己，
由调用它的视图决定摆放位置与拉伸方式。
"""

import tkinter as tk

from gui.theme import THEME, mono_font, ui_font

__all__ = ["Card", "SectionHeader", "HealthLightCard", "KpiTile"]


class Card(tk.Frame):
    """白底 + 1px 细边框的卡片容器；子控件放到 ``body`` 里。"""

    def __init__(self, parent: tk.Misc, *, padding: tuple[int, int] = (18, 14)) -> None:
        super().__init__(
            parent,
            bg=THEME["surface"],
            bd=0,
            highlightthickness=1,
            highlightbackground=THEME["border"],
            highlightcolor=THEME["border"],
        )
        pad_x, pad_y = padding
        self._body = tk.Frame(self, bg=THEME["surface"], bd=0, highlightthickness=0)
        self._body.pack(fill="both", expand=True, padx=pad_x, pady=pad_y)

    @property
    def body(self) -> tk.Frame:
        """卡片内容容器；子控件应 pack/grid 到这里，而不是 Card 本身。"""
        return self._body


class SectionHeader(tk.Frame):
    """编号徽章 + 10pt 加粗分组标题；背景跟随父容器。"""

    def __init__(self, parent: tk.Misc, *, index: str, title: str) -> None:
        try:
            bg = str(parent.cget("background"))
        except (tk.TclError, AttributeError):
            bg = THEME["surface"]
        super().__init__(parent, bg=bg, bd=0, highlightthickness=0)
        self._index = index
        self._title = title
        self._badge_font = ui_font(self, size=9, weight="bold")
        self._title_font = ui_font(self, size=10, weight="bold")
        self._badge = tk.Label(
            self,
            text=index,
            font=self._badge_font,
            fg=THEME["accent"],
            bg=THEME["accent_soft"],
            padx=6,
            pady=1,
            bd=0,
            highlightthickness=0,
        )
        self._badge.pack(side="left")
        self._title_label = tk.Label(
            self,
            text=title,
            font=self._title_font,
            fg=THEME["text_primary"],
            bg=bg,
            anchor="w",
            justify="left",
            bd=0,
            highlightthickness=0,
        )
        self._title_label.pack(side="left", padx=(8, 0))


class HealthLightCard(tk.Frame):
    """体检灯卡片：柔和状态色底/字/边 + 左侧色条 + 自动换行的标题与详情。

    ``level`` 只识别 ``GREEN`` / ``YELLOW`` / ``RED``；其他任何值保留原文
    （``level`` 属性可读），配色回退为中性 ``surface_subtle`` / ``text_secondary`` / ``border``。
    """

    _INITIAL_WRAP = 600
    _MIN_WRAP = 80

    def __init__(self, parent: tk.Misc, *, level: str, title: str, message: str) -> None:
        if level == "GREEN":
            bg, fg, bd = THEME["green_bg"], THEME["green_fg"], THEME["green_bd"]
        elif level == "YELLOW":
            bg, fg, bd = THEME["yellow_bg"], THEME["yellow_fg"], THEME["yellow_bd"]
        elif level == "RED":
            bg, fg, bd = THEME["red_bg"], THEME["red_fg"], THEME["red_bd"]
        else:
            bg, fg, bd = THEME["surface_subtle"], THEME["text_secondary"], THEME["border"]

        super().__init__(
            parent,
            bg=bg,
            bd=0,
            highlightthickness=1,
            highlightbackground=bd,
            highlightcolor=bd,
        )
        self._level = level
        self._title = title
        self._message = message
        self._wrap_length = self._INITIAL_WRAP

        self._title_font = ui_font(self, size=10, weight="bold")
        self._message_font = ui_font(self, size=9)

        # 左侧色条（随卡片高度拉伸，上下各留 12px 呼吸空间）。
        self._bar = tk.Frame(self, bg=fg, width=4, bd=0, highlightthickness=0)
        self._bar.pack(side="left", fill="y", padx=(12, 0), pady=12)

        # 文本区单独成 Frame：宽度变化时以它的实际宽度作为 wraplength。
        self._content = tk.Frame(self, bg=bg, bd=0, highlightthickness=0)
        self._content.pack(side="left", fill="both", expand=True, padx=(10, 14), pady=(10, 12))

        self._title_label = tk.Label(
            self._content,
            text=title,
            font=self._title_font,
            fg=fg,
            bg=bg,
            anchor="w",
            justify="left",
            wraplength=self._wrap_length,
            bd=0,
            highlightthickness=0,
        )
        self._title_label.pack(fill="x", anchor="w")
        self._message_label = tk.Label(
            self._content,
            text=message,
            font=self._message_font,
            fg=fg,
            bg=bg,
            anchor="w",
            justify="left",
            wraplength=self._wrap_length,
            bd=0,
            highlightthickness=0,
        )
        self._message_label.pack(fill="x", anchor="w", pady=(3, 0))

        self._content.bind("<Configure>", self._on_content_configure)

    @property
    def level(self) -> str:
        return self._level

    @property
    def title(self) -> str:
        return self._title

    @property
    def message(self) -> str:
        return self._message

    def _on_content_configure(self, event: tk.Event) -> None:
        width = max(int(event.width) - 2, self._MIN_WRAP)
        if width == self._wrap_length:
            return
        self._wrap_length = width
        self._title_label.configure(wraplength=width)
        self._message_label.configure(wraplength=width)


class KpiTile(tk.Frame):
    """KPI 小卡片：上方大号粗体等宽数值，下方 9pt 说明标签；初始值 “—”。"""

    def __init__(self, parent: tk.Misc, *, label: str) -> None:
        super().__init__(
            parent,
            bg=THEME["surface"],
            bd=0,
            highlightthickness=1,
            highlightbackground=THEME["border"],
            highlightcolor=THEME["border"],
        )
        self._label_text = label
        self._alert = False
        self._value_font = mono_font(self, size=20)
        self._value_font.configure(weight="bold")
        self._label_font = ui_font(self, size=9)

        self._value_label = tk.Label(
            self,
            text="—",
            font=self._value_font,
            fg=THEME["text_primary"],
            bg=THEME["surface"],
            anchor="center",
            justify="center",
            bd=0,
            highlightthickness=0,
        )
        self._value_label.pack(fill="x", padx=8, pady=(10, 0))
        self._caption_label = tk.Label(
            self,
            text=label,
            font=self._label_font,
            fg=THEME["text_secondary"],
            bg=THEME["surface"],
            anchor="center",
            justify="center",
            bd=0,
            highlightthickness=0,
        )
        self._caption_label.pack(fill="x", padx=8, pady=(1, 10))

    def set_value(self, value: int | str, *, alert: bool = False) -> None:
        """更新数值与警示态；``alert=True`` 时整卡切到柔和琥珀色（数值/边框/底色）。"""
        if alert:
            bg = THEME["yellow_bg"]
            border = THEME["yellow_bd"]
            value_fg = THEME["yellow_fg"]
        else:
            bg = THEME["surface"]
            border = THEME["border"]
            value_fg = THEME["text_primary"]
        self._alert = bool(alert)
        self.configure(bg=bg, highlightbackground=border, highlightcolor=border)
        self._value_label.configure(text=str(value), fg=value_fg, bg=bg)
        self._caption_label.configure(bg=bg)
