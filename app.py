"""Speedyf window: shadcn-inspired light UI, compact steps, mapping presets."""

from __future__ import annotations

import json
import os
import re
import subprocess
import sys
import tempfile
import time
import tkinter as tk
from datetime import datetime
from pathlib import Path
from tkinter import filedialog, messagebox, simpledialog

import customtkinter as ctk
from customtkinter.windows.widgets.core_rendering.draw_engine import DrawEngine
from openpyxl import load_workbook

# Polygon strokes keep a constant border width around rounded corners.
# The Windows font-shape corners draw a thinner ring than the straight edges.
DrawEngine.preferred_drawing_method = "polygon_shapes"


def _install_uniform_borders() -> None:
    """Paint rounded borders from a supersampled ring so corners match the straight edges."""
    import math

    from PIL import Image, ImageChops, ImageDraw, ImageTk

    cache: dict[tuple, ImageTk.PhotoImage] = {}

    def photo(width: int, height: int, radius: int, thickness: int, color: str) -> ImageTk.PhotoImage:
        key = (width, height, radius, thickness, color)
        hit = cache.get(key)
        if hit is not None:
            return hit
        scale = 4
        w, h = width * scale, height * scale
        r = max(0, min(radius * scale, min(w, h) // 2))
        inset = max(scale, thickness * scale)
        outer = Image.new("L", (w, h), 0)
        ImageDraw.Draw(outer).rounded_rectangle((0, 0, w - 1, h - 1), radius=r, fill=255)
        inner = Image.new("L", (w, h), 0)
        inner_r = max(0, r - inset)
        if w - 2 * inset > 2 and h - 2 * inset > 2:
            ImageDraw.Draw(inner).rounded_rectangle(
                (inset, inset, w - 1 - inset, h - 1 - inset),
                radius=inner_r,
                fill=255,
            )
        mask = ImageChops.subtract(outer, inner)
        rgb = color.lstrip("#")
        rgba = tuple(int(rgb[i : i + 2], 16) for i in (0, 2, 4)) + (255,)
        image = Image.new("RGBA", (w, h), rgba)
        image.putalpha(mask)
        image = image.resize((width, height), Image.Resampling.BOX)
        # Keep partial corner pixels fully opaque so the curve stays as dark as the straight edges.
        solid = []
        for red, green, blue, alpha in image.getdata():
            if alpha >= 48:
                solid.append((red, green, blue, 255))
            else:
                solid.append((0, 0, 0, 0))
        image.putdata(solid)
        item = ImageTk.PhotoImage(image)
        cache[key] = item
        return item

    def paint(widget) -> None:
        thickness_raw = getattr(widget, "_border_width", 0) or 0
        canvas = getattr(widget, "_canvas", None)
        if canvas is None or thickness_raw <= 0:
            return
        try:
            width = math.floor(widget._apply_widget_scaling(widget._current_width) / 2) * 2
            height = math.floor(widget._apply_widget_scaling(widget._current_height) / 2) * 2
            radius = int(round(widget._apply_widget_scaling(widget._corner_radius or 0)))
            thickness = max(1, int(round(widget._apply_widget_scaling(thickness_raw))))
            color = widget._apply_appearance_mode(widget._border_color)
        except Exception:
            return
        if width < 4 or height < 4 or not isinstance(color, str) or not color.startswith("#") or len(color) < 7:
            return
        image = photo(width, height, radius, thickness, color[:7])
        canvas.delete("uniform_border")
        canvas.delete("border_parts")
        try:
            canvas.create_image(0, 0, image=image, anchor="nw", tags="uniform_border")
        except tk.TclError:
            cache.clear()
            image = photo(width, height, radius, thickness, color[:7])
            canvas.create_image(0, 0, image=image, anchor="nw", tags="uniform_border")
        widget._uniform_border_ref = image

    def wrap(cls) -> None:
        original = cls._draw

        def _draw(self, no_color_updates: bool = False, _original=original) -> None:
            _original(self, no_color_updates)
            paint(self)

        cls._draw = _draw

    from customtkinter.windows.widgets.ctk_button import CTkButton
    from customtkinter.windows.widgets.ctk_entry import CTkEntry
    from customtkinter.windows.widgets.ctk_frame import CTkFrame
    from customtkinter.windows.widgets.ctk_textbox import CTkTextbox

    for cls in (CTkFrame, CTkButton, CTkEntry, CTkTextbox):
        wrap(cls)


_install_uniform_borders()

from filler import FillError, load_decimals, load_mappings, save_decimals, save_mappings
from preview_render import fill_preview_document, render_output_pages

ROOT = Path(__file__).resolve().parent
MAPPINGS_PATH = ROOT / "mappings.json"
PRESETS_DIR = ROOT / "presets"
ASSETS = ROOT / "assets"
FONT_DIR = ASSETS / "fonts"

BG = "#F4F4F5"
HEADER = "#101F34"
NAVY = "#09090B"
BLUE = "#18181B"
BLUE_SOFT = "#FAFAFA"
BLUE_CHIP = "#FFFFFF"
MUTED = "#71717A"
TEXT = "#09090B"
OK = "#16A34A"
ERR = "#DC2626"
WHITE = "#FFFFFF"
BORDER = "#94A3B8"
LINE = "#94A3B8"
BORDER_W = 1
PRIMARY = "#18181B"
PRIMARY_HOVER = "#27272A"
ACCENT = "#F4F4F5"
POPOVER = "#FFFFFF"
HOVER = "#F4F4F5"
RIBBON_MUTED = "#94A3B8"


def _register_geist() -> str:
    try:
        import ctypes

        gdi32 = ctypes.windll.gdi32
        for name in ("Geist-Regular.ttf", "Geist-SemiBold.ttf", "Geist-Bold.ttf"):
            path = FONT_DIR / name
            if path.is_file():
                gdi32.AddFontResourceExW(str(path), 0x10, 0)
        return "Geist"
    except Exception:
        return "Segoe UI"


FONT_FAMILY = _register_geist()


def font_h(size: int = 16):
    return ctk.CTkFont(family=FONT_FAMILY, size=size, weight="bold")


def font_b(size: int = 13):
    return ctk.CTkFont(family=FONT_FAMILY, size=size)


def _shorten(path: str, max_len: int = 36) -> str:
    if len(path) <= max_len:
        return path
    return "…" + path[-(max_len - 1) :]


def _safe_preset_name(name: str) -> str:
    cleaned = re.sub(r"[^\w\s\-]+", "", name).strip()
    cleaned = re.sub(r"\s+", " ", cleaned)
    return cleaned[:60]


class Tooltip:
    def __init__(self, widget, text: str) -> None:
        self.widget = widget
        self.text = text
        self._tip: tk.Toplevel | None = None
        self._job: str | None = None
        widget.bind("<Enter>", self._schedule, add="+")
        widget.bind("<Leave>", self._cancel, add="+")
        widget.bind("<ButtonPress>", self._cancel, add="+")

    def _schedule(self, _event=None) -> None:
        self._cancel()
        self._job = self.widget.after(280, self._show)

    def _cancel(self, _event=None) -> None:
        if self._job:
            try:
                self.widget.after_cancel(self._job)
            except Exception:
                pass
            self._job = None
        if self._tip is not None:
            try:
                self._tip.destroy()
            except Exception:
                pass
            self._tip = None

    def _show(self) -> None:
        self._job = None
        if not self.widget.winfo_ismapped():
            return
        tip = tk.Toplevel(self.widget)
        tip.withdraw()
        tip.overrideredirect(True)
        try:
            tip.attributes("-topmost", True)
        except Exception:
            pass
        label = tk.Label(
            tip,
            text=self.text,
            bg=PRIMARY,
            fg=WHITE,
            padx=10,
            pady=6,
            font=(FONT_FAMILY, 10),
            relief="flat",
        )
        label.pack()
        x = self.widget.winfo_rootx()
        y = self.widget.winfo_rooty() + self.widget.winfo_height() + 8
        tip.geometry(f"+{x}+{y}")
        tip.deiconify()
        self._tip = tip


class ShadcnSelect(ctk.CTkFrame):
    """Outline trigger + menu list (shadcn Select: chevron, check on current value)."""

    def __init__(
        self,
        master,
        values: list[str],
        width: int = 120,
        height: int = 28,
        command=None,
        **_ignored,
    ) -> None:
        super().__init__(master, fg_color="transparent", width=width, height=height)
        self._values = list(values)
        self._command = command
        self._value = self._values[0] if self._values else ""
        self._width = width
        self.pack_propagate(False)
        self.configure(width=width, height=height)

        self.trigger = tk.Frame(
            self,
            bg=WHITE,
            highlightthickness=1,
            highlightbackground=BORDER,
            highlightcolor=BORDER,
            bd=0,
        )
        self.trigger.pack(fill="both", expand=True)
        inner = ctk.CTkFrame(self.trigger, fg_color=WHITE, corner_radius=0)
        inner.pack(fill="both", expand=True)
        inner.grid_columnconfigure(0, weight=1)
        inner.grid_rowconfigure(0, weight=1)

        self._value_label = ctk.CTkLabel(
            inner,
            text="",
            text_color=TEXT,
            font=font_b(12),
            anchor="w",
        )
        self._value_label.grid(row=0, column=0, sticky="nsew", padx=(8, 4))

        chev_size = max(height - 8, 18)
        self._chevron = ctk.CTkLabel(
            inner,
            text="▾",
            width=chev_size,
            height=chev_size,
            corner_radius=4,
            fg_color=HOVER,
            text_color=PRIMARY,
            font=font_h(14),
            anchor="center",
        )
        self._chevron.grid(row=0, column=1, padx=(0, 4), pady=3, sticky="")

        for widget in (self.trigger, inner, self._value_label, self._chevron):
            widget.bind("<Button-1>", lambda _e: self._open())
            try:
                widget.configure(cursor="hand2")
            except Exception:
                pass
        self._refresh_trigger()

    def get(self) -> str:
        return self._value

    def set(self, value: str) -> None:
        self._value = value
        self._refresh_trigger()

    def configure(self, **kwargs):  # type: ignore[override]
        if "values" in kwargs:
            self._values = list(kwargs.pop("values"))
            if self._value not in self._values and self._values:
                self._value = self._values[0]
            self._refresh_trigger()
        if "command" in kwargs:
            self._command = kwargs.pop("command")
        if kwargs:
            super().configure(**kwargs)

    def _refresh_trigger(self) -> None:
        self._value_label.configure(text=self._value or "Select")

    def _open(self) -> None:
        menu = tk.Menu(
            self,
            tearoff=0,
            background=WHITE,
            foreground=TEXT,
            activebackground=HOVER,
            activeforeground=TEXT,
            relief="solid",
            borderwidth=1,
            font=(FONT_FAMILY, 10),
        )
        for item in self._values:
            mark = "✓  " if item == self._value else "     "
            menu.add_command(label=f"{mark}{item}", command=lambda value=item: self._pick(value))
        x = self.trigger.winfo_rootx()
        y = self.trigger.winfo_rooty() + self.trigger.winfo_height() + 2
        try:
            menu.tk_popup(x, y)
        finally:
            menu.grab_release()

    def _pick(self, value: str) -> None:
        self._value = value
        self._refresh_trigger()
        if self._command:
            self._command(value)


class FileCard(ctk.CTkFrame):
    def __init__(
        self,
        master,
        icon: str,
        icon_color: str,
        title: str,
        subtitle: str,
        browse_command,
        clear_command,
    ) -> None:
        super().__init__(master, fg_color=WHITE, corner_radius=10, border_width=BORDER_W, border_color=BORDER)
        self.browse_command = browse_command
        self.clear_command = clear_command
        self.empty_hint = "No file selected"
        # Fixed columns so the filename chip stays the same width for every job and after a file is chosen.
        self.grid_columnconfigure(0, minsize=42, weight=0)
        self.grid_columnconfigure(1, minsize=188, weight=0)
        self.grid_columnconfigure(2, minsize=280, weight=1)
        self.grid_columnconfigure(3, minsize=84, weight=0)
        self.grid_columnconfigure(4, minsize=76, weight=0)

        self.badge = ctk.CTkLabel(
            self,
            text=icon,
            width=28,
            height=28,
            corner_radius=6,
            fg_color=icon_color,
            text_color=WHITE,
            font=font_h(13),
        )
        self.badge.grid(row=0, column=0, padx=(8, 6), pady=4)

        titles = tk.Frame(self, width=188, height=36, bg=WHITE, bd=0, highlightthickness=0)
        titles.grid(row=0, column=1, sticky="w", pady=4)
        titles.pack_propagate(False)
        self.title_label = ctk.CTkLabel(
            titles,
            text=title,
            text_color=NAVY,
            font=font_h(14),
            anchor="w",
            height=16,
        )
        self.title_label.pack(anchor="w", pady=0)
        self.subtitle_label = ctk.CTkLabel(
            titles,
            text=subtitle,
            text_color=MUTED,
            font=font_b(10),
            anchor="w",
            height=13,
        )
        self.subtitle_label.pack(anchor="w", pady=0)

        self.chip = ctk.CTkFrame(self, fg_color=WHITE, corner_radius=8, border_width=BORDER_W, border_color=BORDER)
        self.chip.grid(row=0, column=2, sticky="nsew", padx=6, pady=6)
        self.chip.grid_columnconfigure(0, weight=1)
        self.filename = ctk.CTkLabel(
            self.chip,
            text=self.empty_hint,
            text_color=MUTED,
            font=ctk.CTkFont(size=12),
            anchor="w",
            width=180,
        )
        self.filename.grid(row=0, column=0, sticky="ew", padx=(8, 4), pady=5)
        self.clear_btn = ctk.CTkButton(
            self.chip,
            text="✕",
            width=22,
            height=22,
            fg_color="transparent",
            hover_color=HOVER,
            text_color=MUTED,
            command=self.clear_command,
        )
        self.clear_btn.grid(row=0, column=1, padx=(0, 4))

        ctk.CTkButton(
            self,
            text="Browse",
            width=78,
            height=28,
            corner_radius=8,
            fg_color=WHITE,
            hover_color=HOVER,
            border_width=BORDER_W,
            border_color=BORDER,
            text_color=TEXT,
            font=font_b(12),
            command=self.browse_command,
        ).grid(row=0, column=3, padx=(0, 6), pady=6)

        status_slot = tk.Frame(self, width=76, height=36, bg=WHITE, bd=0, highlightthickness=0)
        status_slot.grid(row=0, column=4, padx=(0, 8), pady=4, sticky="e")
        status_slot.pack_propagate(False)
        self.status = ctk.CTkLabel(
            status_slot,
            text="",
            text_color=OK,
            font=ctk.CTkFont(size=11),
            anchor="e",
        )
        self.status.pack(fill="both", expand=True)

    def set_file(self, path: Path | None, detail: str | None = None) -> None:
        if path is None:
            self.filename.configure(text=self.empty_hint, text_color=MUTED)
            self.status.configure(text="", text_color=MUTED)
            return
        self.filename.configure(text=_shorten(path.name, 36), text_color=NAVY)
        self.status.configure(text="Loaded", text_color=OK)

    def set_labels(self, icon: str, icon_color: str, title: str, subtitle: str) -> None:
        self.badge.configure(text=icon, fg_color=icon_color, image="")
        self.title_label.configure(text=title)
        self.subtitle_label.configure(text=subtitle)


OP_LABELS = [
    "equals",
    "not equals",
    "contains",
    "is empty",
    "is not empty",
    ">",
    ">=",
    "<",
    "<=",
]
OP_TO_CODE = {
    "equals": "eq",
    "not equals": "ne",
    "contains": "contains",
    "is empty": "empty",
    "is not empty": "not_empty",
    ">": "gt",
    ">=": "gte",
    "<": "lt",
    "<=": "lte",
}
CODE_TO_OP = {code: label for label, code in OP_TO_CODE.items()}
JOB_LABELS = ["Excel → Word", "Excel → Excel", "Excel → PDF", "Excel → Slides"]
JOB_CODES = {
    "Excel → Word": "word",
    "Excel → Excel": "excel",
    "Excel → PDF": "pdf",
    "Excel → Slides": "slides",
}
JOB_TAB_TEXT = {
    "Excel → Word": "Excel to Word",
    "Excel → Excel": "Excel to Excel",
    "Excel → PDF": "Excel to PDF",
    "Excel → Slides": "Excel to Slides",
}
CODE_TO_JOB = {code: label for label, code in JOB_CODES.items()}
JOB_SUFFIX = {"word": ".docx", "excel": ".xlsx", "pdf": ".pdf", "slides": ".pptx"}


def creations_dir() -> Path:
    docs = Path.home() / "Documents"
    base = docs if docs.is_dir() else Path.home()
    folder = base / "Friendlyfill Creations"
    folder.mkdir(parents=True, exist_ok=True)
    return folder


def stamped_output_path(template: Path, suffix: str) -> Path:
    stamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
    folder = creations_dir()
    dest = folder / f"{template.stem}_{stamp}{suffix}"
    extra = 2
    while dest.exists():
        dest = folder / f"{template.stem}_{stamp}_{extra}{suffix}"
        extra += 1
    return dest


class FilterRow(ctk.CTkFrame):
    def __init__(self, master, spec: dict | None, on_delete, menu_kw: dict) -> None:
        super().__init__(master, fg_color="transparent")
        spec = spec or {}
        self.grid_columnconfigure(0, weight=1)
        self.column = ctk.CTkEntry(self, placeholder_text="Type", height=28, fg_color=WHITE, border_color=BORDER, border_width=BORDER_W, text_color=NAVY, font=font_b(12))
        self.column.grid(row=0, column=0, sticky="ew", padx=(0, 4))
        if spec.get("column"):
            self.column.insert(0, spec["column"])
        self.op = ShadcnSelect(self, values=OP_LABELS, width=110, height=28)
        self.op.set(CODE_TO_OP.get(spec.get("op", "eq"), "equals"))
        self.op.grid(row=0, column=1, padx=2)
        self.value = ctk.CTkEntry(self, placeholder_text="A", height=28, width=90, fg_color=WHITE, border_color=BORDER, border_width=BORDER_W, text_color=NAVY, font=font_b(12))
        self.value.grid(row=0, column=2, padx=2)
        if spec.get("value") not in (None, ""):
            self.value.insert(0, str(spec.get("value")))
        ctk.CTkButton(
            self, text="✕", width=26, height=26, fg_color="transparent", hover_color="#FEE2E2",
            text_color=MUTED, command=on_delete,
        ).grid(row=0, column=3)

    def to_rule(self) -> dict | None:
        column = self.column.get().strip()
        if not column:
            return None
        op = OP_TO_CODE.get(self.op.get(), "eq")
        rule = {"column": column, "op": op, "value": self.value.get().strip()}
        return rule


class MappingRow(ctk.CTkFrame):
    def __init__(self, master, index: int, key: str, spec: dict, on_delete) -> None:
        super().__init__(master, fg_color="transparent", corner_radius=0, border_width=0)
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(1, weight=1)

        header = ctk.CTkFrame(self, fg_color="transparent")
        header.grid(row=0, column=0, sticky="ew", padx=8, pady=(6, 2))
        header.grid_columnconfigure(1, weight=1)
        header.grid_columnconfigure(2, weight=1)

        self.index_label = ctk.CTkLabel(
            header,
            text=f"{index}",
            text_color=NAVY,
            font=ctk.CTkFont(size=12, weight="bold"),
            width=18,
        )
        self.index_label.grid(row=0, column=0, padx=(0, 2))

        self.placeholder = ctk.CTkEntry(
            header,
            placeholder_text="$XXX",
            fg_color=WHITE,
            border_color=BORDER,
            border_width=BORDER_W,
            text_color=NAVY,
            height=28,
            width=72,
            font=font_b(12),
        )
        self.placeholder.grid(row=0, column=1, sticky="ew", padx=2)
        self.placeholder.insert(0, key)

        self._menu_kw = {}
        self.kind = ShadcnSelect(
            header, values=["formula", "cell", "text", "query"], width=96, height=28, command=self._on_kind
        )
        self.kind.set(spec.get("type", "formula") if spec.get("type") in {"formula", "cell", "text", "query"} else "formula")
        self.kind.grid(row=0, column=2, padx=2)

        self.fmt = ShadcnSelect(header, values=["currency", "number", "plain"], width=100, height=28)
        self.fmt.set(spec.get("format", "currency"))
        self.fmt.grid(row=0, column=3, padx=2)

        delete_btn = ctk.CTkButton(
            header,
            text="🗑",
            width=28,
            height=28,
            corner_radius=6,
            fg_color="transparent",
            hover_color="#FEE2E2",
            text_color=MUTED,
            command=on_delete,
        )
        delete_btn.grid(row=0, column=4, sticky="e")
        Tooltip(delete_btn, "This will delete the mapping.")

        self.sheet = ctk.CTkEntry(
            header,
            placeholder_text="sheet",
            fg_color=WHITE,
            border_color=BORDER,
            border_width=BORDER_W,
            text_color=TEXT,
            height=28,
            width=72,
            font=font_b(12),
        )
        self.sheet.grid(row=1, column=0, columnspan=2, sticky="ew", padx=(0, 2), pady=(4, 0))
        if spec.get("sheet") not in (None, "", 0):
            self.sheet.insert(0, str(spec.get("sheet")))

        self.dest = ctk.CTkEntry(
            header,
            placeholder_text="Write to",
            fg_color=WHITE,
            border_color=BORDER,
            border_width=BORDER_W,
            text_color=TEXT,
            height=28,
            width=88,
            font=font_b(12),
        )
        self.dest.grid(row=1, column=2, columnspan=3, sticky="ew", padx=2, pady=(4, 0))
        if spec.get("dest"):
            self.dest.insert(0, str(spec.get("dest")))
        self._dest_visible = True

        self.source = ctk.CTkTextbox(
            self,
            fg_color=WHITE,
            border_color=BORDER,
            border_width=BORDER_W,
            text_color=TEXT,
            height=72,
            wrap="word",
            font=ctk.CTkFont(size=13),
            activate_scrollbars=True,
        )
        self.source.grid(row=1, column=0, sticky="nsew", padx=8, pady=(2, 8))
        kind = spec.get("type", "formula")
        if kind == "formula":
            self.source.insert("1.0", spec.get("expression", ""))
        elif kind != "query":
            self.source.insert("1.0", spec.get("cell", ""))

        self.query_box = ctk.CTkFrame(self, fg_color=ACCENT, corner_radius=8, border_width=BORDER_W, border_color=BORDER)
        self.query_box.grid(row=2, column=0, sticky="ew", padx=8, pady=(0, 8))
        self.query_box.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(self.query_box, text="Header row", text_color=MUTED, font=ctk.CTkFont(size=11)).grid(
            row=0, column=0, padx=(8, 4), pady=(8, 2), sticky="w"
        )
        self.header_row = ctk.CTkEntry(self.query_box, width=50, height=28, fg_color=WHITE, border_color=BORDER, text_color=NAVY)
        self.header_row.grid(row=0, column=1, sticky="w", pady=(8, 2))
        self.header_row.insert(0, str(spec.get("header_row") or 1))

        ctk.CTkLabel(
            self.query_box,
            text="Filter column named … then aggregate",
            text_color=NAVY,
            font=ctk.CTkFont(size=12, weight="bold"),
        ).grid(row=1, column=0, columnspan=3, sticky="w", padx=8, pady=(4, 2))

        self.filter_host = ctk.CTkFrame(self.query_box, fg_color="transparent")
        self.filter_host.grid(row=2, column=0, columnspan=3, sticky="ew", padx=6)
        self.filter_host.grid_columnconfigure(0, weight=1)
        self.filter_rows: list[FilterRow] = []

        ctk.CTkButton(
            self.query_box,
            text="+ Filter",
            width=80,
            height=26,
            fg_color=WHITE,
            hover_color=HOVER,
            border_width=1,
            border_color=BORDER,
            text_color=TEXT,
            command=self._add_filter,
        ).grid(row=3, column=0, sticky="w", padx=8, pady=4)

        then = ctk.CTkFrame(self.query_box, fg_color="transparent")
        then.grid(row=4, column=0, columnspan=3, sticky="ew", padx=8, pady=(2, 10))
        then.grid_columnconfigure(2, weight=1)
        ctk.CTkLabel(then, text="Then", text_color=MUTED).grid(row=0, column=0, padx=(0, 6))
        self.agg_fn = ShadcnSelect(
            then, values=["sum", "count", "count_nonempty", "average", "min", "max"], width=130, height=28
        )
        agg = spec.get("aggregate") or {}
        self.agg_fn.set(agg.get("fn") or "sum")
        self.agg_fn.grid(row=0, column=1, padx=4)
        self.agg_col = ctk.CTkEntry(
            then, placeholder_text="Billed Charges", height=28, fg_color=WHITE, border_color=BORDER, text_color=NAVY
        )
        self.agg_col.grid(row=0, column=2, sticky="ew", padx=4)
        if agg.get("column"):
            self.agg_col.insert(0, agg["column"])

        for rule in spec.get("filters") or []:
            self._add_filter(rule)
        if not self.filter_rows:
            self._add_filter({"column": "", "op": "eq", "value": ""})

        self._on_kind(self.kind.get())

    def set_dest_visible(self, visible: bool) -> None:
        self._dest_visible = visible
        if visible:
            self.sheet.grid_configure(columnspan=2)
            self.dest.grid()
        else:
            self.dest.grid_remove()
            self.sheet.grid_configure(columnspan=5)

    def _add_filter(self, spec: dict | None = None) -> None:
        holder: list[FilterRow] = []

        def remove() -> None:
            if holder and holder[0] in self.filter_rows:
                self.filter_rows.remove(holder[0])
                holder[0].destroy()

        row = FilterRow(self.filter_host, spec if isinstance(spec, dict) else None, remove, self._menu_kw)
        row.grid(sticky="ew", pady=2)
        holder.append(row)
        self.filter_rows.append(row)

    def _on_kind(self, _value: str) -> None:
        query = self.kind.get() == "query"
        if query:
            self.source.grid_remove()
            self.query_box.grid()
        else:
            self.query_box.grid_remove()
            self.source.grid()

    def to_spec(self) -> tuple[str, dict] | None:
        key = self.placeholder.get().strip()
        if not key:
            return None
        kind = self.kind.get()
        spec: dict = {"type": kind, "format": self.fmt.get()}
        sheet = self.sheet.get().strip()
        if sheet:
            spec["sheet"] = sheet
        dest = self.dest.get().strip()
        if dest and getattr(self, "_dest_visible", False):
            spec["dest"] = dest
        if kind == "query":
            try:
                spec["header_row"] = int(self.header_row.get().strip() or 1)
            except ValueError:
                spec["header_row"] = 1
            spec["filters"] = [rule for row in self.filter_rows if (rule := row.to_rule())]
            spec["aggregate"] = {"fn": self.agg_fn.get(), "column": self.agg_col.get().strip()}
        elif kind == "formula":
            spec["expression"] = self.source.get("1.0", "end").strip()
        else:
            spec["cell"] = self.source.get("1.0", "end").strip()
        return key, spec


class JobTabs(ctk.CTkFrame):
    def __init__(self, master, command=None) -> None:
        super().__init__(master, fg_color="transparent")
        self._command = command
        self._value = "Excel → Word"
        self._buttons: dict[str, ctk.CTkButton] = {}
        for label in JOB_LABELS:
            btn = ctk.CTkButton(
                self,
                text=JOB_TAB_TEXT[label],
                width=108,
                height=28,
                corner_radius=0,
                fg_color="transparent",
                hover_color="#123049",
                text_color=WHITE,
                font=font_b(13),
                command=lambda value=label: self._pick(value),
            )
            btn.pack(side="left", padx=8)
            self._buttons[label] = btn
        self._refresh()

    def get(self) -> str:
        return self._value

    def set(self, value: str) -> None:
        if value in self._buttons:
            self._value = value
            self._refresh()

    def _pick(self, value: str) -> None:
        self.set(value)
        if self._command:
            self._command(value)

    def _refresh(self) -> None:
        for label, btn in self._buttons.items():
            active = label == self._value
            btn.configure(font=font_h(13) if active else font_b(13), text_color=WHITE if active else RIBBON_MUTED)


class App(ctk.CTk):
    def __init__(self) -> None:
        super().__init__()
        ctk.set_appearance_mode("light")
        ctk.set_default_color_theme("blue")

        self.title("FriendlyFill")
        self.geometry("1860x820")
        self.minsize(1140, 700)
        self.configure(fg_color=BG)
        ico = ASSETS / "ff.ico"
        if ico.is_file():
            try:
                self.iconbitmap(str(ico))
            except Exception:
                pass

        self.excel_path: Path | None = None
        self.template_path: Path | None = None
        self.output_path: Path | None = None
        self.last_output: Path | None = None
        self.mapping_rows: list[MappingRow] = []
        self._preset_lock = False
        self._job_lock = True
        self.current_preset = "Current"
        self.preview_pages: list = []
        self.preview_index = 0
        self.preview_docx: Path | None = None
        self._preview_ctk_image = None

        self.grid_columnconfigure(0, weight=1, uniform="pane")
        self.grid_columnconfigure(1, weight=1, uniform="pane")
        self.grid_rowconfigure(1, weight=1)
        self._spin_job = None
        self._generating = False
        self._job_proc: subprocess.Popen | None = None
        self._job_result: Path | None = None
        self._job_status: Path | None = None
        self._job_started = 0.0
        self._job_output: Path | None = None

        self._build_menubar()
        self._build_header()
        self._build_left()
        self._build_right()

        self._load_mapping_rows()
        self._refresh_preset_menu()
        self._refresh_ready()
        self._job_lock = False
        self._apply_template_card()

    def _build_menubar(self) -> None:
        menubar = tk.Menu(self)
        file_menu = tk.Menu(menubar, tearoff=0)
        file_menu.add_command(label="Coming soon…", state="disabled")
        menubar.add_cascade(label="File", menu=file_menu)
        settings = tk.Menu(menubar, tearoff=0)
        self._decimals_var = tk.IntVar(value=load_decimals())
        settings.add_radiobutton(
            label="0 decimal places",
            variable=self._decimals_var,
            value=0,
            command=self._save_decimal_setting,
        )
        settings.add_radiobutton(
            label="1 decimal place",
            variable=self._decimals_var,
            value=1,
            command=self._save_decimal_setting,
        )
        settings.add_radiobutton(
            label="2 decimal places",
            variable=self._decimals_var,
            value=2,
            command=self._save_decimal_setting,
        )
        menubar.add_cascade(label="Settings", menu=settings)
        for name in ("View", "Help"):
            menu = tk.Menu(menubar, tearoff=0)
            menu.add_command(label="Coming soon…", state="disabled")
            menubar.add_cascade(label=name, menu=menu)
        self.configure(menu=menubar)

    def _save_decimal_setting(self) -> None:
        decimals = int(self._decimals_var.get())
        save_decimals(decimals)
        label = "decimal place" if decimals == 1 else "decimal places"
        self.status.configure(text=f"Numbers will round to {decimals} {label}.", text_color=MUTED)

    def _ribbon_photo(self, name: str, height: int):
        from PIL import Image, ImageTk

        raw = self._ribbon_source.get(name)
        if raw is None:
            raw = Image.open(ASSETS / name).convert("RGBA")
            self._ribbon_source[name] = raw
        width = max(1, round(raw.width * (height / raw.height)))
        resized = raw.resize((width, height), Image.Resampling.LANCZOS)
        photo = ImageTk.PhotoImage(resized)
        self._ribbon_refs.append(photo)
        return photo, width

    def _build_header(self) -> None:
        header = ctk.CTkFrame(self, fg_color=HEADER, corner_radius=0, height=64)
        self.header = header
        header.grid(row=0, column=0, columnspan=2, sticky="ew")
        header.grid_columnconfigure(3, weight=1)
        header.grid_propagate(False)
        self._ribbon_refs: list = []
        self._ribbon_source: dict = {}
        self._ribbon_h = 0
        ribbon_h = 64

        left_photo, _left_w = self._ribbon_photo("ribbon-left.png", ribbon_h)
        self._ribbon_left = tk.Label(header, image=left_photo, bg=HEADER, bd=0, padx=0, pady=0)
        self._ribbon_left._ribbon_name = "ribbon-left.png"
        self._ribbon_left.grid(row=0, column=0, sticky="w")

        brand = ctk.CTkFrame(header, fg_color="transparent")
        self._brand = brand
        brand.grid(row=0, column=1, sticky="w", padx=(6, 10))
        mark_path = ASSETS / "ff-mark.png"
        if mark_path.is_file():
            from PIL import Image

            raw = Image.open(mark_path).convert("RGBA")
            self._logo_image = ctk.CTkImage(light_image=raw, dark_image=raw, size=(28, 28))
            ctk.CTkLabel(brand, text="", image=self._logo_image).pack(side="left", padx=(0, 8))
        ctk.CTkLabel(brand, text="FriendlyFill", text_color=WHITE, font=font_h(16)).pack(side="left")
        ctk.CTkLabel(
            brand,
            text="  Save you time — all data stays on your machine",
            text_color=RIBBON_MUTED,
            font=font_b(11),
        ).pack(side="left", padx=(6, 0))

        self.job_menu = JobTabs(header, command=self._on_job_type)
        self.job_menu.grid(row=0, column=2, padx=(8, 4))
        self.job_menu.set("Excel → Word")

        plays_photo, _plays_w = self._ribbon_photo("ribbon-plays.png", ribbon_h)
        self._ribbon_plays = tk.Label(header, image=plays_photo, bg=HEADER, bd=0, padx=0, pady=0)
        self._ribbon_plays._ribbon_name = "ribbon-plays.png"
        self._ribbon_plays.grid(row=0, column=3, sticky="e", padx=(8, 8))

        steps = ctk.CTkFrame(header, fg_color="transparent")
        self._steps = steps
        steps.grid(row=0, column=4, sticky="e", padx=(4, 4))
        self.step_pills: list[tuple[ctk.CTkLabel, ctk.CTkLabel]] = []
        labels = ["Select files", "Generate", "Complete"]
        for i, label in enumerate(labels):
            wrap = ctk.CTkFrame(steps, fg_color="transparent")
            wrap.pack(side="left", padx=5)
            num = ctk.CTkLabel(
                wrap,
                text=str(i + 1),
                width=18,
                height=18,
                corner_radius=9,
                fg_color=WHITE if i == 0 else HEADER,
                text_color=HEADER if i == 0 else RIBBON_MUTED,
                font=font_h(10),
            )
            num.pack(side="left", padx=(0, 5))
            caption = ctk.CTkLabel(wrap, text=label, text_color=WHITE if i == 0 else RIBBON_MUTED, font=font_b(11))
            caption.pack(side="left")
            self.step_pills.append((num, caption))

        right_photo, _right_w = self._ribbon_photo("ribbon-right.png", ribbon_h)
        self._ribbon_right = tk.Label(header, image=right_photo, bg=HEADER, bd=0, padx=0, pady=0)
        self._ribbon_right._ribbon_name = "ribbon-right.png"
        self._ribbon_right.grid(row=0, column=5, sticky="e")
        header.bind("<Configure>", self._layout_ribbon)

    def _layout_ribbon(self, _event=None) -> None:
        width = self.header.winfo_width()
        if width < 400:
            return
        text = self._brand.winfo_reqwidth() + self.job_menu.winfo_reqwidth() + self._steps.winfo_reqwidth() + 28
        remain = max(24, width - text)
        labels = (self._ribbon_left, self._ribbon_plays, self._ribbon_right)
        aspects = []
        for label in labels:
            source = self._ribbon_source[label._ribbon_name]
            aspects.append(source.width / source.height)
        height = int(max(8, min(64, remain / sum(aspects))))
        if height == self._ribbon_h:
            return
        self._ribbon_h = height
        self._ribbon_refs.clear()
        for label in labels:
            photo, _photo_w = self._ribbon_photo(label._ribbon_name, height)
            label.configure(image=photo)
            label.image = photo

    def _set_step(self, index: int) -> None:
        for i, (num, caption) in enumerate(self.step_pills):
            active = i == index
            num.configure(
                fg_color=WHITE if active else HEADER,
                text_color=HEADER if active else RIBBON_MUTED,
            )
            caption.configure(text_color=WHITE if active else RIBBON_MUTED)

    def _calm_scroll(self, scroll: ctk.CTkScrollableFrame) -> None:
        """Stop the scrollbar from forcing a full redraw on every drag step."""
        canvas = scroll._parent_canvas
        bar = scroll._scrollbar
        state = {"w": None, "bbox": None}

        def fit(event):
            width = int(event.width)
            if state["w"] is not None and abs(width - state["w"]) <= 2:
                return
            state["w"] = width
            canvas.itemconfigure(scroll._create_window_id, width=width)

        def region(_event=None):
            bbox = canvas.bbox("all")
            if not bbox or bbox == state["bbox"]:
                return
            state["bbox"] = bbox
            view = canvas.yview()
            canvas.configure(scrollregion=bbox)
            if view != (0.0, 1.0):
                canvas.yview_moveto(view[0])

        canvas.bind("<Configure>", fit)
        scroll.bind("<Configure>", region)

        def draw(no_color_updates: bool = False) -> None:
            idle = bar._canvas.update_idletasks
            bar._canvas.update_idletasks = lambda: None
            try:
                type(bar)._draw(bar, no_color_updates)
            finally:
                bar._canvas.update_idletasks = idle

        bar._draw = draw

    def _build_left(self) -> None:
        left = ctk.CTkFrame(self, fg_color="transparent")
        left.grid(row=1, column=0, sticky="nsew", padx=(20, 10), pady=(8, 14))
        left.grid_columnconfigure(0, weight=1)
        left.grid_rowconfigure(2, weight=1)

        self.excel_box = FileCard(
            left,
            "X",
            "#217346",
            "Excel Data",
            "Source workbook",
            self._pick_excel,
            self._clear_excel,
        )
        self.excel_box.grid(row=0, column=0, sticky="ew", pady=(0, 6))

        self.word_box = FileCard(
            left,
            "W",
            "#2B579A",
            "Word Template",
            "Template to fill",
            self._pick_template,
            self._clear_word,
        )
        self.word_box.grid(row=1, column=0, sticky="ew", pady=(0, 6))

        mapping_box = ctk.CTkFrame(left, fg_color=WHITE, corner_radius=12, border_width=BORDER_W, border_color=BORDER)
        mapping_box.grid(row=2, column=0, sticky="nsew")
        mapping_box.grid_columnconfigure(0, weight=1)
        mapping_box.grid_rowconfigure(2, weight=1)

        head = ctk.CTkFrame(mapping_box, fg_color="transparent")
        head.grid(row=0, column=0, sticky="ew", padx=12, pady=(8, 2))
        head.grid_columnconfigure(1, weight=1)

        titles = ctk.CTkFrame(head, fg_color="transparent")
        titles.grid(row=0, column=0, sticky="w")
        ctk.CTkLabel(
            titles,
            text="Field Mapping",
            text_color=NAVY,
            font=font_h(15),
            anchor="w",
        ).pack(anchor="w")
        self.mapping_hint = ctk.CTkLabel(
            titles,
            text="Map placeholders to cells, formulas, or filter -> sum queries then click generate to replace all at once.",
            text_color=MUTED,
            font=font_b(12),
            anchor="w",
            wraplength=520,
            justify="left",
        )
        self.mapping_hint.pack(anchor="w")

        preset_wrap = ctk.CTkFrame(head, fg_color="transparent")
        preset_wrap.grid(row=0, column=1, sticky="e")
        ctk.CTkLabel(preset_wrap, text="Preset", text_color=MUTED, font=ctk.CTkFont(size=11)).grid(
            row=0, column=0, columnspan=3, sticky="w"
        )
        self.preset_menu = ShadcnSelect(
            preset_wrap,
            values=["Current"],
            width=140,
            height=28,
            command=self._on_preset_chosen,
        )
        self.preset_menu.grid(row=1, column=0, padx=(0, 4))
        ctk.CTkButton(
            preset_wrap,
            text="Save",
            width=52,
            height=28,
            corner_radius=8,
            fg_color=WHITE,
            hover_color=HOVER,
            border_width=BORDER_W,
            border_color=BORDER,
            text_color=TEXT,
            font=font_b(12),
            command=self._save_preset,
        ).grid(row=1, column=1, padx=2)
        ctk.CTkButton(
            preset_wrap,
            text="Import",
            width=62,
            height=28,
            corner_radius=8,
            fg_color=WHITE,
            hover_color=HOVER,
            border_width=BORDER_W,
            border_color=BORDER,
            text_color=TEXT,
            font=font_b(12),
            command=self._import_preset,
        ).grid(row=1, column=2, padx=(2, 0))

        self.mapping_list = ctk.CTkScrollableFrame(
            mapping_box,
            fg_color="transparent",
            scrollbar_button_color=BORDER,
            scrollbar_button_hover_color=MUTED,
        )
        self.mapping_list.grid(row=2, column=0, sticky="nsew", padx=8, pady=(2, 2))
        self.mapping_list.grid_columnconfigure(0, weight=1)
        self.mapping_list.grid_columnconfigure(1, weight=1)
        self._calm_scroll(self.mapping_list)

        foot = ctk.CTkFrame(mapping_box, fg_color="transparent")
        foot.grid(row=3, column=0, sticky="ew", padx=12, pady=(4, 10))
        foot.grid_columnconfigure(0, weight=1)
        ctk.CTkButton(
            foot,
            text="+  Add Mapping",
            height=34,
            corner_radius=8,
            hover_color=HOVER,
            text_color=TEXT,
            border_width=BORDER_W,
            border_color=BORDER,
            fg_color=WHITE,
            font=font_h(13),
            anchor="w",
            command=self._add_blank_mapping,
        ).grid(row=0, column=0, sticky="w")

        actions = ctk.CTkFrame(foot, fg_color="transparent")
        actions.grid(row=0, column=1, sticky="e")
        ctk.CTkLabel(
            actions,
            text="→",
            width=32,
            height=32,
            corner_radius=16,
            fg_color=HOVER,
            text_color=PRIMARY,
            font=font_h(16),
        ).pack(side="left", padx=(0, 8))
        gen_wrap = ctk.CTkFrame(actions, fg_color="transparent")
        gen_wrap.pack(side="left")
        self.generate_btn = ctk.CTkButton(
            gen_wrap,
            text="Generate",
            width=118,
            height=34,
            corner_radius=8,
            fg_color=PRIMARY,
            hover_color=PRIMARY_HOVER,
            text_color=WHITE,
            font=font_h(14),
            command=self._generate,
        )
        self.generate_btn.pack()
        Tooltip(self.generate_btn, "Click here to generate the file.")
        self.gen_spinner = ctk.CTkProgressBar(
            gen_wrap,
            width=118,
            height=4,
            corner_radius=2,
            mode="indeterminate",
            progress_color=PRIMARY,
            fg_color=BORDER,
        )
        self.gen_spinner.pack(pady=(4, 0))
        self.gen_spinner.pack_forget()

    def _build_right(self) -> None:
        right = ctk.CTkFrame(self, fg_color=WHITE, corner_radius=12, border_width=BORDER_W, border_color=BORDER)
        right.grid(row=1, column=1, sticky="nsew", padx=(10, 20), pady=(8, 14))
        right.grid_columnconfigure(0, weight=1)
        right.grid_rowconfigure(2, weight=1)

        top = ctk.CTkFrame(right, fg_color="transparent")
        top.grid(row=0, column=0, sticky="ew", padx=16, pady=(14, 4))
        top.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(
            top,
            text="Output Preview",
            text_color=NAVY,
            font=font_h(17),
            anchor="w",
        ).grid(row=0, column=0, sticky="w")
        self.ready_badge = ctk.CTkLabel(
            top,
            text="Waiting for files",
            text_color=MUTED,
            font=font_h(12),
            anchor="e",
        )
        self.ready_badge.grid(row=0, column=1, sticky="e")
        ctk.CTkLabel(
            right,
            text="Click Preview update to see the filled document. Generate saves the file.",
            text_color=MUTED,
            font=ctk.CTkFont(size=12),
            anchor="w",
        ).grid(row=1, column=0, sticky="ew", padx=16)

        paper = ctk.CTkFrame(right, fg_color=WHITE, corner_radius=12, border_width=BORDER_W, border_color=LINE)
        paper.grid(row=2, column=0, sticky="nsew", padx=16, pady=10)
        paper.grid_columnconfigure(0, weight=1)
        paper.grid_rowconfigure(1, weight=1)
        self._paper = paper

        tools = ctk.CTkFrame(paper, fg_color="transparent")
        tools.grid(row=0, column=0, sticky="ew", padx=8, pady=6)

        self.prev_page_btn = ctk.CTkButton(
            tools, text="<", width=28, height=26, fg_color=WHITE, hover_color=HOVER,
            border_width=BORDER_W, border_color=BORDER, text_color=NAVY, command=self._preview_prev,
        )
        self.prev_page_btn.pack(side="left", padx=(4, 2))
        self.page_label = ctk.CTkLabel(tools, text="– / –", text_color=MUTED, font=ctk.CTkFont(size=12))
        self.page_label.pack(side="left", padx=4)
        self.next_page_btn = ctk.CTkButton(
            tools, text=">", width=28, height=26, fg_color=WHITE, hover_color=HOVER,
            border_width=BORDER_W, border_color=BORDER, text_color=NAVY, command=self._preview_next,
        )
        self.next_page_btn.pack(side="left", padx=2)

        preview_btn = ctk.CTkButton(
            tools,
            text="Update Preview",
            width=130,
            height=28,
            corner_radius=8,
            fg_color=WHITE,
            hover_color=HOVER,
            border_width=BORDER_W,
            border_color=BORDER,
            text_color=TEXT,
            font=font_b(12),
            command=self._preview_update,
        )
        preview_btn.pack(side="left", padx=10)
        Tooltip(preview_btn, "Click this to view the updated preview of what your output will look like.")

        ctk.CTkButton(
            tools,
            text="Open",
            width=64,
            height=26,
            fg_color=WHITE,
            hover_color=HOVER,
            border_width=BORDER_W,
            border_color=BORDER,
            text_color=NAVY,
            command=self._open_document,
        ).pack(side="right", padx=4)
        ctk.CTkButton(
            tools,
            text="Folder",
            width=64,
            height=26,
            fg_color=WHITE,
            hover_color=HOVER,
            border_width=BORDER_W,
            border_color=BORDER,
            text_color=NAVY,
            command=self._open_folder,
        ).pack(side="right", padx=4)

        self.preview_scroll = ctk.CTkScrollableFrame(paper, fg_color=WHITE)
        self.preview_scroll.grid(row=1, column=0, sticky="nsew", padx=8, pady=(0, 8))
        self.preview_scroll.grid_columnconfigure(0, weight=1)
        self._calm_scroll(self.preview_scroll)

        self.preview_image_label = ctk.CTkLabel(
            self.preview_scroll,
            text="Choose Excel and Word, then click Preview update.",
            text_color=MUTED,
            font=ctk.CTkFont(size=13),
            justify="left",
            wraplength=360,
        )
        self.preview_image_label.grid(row=0, column=0, sticky="nsew", padx=8, pady=8)

        self.status = ctk.CTkLabel(
            right,
            text="All processing stays on this PC.",
            text_color=MUTED,
            font=ctk.CTkFont(size=12),
            wraplength=420,
            justify="left",
            anchor="w",
        )
        self.status.grid(row=3, column=0, sticky="ew", padx=16, pady=(0, 12))
        self._preview_panel = right
        right.bind("<Configure>", self._sync_status_wrap)

    def _sync_status_wrap(self, _event=None) -> None:
        width = self._preview_panel.winfo_width()
        if width <= 1:
            return
        self.status.configure(wraplength=max(int(width * 0.85), 200))

    def _set_preview_message(self, text: str) -> None:
        self.preview_pages = []
        self.preview_index = 0
        self.page_label.configure(text="– / –")
        try:
            self.preview_image_label.configure(image="", text=text, text_color=MUTED)
        except Exception:
            self.preview_image_label.configure(text=text, text_color=MUTED)
        self._preview_ctk_image = None

    def _show_preview_page(self) -> None:
        if not self.preview_pages:
            return
        from PIL import Image

        source = self.preview_pages[self.preview_index]
        panel_w = max(self._paper.winfo_width() - 56, 320)
        ratio = panel_w / source.width
        size = (panel_w, max(int(source.height * ratio), 1))
        fitted = source.resize(size, Image.Resampling.LANCZOS)
        photo = ctk.CTkImage(light_image=fitted, dark_image=fitted, size=size)
        self._preview_ctk_image = photo
        self.preview_image_label.configure(image=photo, text="")
        self.page_label.configure(text=f"{self.preview_index + 1} / {len(self.preview_pages)}")

    def _preview_prev(self) -> None:
        if self.preview_index > 0:
            self.preview_index -= 1
            self._show_preview_page()

    def _preview_next(self) -> None:
        if self.preview_index + 1 < len(self.preview_pages):
            self.preview_index += 1
            self._show_preview_page()

    def _load_preview_pages(self, path: Path) -> None:
        self.preview_pages = render_output_pages(path)
        self.preview_index = 0
        self.update_idletasks()
        self._show_preview_page()

    def _job_code(self) -> str:
        return JOB_CODES.get(self.job_menu.get(), "word")

    def _on_job_type(self, _label: str) -> None:
        if self._job_lock:
            return
        self._apply_template_card()
        job = self._job_code()
        if self.template_path:
            ok = {
                "word": {".docx"},
                "excel": {".xlsx", ".xlsm"},
                "pdf": {".pdf", ".docx", ".xlsx", ".xlsm"},
                "slides": {".pptx"},
            }[job]
            if self.template_path.suffix.lower() not in ok:
                self._clear_word()
        self._persist_mappings(quiet=True)
        self.status.configure(text=f"Job type: {self.job_menu.get()}", text_color=MUTED)

    def _apply_template_card(self) -> None:
        job = self._job_code()
        if job == "excel":
            self.word_box.set_labels("X", "#217346", "Excel Template", "Workbook to fill")
            if self.mapping_hint:
                self.mapping_hint.configure(text="Use Write to (Summary!B12) or $tags in template cells. Query = filter then sum.")
        elif job == "pdf":
            self.word_box.set_labels("P", "#B91C1C", "PDF Template", "Fillable PDF or Word/Excel")
            if self.mapping_hint:
                self.mapping_hint.configure(
                    text="Map placeholders to cells, formulas, or filter -> sum queries then click generate to replace all at once."
                )
        elif job == "slides":
            self.word_box.set_labels("S", "#C43E1C", "PowerPoint Template", "Slides to fill")
            if self.mapping_hint:
                self.mapping_hint.configure(
                    text="Map placeholders to cells, formulas, or filter -> sum queries then click generate to replace all at once."
                )
        else:
            self.word_box.set_labels("W", "#2B579A", "Word Template", "Template to fill")
            if self.mapping_hint:
                self.mapping_hint.configure(
                    text="Map placeholders to cells, formulas, or filter -> sum queries then click generate to replace all at once."
                )
        for row in self.mapping_rows:
            row.set_dest_visible(job == "excel")

    def _preview_update(self) -> None:
        if not self.excel_path or not self.excel_path.is_file():
            self.status.configure(text="Choose an Excel file first.", text_color=ERR)
            return
        if not self.template_path or not self.template_path.is_file():
            self.status.configure(text="Choose a template first.", text_color=ERR)
            return
        mappings = self._persist_mappings(quiet=True)
        if not mappings["placeholders"]:
            self.status.configure(text="Add at least one mapping.", text_color=ERR)
            return

        self.status.configure(text="Updating preview…", text_color=MUTED)
        self.update_idletasks()
        try:
            dest, replacements, hits = fill_preview_document(
                self.excel_path, self.template_path, MAPPINGS_PATH
            )
            self.preview_docx = dest
            self._load_preview_pages(dest)
        except FillError as exc:
            self.status.configure(text=str(exc), text_color=ERR)
            messagebox.showerror("Preview failed", str(exc))
            return
        except Exception as exc:
            self.status.configure(text=str(exc), text_color=ERR)
            messagebox.showerror("Preview failed", str(exc))
            return

        found = "placeholder" if hits == 1 else "placeholders"
        values = "   ".join(f"{k} → {v}" for k, v in replacements.items())
        self.status.configure(
            text=f"Preview updated. Filled {hits} {found}. Nothing was saved yet.\n{values}",
            text_color=OK,
        )

    def _excel_detail(self, path: Path) -> str:
        try:
            wb = load_workbook(path, read_only=True, data_only=True, keep_links=False)
            try:
                ws = wb.worksheets[0]
                rows = ws.max_row or 0
                cols = ws.max_column or 0
                return f"File loaded ({rows:,} rows, {cols} columns)"
            finally:
                wb.close()
        except Exception:
            return "File loaded"

    def _clear_mapping_rows(self) -> None:
        for row in self.mapping_rows:
            row.destroy()
        self.mapping_rows.clear()

    def _next_index(self) -> int:
        return len(self.mapping_rows) + 1

    def _add_mapping_row(self, key: str, spec: dict) -> None:
        index = self._next_index()

        def remove(row_ref: list[MappingRow]) -> None:
            if row_ref and row_ref[0] in self.mapping_rows:
                self.mapping_rows.remove(row_ref[0])
                row_ref[0].destroy()
                self._renumber_mappings()
                self._persist_mappings(quiet=True)

        holder: list[MappingRow] = []
        row = MappingRow(self.mapping_list, index, key, spec, on_delete=lambda: remove(holder))
        holder.append(row)
        self.mapping_rows.append(row)
        row.set_dest_visible(self._job_code() == "excel")
        self._relayout_mappings()

    def _relayout_mappings(self) -> None:
        for i, row in enumerate(self.mapping_rows):
            row.grid(row=i // 2, column=i % 2, sticky="nsew", padx=4, pady=4)
            row.index_label.configure(text=f"{i + 1}")

    def _renumber_mappings(self) -> None:
        self._relayout_mappings()

    def _add_blank_mapping(self) -> None:
        n = self._next_index()
        self._add_mapping_row(f"$MAP{n}", {"type": "formula", "expression": "", "format": "currency"})
        self._persist_mappings(quiet=True)

    def _apply_mapping_data(self, mappings: dict) -> None:
        code = (mappings.get("job_type") or "word").lower()
        self._job_lock = True
        self.job_menu.set(CODE_TO_JOB.get(code, "Excel → Word"))
        self._job_lock = False
        self._apply_template_card()
        self._clear_mapping_rows()
        placeholders = mappings.get("placeholders") or {}
        if not placeholders:
            self._add_blank_mapping()
            return
        for key, spec in placeholders.items():
            self._add_mapping_row(key, spec if isinstance(spec, dict) else {})

    def _load_mapping_rows(self) -> None:
        try:
            mappings = load_mappings(MAPPINGS_PATH)
        except Exception as exc:
            self.status.configure(text=f"Could not read mappings.json: {exc}", text_color=ERR)
            self._add_blank_mapping()
            return
        self._apply_mapping_data(mappings)

    def _collect_mappings(self) -> dict:
        placeholders: dict = {}
        for row in self.mapping_rows:
            parsed = row.to_spec()
            if parsed is None:
                continue
            key, spec = parsed
            placeholders[key] = spec
        return {"job_type": self._job_code(), "sheet": 0, "placeholders": placeholders}

    def _persist_mappings(self, quiet: bool = False) -> dict:
        mappings = self._collect_mappings()
        save_mappings(MAPPINGS_PATH, mappings)
        if not quiet:
            self.status.configure(text="Mappings saved.", text_color=MUTED)
        return mappings

    def _preset_files(self) -> dict[str, Path]:
        PRESETS_DIR.mkdir(exist_ok=True)
        found: dict[str, Path] = {}
        for path in sorted(PRESETS_DIR.glob("*.json")):
            found[path.stem] = path
        return found

    def _refresh_preset_menu(self, selected: str | None = None) -> None:
        names = ["Current", *self._preset_files().keys()]
        self._preset_lock = True
        self.preset_menu.configure(values=names or ["Current"])
        self.preset_menu.set(selected or self.current_preset if (selected or self.current_preset) in names else "Current")
        self._preset_lock = False

    def _on_preset_chosen(self, name: str) -> None:
        if self._preset_lock or name == self.current_preset:
            return
        if name == "Current":
            self.current_preset = "Current"
            self._load_mapping_rows()
            self.status.configure(text="Loaded current mappings.", text_color=MUTED)
            return
        path = self._preset_files().get(name)
        if path is None:
            return
        try:
            mappings = load_mappings(path)
            self._apply_mapping_data(mappings)
            save_mappings(MAPPINGS_PATH, mappings)
            self.current_preset = name
            self.status.configure(text=f"Loaded preset “{name}”.", text_color=OK)
        except Exception as exc:
            messagebox.showerror("Could not load preset", str(exc))

    def _save_preset(self) -> None:
        name = simpledialog.askstring("Save mapping preset", "Preset name:", parent=self)
        if not name:
            return
        name = _safe_preset_name(name)
        if not name:
            messagebox.showerror("Name required", "Enter a preset name using letters, numbers, or spaces.")
            return
        PRESETS_DIR.mkdir(exist_ok=True)
        mappings = self._persist_mappings(quiet=True)
        save_mappings(PRESETS_DIR / f"{name}.json", mappings)
        self.current_preset = name
        self._refresh_preset_menu(name)
        self.status.configure(text=f"Saved preset “{name}”.", text_color=OK)

    def _import_preset(self) -> None:
        path = filedialog.askopenfilename(
            title="Import mapping preset",
            filetypes=[("JSON", "*.json"), ("All files", "*.*")],
        )
        if not path:
            return
        try:
            mappings = load_mappings(Path(path))
        except Exception as exc:
            messagebox.showerror("Could not import preset", str(exc))
            return
        name = _safe_preset_name(Path(path).stem) or "imported"
        PRESETS_DIR.mkdir(exist_ok=True)
        dest = PRESETS_DIR / f"{name}.json"
        save_mappings(dest, mappings)
        self._apply_mapping_data(mappings)
        save_mappings(MAPPINGS_PATH, mappings)
        self.current_preset = name
        self._refresh_preset_menu(name)
        self.status.configure(text=f"Imported preset “{name}”.", text_color=OK)

    def _refresh_ready(self) -> None:
        ready = bool(self.excel_path and self.template_path)
        if ready:
            self.ready_badge.configure(text="●  Ready to generate", text_color=OK, font=font_h(12))
            self._set_step(1)
        else:
            self.ready_badge.configure(text="Waiting for files", text_color=MUTED, font=font_h(12))
            self._set_step(0)

    def _pick_excel(self) -> None:
        path = filedialog.askopenfilename(
            title="Choose Excel file",
            filetypes=[("Excel", "*.xlsx *.xlsm"), ("All files", "*.*")],
        )
        if not path:
            return
        self.excel_path = Path(path)
        detail = self._excel_detail(self.excel_path)
        self.excel_box.set_file(self.excel_path, "Loaded")
        self.status.configure(text=f"Excel selected. {detail}", text_color=MUTED)
        self._refresh_ready()

    def _clear_excel(self) -> None:
        self.excel_path = None
        self.excel_box.set_file(None)
        self._refresh_ready()

    def _pick_template(self) -> None:
        job = self._job_code()
        types = {
            "word": [("Word", "*.docx"), ("All files", "*.*")],
            "excel": [("Excel template", "*.xlsx *.xlsm"), ("All files", "*.*")],
            "pdf": [("PDF / Word / Excel", "*.pdf *.docx *.xlsx *.xlsm"), ("All files", "*.*")],
            "slides": [("PowerPoint", "*.pptx"), ("All files", "*.*")],
        }[job]
        path = filedialog.askopenfilename(title="Choose template", filetypes=types)
        if not path:
            return
        self.template_path = Path(path)
        self.word_box.set_file(self.template_path, "File loaded")
        self.output_path = stamped_output_path(self.template_path, JOB_SUFFIX[job])
        self._set_preview_message("Click Preview update to fill mappings and show the real pages.")
        self.status.configure(text="Template selected. Click Preview update to check mappings.", text_color=MUTED)
        self._refresh_ready()

    def _clear_word(self) -> None:
        self.template_path = None
        self.word_box.set_file(None)
        self._set_preview_message("Choose Excel and a template, then click Preview update.")
        self._refresh_ready()

    def _set_generating(self, busy: bool) -> None:
        self._generating = busy
        if busy:
            self.generate_btn.configure(state="disabled", text="Generating…")
            self.gen_spinner.pack(pady=(4, 0))
            try:
                self.gen_spinner.start()
            except Exception:
                pass
            self.status.configure(text="Generating… the app is still working.", text_color=MUTED)
        else:
            try:
                self.gen_spinner.stop()
            except Exception:
                pass
            self.gen_spinner.pack_forget()
            self.generate_btn.configure(state="normal", text="Generate")

    def _generate(self) -> None:
        if self._generating:
            return
        if not self.excel_path or not self.excel_path.is_file():
            self.status.configure(text="Choose an Excel file first.", text_color=ERR)
            return
        if not self.template_path or not self.template_path.is_file():
            self.status.configure(text="Choose a template first.", text_color=ERR)
            return

        mappings = self._persist_mappings(quiet=True)
        if not mappings["placeholders"]:
            self.status.configure(text="Add at least one mapping.", text_color=ERR)
            return

        output = stamped_output_path(self.template_path, JOB_SUFFIX[self._job_code()])
        self.output_path = output

        if output.resolve() == self.template_path.resolve():
            self.status.configure(text="Output cannot overwrite the template.", text_color=ERR)
            return

        work_dir = Path(tempfile.mkdtemp(prefix="speedyf-job-"))
        result_path = work_dir / "result.json"
        status_path = work_dir / "status.txt"
        status_path.write_text("Starting…", encoding="utf-8")
        flags = subprocess.CREATE_NO_WINDOW if sys.platform == "win32" else 0
        try:
            proc = subprocess.Popen(
                [
                    sys.executable,
                    str(ROOT / "job_worker.py"),
                    str(self.excel_path),
                    str(self.template_path),
                    str(output),
                    str(MAPPINGS_PATH),
                    str(result_path),
                    str(status_path),
                ],
                cwd=str(ROOT),
                stdout=subprocess.DEVNULL,
                stderr=subprocess.PIPE,
                creationflags=flags,
            )
        except Exception as exc:
            self._on_generate_fail(exc, "Unexpected error")
            return

        self._job_proc = proc
        self._job_result = result_path
        self._job_status = status_path
        self._job_output = output
        self._job_started = time.time()
        self._set_generating(True)
        self.after(200, self._poll_generate)

    def _poll_generate(self) -> None:
        proc = self._job_proc
        if proc is None:
            return
        code = proc.poll()
        if code is None:
            elapsed = max(1, int(time.time() - self._job_started))
            stage = "Working"
            status_path = getattr(self, "_job_status", None)
            if status_path and Path(status_path).is_file():
                try:
                    stage = Path(status_path).read_text(encoding="utf-8").strip() or stage
                except Exception:
                    pass
            self.status.configure(
                text=f"{stage}… {elapsed}s. The file is written before any preview.",
                text_color=MUTED,
            )
            self.after(250, self._poll_generate)
            return

        self._job_proc = None
        result_path = self._job_result
        output = self._job_output
        payload: dict = {}
        if result_path and result_path.is_file():
            try:
                payload = json.loads(result_path.read_text(encoding="utf-8"))
            except Exception:
                payload = {}
        if not payload.get("ok"):
            extra = ""
            try:
                if proc.stderr:
                    extra = proc.stderr.read().decode("utf-8", errors="replace")[-400:]
            except Exception:
                extra = ""
            message = payload.get("error") or f"Generate stopped unexpectedly (code {code})."
            if extra:
                message = f"{message}\n{extra}"
            title = payload.get("title") or "Could not fill document"
            self._on_generate_fail(RuntimeError(message), title)
            return
        if output is None:
            self._on_generate_fail(RuntimeError("Generate finished but the output path was lost."), "Unexpected error")
            return
        self._on_generate_ok(
            output,
            payload.get("replacements") or {},
            int(payload.get("hits") or 0),
        )

    def _on_generate_fail(self, exc: Exception, title: str) -> None:
        self._set_generating(False)
        self.status.configure(text=str(exc), text_color=ERR)
        messagebox.showerror(title, str(exc))

    def _on_generate_ok(self, output: Path, replacements: dict, hits: int) -> None:
        self.last_output = output
        self.preview_docx = output
        self._set_generating(False)
        self._set_step(2)
        self.ready_badge.configure(text="●  Complete", text_color=OK, font=font_h(12))
        saved = output.is_file()
        if saved:
            self._set_preview_message(
                f"Saved {output.name} in Friendlyfill Creations. Click Update Preview to see pages (Office may take a while)."
            )
        else:
            self._set_preview_message("Generate finished but the output file was not found.")
        found = "placeholder" if hits == 1 else "placeholders"
        preview = "   ".join(f"{k} → {v}" for k, v in replacements.items())
        where = str(output)
        self.status.configure(
            text=f"Saved {output.name} ({hits} {found}).\n{where}\n{preview}",
            text_color=OK if saved else ERR,
        )

    def _open_document(self) -> None:
        target = self.last_output or self.preview_docx or self.output_path
        if target and Path(target).is_file():
            os.startfile(target)  # noqa: S606
        else:
            self.status.configure(text="Preview update or Generate first.", text_color=ERR)

    def _open_folder(self) -> None:
        target = self.last_output or self.output_path
        folder = Path(target).parent if target else creations_dir()
        os.startfile(folder)  # noqa: S606


def main() -> None:
    if sys.platform == "win32":
        try:
            from ctypes import windll

            windll.shcore.SetProcessDpiAwareness(1)
        except Exception:
            pass
    App().mainloop()


if __name__ == "__main__":
    main()
