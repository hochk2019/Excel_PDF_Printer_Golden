import tkinter as tk


def _color(colors, *keys, default="#000000"):
    for k in keys:
        if k in colors and colors[k]:
            return colors[k]
    return default


class Tooltip:
    def __init__(self, widget, text, colors, delay=420, wrap=280):
        self.widget = widget
        self.text = text
        self.colors = colors
        self.delay = delay
        self.wrap = wrap
        self._after_id = None
        self._tip = None

        widget.bind("<Enter>", self._schedule, add="+")
        widget.bind("<Leave>", self._hide, add="+")
        widget.bind("<ButtonPress-1>", self._hide, add="+")

    def _schedule(self, _event=None):
        self._cancel()
        self._after_id = self.widget.after(self.delay, self._show)

    def _cancel(self):
        if self._after_id:
            try:
                self.widget.after_cancel(self._after_id)
            except Exception:
                pass
            self._after_id = None

    def _show(self):
        if self._tip or not self.text:
            return
        try:
            x = self.widget.winfo_pointerx() + 12
            y = self.widget.winfo_pointery() + 16
        except Exception:
            return
        self._tip = tk.Toplevel(self.widget)
        self._tip.wm_overrideredirect(True)
        try:
            self._tip.attributes("-topmost", True)
        except Exception:
            pass
        self._tip.geometry(f"+{x}+{y}")
        label = tk.Label(
            self._tip,
            text=self.text,
            bg=_color(self.colors, "ink", "text", default="#0F172A"),
            fg="white",
            padx=9,
            pady=5,
            justify="left",
            wraplength=self.wrap,
            font=("Segoe UI", 9),
        )
        label.pack()

    def _hide(self, _event=None):
        self._cancel()
        if self._tip:
            try:
                self._tip.destroy()
            except Exception:
                pass
            self._tip = None


def bind_tooltip(widget, text, colors, delay=420):
    widget._tooltip = Tooltip(widget, text, colors, delay=delay)
    return widget._tooltip


def apply_focus_ring(widget, colors, base=1, focus=2, base_color=None, focus_color=None):
    try:
        current_base = widget.cget("highlightthickness")
        base_thickness = int(current_base) if str(current_base).isdigit() and int(current_base) > 0 else base
    except Exception:
        base_thickness = base

    if base_color is None:
        try:
            existing = widget.cget("highlightbackground")
            base_color = existing or _color(colors, "hairline", "border", default="#E2E8F0")
        except Exception:
            base_color = _color(colors, "hairline", "border", default="#E2E8F0")
    if focus_color is None:
        focus_color = _color(colors, "accent", "primary", default="#2563EB")

    try:
        widget.configure(
            highlightthickness=base_thickness,
            highlightbackground=base_color,
            highlightcolor=focus_color,
        )
    except Exception:
        return

    def on_focus_in(_event=None):
        try:
            widget.configure(highlightthickness=focus, highlightcolor=focus_color)
        except Exception:
            pass

    def on_focus_out(_event=None):
        try:
            widget.configure(highlightthickness=base_thickness, highlightbackground=base_color)
        except Exception:
            pass

    widget.bind("<FocusIn>", on_focus_in, add="+")
    widget.bind("<FocusOut>", on_focus_out, add="+")


def set_button_state(button, enabled: bool):
    """Enable or disable a button with consistent muted styling when disabled."""
    if button is None:
        return
    pal = getattr(button, "_btn_palette", None)
    try:
        if enabled:
            cfg = {"state": "normal", "cursor": "hand2"}
            if pal:
                cfg.update(
                    bg=pal["bg"],
                    fg=pal["fg"],
                    highlightbackground=pal["border"],
                )
            button.configure(**cfg)
        else:
            button.configure(
                state="disabled",
                bg="#F1F5F9",
                fg="#94A3B8",
                disabledforeground="#94A3B8",
                highlightbackground="#E2E8F0",
                cursor="arrow",
            )
    except Exception:
        pass


def apply_button_effects(button, colors, style="secondary"):
    accent = _color(colors, "accent", "primary", default="#2563EB")
    accent_hover = _color(colors, "accent_hover", "primary_dark", default="#1D4ED8")
    accent_pressed = _color(colors, "accent_pressed", default="#1E40AF")
    surface_alt = _color(colors, "surface_alt", default="#F8FAFC")
    hairline = _color(colors, "hairline", "border", default="#E2E8F0")
    ink = _color(colors, "ink", "text", default="#0F172A")
    danger = _color(colors, "danger", default="#DC2626")
    danger_soft = _color(colors, "danger_soft", default="#FEE2E2")

    palette = {
        "primary": {
            "bg": accent,
            "fg": "white",
            "hover": accent_hover,
            "pressed": accent_pressed,
            "border": accent_hover,
        },
        "secondary": {
            "bg": "#F1F5F9",
            "fg": ink,
            "hover": "#E2E8F0",
            "pressed": "#CBD5E1",
            "border": "#CBD5E1",
        },
        "ghost": {
            "bg": surface_alt,
            "fg": _color(colors, "ink_secondary", "muted", default="#334155"),
            "hover": "#E2E8F0",
            "pressed": "#CBD5E1",
            "border": hairline,
        },
        "danger": {
            "bg": danger,
            "fg": "white",
            "hover": "#B91C1C",
            "pressed": "#991B1B",
            "border": "#B91C1C",
        },
        "danger_ghost": {
            "bg": "#FEF2F2",
            "fg": danger,
            "hover": danger_soft,
            "pressed": "#FECACA",
            "border": "#FECACA",
        },
    }
    use = palette.get(style, palette["secondary"])
    button._btn_palette = use
    button._btn_colors = colors

    normal_bg = use["bg"]
    normal_fg = use["fg"]
    hover_bg = use["hover"]
    pressed_bg = use["pressed"]
    border_col = use["border"]

    try:
        button.configure(
            bg=normal_bg,
            fg=normal_fg,
            relief="flat",
            bd=0,
            cursor="hand2",
            activebackground=pressed_bg,
            activeforeground=normal_fg,
            disabledforeground="#94A3B8",
            highlightthickness=1,
            highlightbackground=border_col,
        )
    except Exception:
        pass

    def is_disabled():
        try:
            return str(button.cget("state")) == "disabled"
        except Exception:
            return False

    def on_enter(_event=None):
        if not is_disabled():
            button.configure(bg=hover_bg, fg=normal_fg)

    def on_leave(_event=None):
        if not is_disabled():
            button.configure(bg=normal_bg, fg=normal_fg)

    def on_press(_event=None):
        if not is_disabled():
            button.configure(bg=pressed_bg, fg=normal_fg)

    def on_release(_event=None):
        if is_disabled():
            return
        try:
            inside = button == button.winfo_containing(button.winfo_pointerx(), button.winfo_pointery())
        except Exception:
            inside = False
        button.configure(bg=hover_bg if inside else normal_bg, fg=normal_fg)

    button.bind("<Enter>", on_enter, add="+")
    button.bind("<Leave>", on_leave, add="+")
    button.bind("<ButtonPress-1>", on_press, add="+")
    button.bind("<ButtonRelease-1>", on_release, add="+")
    apply_focus_ring(button, colors, base=1, focus=2, base_color=border_col)
    if is_disabled():
        set_button_state(button, False)


class SegmentedControl(tk.Frame):
    """Lightweight flat segmented toggle synced to a Tkinter variable."""

    def __init__(self, parent, variable, options, colors, command=None, padx=10, pady=4, font=None):
        track_bg = _color(colors, "bg", "surface_alt", default="#F1F5F9")
        hairline = _color(colors, "hairline", "border", default="#E2E8F0")
        super().__init__(
            parent,
            bg=track_bg,
            highlightthickness=1,
            highlightbackground=hairline,
            bd=0,
            padx=2,
            pady=2,
        )
        self.variable = variable
        self.options = list(options)
        self.colors = colors
        self.command = command
        self._track_bg = track_bg
        self._active_bg = _color(colors, "surface", "panel", default="#FFFFFF")
        self._hover_bg = _color(colors, "surface_hover", default="#EFF6FF")
        self._accent = _color(colors, "accent", "primary", default="#2563EB")
        self._muted = _color(colors, "muted", default="#64748B")
        self._ink = _color(colors, "ink", "text", default="#0F172A")
        self._font_normal = font or ("Segoe UI", 9)
        self._font_active = (self._font_normal[0], self._font_normal[1], "bold")
        self._items = []

        for idx, (label, value) in enumerate(self.options):
            lbl = tk.Label(
                self,
                text=label,
                bg=self._track_bg,
                fg=self._muted,
                font=self._font_normal,
                padx=padx,
                pady=pady,
                cursor="hand2",
                bd=0,
                relief="flat",
            )
            lbl.pack(side="left", padx=(0 if idx == 0 else 2, 0))
            lbl.bind("<Button-1>", lambda _e, v=value: self._select(v))
            lbl.bind("<Enter>", lambda _e, w=lbl, v=value: self._on_hover(w, v, True))
            lbl.bind("<Leave>", lambda _e, w=lbl, v=value: self._on_hover(w, v, False))
            self._items.append((lbl, value))

        self._trace_id = self.variable.trace_add("write", lambda *_: self._refresh())
        self.bind("<Destroy>", self._cleanup, add="+")
        self._refresh()

    def _cleanup(self, event=None):
        if event is not None and event.widget is not self:
            return
        try:
            self.variable.trace_remove("write", self._trace_id)
        except Exception:
            pass

    def _matches(self, current, value):
        if isinstance(value, bool):
            return bool(current) is value
        return str(current) == str(value)

    def _select(self, value):
        try:
            current = self.variable.get()
        except Exception:
            current = None
        if self._matches(current, value):
            return
        self.variable.set(value)
        if self.command:
            self.command()

    def _on_hover(self, widget, value, entering):
        try:
            current = self.variable.get()
        except Exception:
            current = None
        if self._matches(current, value):
            return
        if entering:
            widget.configure(bg=self._hover_bg, fg=self._ink)
        else:
            widget.configure(bg=self._track_bg, fg=self._muted)

    def _refresh(self):
        try:
            current = self.variable.get()
        except Exception:
            current = None
        for widget, value in self._items:
            active = self._matches(current, value)
            if active:
                widget.configure(
                    bg=self._active_bg,
                    fg=self._accent,
                    font=self._font_active,
                    highlightthickness=1,
                    highlightbackground="#CBD5E1",
                )
            else:
                widget.configure(
                    bg=self._track_bg,
                    fg=self._muted,
                    font=self._font_normal,
                    highlightthickness=0,
                )


def _pill_colors(colors, tone):
    tones = {
        "neutral": (
            _color(colors, "bg", default="#F1F5F9"),
            _color(colors, "ink_secondary", "muted", default="#475569"),
        ),
        "accent": (
            _color(colors, "accent_soft", default="#DBEAFE"),
            _color(colors, "accent_hover", "primary_dark", default="#1D4ED8"),
        ),
        "success": (
            _color(colors, "success_soft", default="#DCFCE7"),
            "#15803D",
        ),
        "warning": (
            _color(colors, "warning_soft", default="#FEF3C7"),
            "#B45309",
        ),
        "danger": (
            _color(colors, "danger_soft", default="#FEE2E2"),
            "#B91C1C",
        ),
    }
    return tones.get(tone, tones["neutral"])


def create_pill(parent, text, colors, tone="neutral"):
    bg, fg = _pill_colors(colors, tone)
    return tk.Label(
        parent,
        text=text,
        bg=bg,
        fg=fg,
        font=("Segoe UI", 8, "bold"),
        padx=8,
        pady=2,
        bd=0,
        relief="flat",
    )


def update_pill(label, text, colors, tone="neutral"):
    bg, fg = _pill_colors(colors, tone)
    label.configure(text=text, bg=bg, fg=fg)


def create_card(parent, colors, title=None, subtitle=None, expand=False, header_right=None, pady=(0, 10)):
    """Create a tone-stepped surface card without harsh borders or nested LabelFrames."""
    surface = _color(colors, "surface", "panel", default="#FFFFFF")
    hairline = _color(colors, "hairline", "border", default="#E2E8F0")
    ink = _color(colors, "ink", "text", default="#0F172A")
    muted = _color(colors, "muted", default="#64748B")

    card = tk.Frame(
        parent,
        bg=surface,
        highlightthickness=1,
        highlightbackground=hairline,
        bd=0,
        padx=14,
        pady=10,
    )
    card.pack(fill="both" if expand else "x", expand=expand, pady=pady)

    header_frame = None
    if title or subtitle or header_right is not None:
        header_frame = tk.Frame(card, bg=surface)
        header_frame.pack(fill="x", pady=(0, 8))
        title_col = tk.Frame(header_frame, bg=surface)
        title_col.pack(side="left", fill="x", expand=True)
        if title:
            tk.Label(
                title_col,
                text=title,
                bg=surface,
                fg=ink,
                font=("Segoe UI", 10, "bold"),
            ).pack(anchor="w")
        if subtitle:
            tk.Label(
                title_col,
                text=subtitle,
                bg=surface,
                fg=muted,
                font=("Segoe UI", 9),
            ).pack(anchor="w")
        right_slot = tk.Frame(header_frame, bg=surface)
        right_slot.pack(side="right")
        card.header_right = right_slot
        if callable(header_right):
            header_right(right_slot)
    else:
        card.header_right = None

    body = tk.Frame(card, bg=surface)
    body.pack(fill="both", expand=True)
    return card, body
