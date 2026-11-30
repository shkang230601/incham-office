# -*- coding: utf-8 -*-
"""둥근 화면 부품 — CustomTkinter(MIT, app\\vendor)의 매끈한 모서리 그리기를 씀.
부품 묶음을 못 불러오면 OK=False 이고, main.py 는 예전 모양으로 그림."""
import tkinter as tk
import tkinter.font as tkfont

OK = False
ctk = None
S = 1.0            # 화면 배율 (main 이 켤 때 넣어 줌)


CRISP = True       # 테두리를 화면 칸에 맞춰 또렷하게 (False 면 매끈하게 섞어 그림)


def _px(n):
    return int(round(n * S))


def crisp_round(cv, w, h, r, b):
    """섞지 않는 둥근 사각형: 바깥(테두리 색, border_parts) + b칸 안쪽(바탕색, inner_parts). 선이 1칸에 딱 맞음."""
    def rr(x0, y0, x1, y1, rad, tag):
        rad = max(0, min(rad, (x1 - x0) // 2, (y1 - y0) // 2))
        if rad < 1:
            cv.create_rectangle(x0, y0, x1, y1, tags=(tag,))
            return
        d = 2 * rad
        for ax, ay, st in ((x0, y0, 90), (x1 - d, y0, 0), (x0, y1 - d, 180), (x1 - d, y1 - d, 270)):
            cv.create_arc(ax, ay, ax + d, ay + d, start=st, extent=90, style="pieslice", tags=(tag,))
        cv.create_rectangle(x0 + rad, y0, x1 - rad, y1, tags=(tag,))
        cv.create_rectangle(x0, y0 + rad, x1, y1 - rad, tags=(tag,))
    x1, y1 = w - 1, h - 1
    if b:
        rr(0, 0, x1, y1, r, "border_parts")
        rr(b, b, x1 - b, y1 - b, max(0, r - b), "inner_parts")
    else:
        rr(0, 0, x1, y1, r, "inner_parts")


def _shape(cv, de, w, h, r, b):
    if CRISP or de is None:
        crisp_round(cv, w, h, r, b)
    else:
        de.draw_rounded_rect_with_border(w, h, r, b)


def redraw_all(widget):
    """테두리 방식을 바꾼 뒤 화면의 둥근 버튼·카드를 모두 다시 그림."""
    for c in widget.winfo_children():
        if isinstance(c, (RBtn, Card)):
            c._size = None
            c._draw()
        redraw_all(c)
try:
    import customtkinter as ctk
    from customtkinter.windows.widgets.core_rendering import CTkCanvas, DrawEngine
    ctk.deactivate_automatic_dpi_awareness()      # 지금 화면과 같은 크기로 (확대 배율을 따로 적용하지 않음)
    ctk.set_appearance_mode("light")
    OK = True
except Exception:                                  # 부품 묶음이 없거나 깨졌을 때
    CTkCanvas, DrawEngine = tk.Canvas, None


def _parent_bg(master):
    try:
        return master.cget("bg")
    except Exception:
        try:
            return master.cget("fg_color")
        except Exception:
            return "white"


class RBtn(CTkCanvas):
    """가벼운 둥근 버튼 (캔버스 하나: 둥근 바탕 + 글자 [+ 작은 색 점]).
    bg 바탕 · fg 글자 · line 테두리 · hover 마우스 올렸을 때 바탕."""

    def __init__(self, master, text="", command=None, font=None, bg="#f7f9fc", fg="#222222", line="#c3cfe2",
                 hover="#e3eaf6", radius=8, border=1, lines=None, dot=None, minw=0, pad=10, **kw):
        self._font = font or ("맑은 고딕", 9)
        f = tkfont.Font(font=self._font)
        rows = str(text).split("\n")
        n = max(len(rows), lines or 1)
        radius, pad, minw = _px(radius), _px(pad), _px(minw)
        border = max(1, _px(border)) if border else 0
        h = f.metrics("linespace") * n + _px(10)
        w = max(minw, max(f.measure(r) for r in rows) + 2 * pad + (_px(12) if dot else 0))
        super().__init__(master, width=w, height=h, bg=_parent_bg(master), highlightthickness=0, bd=0,
                         cursor="hand2")
        self._de = DrawEngine(self) if DrawEngine else None
        self._t, self._cmd, self._bgc, self._fg, self._line, self._hov = text, command, bg, fg, line, hover
        self._r, self._b, self._dot = radius, border, dot
        self._in = False
        self.enabled = True
        self._size = None
        self._job = None
        self.bind("<Configure>", lambda e: self._later())
        self.bind("<Enter>", lambda e: self._hover(True), add="+")
        self.bind("<Leave>", lambda e: self._hover(False), add="+")
        self.bind("<ButtonRelease-1>", self._click)

    def _click(self, e):
        if self.enabled and self._cmd and 0 <= e.x <= self.winfo_width() and 0 <= e.y <= self.winfo_height():
            self._cmd()

    def _hover(self, on):
        self._in = on
        self._paint()

    def _paint(self):
        c = self._hov if (self._in and self.enabled) else self._bgc
        self.itemconfig("inner_parts", fill=c, outline=c)

    def _later(self):
        """크기가 여러 번 바뀌어도 자리가 잡힌 뒤 한 번만 그림."""
        if self._job is None:
            self._job = self.after_idle(self._run)

    def _run(self):
        self._job = None
        self._draw()

    def _draw(self, force=False):
        w, h = self.winfo_width(), self.winfo_height()
        if w < 4:
            return
        if not force and self._size == (w, h):          # 크기가 그대로면 다시 그리지 않음 (빠르게)
            return
        self._size = (w, h)
        self.delete("all")
        _shape(self, self._de, w, h, self._r, self._b)
        self.itemconfig("border_parts", fill=self._line, outline=self._line)
        self._paint()
        x = w // 2
        if self._dot:
            tw = tkfont.Font(font=self._font).measure(max(str(self._t).split("\n"), key=len))
            d = _px(4)
            dx = x - tw // 2 - d
            self.create_rectangle(dx - d, h // 2 - d, dx + d, h // 2 + d, fill=self._dot, outline="")
            x += _px(6)
        self.create_text(x, h // 2, text=self._t, fill=self._fg if self.enabled else "#a9b0bd",
                         font=self._font, justify="center", tags=("txt",))

    def _recolor(self):
        """색만 바뀌었을 때: 다시 그리지 않고 색만 칠함."""
        self.itemconfig("border_parts", fill=self._line, outline=self._line)
        self._paint()
        self.itemconfig("txt", fill=self._fg if self.enabled else "#a9b0bd")

    def config(self, **kw):
        redraw = "text" in kw
        for k, a in (("text", "_t"), ("bg", "_bgc"), ("fg", "_fg"), ("line", "_line"), ("hover", "_hov"),
                     ("command", "_cmd")):
            if k in kw:
                setattr(self, a, kw.pop(k))
        if "state" in kw:
            self.enabled = kw.pop("state") != "disabled"
            kw["cursor"] = "hand2" if self.enabled else "arrow"
        if kw:
            super().config(**kw)
        if redraw or self._size is None:
            self._draw(force=True)
        else:
            self._recolor()
    configure = config

    def invoke(self):
        if self.enabled and self._cmd:
            self._cmd()


class Card(tk.Frame):
    """둥근 흰 카드. 안에 넣을 것은 .inner (바탕색 = fill)."""

    def __init__(self, master, fill="white", line="#dfe6f1", radius=10, pad=6, border=1):
        super().__init__(master, bg=_parent_bg(master), bd=0, highlightthickness=0)
        self._cv = CTkCanvas(self, bg=_parent_bg(master), highlightthickness=0, bd=0, height=10)
        self._cv.place(x=0, y=0, relwidth=1, relheight=1)
        self._de = DrawEngine(self._cv) if DrawEngine else None
        radius, pad = _px(radius), _px(pad)
        border = max(1, _px(border)) if border else 0
        self._fill, self._line, self._r, self._b = fill, line, radius, border
        self._size = None
        self._job = None
        self.inner = tk.Frame(self, bg=fill, bd=0, highlightthickness=0)
        self.inner.pack(fill="both", expand=True, padx=pad, pady=max(_px(3), pad - _px(2)))
        self.bind("<Configure>", lambda e: self._later())

    def _later(self):
        if self._job is None:
            self._job = self.after_idle(self._run)

    def _run(self):
        self._job = None
        self._draw()

    def _draw(self):
        w, h = self.winfo_width(), self.winfo_height()
        if w < 4 or self._size == (w, h):
            return
        self._size = (w, h)
        cv = self._cv
        cv.delete("all")
        _shape(cv, self._de, w, h, self._r, self._b)
        cv.itemconfig("border_parts", fill=self._line, outline=self._line)
        cv.itemconfig("inner_parts", fill=self._fill, outline=self._fill)


def round_canvas(canvas, w, h, radius, fill, line=None, border=0):
    """캔버스 전체에 둥근 사각형을 매끈하게 그림 (RoundButton·RoundBox 용)."""
    if DrawEngine is None:
        return False
    de = DrawEngine(canvas)
    de.draw_rounded_rect_with_border(w, h, radius, border)
    canvas.itemconfig("inner_parts", fill=fill, outline=fill)
    if border:
        canvas.itemconfig("border_parts", fill=line, outline=line)
    return True
