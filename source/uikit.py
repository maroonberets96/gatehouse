"""
UI kit
======

The finishing touches Tk can't do on its own, drawn with Pillow (already bundled for the logo):

  * Card       a rounded panel with a soft shadow, holding ordinary widgets
  * sparkline  a small smooth trend line as an image
  * glow_background  a soft radial glow for the idle screen, moving through the day
  * count_up   numbers that count up to their value when a screen opens
  * display_font  Windows 11's display font for big headings (Segoe UI elsewhere)

Everything falls back quietly to plain Tk when Pillow or the font isn't there. Colours are read
from gatehouse when drawn, so they follow the theme.
"""

import collections
import math
import os
import tkinter as tk
import tkinter.font as tkfont

import gatehouse as core

try:
    from PIL import Image, ImageDraw, ImageFilter, ImageFont, ImageTk
except ImportError:
    Image = None

SS = 3  # supersampling: drawn 3x bigger then shrunk, so curves come out smooth
_images = collections.OrderedDict()  # rendered images, reused while the same size and colours are asked for


def C(name):
    return getattr(core, name)


def rgb(hex_color):
    h = hex_color.lstrip("#")
    return tuple(int(h[i:i + 2], 16) for i in (0, 2, 4))


def is_dark():
    return sum(rgb(C("BG"))) < 384


_families = None


def display_font(widget, size, weight="bold"):
    """The display face of Windows 11's Segoe UI Variable for big figures, else Segoe UI."""
    global _families
    if _families is None:
        _families = set(tkfont.families(widget))
    if weight == "light" and "Segoe UI Variable Display Light" in _families:
        return ("Segoe UI Variable Display Light", size)
    if weight == "semibold" and "Segoe UI Variable Display Semib" in _families:
        return ("Segoe UI Variable Display Semib", size)
    if "Segoe UI Variable Display" in _families:
        return ("Segoe UI Variable Display", size, "bold" if weight == "bold" else "normal")
    return (core.FONT, size, "bold" if weight in ("bold", "semibold") else "normal")


# --------------------------------------------------------------------------
# Rounded card with a soft shadow
# --------------------------------------------------------------------------

def card_image(w, h, fill, bg, radius, shadow, edge=None, left=None, outline=None):
    """A w x h image: the page colour bg, a soft shadow, and a rounded card of colour fill inset
    by `shadow` px on every side. edge: a thin line along the card's top; left: a status strip
    down its left side; outline: a 2px ring (e.g. when selected). All optional colours."""
    key = (w, h, fill, bg, radius, shadow, edge, left, outline)
    if key in _images:
        _images.move_to_end(key)
        return _images[key]
    W, H, R, M = w * SS, h * SS, radius * SS, shadow * SS
    img = Image.new("RGB", (W, H), rgb(bg))
    if shadow:
        mask = Image.new("L", (W, H), 0)
        ImageDraw.Draw(mask).rounded_rectangle((M, M + SS * 3, W - M, H - M + SS * 3), R, fill=110 if is_dark() else 46)
        mask = mask.filter(ImageFilter.GaussianBlur(M * 0.55))
        img.paste(Image.new("RGB", (W, H), (0, 0, 0)), (0, 0), mask)
    card = Image.new("L", (W, H), 0)
    ImageDraw.Draw(card).rounded_rectangle((M, M, W - M, H - M), R, fill=255)
    # a hairline just lighter (dark theme) or darker (light theme) than the card, so it stands off the page
    rim = rgb(outline or (core.mix(fill, "#ffffff", 0.07) if is_dark() else C("BORDER")))
    img.paste(Image.new("RGB", (W, H), rim), (0, 0), card)
    t = 2 * SS if outline else SS
    inner = Image.new("L", (W, H), 0)
    ImageDraw.Draw(inner).rounded_rectangle((M + t, M + t, W - M - t, H - M - t), max(1, R - t), fill=255)
    img.paste(Image.new("RGB", (W, H), rgb(fill)), (0, 0), inner)
    if left:
        strip = Image.new("L", (W, H), 0)
        ImageDraw.Draw(strip).rectangle((M, M, M + 4 * SS, H - M), fill=255)
        strip.paste(0, (0, 0), Image.eval(card, lambda v: 255 - v))
        img.paste(Image.new("RGB", (W, H), rgb(left)), (0, 0), strip)
    if edge:
        # a coloured line hugging the top of the card, clipped to its rounded corners
        line = Image.new("L", (W, H), 0)
        ImageDraw.Draw(line).rectangle((M, M, W - M, M + 3 * SS), fill=255)
        line.paste(0, (0, 0), Image.eval(card, lambda v: 255 - v))
        img.paste(Image.new("RGB", (W, H), rgb(edge)), (0, 0), line)
    photo = ImageTk.PhotoImage(img.resize((w, h), Image.LANCZOS))
    _images[key] = photo
    _images.move_to_end(key)
    while len(_images) > 600:
        _images.popitem(last=False)
    return photo


def pill_image(w, h, fill, radius, ring=None):
    """A w x h rounded rectangle of colour fill on a see-through background, for a button's face.
    ring: a 1px outline colour (e.g. for a quiet button), or None."""
    if Image is None or w < 4 or h < 4:
        return None
    key = ("pill", w, h, fill, radius, ring)
    if key in _images:
        _images.move_to_end(key)
        return _images[key]
    W, H, R = w * SS, h * SS, min(radius, h // 2, w // 2) * SS
    img = Image.new("RGBA", (W, H), rgb(fill) + (0,))
    mask = Image.new("L", (W, H), 0)
    ImageDraw.Draw(mask).rounded_rectangle((0, 0, W - 1, H - 1), R, fill=255)
    if ring:
        img.paste(Image.new("RGBA", (W, H), rgb(ring) + (255,)), (0, 0), mask)
        inner = Image.new("L", (W, H), 0)
        ImageDraw.Draw(inner).rounded_rectangle((SS, SS, W - 1 - SS, H - 1 - SS), max(1, R - SS), fill=255)
        img.paste(Image.new("RGBA", (W, H), rgb(fill) + (255,)), (0, 0), inner)
    else:
        img.putalpha(mask)
    photo = ImageTk.PhotoImage(img.resize((w, h), Image.LANCZOS))
    _images[key] = photo
    _images.move_to_end(key)
    while len(_images) > 600:
        _images.popitem(last=False)
    return photo


def tick_image(size, on, accent, box, edge, gap=8, round_=False):
    """A tick box (or, with round_, a radio dot) for Checkbutton/Radiobutton: on = filled in the
    accent colour with a white tick (or dot), off = an empty box with a border. gap: see-through
    space on its right, so the label doesn't touch it."""
    if Image is None:
        return None
    key = ("tick", size, on, accent, box, edge, gap, round_)
    if key in _images:
        _images.move_to_end(key)
        return _images[key]
    W, H = (size + gap) * SS, size * SS
    img = Image.new("RGBA", (W, H), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    s = size * SS - 1
    shape = d.ellipse if round_ else (lambda xy, **kw: d.rounded_rectangle(xy, 5 * SS, **kw))
    if on:
        shape((0, 0, s, s), fill=rgb(accent) + (255,))
        if round_:
            r = s * 0.22
            d.ellipse((s / 2 - r, s / 2 - r, s / 2 + r, s / 2 + r), fill=(255, 255, 255, 255))
        else:
            d.line([(s * 0.26, s * 0.53), (s * 0.43, s * 0.70), (s * 0.75, s * 0.33)], fill=(255, 255, 255, 255),
                   width=int(2.2 * SS), joint="curve")
    else:
        shape((0, 0, s, s), fill=rgb(edge) + (255,))
        t = int(1.5 * SS)
        if round_:
            d.ellipse((t, t, s - t, s - t), fill=rgb(box) + (255,))
        else:
            d.rounded_rectangle((t, t, s - t, s - t), 4 * SS, fill=rgb(box) + (255,))
    photo = ImageTk.PhotoImage(img.resize((size + gap, size), Image.LANCZOS))
    _images[key] = photo
    _images.move_to_end(key)
    while len(_images) > 600:
        _images.popitem(last=False)
    return photo


def chevron_image(size, color, width=None):
    """A small down-pointing chevron, for a drop-down's arrow."""
    if Image is None:
        return None
    width = width or size * 2
    key = ("chev", size, color, width)
    if key in _images:
        _images.move_to_end(key)
        return _images[key]
    W, H = width * SS, size * SS
    img = Image.new("RGBA", (W, H), (0, 0, 0, 0))
    cx, cy, r = W / 2, H / 2, size * SS * 0.22
    ImageDraw.Draw(img).line([(cx - 1.6 * r, cy - 0.7 * r), (cx, cy + 0.9 * r), (cx + 1.6 * r, cy - 0.7 * r)],
                             fill=rgb(color) + (255,), width=int(1.8 * SS), joint="curve")
    photo = ImageTk.PhotoImage(img.resize((width, size), Image.LANCZOS))
    _images[key] = photo
    _images.move_to_end(key)
    while len(_images) > 600:
        _images.popitem(last=False)
    return photo


class Card(tk.Canvas):
    """A rounded panel. Put widgets in card.inner (its background is the card colour). The card
    grows to fit what's inside, and fills the width its parent gives it. on_click makes the whole
    card clickable (buttons inside keep their own command)."""

    def __init__(self, master, app, fill=None, radius=16, pad=20, shadow=True, edge=None, on_click=None,
                 fixed_height=None, left=None):
        page = master.cget("bg")
        super().__init__(master, bg=page, highlightthickness=0, bd=0)
        self.app = app
        S = app.S
        self.fill, self.page, self.edge, self.left, self.outline = fill or C("PANEL"), page, edge, left, None
        self.radius, self.sh = S(radius), (S(12) if shadow and Image is not None else 0)
        # the content sits far enough in that the rounded corners (and a left strip) stay visible
        self.pad, self.fixed = max(S(pad), int(self.radius * 0.32) + 2, S(7) if left else 0), fixed_height
        if Image is None:  # no Pillow: a plain panel
            self.configure(bg=self.fill)
        self.inner = tk.Frame(self, bg=self.fill)
        self._win = self.create_window(self.sh + self.pad, self.sh + self.pad, window=self.inner, anchor="nw")
        self._bg = None
        self.bind("<Configure>", self._redraw)
        if fixed_height is None:
            self.inner.bind("<Configure>", self._fit, add="+")
        else:
            self.configure(height=fixed_height)
        self.on_click = on_click

    def _fit(self, _e=None):
        want = self.inner.winfo_reqheight() + 2 * (self.pad + self.sh)
        if abs(int(self.cget("height")) - want) > 1:
            self.configure(height=want)

    def _redraw(self, e=None):
        w, h = self.winfo_width(), self.winfo_height()
        if w < 20 or h < 20:
            return
        self.itemconfigure(self._win, width=max(10, w - 2 * (self.pad + self.sh)))
        if self.fixed is not None:
            self.itemconfigure(self._win, height=max(10, h - 2 * (self.pad + self.sh)))
        if Image is None:
            return
        img = card_image(w, h, self.fill, self.page, self.radius, self.sh, self.edge, self.left, self.outline)
        if self._bg is None:
            self._bg = self.create_image(0, 0, image=img, anchor="nw")
            self.tag_lower(self._bg)
        else:
            self.itemconfigure(self._bg, image=img)
        self._img = img

    def set_outline(self, color):
        """A ring round the card (e.g. TEAL when it's selected), or None."""
        if color != self.outline:
            self.outline = color
            self._redraw()

    def finish(self):
        """Call once the content is built: wires clicks on every part of the card."""
        if self.on_click:
            self._wire(self)
        return self

    def _wire(self, w):
        if not isinstance(w, tk.Button):
            w.bind("<Button-1>", lambda e: self.on_click(), add="+")
            try:
                w.configure(cursor="hand2")
            except tk.TclError:
                pass
        for child in w.winfo_children():
            self._wire(child)


# --------------------------------------------------------------------------
# Sparkline and glow
# --------------------------------------------------------------------------

def sparkline(values, w, h, color, bg):
    """A smooth line with a faded area under it and a dot on the latest value."""
    if Image is None or not values:
        return None
    # a day with more voided than sold comes out below nothing: draw it as nothing, not a dip under the line
    values = [max(0, v) for v in values]
    key = ("spark", tuple(values), w, h, color, bg)
    if key in _images:
        _images.move_to_end(key)
        return _images[key]
    W, H = w * SS, h * SS
    pad = 5 * SS
    img = Image.new("RGB", (W, H), rgb(bg))
    top = max(values) or 1
    n = len(values)
    pts = [(pad + (W - 2 * pad) * i / max(1, n - 1), H - pad - (H - 2 * pad) * v / top) for i, v in enumerate(values)]
    # area: a vertical fade from the line's colour to the background
    area = Image.new("L", (W, H), 0)
    ImageDraw.Draw(area).polygon(pts + [(pts[-1][0], H), (pts[0][0], H)], fill=255)
    fade = Image.linear_gradient("L").resize((W, H)).point(lambda v: int((255 - v) * 0.42))
    area = Image.composite(fade, Image.new("L", (W, H), 0), area)
    img.paste(Image.new("RGB", (W, H), rgb(color)), (0, 0), area)
    d = ImageDraw.Draw(img)
    d.line(pts, fill=rgb(color), width=int(2.2 * SS), joint="curve")
    x, y = pts[-1]
    r = 4 * SS
    d.ellipse((x - r, y - r, x + r, y + r), fill=rgb(color), outline=rgb(bg), width=2 * SS)
    photo = ImageTk.PhotoImage(img.resize((w, h), Image.LANCZOS))
    _images[key] = photo
    _images.move_to_end(key)
    while len(_images) > 600:
        _images.popitem(last=False)
    return photo


def success_badge(size, color, bg):
    """A filled circle with a white tick, for the moment a payment goes through."""
    key = ("tick", size, color, bg)
    if key in _images:
        _images.move_to_end(key)
        return _images[key]
    S2 = size * SS
    img = Image.new("RGB", (S2, S2), rgb(bg))
    d = ImageDraw.Draw(img)
    d.ellipse((0, 0, S2 - 1, S2 - 1), fill=rgb(color))
    d.line([(S2 * 0.28, S2 * 0.53), (S2 * 0.44, S2 * 0.68), (S2 * 0.73, S2 * 0.37)], fill=(255, 255, 255),
           width=max(SS, int(S2 * 0.085)), joint="curve")
    photo = ImageTk.PhotoImage(img.resize((size, size), Image.LANCZOS))
    _images[key] = photo
    _images.move_to_end(key)
    while len(_images) > 600:
        _images.popitem(last=False)
    return photo


def analog_clock(size, hour, minute, second, ink, soft, accent):
    """The idle screen's analog clock, drawn smoothly by Pillow on a see-through image, or None.
    ink: the hour marks at 12, 3, 6, 9 and the hour and minute hands; soft: the other marks and the
    ring; accent: the second hand."""
    if Image is None:
        return None
    SS = 3
    W = size * SS
    mid = W / 2
    radius = mid - SS * 2
    unit = W / 240  # line widths grow with the clock

    def point(angle, length):
        rad = math.radians(angle - 90)
        return mid + math.cos(rad) * length, mid + math.sin(rad) * length

    face_key = ("clockface", size, ink, soft)
    if face_key not in _images:
        face = Image.new("RGBA", (W, W), rgb(ink) + (0,))
        d = ImageDraw.Draw(face)
        d.ellipse((mid - radius, mid - radius, mid + radius, mid + radius), outline=rgb(soft) + (90,), width=max(1, int(unit)))
        for i in range(12):
            quarter = i % 3 == 0
            inner = radius * (0.84 if quarter else 0.89)
            d.line((point(i * 30, inner), point(i * 30, radius * 0.95)),
                   fill=rgb(ink if quarter else soft) + (255,), width=int(unit * (3 if quarter else 2)))
        _images[face_key] = face
    img = _images[face_key].copy()
    d = ImageDraw.Draw(img)

    def hand(angle, length, width, color, tail=0.0):
        tip = point(angle, length)
        d.line((point(angle + 180, tail), tip), fill=rgb(color) + (255,), width=width)
        r = width / 2  # rounded end
        d.ellipse((tip[0] - r, tip[1] - r, tip[0] + r, tip[1] + r), fill=rgb(color) + (255,))

    hand((hour % 12 + minute / 60) * 30, radius * 0.5, int(unit * 4), ink)
    hand((minute + second / 60) * 6, radius * 0.76, int(unit * 3), ink)
    hand(second * 6, radius * 0.82, int(unit * 1.5), accent, tail=radius * 0.16)
    hub = unit * 3.5
    d.ellipse((mid - hub, mid - hub, mid + hub, mid + hub), fill=rgb(accent) + (255,))
    photo = ImageTk.PhotoImage(img.resize((size, size), Image.LANCZOS))
    _images["clock"] = photo  # only the current second is kept
    return photo


def text_image(text, px, color, colon_color=None, weight="light"):
    """Very large text (the idle clock) drawn smoothly by Pillow: Tk draws huge text with jagged
    edges. Segoe UI Variable at the given weight ("light" or "bold"), else plain Segoe UI.
    colon_color draws any colon in a softer colour. Returns a see-through image, or None."""
    if Image is None:
        return None
    key = ("text", text, px, color, colon_color, weight)
    if key in _images:
        return _images[key]
    font = None
    fonts = os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts")
    try:
        font = ImageFont.truetype(os.path.join(fonts, "SegUIVar.ttf"), px)
        font.set_variation_by_name("Bold Display" if weight == "bold" else "Light Display")
    except Exception:
        try:
            font = ImageFont.truetype(os.path.join(fonts, "segoeuib.ttf" if weight == "bold" else "segoeuil.ttf"), px)
        except Exception:
            return None
    x0, y0, x1, y1 = font.getbbox(text)
    img = Image.new("RGBA", (x1 - x0 + 4, y1 - y0 + 4), rgb(color) + (0,))
    d = ImageDraw.Draw(img)
    d.text((2 - x0, 2 - y0), text, font=font, fill=rgb(color) + (255,))
    if colon_color and ":" in text:
        # paint over each colon in the softer colour, at the same place it was drawn
        for i, ch in enumerate(text):
            if ch == ":":
                cx = 2 - x0 + font.getlength(text[:i])
                bx0, by0, bx1, by1 = font.getbbox(":")
                d.rectangle((cx + bx0 - 1, 2 - y0 + by0 - 1, cx + bx1 + 1, 2 - y0 + by1 + 1),
                            fill=rgb(color) + (0,))
                d.text((cx, 2 - y0), ":", font=font, fill=rgb(colon_color) + (255,))
    photo = ImageTk.PhotoImage(img)
    for k in [k for k in _images if k[0] == "text"]:
        del _images[k]  # keep only the current time
    _images[key] = photo
    return photo


def glow_background(w, h, phase=0.5):
    """The idle screen's background: the page colour with a soft teal glow towards the top and a
    warm one (the logo's orange) towards the bottom corner. phase (0 = start of the office day,
    1 = its end) moves the light through the day: a cooler, brighter teal in the morning that
    eases off and drifts across, and an orange that warms up towards closing time."""
    if Image is None:
        return None
    phase = round(min(1.0, max(0.0, phase)), 2)
    key = ("glow", w, h, C("BG"), phase)
    if key in _images:
        return _images[key]
    for k in [k for k in _images if k[0] == "glow"]:
        del _images[k]  # one background at a time: the old phase isn't coming back today
    dark = is_dark()
    teal = (0.24 - 0.10 * phase) if dark else (0.12 - 0.05 * phase)
    warm = (0.05 + 0.14 * phase) if dark else (0.03 + 0.07 * phase)
    sw, sh = 192, 108
    base = Image.new("RGB", (sw, sh), rgb(C("BG")))
    for (cx, cy, rad, color, strength) in ((0.18 + 0.2 * phase, -0.1, 0.62, C("TEAL"), teal),
                                           (1.02, 1.12 - 0.08 * phase, 0.42 + 0.08 * phase, "#e07a3c", warm)):
        mask = Image.new("L", (sw, sh), 0)
        d = ImageDraw.Draw(mask)
        r = rad * sw
        d.ellipse((cx * sw - r, cy * sh - r, cx * sw + r, cy * sh + r), fill=int(255 * strength))
        mask = mask.filter(ImageFilter.GaussianBlur(sw * 0.16))
        base.paste(Image.new("RGB", (sw, sh), rgb(color)), (0, 0), mask)
    photo = ImageTk.PhotoImage(base.resize((w, h), Image.BICUBIC))
    _images[key] = photo
    return photo


def dusk_background(w, h):
    """The wallpaper behind the analog clock: the page colour with indigo from the top right, a
    touch of plum from the bottom left and a low warm light under the clock."""
    if Image is None:
        return None
    key = ("dusk", w, h, C("BG"))
    if key in _images:
        return _images[key]
    for k in [k for k in _images if k[0] == "dusk"]:
        del _images[k]
    scale = 1.0 if is_dark() else 0.45
    sw, sh = 192, 108
    base = Image.new("RGB", (sw, sh), rgb(C("BG")))
    for (cx, cy, rad, color, strength) in ((0.86, -0.08, 0.58, "#5457e0", 0.34),
                                           (0.04, 1.08, 0.5, "#a0408a", 0.2),
                                           (0.5, 1.3, 0.4, "#e07a3c", 0.14)):
        mask = Image.new("L", (sw, sh), 0)
        r = rad * sw
        ImageDraw.Draw(mask).ellipse((cx * sw - r, cy * sh - r, cx * sw + r, cy * sh + r),
                                     fill=int(255 * strength * scale))
        mask = mask.filter(ImageFilter.GaussianBlur(sw * 0.16))
        base.paste(Image.new("RGB", (sw, sh), rgb(color)), (0, 0), mask)
    photo = ImageTk.PhotoImage(base.resize((w, h), Image.BICUBIC))
    _images[key] = photo
    return photo


# --------------------------------------------------------------------------
# Motion
# --------------------------------------------------------------------------

def count_up(label, value, fmt, ms=650, start=0):
    """Counts the label's number up from `start` to `value`, easing out; fmt(v) makes the text."""
    job = getattr(label, "_count_job", None)
    if job:
        label.after_cancel(job)
    steps = max(1, ms // 16)

    def tick(i):
        t = i / steps
        eased = 1 - (1 - t) ** 3
        v = value if i >= steps else start + (value - start) * eased
        try:
            label.config(text=fmt(int(round(v))))
        except tk.TclError:
            return
        if i < steps:
            label._count_job = label.after(16, tick, i + 1)
        else:
            label._count_job = None

    if not value:
        label.config(text=fmt(value))
        return
    tick(0)


def slide_in(widget, place_kw, dy=40, ms=180):
    """Places the widget a little lower and slides it up into place."""
    steps = max(1, ms // 15)
    y0 = place_kw.get("y", 0)

    def tick(i):
        t = 1 - (1 - i / steps) ** 3
        try:
            widget.place(**{**place_kw, "y": y0 + dy * (1 - t)})
        except tk.TclError:
            return
        if i < steps:
            widget.after(15, tick, i + 1)

    tick(0)


class StatValue(tk.Label):
    """A tile's big figure. Shown softer when it's nothing (0, £0.00 or a dash), so the figures
    that need someone's attention are the ones that stand out. A colour passed with the text
    (e.g. red for overdue) always wins."""

    ZERO = {"0", "£0.00", "—", "-", ""}

    def configure(self, cnf=None, **kw):
        if "text" in kw and kw.get("fg", kw.get("foreground", C("TEXT"))) == C("TEXT"):
            kw.pop("foreground", None)
            kw["fg"] = C("MUTED") if str(kw["text"]).strip() in self.ZERO else C("TEXT")
        return super().configure(cnf, **kw)

    config = configure
