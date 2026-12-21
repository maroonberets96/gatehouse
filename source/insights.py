"""
Insights
========

Analysis shown inside the app, alongside the CSV/Excel exports:

  * Charts drawn on a plain Tk canvas (no extra libraries, so the .exe stays the same size):
    bars over time, ranked bars and a weekday-by-hour grid, each with a hover/tap tooltip.
  * The Charts tab in Laundry → Reports, Rent → Reports and Cleaner → Reports.
  * A details window for any laundry or drawer entry (sale, void, petty cash, count, banking,
    stock) and for any rent receipt: everything recorded about it, what it is linked to, and
    what can be done with it next.

Colours are read from gatehouse when a widget is drawn, never copied at import, so they
always follow the theme chosen in Settings.
"""

import math
import os
import re
import tkinter as tk
import tkinter.font as tkfont
from datetime import date, timedelta
from tkinter import messagebox

import gatehouse as core
import uikit


def C(name):
    """A theme colour, looked up now (the theme is applied after this module is imported)."""
    return getattr(core, name)


FONT = core.FONT
WEEKDAYS = ("Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun")


# --------------------------------------------------------------------------
# Small helpers
# --------------------------------------------------------------------------

def mix(a, b, t):
    """The colour t of the way from hex colour a to hex colour b."""
    a, b = a.lstrip("#"), b.lstrip("#")
    rgb = [round(int(a[i:i + 2], 16) + (int(b[i:i + 2], 16) - int(a[i:i + 2], 16)) * t) for i in (0, 2, 4)]
    return "#%02x%02x%02x" % tuple(rgb)


def nice_ticks(lo, hi, count=4):
    """Round-numbered axis ticks covering lo..hi (always including 0)."""
    lo, hi = min(lo, 0), max(hi, 0)
    if hi == lo:
        hi = lo + 1
    raw = (hi - lo) / count
    mag = 10 ** math.floor(math.log10(raw))
    step = next(m * mag for m in (1, 2, 2.5, 5, 10) if m * mag >= raw)
    start = math.floor(lo / step) * step
    ticks, t = [], start
    while t < hi + step * 0.5:
        ticks.append(round(t, 6))
        t += step
    return ticks


def money_tick(pence):
    pounds = pence / 100
    if abs(pounds) >= 1000:
        return f"£{pounds / 1000:,.1f}k".replace(".0k", "k")
    return f"£{pounds:,.0f}" if pence % 100 == 0 else f"£{pounds:,.2f}"


def plural(n, word, many=None):
    return f"{n} {word if n == 1 else (many or word + 's')}"


def pct_change(now, before):
    """'▲ 12%' / '▼ 5%' / 'same' compared with the period before, or '' if there's nothing to compare."""
    if not before:
        return ""
    change = (now - before) / abs(before) * 100
    if abs(change) < 0.5:
        return "same as the period before"
    return f"{'▲' if change > 0 else '▼'} {abs(change):.0f}% on the period before"


def buckets(start, end):
    """Splits start..end into days (up to 6 weeks), weeks (up to ~7 months) or months, so a bar
    chart never has more bars than it can show. Returns (unit, [(label, first day, last day)])."""
    days = (end - start).days + 1
    out = []
    if days <= 42:
        unit = "day"
        for i in range(days):
            d = start + timedelta(days=i)
            out.append((f"{d.day} {d:%b}" if days > 7 else f"{d:%a} {d.day}", d, d))
    elif days <= 210:
        unit = "week"
        d = start - timedelta(days=start.weekday())
        while d <= end:
            out.append((f"{d.day} {d:%b}", max(d, start), min(d + timedelta(days=6), end)))
            d += timedelta(days=7)
    else:
        unit = "month"
        d = start.replace(day=1)
        while d <= end:
            nxt = (d.replace(day=28) + timedelta(days=4)).replace(day=1)
            out.append((f"{d:%b %y}", max(d, start), min(nxt - timedelta(days=1), end)))
            d = nxt
    return unit, out


def bucket_index(bks):
    """date -> index into bks."""
    index = {}
    for i, (_, first, last) in enumerate(bks):
        d = first
        while d <= last:
            index[d] = i
            d += timedelta(days=1)
    return index


# Petty cash grouped by what it was for, from the words staff typed. First match wins.
PETTY_GROUPS = (
    ("Postage", ("stamp", "postage", "royal mail", "parcel", "courier", "post office")),
    ("Cleaning", ("clean", "bleach", "mop", "detergent", "soap", "bin bag", "bin liner", "wipes", "sponge",
                  "toilet", "washing up", "hand wash", "disinfect", "hygiene")),
    ("Repairs & maintenance", ("repair", "fix", "bulb", "batter", "lock", "tool", "screw", "paint", "plumb",
                               "hardware", "maintenance", "fuse", "plug", "tape", "glue", "screwfix", "b&q")),
    ("Office & stationery", ("stationery", "paper", "pen", "ink", "toner", "printer", "envelope", "office",
                             "folder", "file", "staple", "label")),
    ("Refreshments", ("milk", "tea", "coffee", "sugar", "water", "food", "biscuit", "refreshment", "lunch",
                      "snack", "drink")),
    ("Travel", ("travel", "bus", "train", "taxi", "uber", "parking", "petrol", "fuel", "oyster", "congestion")),
)


def petty_group(text):
    low = (text or "").lower()
    for name, words in PETTY_GROUPS:
        if any(w in low for w in words):
            return name
    return "Other"


def settle_receipts(notes):
    """The shop receipts listed on a petty cash hand-in: [(shop, pence)]."""
    m = re.search(r"\): ([^)]*?); spent ", notes or "") or re.search(r".*\): (.*?); spent ", notes or "")
    if not m:
        return []
    out = []
    for part in m.group(1).split(", "):
        mm = re.match(r"(.*) (-?£[\d,]+\.\d\d)$", part.strip())
        if mm:
            out.append((mm.group(1), core.parse_pence(mm.group(2).replace("£", "")) or 0))
    return out


# --------------------------------------------------------------------------
# Charts
# --------------------------------------------------------------------------

class Chart(tk.Canvas):
    """Base for the charts: redraws when resized, and keeps a list of hit areas so hovering
    (mouse) or tapping (touch) shows a tooltip, and a click opens what's under it."""

    PAD_L, PAD_R, PAD_T, PAD_B = 64, 18, 34, 34

    def __init__(self, master, app, height=300, empty="Nothing to show for these dates."):
        super().__init__(master, bg=C("PANEL"), highlightthickness=0, bd=0, height=app.S(height))
        self.app, self.S, self.empty_text = app, app.S, empty
        self.hits = []          # (x0, y0, x1, y1, tooltip lines, on_click or None, highlight key)
        self._hover = None
        self.bind("<Configure>", lambda e: self.redraw())
        self.bind("<Motion>", self._motion)
        self.bind("<Leave>", lambda e: self._show_tip(None))
        self.bind("<ButtonRelease-1>", self._click)

    # subclasses fill self.hits in _draw(w, h) and return False when there is nothing to draw
    def _draw(self, w, h):
        return False

    def redraw(self):
        self.delete("all")
        self.hits, self._hover = [], None
        w, h = self.winfo_width(), self.winfo_height()
        if w < 50 or h < 50:
            return
        if not self._draw(w, h):
            self.create_text(w / 2, h / 2, text=self.empty_text, fill=C("MUTED"), font=(FONT, 11))

    def font(self, size=9, bold=False):
        return (FONT, size, "bold") if bold else (FONT, size)

    def measure(self, text, size=9):
        fonts = self.__dict__.setdefault("_fonts", {})
        if size not in fonts:
            fonts[size] = tkfont.Font(root=self, family=FONT, size=size)
        return fonts[size].measure(text)

    def legend(self, items, w):
        """items: [(name, colour)], drawn top right."""
        x = w - self.S(self.PAD_R)
        for name, color in reversed(items):
            tid = self.create_text(x, self.S(12), text=name, anchor="e", fill=C("MUTED"), font=self.font(9))
            x0 = self.bbox(tid)[0]
            self.create_rectangle(x0 - self.S(16), self.S(7), x0 - self.S(6), self.S(17), fill=color, width=0)
            x = x0 - self.S(28)

    def _hit_at(self, x, y):
        for hit in self.hits:
            if hit[0] <= x <= hit[2] and hit[1] <= y <= hit[3]:
                return hit
        return None

    def _motion(self, e):
        self._show_tip(self._hit_at(e.x, e.y), e.x, e.y)

    def _click(self, e):
        hit = self._hit_at(e.x, e.y)
        if hit is None:
            return
        if hit[5] is not None and (not core.TOUCH or self._hover is hit):
            hit[5]()  # on a touch screen the first tap shows the tooltip, the second opens it
        else:
            self._show_tip(hit, e.x, e.y)

    def _highlight(self, hit, on):
        """Subclasses colour the hovered mark."""

    def _show_tip(self, hit, x=0, y=0):
        self.delete("tip")
        if self._hover is not None and self._hover is not hit:
            self._highlight(self._hover, False)
        self._hover = hit
        if hit is None:
            self.config(cursor="")
            return
        self._highlight(hit, True)
        self.config(cursor="hand2" if hit[5] else "")
        lines = hit[4]
        pad = self.S(8)
        tid = self.create_text(0, 0, text=lines[0], anchor="nw", fill=C("TEXT"), font=self.font(10, True), tags="tip")
        rest = None
        if len(lines) > 1:
            rest = self.create_text(0, 0, text="\n".join(lines[1:]), anchor="nw", fill=C("MUTED"),
                                    font=self.font(9), tags="tip")
        boxes = [self.bbox(i) for i in (tid, rest) if i]
        tw = max(b[2] - b[0] for b in boxes)
        th = sum(b[3] - b[1] for b in boxes) + (self.S(2) if rest else 0)
        bx = min(max(x + self.S(14), pad), self.winfo_width() - tw - 3 * pad)
        if bx < x and x - self.S(14) - tw - 2 * pad > 0:
            bx = x - self.S(14) - tw - 2 * pad
        by = min(max(y - th - self.S(18), pad), self.winfo_height() - th - 3 * pad)
        self.move(tid, bx + pad, by + pad)
        if rest:
            self.move(rest, bx + pad, by + pad + (boxes[0][3] - boxes[0][1]) + self.S(2))
        box = self.create_rectangle(bx, by, bx + tw + 2 * pad, by + th + 2 * pad, fill=C("PANEL_2"),
                                    outline=C("BORDER"), tags="tip")
        self.tag_lower(box, tid)


class BarChart(Chart):
    """Vertical bars, one group per label, one bar per series (side by side). Values may be
    negative (e.g. short at banking): bars then hang below the zero line."""

    def set(self, labels, series, money=True, tips=None, on_click=None):
        """series: [(name, values, colour)]. tips(i) -> tooltip lines. on_click(i) or None."""
        self.labels, self.series, self.money = labels, series, money
        self.tips, self.on_click = tips, on_click
        self.redraw()

    def fmt(self, v):
        return money_tick(v) if self.money else f"{v:,.0f}"

    def _draw(self, w, h):
        if not getattr(self, "labels", None) or not any(v for _, vals, _ in self.series for v in vals):
            return False
        S = self.S
        values = [v for _, vals, _ in self.series for v in vals]
        ticks = nice_ticks(min(values), max(values))
        lo, hi = ticks[0], ticks[-1]
        left, right, top, bottom = S(self.PAD_L), w - S(self.PAD_R), S(self.PAD_T), h - S(self.PAD_B)
        y_of = lambda v: bottom - (v - lo) / (hi - lo) * (bottom - top)
        for t in ticks:
            y = y_of(t)
            self.create_line(left, y, right, y, fill=C("BORDER") if t == 0 else mix(C("PANEL"), C("BORDER"), 0.5))
            self.create_text(left - S(8), y, text=self.fmt(t), anchor="e", fill=C("MUTED"), font=self.font(9))
        if len(self.series) > 1:
            self.legend([(name, color) for name, _, color in self.series], w)

        n, k = len(self.labels), len(self.series)
        slot = (right - left) / n
        bar = max(1.0, min(S(28), (slot * 0.72 - S(2) * (k - 1)) / k))
        group = bar * k + S(2) * (k - 1)
        zero = y_of(0)
        self._bars = {}
        # thin out the labels so they never overlap
        label_w = max(self.measure(l) for l in self.labels)
        every = max(1, math.ceil((label_w + S(10)) / slot))
        for i, label in enumerate(self.labels):
            cx = left + slot * (i + 0.5)
            band = self.create_rectangle(left + slot * i + 1, top, left + slot * (i + 1) - 1, bottom,
                                         fill=C("PANEL"), width=0)
            self.tag_lower(band)
            ids = []
            for j, (_, vals, color) in enumerate(self.series):
                v = vals[i]
                if not v:
                    continue
                x0 = cx - group / 2 + j * (bar + S(2))
                y = y_of(v)
                ids.append(self.create_rectangle(x0, min(y, zero), x0 + bar, max(y, zero), fill=color, width=0))
                if len(self.series) == 1 and len(self.labels) <= 14 and min(y, zero) >= S(14):
                    self.create_text(x0 + bar / 2, min(y, zero) - S(4), text=self.fmt(v), anchor="s",
                                     fill=C("MUTED"), font=self.font(8))
            if i % every == 0:
                self.create_text(cx, bottom + S(8), text=label, anchor="n", fill=C("MUTED"), font=self.font(9))
            tip = self.tips(i) if self.tips else [label] + [f"{name}: {self.fmt(vals[i])}" for name, vals, _ in self.series]
            click = (lambda i=i: self.on_click(i)) if self.on_click else None
            hit = (left + slot * i, top, left + slot * (i + 1), bottom, tip, click, i)
            self.hits.append(hit)
            self._bars[i] = band
        return True

    def _highlight(self, hit, on):
        band = self._bars.get(hit[6])
        if band:
            self.itemconfig(band, fill=C("PANEL_2") if on else C("PANEL"))


class RankChart(Chart):
    """Horizontal bars, biggest first, with the label on the left and the value at the end."""

    def set(self, rows, money=True, color=None, on_click=None, tips=None, fmt=None):
        """rows: [(label, value)]. on_click(i) / tips(i) take the row's index. fmt(value) -> the
        text at the end of each bar (default: money or a plain number)."""
        self.rows, self.money, self.color, self.fmt_value = rows, money, color, fmt
        self.on_click, self.tips = on_click, tips
        self.redraw()

    def _draw(self, w, h):
        rows = [r for r in getattr(self, "rows", []) if r[1]]
        if not rows:
            return False
        S = self.S
        color = self.color or C("TEAL")
        row_h = S(34)
        fit = max(1, int((h - S(12)) / row_h))
        total_rows = len(rows)
        rows = rows[:fit]
        label_w = min(S(240), max(self.measure(r[0], 10) for r in rows) + S(4))
        left, right = S(8) + label_w + S(10), w - S(90)
        top = S(6)
        biggest = max(r[1] for r in rows)
        fmt = getattr(self, "fmt_value", None) or (core.fmt_money if self.money else (lambda v: f"{v:,.0f}"))
        self._bars = {}
        for i, (label, value) in enumerate(rows):
            y = top + i * row_h
            band = self.create_rectangle(0, y, w, y + row_h, fill=C("PANEL"), width=0)
            shown = label if len(label) <= 32 else label[:31] + "…"
            self.create_text(left - S(10), y + row_h / 2, text=shown, anchor="e", fill=C("TEXT"), font=self.font(10))
            x1 = left + max(S(3), (right - left) * value / biggest)
            self.create_rectangle(left, y + S(8), x1, y + row_h - S(8), fill=color, width=0)
            self.create_text(x1 + S(8), y + row_h / 2, text=fmt(value), anchor="w", fill=C("MUTED"),
                             font=self.font(10, True))
            tip = self.tips(i) if self.tips else [label, fmt(value)]
            click = (lambda i=i: self.on_click(i)) if self.on_click else None
            self.hits.append((0, y, w, y + row_h, tip, click, i))
            self._bars[i] = band
        if total_rows > len(rows):
            self.create_text(w - S(10), h - S(6), text=f"+{total_rows - len(rows)} more",
                             anchor="se", fill=C("MUTED"), font=self.font(9))
        return True

    def _highlight(self, hit, on):
        band = self._bars.get(hit[6])
        if band:
            self.itemconfig(band, fill=C("PANEL_2") if on else C("PANEL"))


class HeatChart(Chart):
    """A weekday-by-hour grid; the darker the cell, the busier."""

    def set(self, counts, hours, unit="sale"):
        """counts: {(weekday 0-6, hour): n}. hours: the hours to show, e.g. range(8, 20)."""
        self.counts, self.hours, self.unit = counts, list(hours), unit
        self.redraw()

    def _draw(self, w, h):
        counts = getattr(self, "counts", None)
        if not counts:
            return False
        S = self.S
        left, top, right, bottom = S(52), S(26), w - S(18), h - S(10)
        cw = (right - left) / len(self.hours)
        ch = (bottom - top) / 7
        biggest = max(counts.values())
        base, full = C("PANEL_2"), C("TEAL")
        for j, hr in enumerate(self.hours):
            if len(self.hours) <= 14 or j % 2 == 0:
                self.create_text(left + cw * (j + 0.5), top - S(10), text=f"{hr:02d}:00", fill=C("MUTED"),
                                 font=self.font(9))
        self._cells = {}
        for d in range(7):
            y = top + ch * d
            self.create_text(left - S(10), y + ch / 2, text=WEEKDAYS[d], anchor="e", fill=C("MUTED"),
                             font=self.font(9, True))
            for j, hr in enumerate(self.hours):
                n = counts.get((d, hr), 0)
                fill = mix(base, full, 0.15 + 0.85 * n / biggest) if n else base
                x = left + cw * j
                cell = self.create_rectangle(x + 1, y + 1, x + cw - 1, y + ch - 1, fill=fill, outline=C("PANEL"))
                if n and cw > S(26):
                    self.create_text(x + cw / 2, y + ch / 2, text=str(n), font=self.font(9),
                                     fill="#ffffff" if n / biggest > 0.55 else C("TEXT"))
                tip = [f"{WEEKDAYS[d]}  {hr:02d}:00–{hr + 1:02d}:00", plural(n, self.unit)]
                self.hits.append((x, y, x + cw, y + ch, tip, None, cell))
        return True

    def _highlight(self, hit, on):
        self.itemconfig(hit[6], outline=C("TEXT") if on else C("PANEL"), width=2 if on else 1)


# --------------------------------------------------------------------------
# Shared pieces: stat tiles, segmented buttons, a list of entries
# --------------------------------------------------------------------------

def stat_tile(parent, title, accent, value="", sub="", bg=None, big=17):
    """A figure with a coloured top edge. Returns (value label, sub label)."""
    bg = bg or C("PANEL_2")
    card = tk.Frame(parent, bg=bg)
    tk.Frame(card, bg=accent, height=3).pack(fill="x")
    tk.Label(card, text=title, font=(FONT, 9, "bold"), fg=C("MUTED"), bg=bg, anchor="w").pack(
        fill="x", padx=12, pady=(8, 0))
    val = tk.Label(card, text=value, font=(FONT, big, "bold"), fg=C("TEXT"), bg=bg, anchor="w")
    val.pack(fill="x", padx=12)
    sub_label = tk.Label(card, text=sub, font=(FONT, 9), fg=C("MUTED"), bg=bg, anchor="w")
    sub_label.pack(fill="x", padx=12, pady=(0, 8))
    card.value, card.sub = val, sub_label
    return card


class Segmented(tk.Frame):
    """A row of buttons where one is picked (like tabs, but small)."""

    def __init__(self, master, options, command, color=None):
        super().__init__(master, bg=master["bg"])
        self.command, self.color = command, color or C("TEAL")
        self.buttons = {}
        for key, text in options:
            btn = core.HoverButton(self, text=text, font=(FONT, 9, "bold"), padx=12, pady=5,
                                   command=lambda k=key: self.pick(k))
            btn.pack(side="left", padx=(0, 4))
            self.buttons[key] = btn
        self.value = options[0][0]

    def pick(self, key, notify=True):
        self.value = key
        for k, btn in self.buttons.items():
            if k == key:
                btn.set_colors(self.color, self.color, "#ffffff")
            else:
                btn.set_colors(C("GREY_BTN"), C("GREY_HOVER"), C("TEXT"))
        if notify:
            self.command(key)


ENTRY_KINDS = {
    core.TYPE_SALE: ("Token sale", "GREEN"), core.TYPE_VOID: ("Void", "RED"),
    core.TYPE_FREE_TOKEN: ("Free token", "ORANGE"),
    core.TYPE_PETTY: ("Petty cash out", "PURPLE"), core.TYPE_PETTY_SETTLE: ("Petty cash receipt handed in", "PURPLE"),
    core.TYPE_NOSALE: ("Drawer opened", "AMBER"), core.TYPE_COUNT: ("Cash counted", "AMBER"),
    core.TYPE_BANKED: ("Banked", "TEAL"), core.TYPE_KEPT: ("Kept in the drawer", "TEAL"),
    core.TYPE_STOCK_IN: ("Tokens delivered", "TEAL"), core.TYPE_STOCK_COUNT: ("Tokens counted", "AMBER"),
    core.TYPE_ACCEPTED: ("Log accepted by an admin", "TAMPERED_FG"),
}


def entry_kind(rec):
    title, color = ENTRY_KINDS.get(rec["type"], (rec["type"].title(), "GREY_BTN"))
    return title, C(color)


def entry_card(app, rec):
    """(title, lines, badge, colour, faded) describing one log entry as a card."""
    kind, color = entry_kind(rec)
    voided = rec["receipt"] in app.voided_receipts()
    if rec["type"] in (core.TYPE_SALE, core.TYPE_FREE_TOKEN):
        title = f"Flat {rec['flat']}  ·  {rec['name']}" if rec["flat"] else kind
        detail = core.describe_items(rec["wash"], rec["dry"])
    elif rec["type"] in core.STOCK_TYPES:
        title, detail = kind, core.describe_items(abs(rec["wash"]), abs(rec["dry"])) if rec["type"] == core.TYPE_STOCK_IN \
            else rec["notes"]
    else:
        title, detail = kind, rec["notes"]
    when = f"#{rec['receipt']}  ·  {core.friendly_date(rec['dt'])} {rec['dt']:%H:%M}  ·  {rec['staff']}"
    if voided:
        badge = "Voided"
    elif core.is_free_token(rec):
        badge = "Free" if rec["type"] == core.TYPE_FREE_TOKEN else "Void"
    elif rec["type"] in (core.TYPE_NOSALE,) + core.STOCK_TYPES + (core.TYPE_ACCEPTED,):
        badge = {core.TYPE_NOSALE: "No sale", core.TYPE_STOCK_IN: "Stock in", core.TYPE_STOCK_COUNT: "Stock count",
                 core.TYPE_ACCEPTED: "Accepted"}[rec["type"]]
    else:
        badge = ("+" if rec["total"] > 0 else "") + core.fmt_money(rec["total"])
    return title, (detail, when), badge, (C("DIM") if voided else color), voided


class EntryListWindow(core.Dialog):
    """A list of log entries (e.g. one day, or one kind of petty cash); tap one twice (or press
    Details) to see everything about it."""

    def __init__(self, parent, app, title, sub, records):
        super().__init__(parent, title, resizable=True)
        self.app = app
        S = app.S
        self.geometry(f"{S(820)}x{S(640)}")
        self.minsize(S(640), S(420))
        self.heading(title, sub)
        table = tk.Frame(self.body, bg=C("PANEL"))
        foot = tk.Frame(self.body, bg=C("PANEL"))
        foot.pack(side="bottom", fill="x", pady=(14, 0))
        core.HoverButton(foot, text="Close", command=self.cancel).pack(side="right")
        core.HoverButton(foot, text="Details", bg="primary", font=(FONT, 10, "bold"),
                         command=self.open).pack(side="left")
        table.pack(fill="both", expand=True, pady=(16, 0))
        self.cards = core.CardList(table, app, on_open=self.open, tap_again_opens=True)
        self.cards.pack(fill="both", expand=True)
        self.by_id = {}
        for rec in reversed(records):
            title, lines, badge, color, faded = entry_card(app, rec)
            self.cards.add(rec["receipt"], title, lines, badge, color, quiet=faded, faded=faded,
                           flagged=rec["tampered"])
            self.by_id[str(rec["receipt"])] = rec
        self.cards.finish()
        if not records:
            tk.Label(table, text="Nothing here.", font=(FONT, 11), fg=C("MUTED"), bg=C("PANEL")).place(
                relx=0.5, rely=0.5, anchor="center")

    def open(self):
        sel = self.cards.selection()
        if not sel:
            messagebox.showinfo("Details", "Tap an entry first.", parent=self)
            return
        EntryDetails(self, self.app, int(sel[0].split("-")[0])).show()


# --------------------------------------------------------------------------
# Details window
# --------------------------------------------------------------------------

class DetailsBase(core.Dialog):
    """Layout shared by the details windows: a header with the amount and a status chip, then
    sections of label/value rows, links to related entries, and buttons along the bottom."""

    def __init__(self, parent, app, title):
        super().__init__(parent, title, resizable=True)
        self.app = app
        S = app.S
        self.geometry(f"{S(640)}x{S(720)}")
        self.minsize(S(560), S(460))
        self.foot = tk.Frame(self.body, bg=C("PANEL"))
        self.foot.pack(side="bottom", fill="x", pady=(14, 0))
        core.HoverButton(self.foot, text="Close", command=self.cancel).pack(side="right")
        # the content scrolls (a long petty cash entry with photos can be taller than the screen)
        outer = tk.Frame(self.body, bg=C("PANEL"))
        outer.pack(fill="both", expand=True)
        if not hasattr(core, "S"):
            core.S = S
        canvas = tk.Canvas(outer, bg=C("PANEL"), highlightthickness=0, bd=0, yscrollincrement=core.S(20))
        sb = core.ttk.Scrollbar(outer, orient="vertical", command=canvas.yview)
        canvas.configure(yscrollcommand=sb.set)
        canvas.pack(side="left", fill="both", expand=True)
        self.page = tk.Frame(canvas, bg=C("PANEL"))
        win = canvas.create_window(0, 0, window=self.page, anchor="nw")
        core.enable_drag_scroll(canvas)

        def fit(_e=None):
            canvas.configure(scrollregion=canvas.bbox("all"))
            needs = self.page.winfo_reqheight() > canvas.winfo_height()
            if needs and not sb.winfo_ismapped():
                sb.pack(side="right", fill="y")
            elif not needs and sb.winfo_ismapped():
                sb.pack_forget()

        self.page.bind("<Configure>", fit)
        canvas.bind("<Configure>", lambda e: (canvas.itemconfigure(win, width=e.width), fit()))
        prev_wheel = self.bind_all("<MouseWheel>")

        def _on_wheel(e):
            if canvas.winfo_exists():
                canvas.yview_scroll(int(-e.delta / 120) * 2, "units")

        def _restore_wheel(e):
            if e.widget is self:
                if prev_wheel:
                    self.app.bind_all("<MouseWheel>", prev_wheel)
                else:
                    canvas.unbind_all("<MouseWheel>")

        canvas.bind_all("<MouseWheel>", _on_wheel)
        self.bind("<Enter>", lambda e: canvas.winfo_exists() and canvas.bind_all("<MouseWheel>", _on_wheel))
        self.bind("<Destroy>", _restore_wheel, add="+")
        self._photos = []

    # ---- building blocks -------------------------------------------------
    def header(self, kicker, title, amount="", amount_color=None, chip="", chip_color=None, sub=""):
        S = self.app.S
        top = tk.Frame(self.page, bg=C("PANEL"))
        top.pack(fill="x")
        left = tk.Frame(top, bg=C("PANEL"))
        left.pack(side="left", fill="x", expand=True)
        tk.Label(left, text=kicker, font=(FONT, 10, "bold"), fg=C("MUTED"), bg=C("PANEL"),
                 anchor="w").pack(fill="x")
        tk.Label(left, text=title, font=(FONT, 17, "bold"), fg=C("TEXT"), bg=C("PANEL"), anchor="w",
                 justify="left", wraplength=S(380)).pack(fill="x")
        if sub:
            tk.Label(left, text=sub, font=(FONT, 10), fg=C("MUTED"), bg=C("PANEL"), anchor="w").pack(fill="x")
        right = tk.Frame(top, bg=C("PANEL"))
        right.pack(side="right", anchor="n")
        if amount:
            tk.Label(right, text=amount, font=(FONT, 22, "bold"), fg=amount_color or C("TEXT"),
                     bg=C("PANEL"), anchor="e").pack(anchor="e")
        if chip:
            color = chip_color or C("MUTED")
            tk.Label(right, text=chip, font=(FONT, 9, "bold"), fg=color, bg=core.mix(C("PANEL"), color, 0.2),
                     padx=S(10), pady=S(3)).pack(anchor="e", pady=(S(4), 0))

    def banner(self, text, fg=None, bg=None):
        tk.Label(self.page, text=text, font=(FONT, 10, "bold"), fg=fg or C("TAMPERED_FG"),
                 bg=bg or C("TAMPERED_BG"), anchor="w", justify="left", wraplength=self.app.S(540),
                 padx=12, pady=8).pack(fill="x", pady=(self.app.S(12), 0))

    def section(self, title):
        S = self.app.S
        tk.Label(self.page, text=title, font=(FONT, 10, "bold"), fg=C("MUTED"), bg=C("PANEL"),
                 anchor="w").pack(fill="x", pady=(S(18), S(4)))
        holder = uikit.Card(self.page, self.app, fill=C("PANEL_2"), radius=12, pad=0, shadow=False)
        holder.pack(fill="x")
        box = holder.inner
        box.columnconfigure(1, weight=1)
        box.rows = 0
        return box

    def row(self, box, label, value, color=None, bold=False):
        if value in (None, ""):
            return
        S = self.app.S
        r = box.rows
        tk.Label(box, text=label, font=(FONT, 10), fg=C("MUTED"), bg=C("PANEL_2"), anchor="nw").grid(
            row=r, column=0, sticky="nw", padx=(S(14), S(16)), pady=(S(9) if r == 0 else S(4), S(4)))
        tk.Label(box, text=value, font=(FONT, 10, "bold" if bold else "normal"), fg=color or C("TEXT"),
                 bg=C("PANEL_2"), anchor="w", justify="left", wraplength=S(380)).grid(
            row=r, column=1, sticky="w", padx=(0, S(14)), pady=(S(9) if r == 0 else S(4), S(4)))
        box.rows += 1

    def end_rows(self, box):
        tk.Frame(box, bg=C("PANEL_2"), height=self.app.S(6)).grid(row=box.rows, column=0, columnspan=2)

    def timeline(self, steps):
        """steps: [(done, title, detail)] drawn as a vertical line of dots."""
        S = self.app.S
        holder = uikit.Card(self.page, self.app, fill=C("PANEL_2"), radius=12, pad=0, shadow=False)
        holder.pack(fill="x")
        box = holder.inner
        for i, (state, title, detail) in enumerate(steps):
            row = tk.Frame(box, bg=C("PANEL_2"))
            row.pack(fill="x", padx=S(14), pady=(S(10) if i == 0 else S(2), S(10) if i == len(steps) - 1 else S(2)))
            color = {"done": C("GREEN"), "wait": C("AMBER"), "bad": C("RED"), "todo": C("DIM")}[state]
            dot = tk.Canvas(row, width=S(16), height=S(16), bg=C("PANEL_2"), highlightthickness=0)
            dot.create_oval(S(3), S(3), S(13), S(13), fill=color if state != "todo" else C("PANEL_2"),
                            outline=color, width=2)
            dot.pack(side="left", anchor="n", pady=(S(2), 0))
            text = tk.Frame(row, bg=C("PANEL_2"))
            text.pack(side="left", fill="x", expand=True, padx=(S(10), 0))
            tk.Label(text, text=title, font=(FONT, 10, "bold"), fg=C("TEXT") if state != "todo" else C("MUTED"),
                     bg=C("PANEL_2"), anchor="w").pack(fill="x")
            if detail:
                tk.Label(text, text=detail, font=(FONT, 9), fg=C("MUTED"), bg=C("PANEL_2"), anchor="w",
                         justify="left", wraplength=S(460)).pack(fill="x")

    def link(self, box, text, command):
        S = self.app.S
        lab = tk.Label(box, text=text + "  ›", font=(FONT, 10, "underline"), fg=C("TEAL"), bg=C("PANEL_2"),
                       cursor="hand2", anchor="w")
        lab.grid(row=box.rows, column=0, columnspan=2, sticky="w", padx=S(14), pady=(S(4), S(4)))
        lab.bind("<Button-1>", lambda e: command())
        box.rows += 1

    def photos(self, paths):
        S = self.app.S
        if not paths:
            return
        holder = uikit.Card(self.page, self.app, fill=C("PANEL_2"), radius=12, pad=0, shadow=False)
        holder.pack(fill="x")
        box = holder.inner
        strip = tk.Frame(box, bg=C("PANEL_2"))
        strip.pack(fill="x", padx=S(12), pady=S(12))
        for i, path in enumerate(paths):
            thumb = None
            if core.Image is not None:
                try:
                    img = core.Image.open(path)
                    img.thumbnail((S(150), S(150)))
                    thumb = core.ImageTk.PhotoImage(img)
                    self._photos.append(thumb)
                except Exception:
                    thumb = None
            if thumb is not None:
                lab = tk.Label(strip, image=thumb, bg=C("PANEL_2"), cursor="hand2", bd=0)
            else:
                lab = tk.Label(strip, text=f"Photo {i + 1}", font=(FONT, 10, "underline"), fg=C("TEAL"),
                               bg=C("PANEL_2"), cursor="hand2")
            lab.grid(row=i // 3, column=i % 3, padx=(0, S(10)), pady=(0, S(10)), sticky="nw")
            lab.bind("<Button-1>", lambda e, p=path: os.startfile(p))
        tk.Label(box, text="Tap a photo to open it full size.", font=(FONT, 9), fg=C("DIM"), bg=C("PANEL_2"),
                 anchor="w").pack(fill="x", padx=S(12), pady=(0, S(10)))

    def button(self, text, command, primary=False, danger=False):
        core.HoverButton(self.foot, text=text, bg="danger" if danger else "primary" if primary else None,
                         font=(FONT, 10, "bold"), command=command).pack(side="left", padx=(0, 6))

    def then(self, action):
        """Closes this window, then runs action (so its own dialogs aren't stacked on this one)."""
        def run():
            self.close()
            action()
        return run


def when(dt):
    return f"{dt:%a %d %b %Y, %H:%M}"


class EntryDetails(DetailsBase):
    """Everything about one laundry or drawer log entry. actions: show the buttons that change
    things (void, hand in a receipt); off when opened from Reports, which is for looking only."""

    def __init__(self, parent, app, receipt, actions=None):
        rec = next((r for r in app.records if r["receipt"] == receipt), None)
        super().__init__(parent, app, f"#{receipt}")
        self.rec = rec
        self.actions = (parent is app or isinstance(parent, core.App)) if actions is None else actions
        if rec is None:
            self.header("Not found", f"Entry #{receipt} is not in the log")
            return
        records = app.records
        self.voids = {r["ref"]: r for r in records if r["type"] == core.TYPE_VOID and r["ref"] is not None}
        self.by_receipt = {r["receipt"]: r for r in records}
        self.balance = self._balance_after(rec)
        kind, color = entry_kind(rec)
        builder = {
            core.TYPE_SALE: self._sale, core.TYPE_FREE_TOKEN: self._free_token, core.TYPE_VOID: self._void,
            core.TYPE_PETTY: self._petty,
            core.TYPE_PETTY_SETTLE: self._settle, core.TYPE_BANKED: self._banked, core.TYPE_KEPT: self._kept,
            core.TYPE_COUNT: self._count, core.TYPE_NOSALE: self._nosale,
        }.get(rec["type"], self._other)
        builder(rec, kind, color)
        self._recorded(rec)

    # ---- facts every entry has -------------------------------------------
    def _balance_after(self, target):
        balance = 0
        for r in self.app.records:
            if r["type"] in (core.TYPE_ACCEPTED,) + core.STOCK_TYPES:
                continue
            balance = 0 if r["type"] == core.TYPE_BANKED else balance + r["total"]
            if r is target:
                return balance
        return None

    def _recorded(self, rec):
        if rec["tampered"]:
            self.banner("This entry was changed, added or removed outside the app. Check it against the "
                        "paper records before relying on it.")
        box = self.section("Recorded")
        self.row(box, "Log number", f"#{rec['receipt']}")
        self.row(box, "Date and time", when(rec["dt"]))
        self.row(box, "Staff", rec["staff"])
        if rec["type"] not in (core.TYPE_ACCEPTED,) + core.STOCK_TYPES and not core.is_free_token(rec) \
                and self.balance is not None:
            self.row(box, "Drawer after this", core.fmt_money(self.balance))
        self.end_rows(box)

    def _voided_by(self, rec):
        void = self.voids.get(rec["receipt"])
        if void is None:
            return None
        reason = void["notes"].split(": ", 1)[1] if ": " in void["notes"] else void["notes"]
        return void, reason

    def _void_button(self, rec):
        if self.actions and rec["receipt"] not in self.voids:
            self.button("Void…", self.then(lambda: self.app.void_selected((str(rec["receipt"]),))), danger=True)

    # ---- one builder per kind --------------------------------------------
    def _sale(self, rec, kind, color):
        voided = self._voided_by(rec)
        self.header(kind, f"Flat {rec['flat']}" + (f"  ·  {rec['name']}" if rec["name"] else ""),
                    core.fmt_money(rec["total"]), C("DIM") if voided else C("TEXT"),
                    "Voided" if voided else "Paid", C("RED") if voided else C("GREEN"),
                    sub=f"{rec['dt']:%A %d %B %Y}  ·  {rec['dt']:%H:%M}")
        box = self.section("Sale")
        self.row(box, "Washing tokens", str(rec["wash"]) if rec["wash"] else "")
        self.row(box, "Dryer tokens", str(rec["dry"]) if rec["dry"] else "")
        self.row(box, "Total", core.fmt_money(rec["total"]), bold=True)
        m = re.match(r"Cash given (£[\d,.]+), change (£[\d,.]+)", rec["notes"])
        if m:
            self.row(box, "Cash given", m.group(1))
            self.row(box, "Change", m.group(2))
        elif rec["notes"]:
            self.row(box, "Notes", rec["notes"])
        self.end_rows(box)
        self._voided_section(voided)
        if rec["flat"]:
            self._flat_context(rec)
            self.button("Flat history", lambda: core.TenantHistoryWindow(self, self.app, rec["flat"]).show())
        self._void_button(rec)

    def _voided_section(self, voided):
        if voided:
            void, reason = voided
            box = self.section("Voided")
            self.row(box, "Reason", reason)
            self.row(box, "By", f"{void['staff']}, {when(void['dt'])}")
            self.link(box, f"Open void #{void['receipt']}", lambda: self._open(void["receipt"]))
            self.end_rows(box)

    def _free_token(self, rec, kind, color):
        voided = self._voided_by(rec)
        self.header(kind, f"Flat {rec['flat']}" + (f"  ·  {rec['name']}" if rec["name"] else ""),
                    "Free", C("DIM") if voided else C("TEXT"),
                    "Voided" if voided else "", C("RED") if voided else None,
                    sub=f"{rec['dt']:%A %d %B %Y}  ·  {rec['dt']:%H:%M}")
        box = self.section("Free token")
        self.row(box, "Tokens given", core.describe_items(rec["wash"], rec["dry"]))
        self.row(box, "Why", rec["notes"])
        self.end_rows(box)
        self._voided_section(voided)
        self.button("Flat history", lambda: core.TenantHistoryWindow(self, self.app, rec["flat"]).show())
        self._void_button(rec)

    def _flat_context(self, rec):
        voided = self.app.voided_receipts()
        sales = [r for r in self.app.records if r["type"] == core.TYPE_SALE and r["flat"] == rec["flat"]
                 and r["receipt"] not in voided]
        if not sales:
            return
        month = rec["dt"].date().replace(day=1)
        in_month = [r for r in sales if r["dt"].date() >= month and r["dt"].date().month == month.month
                    and r["dt"].date().year == month.year]
        before = [r for r in sales if r["receipt"] < rec["receipt"]]
        box = self.section(f"Flat {rec['flat']}")
        self.row(box, f"In {month:%B %Y}", f"{plural(len(in_month), 'purchase')}, "
                                           f"{core.fmt_money(sum(r['total'] for r in in_month))}")
        self.row(box, "All time", f"{plural(len(sales), 'purchase')}, {core.fmt_money(sum(r['total'] for r in sales))}")
        if before:
            gap = (rec["dt"].date() - before[-1]["dt"].date()).days
            self.row(box, "Previous purchase", f"{core.friendly_date(before[-1]['dt'])} "
                                               f"({'same day' if gap == 0 else plural(gap, 'day') + ' before'})")
        self.end_rows(box)

    def _void(self, rec, kind, color):
        target = self.by_receipt.get(rec["ref"])
        reason = rec["notes"].split(": ", 1)[1] if ": " in rec["notes"] else rec["notes"]
        what = ("petty cash" if target and target["type"] in (core.TYPE_PETTY, core.TYPE_PETTY_SETTLE) else
                "free token" if core.is_free_token(rec) else "sale")
        self.header(kind, f"Void of {what} #{rec['ref']}", core.fmt_money(rec["total"]), C("RED"),
                    sub=f"{rec['dt']:%A %d %B %Y}  ·  {rec['dt']:%H:%M}")
        box = self.section("Why")
        self.row(box, "Reason", reason)
        self.row(box, "Approved by", rec["staff"])
        self.end_rows(box)
        if target:
            box = self.section("What was voided")
            t_kind, _ = entry_kind(target)
            self.row(box, "Entry", f"{t_kind} #{target['receipt']}, {when(target['dt'])}")
            if target["type"] in (core.TYPE_SALE, core.TYPE_FREE_TOKEN):
                self.row(box, "Flat", f"{target['flat']}  ·  {target['name']}")
                self.row(box, "Items", core.describe_items(target["wash"], target["dry"]))
            else:
                self.row(box, "For", target["notes"])
            self.row(box, "Amount", core.fmt_money(target["total"]))
            self.row(box, "Taken by", target["staff"])
            self.link(box, f"Open #{target['receipt']}", lambda: self._open(target["receipt"]))
            self.end_rows(box)

    def _petty(self, rec, kind, color, focus_settle=None):
        a = core.petty_advances(self.app.records).get(rec["receipt"], {"settled": None, "voided": False})
        settled, voided = a["settled"], a["voided"]
        taken = -rec["total"]
        today = date.today()
        if voided:
            chip, chip_color = "Voided", C("RED")
        elif settled is None:
            days = (today - rec["dt"].date()).days
            chip, chip_color = (f"Waiting {plural(days, 'day')}" if days else "Waiting for receipt"), C("AMBER")
        else:
            chip, chip_color = "Receipt handed in", C("GREEN")
        self.header("Petty cash", rec["notes"] or "Petty cash", core.fmt_money(taken),
                    C("DIM") if voided else C("TEXT"), chip, chip_color,
                    sub=f"Group: {petty_group(rec['notes'])}")
        if not voided and settled is None and (today - rec["dt"].date()).days > 7:
            self.banner(f"Taken {plural((today - rec['dt'].date()).days, 'day')} ago and the receipt hasn't been "
                        "handed in yet.", fg=C("AMBER"), bg=C("PANEL_2"))

        tk.Label(self.page, text="Progress", font=(FONT, 10, "bold"), fg=C("MUTED"), bg=C("PANEL"),
                 anchor="w").pack(fill="x", pady=(self.app.S(18), self.app.S(4)))
        steps = [("done", f"Taken: {core.fmt_money(taken)}", f"by {rec['staff']}, {when(rec['dt'])}")]
        if voided:
            void, reason = self._voided_by(rec)
            steps.append(("bad", "Voided", f"by {void['staff']}, {when(void['dt'])} · {reason}"))
        elif settled is None:
            steps.append(("wait", "Receipt and change", "Not handed in yet"))
        else:
            back = settled["total"]
            spent = taken - back
            open_for = (settled["dt"].date() - rec["dt"].date()).days
            outcome = (f"{core.fmt_money(back)} change put back" if back > 0 else
                       f"{core.fmt_money(-back)} more paid out" if back < 0 else "no change")
            steps.append(("done", f"Receipt handed in: spent {core.fmt_money(spent)}",
                          f"by {settled['staff']}, {when(settled['dt'])} · {outcome} · "
                          f"{'same day' if open_for == 0 else plural(open_for, 'day') + ' later'}"))
        self.timeline(steps)

        if settled is not None:
            box = self.section("Money")
            back = settled["total"]
            self.row(box, "Taken", core.fmt_money(taken))
            self.row(box, "Spent", core.fmt_money(taken - back), bold=True)
            self.row(box, "Change back" if back >= 0 else "Paid out on top", core.fmt_money(abs(back)))
            self.end_rows(box)
            shops = settle_receipts(settled["notes"])
            if shops:
                box = self.section(f"Receipts ({len(shops)})")
                for shop, pence in shops:
                    self.row(box, shop, core.fmt_money(pence))
                self.end_rows(box)
            photos = core.petty_photos(settled)
            if photos:
                tk.Label(self.page, text=f"RECEIPT PHOTOS ({len(photos)})", font=(FONT, 9, "bold"), fg=C("MUTED"),
                         bg=C("PANEL"), anchor="w").pack(fill="x", pady=(self.app.S(18), self.app.S(4)))
                self.photos(photos)
                self.button("Open photos folder", lambda: os.startfile(os.path.dirname(photos[0])))
            box = self.section("Linked entries")
            self.link(box, f"Receipt hand-in #{settled['receipt']}", lambda: self._open(settled["receipt"]))
            self.end_rows(box)
        if self.actions and not voided and settled is None:
            self.button("Hand in receipt…", self.then(lambda: self.app.settle_petty(rec)), primary=True)
        if not settled:
            self._void_button(rec)

    def _settle(self, rec, kind, color):
        advance = self.by_receipt.get(rec["ref"])
        voided = self._voided_by(rec)
        if voided:
            void, reason = voided
            self.header(kind, f"For petty cash #{rec['ref']}", core.fmt_money(rec["total"]), C("DIM"),
                        "Voided", C("RED"))
            box = self.section("Voided")
            self.row(box, "Reason", reason)
            self.row(box, "By", f"{void['staff']}, {when(void['dt'])}")
            self.end_rows(box)
            shops = settle_receipts(rec["notes"])
            if shops:
                box = self.section("Receipts it listed")
                for shop, pence in shops:
                    self.row(box, shop, core.fmt_money(pence))
                self.end_rows(box)
        elif advance is not None:
            self._petty(advance, *entry_kind(advance))
            self.balance = self._balance_after(rec)
            self._void_button(rec)
            return
        else:
            self.header(kind, rec["notes"], core.fmt_money(rec["total"]))
        if advance is not None:
            box = self.section("Linked entries")
            self.link(box, f"Petty cash #{advance['receipt']}", lambda: self._open(advance["receipt"]))
            self.end_rows(box)

    def _banking(self, banked_rec):
        return next((b for b in core.bankings(self.app.records) if b["rec"] is banked_rec), None)

    def _banked(self, rec, kind, color):
        b = self._banking(rec)
        diff = b["difference"] if b else 0
        chip, chip_color = ("Matched", C("GREEN")) if not diff else \
            (f"{'Over' if diff > 0 else 'Short'} {core.fmt_money(abs(diff))}", C("AMBER") if diff > 0 else C("RED"))
        self.header("Banked", f"Banking T{rec['receipt']}", core.fmt_money(-rec["total"]), C("TEXT"), chip, chip_color,
                    sub=f"{rec['dt']:%A %d %B %Y}  ·  {rec['dt']:%H:%M}")
        if b is None:
            return
        box = self.section("Count")
        self.row(box, "Should have been", core.fmt_money(b["expected"]))
        self.row(box, "Counted", core.fmt_money(b["counted"]))
        self.row(box, "Difference", "none" if not diff else f"{'over' if diff > 0 else 'short'} "
                                                             f"{core.fmt_money(abs(diff))}",
                 color=None if not diff else C("AMBER") if diff > 0 else C("RED"), bold=bool(diff))
        self.row(box, "Paid into the bank", core.fmt_money(b["paid"]), bold=True)
        self.row(box, "Kept in the drawer", core.fmt_money(b["kept"]) if b["kept"] else "")
        self.row(box, "Paying-in slip", b["slip"] or "no reference")
        self.end_rows(box)

        rows = b["rows"]
        petty = self.app.petty_receipts()
        s = core.summarise(rows, petty)
        box = self.section("What it covered")
        if rows:
            self.row(box, "Period", f"{rows[0]['dt']:%d/%m/%Y} to {rec['dt']:%d/%m/%Y}")
        self.row(box, "Token sales", f"{plural(s['sales'], 'sale')}, {core.fmt_money(s['total'])}")
        self.row(box, "Tokens", core.describe_items(s["wash"], s["dry"]))
        self.row(box, "Petty cash", core.fmt_money(s["petty"]) if s["petty"] else "none")
        kept_before = sum(r["total"] for r in rows if r["type"] == core.TYPE_KEPT)
        self.row(box, "Float from last time", core.fmt_money(kept_before) if kept_before else "")
        counts = sum(r["total"] for r in rows if r["type"] == core.TYPE_COUNT)
        self.row(box, "Count corrections", core.fmt_money(counts) if counts else "")
        self.link(box, f"Show all {plural(len(rows), 'entry', 'entries')}", lambda: EntryListWindow(
            self, self.app, f"Banking T{rec['receipt']}", "Everything this banking covered, newest first.",
            rows).show())
        self.end_rows(box)
        self.button("Banking sheet", lambda: self.app.print_token_banking(rec["receipt"], keep=False, parent=self),
                    primary=True)

    def _kept(self, rec, kind, color):
        self.header(kind, "Float left in the drawer", core.fmt_money(rec["total"]),
                    sub=f"{rec['dt']:%A %d %B %Y}  ·  {rec['dt']:%H:%M}")
        banked = next((r for r in reversed(self.app.records) if r["type"] == core.TYPE_BANKED
                       and r["receipt"] < rec["receipt"]), None)
        box = self.section("Linked entries")
        self.row(box, "Notes", rec["notes"])
        if banked:
            self.link(box, f"Banking T{banked['receipt']}", lambda: self._open(banked["receipt"]))
        self.end_rows(box)

    def _count(self, rec, kind, color):
        diff = rec["total"]
        m = re.match(r"Counted (£[\d,.]+), expected (£[\d,.]+)", rec["notes"])
        extra = rec["notes"].split(" · ", 1)[1] if " · " in rec["notes"] else ""
        chip, chip_color = ("Correct", C("GREEN")) if not diff else \
            (f"{'Over' if diff > 0 else 'Short'} {core.fmt_money(abs(diff))}", C("AMBER") if diff > 0 else C("RED"))
        self.header(kind, m.group(1) if m else "Drawer counted", "", None, chip, chip_color,
                    sub=f"{rec['dt']:%A %d %B %Y}  ·  {rec['dt']:%H:%M}")
        box = self.section("Count")
        if m:
            self.row(box, "Expected", m.group(2))
            self.row(box, "Counted", m.group(1), bold=True)
        self.row(box, "Difference", "none" if not diff else ("+" if diff > 0 else "") + core.fmt_money(diff),
                 color=None if not diff else C("AMBER") if diff > 0 else C("RED"))
        self.row(box, "Note", extra)
        self.end_rows(box)

    def _nosale(self, rec, kind, color):
        self.header(kind, "No sale", "", None, "No sale", C("AMBER"),
                    sub=f"{rec['dt']:%A %d %B %Y}  ·  {rec['dt']:%H:%M}")
        box = self.section("Why")
        self.row(box, "Reason", rec["notes"] or "none given")
        self.end_rows(box)
        m = re.search(r"rent receipt (\d+)", rec["notes"])
        if m:
            p = self.app.rent.payments().get(int(m.group(1)))
            if p:
                box = self.section("Linked entries")
                self.link(box, f"Rent receipt {p['receipt']}  ·  {p['name']}",
                          lambda: RentDetails(self, self.app, p["receipt"]).show())
                self.end_rows(box)

    def _other(self, rec, kind, color):
        sub = f"{rec['dt']:%A %d %B %Y}  ·  {rec['dt']:%H:%M}"
        if rec["type"] in core.STOCK_TYPES:
            self.header("Token stock", kind, "", None, sub=sub)
            box = self.section("Tokens" if rec["type"] == core.TYPE_STOCK_IN else "Difference from expected")
            sign = (lambda q: ("+" if q > 0 else "") + str(q)) if rec["type"] == core.TYPE_STOCK_COUNT else str
            self.row(box, "Washing", sign(rec["wash"]))
            self.row(box, "Dryer", sign(rec["dry"]))
            self.row(box, "Notes", rec["notes"])
            self.end_rows(box)
        else:
            self.header(kind, kind, core.fmt_money(rec["total"]) if rec["total"] else "", sub=sub)
            box = self.section("Notes")
            self.row(box, "Notes", rec["notes"] or "none")
            self.end_rows(box)

    def _open(self, receipt):
        EntryDetails(self, self.app, receipt, actions=False).show()


class RentDetails(DetailsBase):
    """Everything about one rent receipt: who paid what for, and where the money is now."""

    def __init__(self, parent, app, receipt):
        super().__init__(parent, app, f"Receipt {receipt}")
        rent = app.rent_module
        store = app.rent
        p = store.payments().get(receipt)
        if p is None:
            self.header("Not found", f"Receipt {receipt} is not in the rent log")
            return
        status = rent.RentStore.status(p)
        chip_color = {rent.S_AWAITING: C("AMBER"), rent.S_IN_SAFE: C("ORANGE"), rent.S_BANKED: C("GREEN"),
                      rent.S_CANCELLED: C("RED")}[status]
        self.header(f"Rent receipt {p['receipt']}", p["name"] or "(no name)", core.fmt_money(p["total"]),
                    C("DIM") if status == rent.S_CANCELLED else C("TEXT"), rent.STATUS_TEXT[status], chip_color,
                    sub=p["address"])
        if p["tampered"]:
            self.banner("This receipt's entries were changed outside the app. Check it against the paper copy.")

        box = self.section("Payment")
        self.row(box, "For", p["kind"] + (f" – {p['details']}" if p["details"] else ""))
        self.row(box, "Cash", core.fmt_money(p["cash"]) if p["cash"] else "")
        self.row(box, "Cheque", core.fmt_money(p["cheque"]) if p["cheque"] else "")
        self.row(box, "Total", core.fmt_money(p["total"]), bold=True)
        self.row(box, "Tenant ref", p["ref"] or "new tenant (no ref yet)")
        self.row(box, "Notes", p["notes"])
        self.end_rows(box)

        tk.Label(self.page, text="Progress", font=(FONT, 10, "bold"), fg=C("MUTED"), bg=C("PANEL"),
                 anchor="w").pack(fill="x", pady=(app.S(18), app.S(4)))
        steps = [("done", "Taken", f"by {p['taken_by']}, {when(p['dt'])}")]
        if p["cancelled_at"]:
            steps.append(("bad", "Cancelled", f"by {p['cancelled_by']}, {when(p['cancelled_at'])} · {p['cancel_reason']}"))
        else:
            if p["checked_at"]:
                steps.append(("done", "Checked and put in the safe", f"by {p['checked_by']}, {when(p['checked_at'])}"))
            else:
                days = (date.today() - p["dt"].date()).days
                steps.append(("wait", "Checked and put in the safe",
                              "Waiting for a checker" + (f" ({plural(days, 'day')})" if days else "")))
            if p["banked_at"]:
                took = (p["bank_date"] - p["dt"].date()).days if p["bank_date"] else None
                steps.append(("done", f"Banked in {p['deposit']}",
                              f"by {p['banked_by']}, bank date {p['bank_date']:%d/%m/%Y}"
                              + (f" · slip {p['slip']}" if p["slip"] else "")
                              + (f" · {plural(took, 'day')} after it was taken" if took is not None else "")))
            else:
                late = p["checked_at"] and (date.today() - p["dt"].date()).days > store.unbanked_days()
                steps.append(("wait" if p["checked_at"] else "todo", "Banked",
                              "Overdue for banking" if late else "Not banked yet"))
        self.timeline(steps)

        if p["deposit"]:
            d = store.deposits().get(p["deposit"])
            if d:
                box = self.section(f"Deposit {d['deposit']}")
                self.row(box, "Receipts in it", plural(len(d["receipts"]), "receipt"))
                self.row(box, "Deposit total", core.fmt_money(d["total"]))
                self.row(box, "Paying-in slip", d["slip"])
                self.end_rows(box)

        tenant = next((t for t in store.tenants if (p["ref"].lstrip("0") and t["ref"].lstrip("0") == p["ref"].lstrip("0"))
                       or rent.tenant_key(t) == rent.tenant_key(p)), None)
        if tenant:
            pays = [q for q in store.payments_for(tenant) if not q["cancelled_at"]]
            year = [q for q in pays if q["dt"].date() > date.today() - timedelta(days=365)]
            box = self.section("This tenancy")
            self.row(box, "Last 12 months", f"{plural(len(year), 'payment')}, {core.fmt_money(sum(q['total'] for q in year))}")
            self.row(box, "All time", f"{plural(len(pays), 'payment')}, {core.fmt_money(sum(q['total'] for q in pays))}")
            self.end_rows(box)
            self.button("Tenant history", lambda: rent.RentHistoryWindow(app, store, tenant).show())
        self.button("Reprint receipt", lambda: rent.reprint_receipt(p, store.org(), self), primary=True)


# --------------------------------------------------------------------------
# Charts tabs
# --------------------------------------------------------------------------

class ChartsPanel(tk.Frame):
    """A picker of views above one big chart, with a line of plain-English findings under the
    picker. Subclasses define VIEWS and a draw_<key>() for each."""

    VIEWS = ()

    def __init__(self, master, app):
        super().__init__(master, bg=C("PANEL"))
        self.app = app
        S = app.S
        top = tk.Frame(self, bg=C("PANEL"))
        top.pack(fill="x", pady=(S(12), 0))
        self.picker = Segmented(top, self.VIEWS, self.show)
        self.picker.pack(side="left")
        self.finding = tk.Label(self, text="", font=(FONT, 11), fg=C("TEXT"), bg=C("PANEL"), anchor="w",
                                justify="left")
        self.finding.pack(fill="x", pady=(S(12), S(4)))
        self.note = tk.Label(self, text="", font=(FONT, 9), fg=C("DIM"), bg=C("PANEL"), anchor="w", justify="left")
        self.note.pack(fill="x", side="bottom", pady=(S(4), 0))
        self.area = tk.Frame(self, bg=C("PANEL"))
        self.area.pack(fill="both", expand=True)
        self.charts = {}
        self.data = None
        self.picker.pick(self.VIEWS[0][0], notify=False)
        self.finding.bind("<Configure>", lambda e: self.finding.config(wraplength=max(200, e.width - 10)))

    def chart(self, cls):
        """The one chart of this class (kept, so switching views doesn't rebuild widgets)."""
        if cls not in self.charts:
            self.charts[cls] = cls(self.area, self.app)
        for c, w in self.charts.items():
            if c is not cls:
                w.pack_forget()
        w = self.charts[cls]
        if not w.winfo_ismapped():
            w.pack(fill="both", expand=True)
        return w

    def update_data(self, **data):
        self.data = data
        self.show(self.picker.value)

    def show(self, key):
        if self.data is None:
            return
        self.note.config(text="")
        getattr(self, f"draw_{key}")()


class LaundryCharts(ChartsPanel):
    VIEWS = (("takings", "Takings"), ("tokens", "Tokens"), ("busy", "Busy times"), ("flats", "Top flats"),
             ("petty", "Petty cash"), ("banking", "Banking"))

    def __init__(self, master, app, window):
        super().__init__(master, app)
        self.window = window  # the Reports window: clicking a week or month narrows its dates

    def _series(self):
        start, end = self.data["range"]
        unit, bks = buckets(start, end)
        index = bucket_index(bks)
        rows = [[0, 0, 0, 0, 0] for _ in bks]  # wash, dry, takings, sales, petty
        for d, vals in self.data["summary"]["by_day"].items():
            if d in index:
                for k in range(5):
                    rows[index[d]][k] += vals[k]
        return unit, bks, rows

    def _drill(self, unit, bks, i):
        _, first, last = bks[i]
        if unit == "day":
            recs = [r for r in self.data["rows"] if r["dt"].date() == first and r["type"] not in core.STOCK_TYPES
                    and r["type"] != core.TYPE_ACCEPTED]
            EntryListWindow(self.window, self.app, f"{first:%A %d %B %Y}",
                            "Everything recorded that day, newest first.", recs).show()
        else:
            self.window.set_range(first, last)

    def draw_takings(self):
        unit, bks, rows = self._series()
        s = self.data["summary"]
        days = (self.data["range"][1] - self.data["range"][0]).days + 1
        trading = [d for d, v in s["by_day"].items() if v[3]]
        best = max(s["by_day"].items(), key=lambda kv: kv[1][2], default=None)
        parts = [f"{core.fmt_money(s['total'])} taken over {plural(days, 'day')}"]
        if trading:
            parts.append(f"{core.fmt_money(s['total'] // len(trading))} on an average trading day")
        if best and best[1][2] > 0:
            parts.append(f"best day {best[0]:%a %d %b} ({core.fmt_money(best[1][2])})")
        if s["petty"]:
            parts.append(f"net cash after petty cash {core.fmt_money(s['total'] - s['petty'])}")
        compare = self.data.get("previous")
        if compare is not None:
            change = pct_change(s["total"], compare["total"])
            if change:
                parts.append(change)
        self.finding.config(text="  ·  ".join(parts))
        tip_unit = {"day": "", "week": "Week of ", "month": ""}[unit]

        def tips(i):
            label, first, last = bks[i]
            r = rows[i]
            head = f"{first:%A %d %B}" if unit == "day" else f"{tip_unit}{first:%d %b} – {last:%d %b}" \
                if unit == "week" else f"{first:%B %Y}"
            lines = [head, f"Takings {core.fmt_money(r[2])}  ({plural(r[3], 'sale')})"]
            if r[4]:
                lines.append(f"Petty cash {core.fmt_money(r[4])}")
            lines.append("Tap to see the entries" if unit == "day" else f"Tap to show this {unit}")
            return lines

        self.chart(BarChart).set([b[0] for b in bks], [("Takings", [r[2] for r in rows], C("GREEN")),
                                                       ("Petty cash", [r[4] for r in rows], C("PURPLE"))],
                                 tips=tips, on_click=lambda i: self._drill(unit, bks, i))
        self.note.config(text=f"One bar per {unit}. Voids are taken off the day of the void.")

    def draw_tokens(self):
        unit, bks, rows = self._series()
        s = self.data["summary"]
        total = s["wash"] + s["dry"]
        parts = [f"{s['wash']} washing and {s['dry']} dryer tokens sold"]
        if total:
            parts.append(f"dryer is {s['dry'] * 100 // total}% of tokens")
        if s["free"]:
            parts.append(f"{plural(s['free'], 'free token')} for stuck coins")
        parts += self.stock_forecast()
        self.finding.config(text="  ·  ".join(parts))
        self.chart(BarChart).set([b[0] for b in bks], [("Washing", [r[0] for r in rows], C("TEAL")),
                                                       ("Dryer", [r[1] for r in rows], C("ORANGE"))],
                                 money=False, on_click=lambda i: self._drill(unit, bks, i))
        self.note.config(text=f"One bar per {unit}. Stock forecast uses the last 28 days of sales.")

    def stock_forecast(self):
        """'about 12 days of washing tokens left' from the last 28 days' sales."""
        stock = core.token_stock(self.app.records)
        if stock is None:
            return []
        since = date.today() - timedelta(days=28)
        recent = core.summarise([r for r in self.app.records if r["dt"].date() > since])
        out = []
        for key, name in (("wash", "washing"), ("dry", "dryer")):
            rate = recent[key] / 28
            if rate <= 0:
                out.append(f"{stock[key]} {name} in stock")
            else:
                out.append(f"{stock[key]} {name} in stock (about {plural(int(stock[key] / rate), 'day')})")
        return out

    def draw_busy(self):
        voided = self.app.voided_receipts()
        sales = [r for r in self.data["rows"] if r["type"] == core.TYPE_SALE and r["receipt"] not in voided]
        counts = {}
        for r in sales:
            key = (r["dt"].weekday(), r["dt"].hour)
            counts[key] = counts.get(key, 0) + 1
        if counts:
            hours = [h for _, h in counts]
            span = range(min(min(hours), 9), max(max(hours), 17) + 1)
            by_day = [sum(n for (d, _), n in counts.items() if d == wd) for wd in range(7)]
            by_hour = {h: sum(n for (_, hh), n in counts.items() if hh == h) for h in span}
            peak = max(by_hour, key=by_hour.get)
            names = ("Mondays", "Tuesdays", "Wednesdays", "Thursdays", "Fridays", "Saturdays", "Sundays")
            self.finding.config(text=f"Busiest on {names[by_day.index(max(by_day))]}  ·  "
                                     f"busiest hour {peak:02d}:00–{peak + 1:02d}:00  ·  "
                                     f"quietest on {names[by_day.index(min(by_day))]}")
        else:
            span = range(9, 18)
            self.finding.config(text="No sales in these dates.")
        self.chart(HeatChart).set(counts, span)
        self.note.config(text="Number of sales by day of the week and hour. Darker means busier.")

    def draw_flats(self):
        current = {t["flat"]: t["name"] for t in self.app.tenants}
        flats = sorted(self.data["summary"]["by_flat"].items(), key=lambda kv: -kv[1]["total"])
        flats = [(f, v) for f, v in flats if f and v["total"] > 0]
        total = sum(v["total"] for _, v in flats)
        if flats:
            top3 = sum(v["total"] for _, v in flats[:3])
            buying = len(flats)
            parts = [f"{plural(buying, 'flat')} bought tokens"]
            if buying > 3:
                parts.append(f"the top 3 made up {top3 * 100 // total}% of takings")
            parts.append(f"average {core.fmt_money(total // buying)} a flat")
            self.finding.config(text="  ·  ".join(parts))
        else:
            self.finding.config(text="No sales in these dates.")
        rows = [(f"Flat {f}  ·  {current.get(f) or v['name']}", v["total"]) for f, v in flats]

        def tips(i):
            f, v = flats[i]
            return [rows[i][0], f"Spent {core.fmt_money(v['total'])}",
                    core.describe_items(v["wash"], v["dry"]), "Tap for this flat's history"]

        self.chart(RankChart).set(rows, color=C("TEAL"), tips=tips,
                                  on_click=lambda i: core.TenantHistoryWindow(self.window, self.app, flats[i][0]).show())

    def _petty_items(self):
        advances = core.petty_advances(self.app.records)
        out = []
        for r in self.data["rows"]:
            if r["type"] != core.TYPE_PETTY:
                continue
            a = advances[r["receipt"]]
            if a["voided"]:
                continue
            spent = -r["total"] - (a["settled"]["total"] if a["settled"] else 0)
            out.append((r, spent, a["settled"]))
        return out

    def draw_petty(self):
        items = self._petty_items()
        groups = {}
        for r, spent, settled in items:
            g = groups.setdefault(petty_group(r["notes"]), [0, []])
            g[0] += spent
            g[1].append(r)
        ranked = sorted(groups.items(), key=lambda kv: -kv[1][0])
        waiting = [r for r, _, settled in items if settled is None]
        if items:
            total = sum(spent for _, spent, _ in items)
            parts = [f"{core.fmt_money(total)} across {plural(len(items), 'advance')}"]
            if ranked:
                parts.append(f"most on {ranked[0][0].lower()} ({core.fmt_money(ranked[0][1][0])})")
            if waiting:
                parts.append(f"{len(waiting)} still waiting for a receipt")
            self.finding.config(text="  ·  ".join(parts))
        else:
            self.finding.config(text="No petty cash in these dates.")

        def tips(i):
            name, (spent, recs) = ranked[i]
            shown = [f"#{r['receipt']} {r['notes']}" for r in recs[:4]]
            return [name, f"{core.fmt_money(spent)} · {plural(len(recs), 'advance')}"] + shown + \
                (["…"] if len(recs) > 4 else []) + ["Tap to list them"]

        def open_group(i):
            name, (_, recs) = ranked[i]
            EntryListWindow(self.window, self.app, f"Petty cash: {name}",
                            "Tap an entry twice for its receipt, photos and change.", recs).show()

        self.chart(RankChart).set([(name, g[0]) for name, g in ranked], color=C("PURPLE"), tips=tips,
                                  on_click=open_group)
        self.note.config(text="Grouped by the words in \"What for\". Open advances count what was taken.")

    def draw_banking(self):
        start, end = self.data["range"]
        bks = [b for b in core.bankings(self.app.records) if start <= b["rec"]["dt"].date() <= end]
        if bks:
            exact = sum(1 for b in bks if not b["difference"])
            net = sum(b["difference"] for b in bks)
            paid = sum(b["paid"] for b in bks)
            parts = [f"{plural(len(bks), 'banking')}, {core.fmt_money(paid)} paid in",
                     f"{exact} of {len(bks)} matched exactly"]
            if net:
                parts.append(f"overall {'over' if net > 0 else 'short'} {core.fmt_money(abs(net))}")
            self.finding.config(text="  ·  ".join(parts))
        else:
            self.finding.config(text="No bankings in these dates.")

        def tips(i):
            b = bks[i]
            diff = b["difference"]
            return [f"Banking T{b['rec']['receipt']}  ·  {b['rec']['dt']:%d/%m/%Y}",
                    f"Should have been {core.fmt_money(b['expected'])}", f"Counted {core.fmt_money(b['counted'])}",
                    "Matched" if not diff else f"{'Over' if diff > 0 else 'Short'} {core.fmt_money(abs(diff))}",
                    "Tap for details"]

        labels = [f"{b['rec']['dt']:%d %b}" for b in bks]
        chart = self.chart(BarChart)
        chart.empty_text = "No bankings in these dates."
        if bks and not any(b["difference"] for b in bks):
            # all matched: show what was paid in instead of a chart of zeros
            chart.set(labels, [("Paid in", [b["paid"] for b in bks], C("TEAL"))], tips=tips,
                      on_click=lambda i: EntryDetails(self.window, self.app, bks[i]["rec"]["receipt"]).show())
            self.note.config(text="Every banking matched what the app expected, so this shows the amount paid in.")
            return
        chart.set(labels, [("Over", [max(b["difference"], 0) for b in bks], C("AMBER")),
                           ("Short", [min(b["difference"], 0) for b in bks], C("RED"))], tips=tips,
                  on_click=lambda i: EntryDetails(self.window, self.app, bks[i]["rec"]["receipt"]).show())
        self.note.config(text="How far each banking was from what the app expected. No bar means it matched.")


class RentCharts(ChartsPanel):
    VIEWS = (("received", "Received"), ("kinds", "By type"), ("speed", "Time to bank"), ("staff", "By staff"))

    def __init__(self, master, app, window):
        super().__init__(master, app)
        self.window = window

    def live(self):
        return [p for p in self.data["pays"] if not p["cancelled_at"]]

    def draw_received(self):
        start, end = self.data["range"]
        unit, bks = buckets(start, end)
        index = bucket_index(bks)
        cash, cheque = [0] * len(bks), [0] * len(bks)
        count = [0] * len(bks)
        live = self.live()
        for p in live:
            i = index.get(p["dt"].date())
            if i is not None:
                cash[i] += p["cash"]
                cheque[i] += p["cheque"]
                count[i] += 1
        total = sum(p["total"] for p in live)
        parts = [f"{core.fmt_money(total)} from {plural(len(live), 'receipt')}"]
        if total:
            parts.append(f"{sum(p['cash'] for p in live) * 100 // total}% cash")
            parts.append(f"average receipt {core.fmt_money(total // len(live))}")
        prev = self.data.get("previous")
        if prev is not None:
            change = pct_change(total, prev)
            if change:
                parts.append(change)
        self.finding.config(text="  ·  ".join(parts))

        def tips(i):
            label, first, last = bks[i]
            head = f"{first:%A %d %B}" if unit == "day" else f"{first:%d %b} – {last:%d %b}" if unit == "week" \
                else f"{first:%B %Y}"
            return [head, f"Cash {core.fmt_money(cash[i])}", f"Cheques {core.fmt_money(cheque[i])}",
                    plural(count[i], "receipt"), "Tap to show these dates" if unit != "day" else "Tap to show this day"]

        self.chart(BarChart).set([b[0] for b in bks], [("Cash", cash, C("GREEN")), ("Cheques", cheque, C("BLUE"))],
                                 tips=tips, on_click=lambda i: self.window.set_range(bks[i][1], bks[i][2]))
        self.note.config(text=f"One bar per {unit}, by the date the payment was taken.")

    def draw_kinds(self):
        kinds = {}
        for p in self.live():
            k = kinds.setdefault(p["kind"], [0, 0])
            k[0] += p["total"]
            k[1] += 1
        ranked = sorted(kinds.items(), key=lambda kv: -kv[1][0])
        total = sum(v[0] for _, v in ranked)
        self.finding.config(text="  ·  ".join(f"{k} {v[0] * 100 // total}%" for k, v in ranked) if total
                            else "No payments in these dates.")
        self.chart(RankChart).set([(k, v[0]) for k, v in ranked], color=C("GREEN"),
                                  tips=lambda i: [ranked[i][0], core.fmt_money(ranked[i][1][0]),
                                                  plural(ranked[i][1][1], "receipt")])

    def draw_speed(self):
        """How long payments took from being taken to being banked."""
        banked = [p for p in self.live() if p["bank_date"]]
        groups = (("Same day", 0, 0), ("1–2 days", 1, 2), ("3–7 days", 3, 7), ("8–14 days", 8, 14),
                  ("Over 2 weeks", 15, 10 ** 6))
        counts = [0] * len(groups)
        days = []
        for p in banked:
            d = max(0, (p["bank_date"] - p["dt"].date()).days)
            days.append(d)
            for i, (_, lo, hi) in enumerate(groups):
                if lo <= d <= hi:
                    counts[i] += 1
        waiting = [p for p in self.live() if not p["bank_date"]]
        if days:
            days.sort()
            median = days[len(days) // 2]
            limit = self.app.rent.unbanked_days()
            late = sum(1 for d in days if d > limit)
            parts = [f"Usually banked {('the same day' if median == 0 else 'within ' + plural(median, 'day'))}",
                     f"{late} of {len(days)} took longer than the {limit}-day limit"]
            if waiting:
                parts.append(f"{len(waiting)} from these dates not banked yet")
            self.finding.config(text="  ·  ".join(parts))
        else:
            self.finding.config(text="Nothing from these dates has been banked yet.")
        self.chart(BarChart).set([g[0] for g in groups], [("Receipts", counts, C("TEAL"))], money=False)
        self.note.config(text="Days from taking each payment to its bank date. The limit is in Settings → General.")

    def draw_staff(self):
        taken, checked = {}, {}
        for p in self.live():
            taken[p["taken_by"]] = taken.get(p["taken_by"], 0) + 1
            if p["checked_by"]:
                checked[p["checked_by"]] = checked.get(p["checked_by"], 0) + 1
        ranked = sorted(taken.items(), key=lambda kv: -kv[1])
        self.finding.config(text="  ·  ".join(f"{n}: {plural(c, 'receipt')} taken, {checked.get(n, 0)} checked"
                                              for n, c in ranked) if ranked else "No payments in these dates.")
        self.chart(RankChart).set(ranked, money=False, color=C("TEAL"),
                                  tips=lambda i: [ranked[i][0], f"{plural(ranked[i][1], 'receipt')} taken",
                                                  f"{checked.get(ranked[i][0], 0)} checked"])
        self.note.config(text="Receipts taken by each member of staff (cancelled ones not counted).")


def hours_text(minutes):
    """150 -> '2h 30m', 45 -> '45m'."""
    h, m = divmod(int(round(minutes)), 60)
    return f"{h}h {m:02d}m" if h else f"{m}m"


class CleanerCharts(ChartsPanel):
    """Cleaner → Reports. update_data(shifts=..., requests=..., range=..., previous=...): shifts are the
    shift dicts in the dates (voided left out) with "rooms" ({room: (state, missed tasks)}) and
    "minutes" (time on site, or None) added; requests are the supply requests in the dates."""

    VIEWS = (("visits", "Visits"), ("rooms", "Rooms"), ("missed", "Missed tasks"), ("cleaners", "By cleaner"),
             ("supplies", "Supplies"))

    def __init__(self, master, app, window):
        super().__init__(master, app)
        self.window = window

    def draw_visits(self):
        start, end = self.data["range"]
        unit, bks = buckets(start, end)
        index = bucket_index(bks)
        visits, minutes, names = [0] * len(bks), [0] * len(bks), [set() for _ in bks]
        shifts = self.data["shifts"]
        for s in shifts:
            i = index.get(s["dt"].date())
            if i is not None:
                visits[i] += 1
                minutes[i] += s["minutes"] or 0
                names[i].add(s["cleaner"])
        timed = [s["minutes"] for s in shifts if s["minutes"]]
        parts = [plural(len(shifts), "visit")]
        if timed:
            parts.append(f"{hours_text(sum(timed))} on site, about {hours_text(sum(timed) / len(timed))} a visit")
        starts = sorted(s["time_in"] for s in shifts if re.fullmatch(r"\d\d:\d\d", s["time_in"] or ""))
        if starts:
            parts.append(f"usually arrives around {starts[len(starts) // 2]}")
        prev = self.data.get("previous")
        if prev is not None:
            change = pct_change(len(shifts), prev)
            if change:
                parts.append(change)
        self.finding.config(text="  ·  ".join(parts) if shifts else "No cleaning visits in these dates.")

        def tips(i):
            label, first, last = bks[i]
            head = f"{first:%A %d %B}" if unit == "day" else f"{first:%d %b} – {last:%d %b}" if unit == "week" \
                else f"{first:%B %Y}"
            return [head, plural(visits[i], "visit"), f"{hours_text(minutes[i])} on site",
                    ", ".join(sorted(names[i])) or "nobody"]

        self.chart(BarChart).set([b[0] for b in bks], [("Visits", visits, C("LIME"))], money=False, tips=tips,
                                 on_click=None if unit == "day" else
                                 (lambda i: self.window.set_range(bks[i][1], bks[i][2])))
        self.note.config(text=f"One bar per {unit}: cleaning visits by the day they started.")

    def draw_rooms(self):
        counts = {}
        for s in self.data["shifts"]:
            for room, (state, _) in s["rooms"].items():
                counts.setdefault(room, {"done": 0, "part": 0, "not done": 0, "locked": 0})[state] += 1
        rows = []
        for room, c in counts.items():
            total = sum(c.values())
            rows.append((room, c["done"] * 100 // total, c, total))
        rows.sort(key=lambda r: (-r[1], r[0]))
        if rows:
            worst = min(rows, key=lambda r: r[1])
            full = [r[0] for r in rows if r[1] == 100]
            parts = [f"{len(full)} of {len(rows)} rooms done in full every visit" if full else
                     "No room was done in full every visit"]
            if worst[1] < 100:
                parts.append(f"least often done: {worst[0]} ({worst[1]}%)")
            self.finding.config(text="  ·  ".join(parts))
        else:
            self.finding.config(text="No room checklists in these dates. Visits before the room tiles only "
                                     "recorded a summary.")
        # a room never done in full still gets a sliver of bar, so it isn't left off the chart
        self.chart(RankChart).set([(r[0], max(0.5, r[1])) for r in rows], money=False, color=C("LIME"),
                                  fmt=lambda v: "0%" if v < 1 else f"{int(v)}%",
                                  tips=lambda i: [rows[i][0], f"Done in full {rows[i][2]['done']} of {rows[i][3]}",
                                                  f"Part done {rows[i][2]['part']}",
                                                  f"Not done {rows[i][2]['not done']}",
                                                  f"Locked {rows[i][2]['locked']}"])
        self.note.config(text="How often each room was done in full, out of the visits that checked it room by room.")

    def draw_missed(self):
        missed = {}
        for s in self.data["shifts"]:
            for room, (state, tasks) in s["rooms"].items():
                if state in ("not done", "locked"):
                    key = f"{room}: {'locked' if state == 'locked' else 'whole room not done'}"
                    missed[key] = missed.get(key, 0) + 1
                for t in tasks:
                    key = f"{room}: {t}"
                    missed[key] = missed.get(key, 0) + 1
        ranked = sorted(missed.items(), key=lambda kv: (-kv[1], kv[0]))
        self.finding.config(text=("Most often missed: " + "; ".join(f"{k} ({plural(v, 'time')})"
                                                                     for k, v in ranked[:3]))
                            if ranked else "Nothing was missed in these dates.")
        self.chart(RankChart).set(ranked, money=False, color=C("ORANGE"),
                                  tips=lambda i: [ranked[i][0], f"Missed {plural(ranked[i][1], 'time')}"])
        self.note.config(text="Tasks left out when a room was part done, and rooms not done or locked.")

    def draw_cleaners(self):
        by = {}
        for s in self.data["shifts"]:
            b = by.setdefault(s["cleaner"] or "(no name)", [0, 0])
            b[0] += 1
            b[1] += s["minutes"] or 0
        ranked = sorted(by.items(), key=lambda kv: (-kv[1][0], kv[0]))
        self.finding.config(text="  ·  ".join(f"{n}: {plural(v[0], 'visit')}, {hours_text(v[1])}" for n, v in ranked)
                            if ranked else "No cleaning visits in these dates.")
        self.chart(RankChart).set([(n, v[0]) for n, v in ranked], money=False, color=C("LIME"),
                                  tips=lambda i: [ranked[i][0], plural(ranked[i][1][0], "visit"),
                                                  f"{hours_text(ranked[i][1][1])} on site"])
        self.note.config(text="Visits by each cleaner, by the name typed at check-in.")

    def draw_supplies(self):
        reqs = [r for r in self.data["requests"] if r["status"] != "voided"]
        items = {}
        for r in reqs:
            for item in (x.strip() for x in r["items"].split(",")):
                if item:
                    items[item] = items.get(item, 0) + 1
        ranked = sorted(items.items(), key=lambda kv: (-kv[1], kv[0]))
        days = sorted((r["delivered_at"].date() - r["dt"].date()).days for r in reqs if r["delivered_at"])
        waiting = [r for r in reqs if r["status"] in ("pending", "ordered")]
        parts = [plural(len(reqs), "request")]
        if days:
            parts.append(f"usually delivered within {plural(days[len(days) // 2], 'day')}")
        if waiting:
            parts.append(f"{len(waiting)} still waiting")
        if ranked:
            parts.append("asked for most: " + ", ".join(k for k, _ in ranked[:3]))
        self.finding.config(text="  ·  ".join(parts) if reqs else "No supply requests in these dates.")
        self.chart(RankChart).set(ranked, money=False, color=C("PURPLE"),
                                  tips=lambda i: [ranked[i][0], f"Asked for {plural(ranked[i][1], 'time')}"])
        self.note.config(text="How often each item was asked for. Days to delivery run from request to Delivered.")
