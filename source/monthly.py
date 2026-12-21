"""
Monthly summary
===============

One A4 page for a month, to hand to the Deputy CEO: rent, laundry tokens, keys, post, visitors
and the cleaner, each figure beside the month before, then what was still open when it was
printed. Saved as reports/<year>/Monthly_<yyyy-mm>.pdf next to the .exe.

Last month's summary is made automatically the first time the app opens in a new month, so it's
ready on the 1st; any month can be made again from Home -> Monthly summary.
"""

import os
from datetime import date, datetime, timedelta

import tkinter as tk
from tkinter import messagebox, ttk

import gatehouse as core
import rent as R
from gatehouse import (BASE_DIR, FONT, Dialog, HoverButton, bankings, fmt_money, open_advances,
                              summarise, token_stock)

REPORTS_DIR = os.path.join(BASE_DIR, "reports")


def month_range(year, month):
    """(first day, last day) of a month."""
    first = date(year, month, 1)
    return first, (first + timedelta(days=32)).replace(day=1) - timedelta(days=1)


def previous_month(year, month):
    return (year - 1, 12) if month == 1 else (year, month - 1)


def summary_path(year, month):
    return os.path.join(REPORTS_DIR, str(year), f"Monthly_{year}-{month:02d}.pdf")


def plural(n, word, many=None):
    return f"{n} {word if n == 1 else (many or word + 's')}"


def month_figures(app, first, last):
    """{section: [(label, value, kind)]} for first..last; kind is "money", "count", "signed" (over or
    short) or "pair" (cash / cheques, no change shown)."""
    def within(dt):
        return dt is not None and first <= (dt.date() if isinstance(dt, datetime) else dt) <= last

    # rent and deposits
    pays = [p for p in app.rent.payments().values() if within(p["dt"])]
    taken = [p for p in pays if not p["cancelled_at"]]
    deposits = [d for d in app.rent.deposits().values() if within(d["bank_date"])]

    # laundry tokens
    s = summarise([r for r in app.records if within(r["dt"])], app.petty_receipts())
    banked = [b for b in bankings(app.records) if within(b["rec"]["dt"])]

    # keys, post, visitors, cleaner
    keys = app.keys_module
    cleaner = app.cleaner_module
    loans = [l for l in app.keys.loans().values() if not l["voided_at"]]
    issued = [l for l in loans if within(l["dt"])]
    returned = [e for l in loans for e in l["events"] if e["Type"] == keys.K_RETURNED and within(e["dt"])]
    post = [it for it in app.post.items().values() if not it["voided_at"] and within(it["dt"])]
    visits = [v for v in app.visitors.visits().values() if not v["voided_at"] and within(v["dt"])]
    shifts = [sh for sh in app.cleaner.shifts().values() if not sh["voided_at"] and within(sh["dt"])]
    timed = [m for sh in shifts for m in (cleaner.shift_minutes(sh),) if m is not None]
    room_states = [r["state"] for sh in shifts for r in cleaner.room_results(sh["tasks"]).values()]
    rooms_pct = (room_states.count("done") * 100 // len(room_states)) if room_states else None
    requests = [r for r in app.cleaner.requests().values() if not r["voided_at"] and within(r["dt"])]

    return {
        "Rent & deposits": [
            ("Receipts issued", len(taken), "count"),
            ("Rent taken", sum(p["total"] for p in taken), "money"),
            ("   cash / cheques", (sum(p["cash"] for p in taken), sum(p["cheque"] for p in taken)), "pair"),
            ("Receipts cancelled", sum(1 for p in pays if p["cancelled_at"]), "count"),
            ("Paid into the bank", sum(d["total"] for d in deposits), "money"),
        ],
        "Laundry tokens (Maple Court)": [
            ("Takings", s["total"], "money"),
            ("Sales", s["sales"] - s["voids"], "count"),
            ("Washing tokens sold", s["wash"], "count"),
            ("Dryer tokens sold", s["dry"], "count"),
            ("Free tokens given", s["free"], "count"),
            ("Voids", s["voids"], "count"),
            ("Petty cash spent", s["petty"], "money"),
            ("Token takings banked", sum(b["paid"] for b in banked), "money"),
            ("Over / short at banking", sum(b["difference"] for b in banked), "signed"),
        ],
        "Keys, post and visitors": [
            ("Key slips issued", len(issued), "count"),
            ("Key slips returned", len(returned), "count"),
            ("Post received", sum(1 for it in post if it["incoming"]), "count"),
            ("Post sent", sum(1 for it in post if not it["incoming"]), "count"),
            ("Postage", sum(it["cost"] for it in post if not it["incoming"]), "money"),
            ("Visitors signed in", len(visits), "count"),
            ("Cleaner shifts", len(shifts), "count"),
            ("Cleaner time on site", sum(timed), "minutes"),
            ("Rooms completed in full", rooms_pct, "pct"),
            ("Cleaning supply requests", len(requests), "count"),
        ],
    }


STAFF_COLUMNS = [("Staff", 34, "l"), ("Receipts", 20, "r"), ("Rent taken", 26, "r"), ("Checked", 20, "r"),
                 ("Laundry", 20, "r"), ("Key slips", 18, "r"), ("Post", 18, "r"), ("Visitors", 18, "r")]


def staff_figures(app, first, last):
    """One row per member of staff who did anything in first..last, busiest first: rent receipts
    issued, rent taken, payments checked/banked, laundry sales, key slips issued/returned, post logged/handed
    and visitors signed in/out. Then the totals row."""
    def within(dt):
        return dt is not None and first <= (dt.date() if isinstance(dt, datetime) else dt) <= last

    voided = app.voided_receipts()
    keys = app.keys_module
    counts = {}

    def add(name, i, n=1):
        name = (name or "").strip()
        if name:
            counts.setdefault(name, [0] * 7)[i] += n

    for p in app.rent.payments().values():
        if not p["cancelled_at"]:
            if within(p["dt"]):
                add(p["taken_by"], 0)
                add(p["taken_by"], 1, p["total"])
            if within(p.get("checked_at")):
                add(p.get("checked_by"), 2)
            if within(p.get("banked_at") or p.get("bank_date")):
                add(p.get("banked_by"), 2)
    for r in app.records:
        if r["type"] == core.TYPE_SALE and r["receipt"] not in voided and within(r["dt"]):
            add(r["staff"], 3)
    for l in app.keys.loans().values():
        if not l["voided_at"]:
            if within(l["dt"]):
                add(l["issued_by"], 4)
            for e in l["events"]:
                if e["Type"] == keys.K_RETURNED and within(e["dt"]):
                    add(e["Staff"], 4)
    for it in app.post.items().values():
        if not it["voided_at"]:
            if within(it["dt"]):
                add(it["staff"], 5)
            if within(it.get("handed_at")):
                add(it.get("handed_by"), 5)
    for v in app.visitors.visits().values():
        if not v["voided_at"]:
            if within(v["dt"]):
                add(v["staff"], 6)
            if within(v.get("out_at")):
                add(v.get("out_by"), 6)

    def cells(c):
        return [str(c[0]) if c[0] else "—", fmt_money(c[1]) if c[1] else "—"] + [str(n) if n else "—" for n in c[2:]]

    # busiest first: everything they recorded, counting rent by receipts rather than pounds
    order = sorted(counts, key=lambda n: (-(sum(counts[n]) - counts[n][1]), n.lower()))
    rows = [[name] + cells(counts[name]) for name in order]
    totals = [sum(c[i] for c in counts.values()) for i in range(7)]
    return rows, ["Total"] + cells(totals)


def still_open(app):
    """[(label, value)]: what was open when the summary was made."""
    rent, store = app.rent_module, app.rent
    pays = list(store.payments().values())
    awaiting = [p for p in pays if store.status(p) == rent.S_AWAITING]
    in_safe = [p for p in pays if store.status(p) == rent.S_IN_SAFE]
    keys = app.keys_module
    out = app.keys.out_now()
    late = sum(1 for l in out if app.keys.status(l) == keys.S_OVERDUE)
    petty = open_advances(app.records)
    stock = token_stock(app.records)
    rows = [
        ("Rent waiting to be checked", f"{fmt_money(sum(p['total'] for p in awaiting))}  ({len(awaiting)})"),
        ("Rent in the safe, not yet banked", f"{fmt_money(sum(p['total'] for p in in_safe))}  ({len(in_safe)})"),
        ("Keys out", f"{plural(len(out), 'slip')}" + (f", {late} overdue" if late else "")),
        ("Post waiting to be handed over", str(len(app.post.waiting()))),
        ("Cleaning supply requests waiting", str(len(app.cleaner.pending_requests()))),
        ("Petty cash waiting for receipts",
         f"{fmt_money(-sum(r['total'] for r in petty))}  ({len(petty)})" if petty else "none"),
    ]
    if stock is not None:
        rows.append(("Tokens in stock", f"{stock['wash']} washing, {stock['dry']} dryer"))
    return rows


def _value(v, kind):
    if kind == "money":
        return fmt_money(v)
    if kind == "pair":
        return " / ".join(fmt_money(n) for n in v)
    if kind == "signed":
        return "—" if not v else ("+" if v > 0 else "-") + fmt_money(abs(v))
    if kind == "minutes":
        if not v:
            return "—"
        h, m = divmod(int(round(v)), 60)
        return f"{h}h {m:02d}m" if h else f"{m}m"
    if kind == "pct":
        return "—" if v is None else f"{v}%"
    return str(v)


def _change(now, before, kind):
    """'up 12%' / 'down 5%' / 'same' against the month before (words: the PDF font has no arrows)."""
    if kind == "pct":
        if now is None or before is None:
            return ""
        diff = now - before
        return f"{'up' if diff > 0 else 'down'} {abs(diff)}%" if diff else "same"
    if kind in ("signed", "pair") or now == before:
        return "same" if kind in ("count", "money") or (kind == "minutes" and now) else ""
    if not before:
        return "new" if now else ""
    pct = round((now - before) * 100 / abs(before))
    return f"{'up' if pct > 0 else 'down'} {abs(pct)}%" if pct else "same"


def make_monthly_summary_pdf(app, year, month, path=None):
    """Writes the summary for a month and returns its path."""
    if R.canvas is None:
        raise RuntimeError("The PDF library (reportlab) is not available.")
    from reportlab.lib.colors import HexColor
    from reportlab.lib.units import mm

    first, last = month_range(year, month)
    py, pm = previous_month(year, month)
    p_first, p_last = month_range(py, pm)
    now_figs, before_figs = month_figures(app, first, last), month_figures(app, p_first, p_last)
    path = path or summary_path(year, month)
    os.makedirs(os.path.dirname(path), exist_ok=True)

    org = app.rent.org()
    title = f"{first:%B %Y}"
    info = [("Month", title), ("Compared with", f"{p_first:%B %Y}"), ("Made", f"{datetime.now():%d/%m/%Y}")]
    c, new_page, footer = R._sheet(path, "MONTHLY SUMMARY", f"Monthly summary {title}", info,
                                   f"Monthly summary {title} · made {datetime.now():%d/%m/%Y %H:%M} "
                                   "from the Gatehouse logs", org)
    y = R._letterhead(c, org, "MONTHLY SUMMARY", info)
    muted = HexColor("#6b6b73")
    left = R.SHEET_LEFT * mm

    def section(y, rows_needed):
        """A new page if the section's heading and first few rows wouldn't fit on this one."""
        return new_page() if y < (28 + 7 + 5.6 * min(rows_needed, 4)) * mm else y

    # each section's title sits in its table's grey heading row
    for heading, rows in now_figs.items():
        before = {label: v for label, v, _ in before_figs[heading]}
        columns = [(heading, 84, "l"), (f"{first:%B}", 32, "r"), (f"{p_first:%B}", 32, "r"), ("Change", 26, "r")]
        table = [[label, _value(v, kind), _value(before[label], kind), _change(v, before[label], kind)]
                 for label, v, kind in rows]
        y = R._table(c, section(y, len(table)), columns, table, new_page=new_page) - 4 * mm

    staff_rows, staff_total = staff_figures(app, first, last)
    if staff_rows:
        y = R._table(c, section(y, len(staff_rows) + 1), STAFF_COLUMNS, staff_rows, total=staff_total,
                     new_page=new_page) - 4 * mm

    made_today = date.today()
    still = [list(r) for r in still_open(app)]
    y = R._table(c, section(y, len(still)), [(f"Still open on {made_today:%d/%m/%Y}", 116, "l"), ("Now", 58, "r")],
                 still, new_page=new_page) - 4 * mm
    if made_today <= last:
        c.setFont("Helvetica-Oblique", 8.5)
        c.setFillColor(muted)
        c.drawString(left, y, f"{first:%B} isn't over yet: these are the figures so far.")
    footer()
    c.showPage()
    c.save()
    return path


class MonthlySummaryDialog(Dialog):
    """Pick a month (last month to start with) and open or print its summary. It is made fresh each
    time, so anything recorded late (a cancelled receipt, a banking) is included."""

    def __init__(self, app):
        super().__init__(app, "Monthly summary")
        self.app = app
        self.heading("Monthly summary", "One page for the month: rent, laundry, keys, post, visitors "
                                        "and the cleaner, each beside the month before.")
        today = date.today()
        all_dates = [
            *(r["dt"].date() for r in app.records if r.get("dt")),
            *(p["dt"].date() for p in app.rent.payments().values() if p.get("dt")),
            *(e["dt"].date() for e in app.keys.entries if e.get("dt")),
            *(e["dt"].date() for e in app.post.entries if e.get("dt")),
            *(e["dt"].date() for e in app.visitors.entries if e.get("dt")),
            *(e["dt"].date() for e in app.cleaner.entries if e.get("dt")),
        ]
        earliest = min(all_dates, default=today)
        earliest_ym = (earliest.year, earliest.month)
        months, y, m = [], today.year, today.month
        while len(months) < 24 or (y, m) >= earliest_ym:
            months.append((y, m))
            y, m = previous_month(y, m)
        self.months = months
        labels = [f"{date(y, m, 1):%B %Y}" + (" (so far)" if (y, m) == (today.year, today.month) else "")
                  for y, m in months]
        self.label("MONTH")
        self.var = tk.StringVar(value=labels[1])
        box = ttk.Combobox(self.body, textvariable=self.var, values=labels, state="readonly",
                           width=24, font=(FONT, 11))
        box.pack(anchor="w", ipady=3)
        self.labels = labels
        row = tk.Frame(self.body, bg=core.PANEL)  # colours: looked up now, after the theme is set
        row.pack(fill="x", pady=(18, 0))
        HoverButton(row, text="Open PDF", bg="primary", command=lambda: self.make(False)).pack(side="right")
        HoverButton(row, text="Print", command=lambda: self.make(True)).pack(side="right", padx=(0, 8))
        HoverButton(row, text="Close", command=self.cancel).pack(side="right", padx=(0, 8))
        self.bind("<Return>", lambda e: self.make(False))
        tk.Label(self.body, text=f"Saved in {REPORTS_DIR}", font=(FONT, 9), fg=core.DIM,
                 bg=core.PANEL, anchor="w").pack(fill="x", pady=(12, 0))

    def make(self, printing):
        year, month = self.months[self.labels.index(self.var.get())]
        try:
            path = make_monthly_summary_pdf(self.app, year, month)
        except PermissionError:
            messagebox.showwarning("Monthly summary", "The summary for that month is open in another "
                                   "program. Close it and try again.", parent=self)
            return
        except Exception as e:
            messagebox.showerror("Monthly summary", f"The summary could not be made:\n\n{e}", parent=self)
            return
        if printing:
            R.print_file(path, self.app, "monthly summary")  # the app: this window closes first
        else:
            R.open_file(path)
        self.close()


def make_last_month_if_missing(app):
    """The first time the app opens in a month, last month's summary is made, so it's ready on the
    1st. Never raises: a missing summary mustn't stop the app opening. Returns the path or None."""
    today = date.today()
    year, month = previous_month(today.year, today.month)
    path = summary_path(year, month)
    if os.path.exists(path):
        return None
    first, last = month_range(year, month)
    try:
        active = (
            any(first <= r["dt"].date() <= last for r in app.records)
            or any(first <= p["dt"].date() <= last for p in app.rent.payments().values())
            or any(first <= e["dt"].date() <= last for e in app.keys.entries)
            or any(first <= e["dt"].date() <= last for e in app.post.entries)
            or any(first <= e["dt"].date() <= last for e in app.visitors.entries)
            or any(first <= e["dt"].date() <= last for e in app.cleaner.entries)
        )
        if not active:
            return None  # nothing happened that month (e.g. before the app was in use)
        return make_monthly_summary_pdf(app, year, month, path)
    except Exception:
        return None
