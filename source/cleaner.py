"""
Cleaner logbook, checklist & supply requests
============================================

Replaces the paper cleaning checklists (Cleaning Checklist, Kitchen Checklist, and Board Room
2nd Floor Checklist) and tracks cleaner check-in/check-out times and cleaning material requests.

Actions:
  Check in       The cleaner types their name on arrival, no PIN. Logs start time.
  Check out      No PIN when leaving. A tile per room: Done, Part done (ticks; the log names what
                 was missed) or Not done / Locked. Only office staff can enter a time out other
                 than now, which does need a staff PIN. Staff can open a shift to see it by room.
  Amend times    Office staff PIN, with a reason, when a cleaner forgot to check in or out.
  Supplies       Name and items, no PIN, to request cleaning materials (opens a simple pop-up).
                 Office staff (with a PIN) can mark requests as Ordered / Delivered.
  Email supplies Office staff only (hidden from the cleaner), with a staff PIN: emails the office
                 manager (Settings > Supplies email) the requests still to be ordered, or the one
                 selected, through Outlook on this PC. Logged against each request.
  Void           Admin or checker PIN to void a mistaken entry, with a reason.
  Reports        Office staff: visits, rooms done in full, missed tasks, time on site and
                 supplies over any dates, as charts and tables. Tap a visit for it in full.

Data file, in data/:
  cleaner_log.csv   every check-in, check-out, time amendment, supply request/update/email and void
                    (append-only, with the same Check chain as the other logs; seeded on first
                    run from cleaner_history.csv, the paper checklists typed up)
"""

import csv
import os
import re
import sys
import tkinter as tk
from datetime import date, datetime, timedelta
from tkinter import messagebox, ttk
from urllib.parse import quote

from gatehouse import (
    day_text,
    LIME,
    EmptyState, show_filter_counts,
    CheckBox,
    AMBER, BASE_DIR, BG, BLUE, BLUE_HOVER, BORDER, DATA_DIR, DIM, FONT, GREEN, GREEN_HOVER,
    GREY_BTN, GREY_HOVER, MUTED, ORANGE, ORANGE_HOVER, PANEL, PANEL_2, PURPLE,
    RED, RED_HOVER, SOURCE_DIR, TEAL, TEAL_HOVER, TEXT, CardList, Dialog, FieldsDialog, HoverButton,
    PinDialog, PlaceholderEntry, admin_save_path, append_csv_rows, entry_opts, friendly_date,
    make_sortable, parse_int, ROW_A, ROW_B, UI_DATE_FMT, number_box, parse_ui_date,
)
from logbook import ChainLog
from rent import open_file, write_xlsx

CLEANER_LOG_PATH = os.path.join(DATA_DIR, "cleaner_log.csv")
CLEANER_HEADERS = [
    "Entry No", "Date & Time", "Type", "Ref No", "Cleaner", "Time In", "Time Out",
    "Areas", "Tasks Done", "Items", "Status", "Staff", "Notes", "Check",
]
CLEANER_SALT = b"gatehouse/cleaner-chain/v1"

C_IN = "CHECKED IN"
C_OUT = "CHECKED OUT"
C_REQ = "SUPPLY REQUEST"
C_ORD = "SUPPLY ORDERED"
C_DEL = "SUPPLY DELIVERED"
C_MAIL = "SUPPLY EMAILED"
C_VOID = "VOIDED"
C_AMEND = "TIMES AMENDED"

S_IN, S_DONE, S_VOIDED = "in", "done", "voided"
R_PENDING, R_ORDERED, R_DELIVERED, R_VOIDED = "pending", "ordered", "delivered", "voided"

# The checklist, floor by floor as the cleaner walks the building (from the paper checklists).
TOILET_TASKS = [
    "Stock supplies (Toilet Paper, Paper Towels, Hand Soap, Air Freshener)",
    "Empty trash & replace bin liners",
    "Clean sinks, countertops & fixtures",
    "Polish soap dispensers & mirrors",
    "Clean toilets & urinals",
    "Wipe surfaces, doors & walls",
    "Sweep & mop bathroom floors",
]
SHOWER_TASK = "Clean shower doors & descale shower"
KITCHEN_TASKS = [
    "Stock supplies (Paper Towels, Hand Soap, Washing Up Liquid)",
    "Clean microwave inside & out",
    "Wash remaining dishes & cutlery",
    "Empty trash & wipe down bin",
    "Clean sinks, countertops & taps",
    "Wipe down kitchen units & surfaces",
    "Bleach sink drain",
    "Clean fridges",
    "Sweep & mop kitchen floor",
]

# One tile per room: (floor, room, name in the log, word for "couldn't do it", tasks)
CHECKLIST_ROOMS = [
    ("Ground Floor", "Toilets (3)", "Ground Floor Toilets", "Not done", TOILET_TASKS),
    ("Ground Floor", "Kitchen", "Ground Floor Kitchen", "Not done", KITCHEN_TASKS),
    ("1st Floor", "Toilet & Shower", "1st Floor Toilet", "Not done",
     TOILET_TASKS[:-1] + [SHOWER_TASK, TOILET_TASKS[-1]]),
    ("1st Floor", "Kitchen", "1st Floor Kitchen", "Not done", KITCHEN_TASKS),
    ("1st Floor", "CEO Office Kitchen", "CEO Office Kitchen", "Locked", KITCHEN_TASKS),
    ("2nd Floor", "Conference Room & 2 Toilets", "2nd Floor Conference Room", "Not done", [
        "Stock supplies (Toilet Paper, Paper Towels, Hand Soap, Air Freshener)",
        "Empty trash",
        "Wipe Conference Room table, surfaces & walls",
        "Clean sinks, countertops & fixtures",
        "Clean 2nd floor toilets (Male & Female)",
        "Sweep & mop Conference Room and washroom floors",
    ]),
]
SUMMARY_SEP = " · "  # between rooms in the log's Tasks Done column


def card_summary(tasks):
    """The short line for the list: rooms fully done are counted, anything else is spelled out.
    Shifts from before the room tiles have no ': done' parts, so they come back unchanged."""
    parts = tasks.split(SUMMARY_SEP)
    done = [p for p in parts if p.endswith(": done")]
    if not done:
        return tasks
    others = [p for p in parts if p not in done]
    if not others:
        return f"All {plural(len(done), 'room')} done"
    return SUMMARY_SEP.join([f"{plural(len(done), 'room')} done"] + others)

COMMON_SUPPLIES = [
    "Toilet Paper", "Paper Towels", "Hand Soap", "Air Freshener",
    "Bleach", "Washing Up Liquid", "Bin Bags", "Surface Spray",
    "Floor Cleaner", "Descaler", "Sponges & Cloths", "Cleaning Gloves",
]

# The paper checklists, typed up. Kept out of the code (it names the cleaners) and bundled into the
# .exe, so the history is there on first run; a copy next to the .exe overrides it.
HISTORY_FILE = "cleaner_history.csv"
HISTORY_HEADERS = ["Date", "Time In", "Time Out", "Cleaner", "Areas", "Tasks Done", "Notes"]


def load_history():
    """(date, time in, time out, cleaner, areas, tasks, notes) for each paper checklist shift, or []."""
    for folder in (BASE_DIR, SOURCE_DIR, getattr(sys, "_MEIPASS", None)):
        path = os.path.join(folder, HISTORY_FILE) if folder else ""
        if path and os.path.exists(path):
            try:
                with open(path, newline="", encoding="utf-8-sig") as f:
                    return [tuple((row.get(h) or "").strip() for h in HISTORY_HEADERS) for row in csv.DictReader(f)]
            except OSError:
                return []
    return []


def shift_name(n):
    return f"C{n:04d}"


def req_name(n):
    return f"M{n:04d}"


def plural(n, word):
    return f"{n} {word}{'' if n == 1 else 's'}"


def parse_time(text):
    """'10:48', '1048' or '10.48' -> (10, 48), or None."""
    m = re.fullmatch(r"(\d{1,2})[:.]?(\d\d)", text.strip())
    if not m:
        return None
    h, mi = int(m.group(1)), int(m.group(2))
    return (h, mi) if h < 24 and mi < 60 else None


def hhmm(t):
    return f"{t[0]:02d}:{t[1]:02d}"


class CleanerStore(ChainLog):
    def __init__(self, app):
        self._shifts = None
        self._requests = None
        # Seeded only on a true first run: if the app has written to this log before (it has a tip),
        # an empty or missing file is reported as entries deleted, like the other logs.
        needs_seed = ((not os.path.exists(CLEANER_LOG_PATH) or os.path.getsize(CLEANER_LOG_PATH) == 0)
                      and not app.cfg.get("cleaner_log_tip"))
        super().__init__(
            app, CLEANER_LOG_PATH, CLEANER_HEADERS, CLEANER_SALT,
            "cleaner_log_tip", "cleaner log",
            (C_IN, C_OUT, C_AMEND, C_REQ, C_ORD, C_DEL, C_MAIL, C_VOID),
        )
        if needs_seed and not self.entries:
            self._seed_historical_data()

    def _seed_historical_data(self):
        """Populates the historical paper checklists on first launch so moving the .exe is enough."""
        prev, new_entries, rows_to_write = self.last_check, [], []
        entry_no = shift_no = 1
        for d_str, t_in, t_out, cleaner, areas, tasks, notes in load_history():
            try:
                dt_in = datetime.strptime(f"{d_str} {t_in}", "%Y-%m-%d %H:%M")
                dt_out = datetime.strptime(f"{d_str} {t_out}", "%Y-%m-%d %H:%M")
            except ValueError:
                continue  # a line that isn't a shift (e.g. edited in Excel)
            e_in = {f: "" for f in self.fields}
            e_in.update({
                "Type": C_IN, "Ref No": str(shift_no), "Cleaner": cleaner,
                "Time In": t_in, "Staff": cleaner, "Notes": notes,
                "entry": entry_no, "dt": dt_in, "tampered": False,
            })
            e_in["check"] = prev = self._check_of(prev, e_in)
            new_entries.append(e_in)
            rows_to_write.append(self._to_row(e_in))
            entry_no += 1

            e_out = {f: "" for f in self.fields}
            e_out.update({
                "Type": C_OUT, "Ref No": str(shift_no), "Cleaner": cleaner,
                "Time In": t_in, "Time Out": t_out, "Areas": areas,
                "Tasks Done": tasks, "Staff": cleaner, "Notes": notes,
                "entry": entry_no, "dt": dt_out, "tampered": False,
            })
            e_out["check"] = prev = self._check_of(prev, e_out)
            new_entries.append(e_out)
            rows_to_write.append(self._to_row(e_out))
            entry_no += 1
            shift_no += 1
        if not rows_to_write:
            return
        try:
            append_csv_rows(self.path, self.headers, rows_to_write)
            self.entries.extend(new_entries)
            self.last_check = prev
            self._set_tip()
            self.changed()
        except OSError:
            pass

    def changed(self):
        self._shifts = None
        self._requests = None

    def shifts(self):
        """shift number -> shift dict, built from C_IN / C_OUT / C_AMEND / C_VOID entries."""
        if self._shifts is not None:
            return self._shifts
        shifts = {}
        for e in self.entries:
            n = parse_int(e["Ref No"], default=None)
            if e["Type"] == C_IN and n is not None:
                t_in = parse_time(e["Time In"])
                dt_in = e["dt"].replace(hour=t_in[0], minute=t_in[1], second=0) if t_in else e["dt"]
                shifts[n] = {
                    "no": n, "dt": dt_in, "recorded_at": e["dt"], "cleaner": e["Cleaner"],
                    "time_in": e["Time In"] or e["dt"].strftime("%H:%M"),
                    "time_out": "", "out_at": None, "out_by": "",
                    "areas": "", "tasks": "", "staff": e["Staff"], "notes": e["Notes"],
                    "voided_at": None, "voided_by": "", "void_reason": "", "amended": "",
                    "status": S_IN, "tampered": e["tampered"],
                }
        for e in self.entries:
            if e["Type"] not in (C_OUT, C_AMEND, C_VOID):
                continue
            n = parse_int(e["Ref No"], default=None)
            s = shifts.get(n)
            if s is None:
                continue
            if e["Type"] == C_OUT:
                s["tampered"] = s["tampered"] or e["tampered"]
                t = parse_time(e["Time Out"])
                if t:
                    base_date = e["dt"].date() if e["dt"].date() > s["dt"].date() else s["dt"].date()
                    out = datetime.combine(base_date, datetime.min.time()).replace(hour=t[0], minute=t[1])
                    if out < s["dt"]:
                        out += timedelta(days=1)
                else:
                    out = e["dt"]
                s.update(
                    time_out=e["Time Out"] or e["dt"].strftime("%H:%M"),
                    out_at=out, out_by=e["Staff"],
                    areas=e["Areas"], tasks=e["Tasks Done"],
                    notes=e["Notes"] or s["notes"],
                    status=S_VOIDED if s["voided_at"] else S_DONE,
                )
            elif e["Type"] == C_AMEND:
                s["tampered"] = s["tampered"] or e["tampered"]
                t_in = parse_time(e["Time In"])
                if t_in:
                    s["recorded_at"] = s.get("recorded_at", s["dt"])
                    s["time_in"] = e["Time In"]
                    s["dt"] = s["dt"].replace(hour=t_in[0], minute=t_in[1], second=0)
                t = parse_time(e["Time Out"])
                if t:
                    out = s["dt"].replace(hour=t[0], minute=t[1], second=0)
                    if out < s["dt"]:
                        out += timedelta(days=1)
                    s.update(
                        time_out=e["Time Out"],
                        out_at=out,
                        out_by=s["out_by"] or e["Staff"],
                        status=S_VOIDED if s["voided_at"] else S_DONE,
                    )
                elif s["out_at"] and t_in and s["out_at"] < s["dt"]:
                    s["out_at"] += timedelta(days=1)
                s["amended"] = f"times amended by {e['Staff']}: {e['Notes']}"
            elif e["Type"] == C_VOID and e["Status"] != "supply":
                s["tampered"] = s["tampered"] or e["tampered"]
                s.update(voided_at=e["dt"], voided_by=e["Staff"], void_reason=e["Notes"], status=S_VOIDED)
        self._shifts = shifts
        return shifts

    def requests(self):
        """request number -> material request dict, built from C_REQ / C_ORD / C_DEL / C_VOID."""
        if self._requests is not None:
            return self._requests
        reqs = {}
        for e in self.entries:
            n = parse_int(e["Ref No"], default=None)
            if e["Type"] == C_REQ and n is not None:
                reqs[n] = {
                    "no": n, "dt": e["dt"], "cleaner": e["Cleaner"],
                    "areas": e["Areas"], "items": e["Items"],
                    "status": R_PENDING, "staff": e["Staff"], "notes": e["Notes"],
                    "ordered_at": None, "ordered_by": "",
                    "delivered_at": None, "delivered_by": "",
                    "emailed_at": None, "emailed_by": "",
                    "voided_at": None, "voided_by": "", "void_reason": "",
                    "tampered": e["tampered"],
                }
        for e in self.entries:
            if e["Type"] not in (C_ORD, C_DEL, C_MAIL, C_VOID):
                continue
            n = parse_int(e["Ref No"], default=None)
            r = reqs.get(n)
            if r is None:
                continue
            if e["Type"] == C_ORD:
                r["tampered"] = r["tampered"] or e["tampered"]
                r.update(status=R_ORDERED, ordered_at=e["dt"], ordered_by=e["Staff"])
                if e["Notes"]:
                    r["notes"] = (r["notes"] + " · " + e["Notes"]).strip(" ·")
            elif e["Type"] == C_DEL:
                r["tampered"] = r["tampered"] or e["tampered"]
                r.update(status=R_DELIVERED, delivered_at=e["dt"], delivered_by=e["Staff"])
                if e["Notes"]:
                    r["notes"] = (r["notes"] + " · " + e["Notes"]).strip(" ·")
            elif e["Type"] == C_MAIL:
                r["tampered"] = r["tampered"] or e["tampered"]
                r.update(emailed_at=e["dt"], emailed_by=e["Staff"])
            elif e["Type"] == C_VOID and e["Status"] == "supply":
                r["tampered"] = r["tampered"] or e["tampered"]
                r.update(status=R_VOIDED, voided_at=e["dt"], voided_by=e["Staff"], void_reason=e["Notes"])
        self._requests = reqs
        return reqs

    @staticmethod
    def shift_status(s):
        if s["voided_at"]:
            return S_VOIDED
        return S_DONE if s["out_at"] else S_IN

    def next_shift(self):
        return max([0] + list(self.shifts())) + 1

    def next_request(self):
        return max([0] + list(self.requests())) + 1

    def in_now(self):
        return [s for s in self.shifts().values() if self.shift_status(s) == S_IN]

    def forgotten(self):
        today = date.today()
        return [s for s in self.in_now() if s["dt"].date() < today]

    def pending_requests(self):
        return [r for r in self.requests().values() if r["status"] in (R_PENDING, R_ORDERED)]

    def supply_requests(self):
        return list(self.requests().values())


# --------------------------------------------------------------------------
# Emailing supply requests to the office manager
# --------------------------------------------------------------------------

DEFAULT_SUPPLIES_EMAIL = {"name": "", "to": "", "cc": ""}  # set in Settings > Supplies email (config.json)


def supplies_email(cfg):
    """Who supply requests are emailed to (Settings > Supplies email): name, to, cc."""
    out = dict(DEFAULT_SUPPLIES_EMAIL)
    saved = cfg.get("supplies_email")
    if isinstance(saved, dict):
        out.update({k: str(saved.get(k, v)).strip() for k, v in DEFAULT_SUPPLIES_EMAIL.items()})
    return out


def valid_email(text):
    return bool(re.fullmatch(r"[^\s@]+@[^\s@]+\.[^\s@]+", text or ""))


def send_email(to, subject, body, cc=""):
    """Sends an email from this PC. Returns "sent" when Outlook sent it, or "opened" when Outlook
    couldn't (not installed, the new Outlook, or no account) and the email was instead opened,
    filled in, in the default mail app for the member of staff to press Send. Raises if neither works."""
    try:
        import pythoncom
        import win32com.client
        pythoncom.CoInitialize()
        try:
            outlook = win32com.client.Dispatch("Outlook.Application")
            mail = outlook.CreateItem(0)  # olMailItem
            mail.To = to
            if cc:
                mail.CC = cc
            mail.Subject = subject
            mail.Body = body
            mail.Send()
            try:  # if Outlook wasn't open, push the Outbox now rather than when someone next opens it
                outlook.GetNamespace("MAPI").SendAndReceive(False)
            except Exception:
                pass
            return "sent"
        finally:
            pythoncom.CoUninitialize()
    except Exception:
        pass
    params = [("subject", subject), ("body", body)] + ([("cc", cc)] if cc else [])
    url = "mailto:" + quote(to) + "?" + "&".join(f"{k}={quote(v)}" for k, v in params)
    os.startfile(url)
    return "opened"


def supplies_email_text(reqs, staff_name, to_name):
    """Subject and body for a supply request email: one request, or all still to be ordered."""
    one = len(reqs) == 1
    subject = (f"Cleaning supplies needed - {req_name(reqs[0]['no'])}: {reqs[0]['items']}" if one
               else f"Cleaning supplies needed - {len(reqs)} requests to order")
    lines = [f"Hi {to_name.split()[0] if to_name.strip() else 'there'},", "",
             "The cleaner has asked for the following cleaning supplies"
             + (":" if one else f" ({len(reqs)} requests, oldest first):"), ""]
    for r in reqs:
        lines.append(f"{req_name(r['no'])}  -  {r['items']}")
        lines.append(f"    Requested {r['dt']:%A %d %B %Y} at {r['dt']:%H:%M} by {r['cleaner']}")
        if r["status"] == R_ORDERED and r["ordered_at"]:
            lines.append(f"    Marked as ordered {r['ordered_at']:%d/%m/%Y} by {r['ordered_by']}")
        if r["notes"]:
            lines.append(f"    Notes: {r['notes']}")
        lines.append("")
    lines += [f"Sent by {staff_name} from the Gatehouse app, {datetime.now():%d/%m/%Y %H:%M}.",
              "Once the items arrive, please mark the request as delivered in the app "
              "(Cleaner > More > Update supply)."]
    return subject, "\n".join(lines)


def build_email_tab(win, p):
    """Settings > Supplies email: who the Email supplies button on the Cleaner tab writes to."""
    cur = supplies_email(win.app.cfg)
    entries = {}
    for key, label, hint in (("name", "Office manager's name", "e.g. Jane Smith"),
                             ("to", "Email address (To)", "e.g. name@example.org"),
                             ("cc", "Copy to (CC, optional)", "one or more addresses, separated by ;")):
        win._label(p, label, top=0 if key == "name" else 10)
        e = PlaceholderEntry(p, hint, width=60)
        if cur[key]:
            e.set(cur[key])
        e.pack(fill="x", ipady=4)
        entries[key] = e

    def read():
        vals = {k: e.value() for k, e in entries.items()}
        if not vals["name"]:
            messagebox.showwarning("Supplies email", "Enter the office manager's name.", parent=win)
            return None
        if not valid_email(vals["to"]):
            messagebox.showwarning("Supplies email", "Enter a full email address, e.g. name@example.org.",
                                   parent=win)
            return None
        bad = [a for a in re.split(r"[;,\s]+", vals["cc"]) if a and not valid_email(a)]
        if bad:
            messagebox.showwarning("Supplies email", f"This doesn't look like an email address: {bad[0]}", parent=win)
            return None
        return vals

    def save(quiet=False):
        vals = read()
        if vals is None:
            return None
        win.app.cfg["supplies_email"] = vals
        win.app.save_cfg()
        if not quiet:
            win.app.set_message(f"✓ Supply request emails will go to {vals['name']} <{vals['to']}>")
        return vals

    def test():
        vals = save(quiet=True)
        if vals is None:
            return
        try:
            how = send_email(vals["to"], "Test from the Gatehouse app",
                             f"Hi {vals['name'].split()[0]},\n\nThis is a test. Cleaning supply requests from the "
                             f"Front Office app will be emailed to this address.\n\nSent by {win.admin['name']} "
                             f"on {datetime.now():%d/%m/%Y at %H:%M}.", vals["cc"])
        except Exception as e:
            messagebox.showerror("Supplies email", f"Could not send the test email:\n\n{e}", parent=win)
            return
        messagebox.showinfo("Supplies email", f"Test email sent to {vals['to']} through Outlook." if how == "sent"
                            else "Outlook couldn't send it from here, so the test email has been opened in this "
                                 "PC's mail app instead. Press Send there.", parent=win)

    row = tk.Frame(p, bg=PANEL)
    row.pack(fill="x", pady=(16, 0))
    HoverButton(row, text="Save", bg=TEAL, hover=TEAL_HOVER, command=save).pack(side="left")
    HoverButton(row, text="Send a test email", font=(FONT, 10, "bold"), command=test).pack(side="left", padx=10)
    win._note(p, "On the Cleaner tab, office staff see an Email supplies button (the cleaner doesn't). It asks "
                 "for a staff PIN, then emails the supply requests still to be ordered (or the one selected in "
                 "the list) to this address, through Outlook on this PC, and notes on each request who emailed it "
                 "and when. If Outlook can't send from this PC, the email opens ready to send in the mail app "
                 "instead.")


# --------------------------------------------------------------------------
# Simple Pop-up Dialogs: Check-out Checklist & Supply Request
# --------------------------------------------------------------------------

class CheckOutDialog(Dialog):
    """Clean, easy-to-read checklist when checking out."""

    def __init__(self, parent, app, shift, time_locked=False):
        super().__init__(parent, "Complete checklist & check out", resizable=True)
        self.app = app
        self.shift = shift
        S = app.S
        self.minsize(S(900), S(520))

        now = datetime.now()
        same_day = shift["dt"].date() == now.date()
        self.heading(
            f"Check out  ·  {shift['cleaner']}",
            f"Checked in at {shift['time_in']}. Choose an answer for every room, then press Check out.",
        )

        foot = tk.Frame(self.body, bg=PANEL)
        foot.pack(side="bottom", fill="x", pady=(S(14), 0))
        self.error = tk.Label(foot, text="", font=(FONT, 10, "bold"), fg=RED, bg=PANEL, anchor="w")
        self.error.pack(side="left", fill="x", expand=True)
        HoverButton(foot, text="Check out", bg="primary",
                    font=(FONT, 12, "bold"), pady=10, command=self.confirm).pack(side="right")
        HoverButton(foot, text="Cancel", command=self.cancel).pack(side="right", padx=(0, 8))

        # Time out & Notes row
        top = tk.Frame(self.body, bg=PANEL)
        top.pack(fill="x", pady=(S(12), S(10)))
        tk.Label(top, text="Time out:", font=(FONT, 11, "bold"), fg=MUTED, bg=PANEL).pack(side="left")
        self.default_time = now.strftime("%H:%M") if same_day else ""
        self.time_var = tk.StringVar(value=self.default_time)
        time_box = tk.Entry(top, textvariable=self.time_var, width=8, **entry_opts())
        time_box.pack(side="left", padx=(8, 20), ipady=4)
        if time_locked:  # a cleaner checks out now; office staff can amend the time afterwards
            time_box.config(state="readonly")

        tk.Label(top, text="Note (optional):", font=(FONT, 11, "bold"), fg=MUTED, bg=PANEL).pack(side="left")
        self.note_var = tk.StringVar(value=shift["notes"])
        tk.Entry(top, textvariable=self.note_var, width=30, **entry_opts()).pack(
            side="left", padx=(8, 0), fill="x", expand=True, ipady=4
        )

        # A tile for each room. Scrolls if it doesn't all fit on a small screen.
        view = tk.Frame(self.body, bg=PANEL)
        view.pack(fill="both", expand=True)
        # asked for in the canvas's size, not with geometry(): centring the window goes by what it asks for
        self.canvas = tk.Canvas(view, bg=PANEL, bd=0, highlightthickness=0,
                                width=min(S(1230), self.winfo_screenwidth() - S(90)),
                                height=min(S(690), self.winfo_screenheight() - S(290)))
        self.scrollbar = ttk.Scrollbar(view, orient="vertical", command=self.canvas.yview)
        self.canvas.configure(yscrollcommand=self.scrollbar.set)
        self.canvas.pack(side="left", fill="both", expand=True)
        cols = tk.Frame(self.canvas, bg=PANEL)
        window = self.canvas.create_window(0, 0, window=cols, anchor="nw")

        def fit(_=None):
            self.canvas.itemconfigure(window, width=self.canvas.winfo_width())
            self.canvas.configure(scrollregion=(0, 0, cols.winfo_reqwidth(), cols.winfo_reqheight()))
            if cols.winfo_reqheight() > self.canvas.winfo_height():
                self.scrollbar.pack(side="right", fill="y", padx=(S(6), 0))
            else:
                self.scrollbar.pack_forget()
                self.canvas.yview_moveto(0)

        self.canvas.bind("<Configure>", fit)
        cols.bind("<Configure>", fit)
        self.canvas.configure(yscrollincrement=S(20))

        def _wheel(e):
            if self.canvas.winfo_exists() and cols.winfo_reqheight() > self.canvas.winfo_height():
                steps = int(-e.delta / 120) or (-1 if e.delta > 0 else 1)
                self.canvas.yview_scroll(steps * 2, "units")

        self.canvas.bind("<Enter>", lambda e: self.canvas.bind_all("<MouseWheel>", _wheel))
        self.canvas.bind("<Leave>", lambda e: self.canvas.unbind_all("<MouseWheel>"))
        self.bind("<Destroy>", lambda e: self.canvas.unbind_all("<MouseWheel>") if e.widget is self else None)
        enable_drag_scroll(self.canvas)

        self.rooms = []
        for i, spec in enumerate(CHECKLIST_ROOMS):
            cols.columnconfigure(i % 3, weight=1, uniform="room")
            self.rooms.append(self._room_tile(cols, spec, i // 3, i % 3))
        self._show_progress()

    def _room_tile(self, parent, spec, row, column):
        S = self.app.S
        floor, room_name, log_name, skip_word, tasks = spec
        tile = tk.Frame(parent, bg=PANEL_2)
        tile.grid(row=row, column=column, sticky="nsew",
                  padx=(0 if column == 0 else S(10), 0), pady=(0 if row == 0 else S(10), 0))
        stripe = tk.Frame(tile, bg=BORDER, height=S(4))
        stripe.pack(fill="x")
        tk.Label(tile, text=floor, font=(FONT, 10, "bold"), fg=MUTED, bg=PANEL_2,
                 anchor="w").pack(fill="x", padx=14, pady=(10, 0))
        tk.Label(tile, text=room_name, font=(FONT, 13, "bold"), fg=TEXT, bg=PANEL_2,
                 anchor="w").pack(fill="x", padx=14)

        room = {"name": log_name, "word": skip_word.lower(), "state": None, "stripe": stripe, "buttons": {},
                "tasks": tasks, "vars": []}
        row_btns = tk.Frame(tile, bg=PANEL_2)
        row_btns.pack(fill="x", padx=14, pady=(8, 6))
        for key, text in (("done", "Done"), ("part", "Part done"), ("skip", skip_word)):
            row_btns.columnconfigure(len(room["buttons"]), weight=1, uniform="answer")
            btn = HoverButton(row_btns, text=text, font=(FONT, 11, "bold"), padx=4, pady=9,
                              command=lambda k=key, r=room: self.answer(r, k))
            btn.grid(row=0, column=len(room["buttons"]), sticky="ew", padx=(0 if not room["buttons"] else S(4), 0))
            room["buttons"][key] = btn

        # what "Done" covers; Part done swaps it for tick boxes
        room["detail"] = tk.Frame(tile, bg=PANEL_2)
        room["detail"].pack(fill="both", expand=True, padx=14, pady=(0, 12))
        room["list"] = tk.Label(room["detail"], text=SUMMARY_SEP.join(tasks), font=(FONT, 10), fg=MUTED, bg=PANEL_2,
                                anchor="nw", justify="left", wraplength=S(365))
        room["list"].pack(fill="x")
        room["ticks"] = tk.Frame(room["detail"], bg=PANEL_2)
        tk.Label(room["ticks"], text="Tick what you did:", font=(FONT, 10, "bold"), fg=TEXT, bg=PANEL_2,
                 anchor="w").pack(fill="x", pady=(0, 2))
        for task in tasks:
            var = tk.BooleanVar(value=False)
            CheckBox(
                room["ticks"], text=task, variable=var, font=(FONT, 10),
                fg=TEXT, bg=PANEL_2, selectcolor=PANEL, activebackground=PANEL_2,
                activeforeground=TEXT, anchor="w", justify="left", wraplength=S(345),
                bd=0, highlightthickness=0,
            ).pack(fill="x", pady=1)
            room["vars"].append(var)
        room["why"] = PlaceholderEntry(room["detail"], "Why? e.g. no bleach left (optional)")
        return room

    def answer(self, room, key):
        """Done, Part done, or Not done / Locked: colours the tile and shows what that answer needs."""
        room["state"] = key
        colours = {"done": (GREEN, GREEN_HOVER), "part": (ORANGE, ORANGE_HOVER), "skip": (RED, RED_HOVER)}
        if room["word"] == "locked":
            colours["skip"] = (BLUE, BLUE_HOVER)
        for k, btn in room["buttons"].items():
            if k == key:
                btn.set_colors(*colours[k], "#ffffff")
            else:
                btn.set_colors(GREY_BTN, GREY_HOVER, TEXT)
        room["stripe"].config(bg=colours[key][0])
        for w in (room["list"], room["ticks"], room["why"]):
            w.pack_forget()
        if key == "part":
            room["ticks"].pack(fill="x")
            room["why"].pack(fill="x", pady=(8, 0), ipady=4)
        else:
            room["list"].pack(fill="x")
            if key == "skip" and room["word"] != "locked":  # a locked door explains itself
                room["why"].pack(fill="x", pady=(8, 0), ipady=4)
        self._show_progress()

    def _show_progress(self):
        answered = sum(1 for r in self.rooms if r["state"])
        self.error.config(fg=MUTED, text=f"{answered} of {len(self.rooms)} rooms answered")

    @staticmethod
    def _room_line(room):
        """(line for the log, whether any of the room's work was done)"""
        why = room["why"].value()
        why = f" ({why})" if why and room["state"] != "done" and not (room["state"] == "skip" and room["word"] == "locked") else ""
        if room["state"] == "done":
            return f"{room['name']}: done", True
        if room["state"] == "skip":
            return f"{room['name']}: {room['word']}{why}", False
        missed = [t for t, v in zip(room["tasks"], room["vars"]) if not v.get()]
        if not missed:  # ticked the lot
            return f"{room['name']}: done", True
        return f"{room['name']}: part done, missed {'; '.join(missed)}{why}", True

    def _problem(self, text):
        self.error.config(fg=RED, text=text)

    def confirm(self):
        t = parse_time(self.time_var.get())
        if not t:
            self._problem("Enter the time out as HH:MM, e.g. 12:30")
            return
        t_in = parse_time(self.shift["time_in"])
        if t_in and (t[0], t[1]) < t_in:
            self._problem(f"Time out cannot be before check-in ({self.shift['time_in']}).")
            return
        waiting = [r["name"] for r in self.rooms if not r["state"]]
        if waiting:
            self._problem("Still to answer: " + ", ".join(waiting))
            return
        no_ticks = [r["name"] for r in self.rooms if r["state"] == "part" and not any(v.get() for v in r["vars"])]
        if no_ticks:
            self._problem("Tick what you did, or choose Not done: " + ", ".join(no_ticks))
            return
        lines = [self._room_line(r) for r in self.rooms]
        if not any(worked for _, worked in lines):
            self._problem("At least one room must be done or part done.")
            return

        self.result = {
            "time_out": hhmm(t),
            "time_edited": hhmm(t) != self.default_time,
            "areas": "; ".join(r["name"] for r, (_, worked) in zip(self.rooms, lines) if worked),
            "tasks": SUMMARY_SEP.join(line for line, _ in lines),
            "notes": self.note_var.get().strip(),
        }
        self.close()


ROOM_INFO = {name: (floor, label, tasks) for floor, label, name, _, tasks in CHECKLIST_ROOMS}
ROOM_NAMES = [r[2] for r in CHECKLIST_ROOMS]


def enable_drag_scroll(canvas, step=20):
    """Enables finger/mouse drag scrolling on a tk.Canvas with yscrollincrement."""
    drag = {"y": 0, "acc": 0}

    def _start(e):
        drag["y"] = e.y_root
        drag["acc"] = 0

    def _move(e):
        drag["acc"] += drag["y"] - e.y_root
        drag["y"] = e.y_root
        while abs(drag["acc"]) >= step:
            unit = 1 if drag["acc"] > 0 else -1
            canvas.yview_scroll(unit, "units")
            drag["acc"] -= unit * step

    canvas.bind("<ButtonPress-1>", _start, add="+")
    canvas.bind("<B1-Motion>", _move, add="+")


def room_results(shift_or_tasks, areas=""):
    """What a check-out recorded for each room, in order: {room: {"state", "missed", "why"}}.
    state is "done", "part", "not done" or "locked"; missed lists the tasks left out of a part-done
    room; why is the reason typed, if any. Also supports historical shifts from cleaner_history.csv."""
    if isinstance(shift_or_tasks, dict):
        raw = shift_or_tasks.get("tasks") or ""
        areas = shift_or_tasks.get("areas") or areas
    else:
        raw = shift_or_tasks or ""
    if ": " not in raw:
        low_raw = raw.lower()
        if "checklists completed" in low_raw or "checklist completed" in low_raw:
            explicit = [a.strip() for a in re.split(r"[,;]", areas or "") if a.strip() in ROOM_NAMES]
            if explicit:
                matched = explicit
            elif "kitchen checklist" in low_raw:
                matched = [r for r in ROOM_NAMES if "Kitchen" in r]
            else:
                matched = list(ROOM_NAMES)
            return {r: {"state": "done", "missed": [], "why": ""} for r in matched}
        return {}
    out = {}
    for part in raw.split(SUMMARY_SEP):
        name, sep, what = part.partition(": ")
        if not sep:
            continue
        low = what.lower()
        if low == "done":
            out[name] = {"state": "done", "missed": [], "why": ""}
        elif low.startswith("part done") or low.startswith("missed"):
            if "missed — " in what:
                rest = what.split("missed — ", 1)[1]
            elif "Missed — " in what:
                rest = what.split("Missed — ", 1)[1]
            elif "missed " in what:
                rest = what.split("missed ", 1)[1]
            else:
                rest = ""
            known = ROOM_INFO.get(name, ("", "", []))[2]
            rest = rest.strip()
            why = ""
            # Extract trailing (reason) first so words inside why never match another task in known
            pieces = [p.strip() for p in rest.split("; ") if p.strip()]
            if pieces:
                last_p = pieces[-1]
                if last_p not in known and last_p.endswith(")"):
                    matched_known = [t for t in known if last_p.startswith(t + " (")]
                    if matched_known:
                        t_match = max(matched_known, key=len)
                        why = last_p[len(t_match) + 2:-1].strip()
                        pieces[-1] = t_match
                    elif " (" in last_p:
                        idx = last_p.rfind(" (")
                        why = last_p[idx + 2:-1].strip()
                        pieces[-1] = last_p[:idx].strip()
            clean_rest = "; ".join(pieces)
            missed = [t for t in known if t in pieces or t in clean_rest]
            if not missed and pieces:
                missed = pieces
            out[name] = {"state": "part", "missed": missed, "why": why}
        else:
            state = "locked" if low.startswith("locked") else "not done"
            why = what[len(state):].strip() if low.startswith(state) else what
            out[name] = {"state": state, "missed": [], "why": why.strip().strip("()")}
    return out


def shift_minutes(s):
    """Minutes from time in to time out, or None if either is missing or they don't make sense."""
    t_in, t_out = parse_time(s["time_in"] or ""), parse_time(s["time_out"] or "")
    if not t_in or not t_out:
        return None
    m = (t_out[0] * 60 + t_out[1]) - (t_in[0] * 60 + t_in[1])
    if m < 0:
        m += 24 * 60
    return m


def hours_text(minutes):
    h, m = divmod(int(round(minutes)), 60)
    return f"{h}h {m:02d}m" if h else f"{m}m"


def _scroll_area(parent, app, max_height, window):
    """A frame that scrolls (wheel or drag) once its content is taller than max_height. Returns it.
    The wheel works anywhere in window."""
    S = app.S
    canvas = tk.Canvas(parent, bg=PANEL, highlightthickness=0, bd=0, yscrollincrement=S(20), width=S(620))
    canvas.pack(fill="both", expand=True)
    inner = tk.Frame(canvas, bg=PANEL)
    win = canvas.create_window(0, 0, window=inner, anchor="nw")

    def fit(_=None):
        canvas.configure(scrollregion=canvas.bbox("all"), height=min(max_height, inner.winfo_reqheight()))
    inner.bind("<Configure>", fit)
    canvas.bind("<Configure>", lambda e: canvas.itemconfigure(win, width=e.width))

    def wheel(e):
        if canvas.winfo_exists() and inner.winfo_reqheight() > canvas.winfo_height():
            steps = int(-e.delta / 120) or (-1 if e.delta > 0 else 1)
            canvas.yview_scroll(steps * 2, "units")

    canvas.bind("<Enter>", lambda e: canvas.bind_all("<MouseWheel>", wheel))
    canvas.bind("<Leave>", lambda e: canvas.unbind_all("<MouseWheel>"))
    window.bind("<Destroy>", lambda e: canvas.unbind_all("<MouseWheel>") if e.widget is window else None, add="+")
    enable_drag_scroll(canvas, step=S(20))
    return inner


class ShiftDetailDialog(Dialog):
    """For office staff: one cleaning visit in full. Its times, each room with every task ticked or
    missed and the reason given, notes and corrections, and how it compares with the visit before."""

    STATES = {"done": ("Done", "GREEN"), "part": ("Part done", "AMBER"), "not done": ("Not done", "RED"),
              "locked": ("Locked", "BLUE")}

    def __init__(self, parent, shift, store=None, app=None):
        super().__init__(parent, "Cleaning visit", resizable=True)
        import uikit
        app = app or parent
        S = app.S
        status = CleanerStore.shift_status(shift)
        minutes = shift_minutes(shift)
        rooms = room_results(shift)
        sub = [shift_name(shift["no"])]
        sub.append("still checked in" if status == S_IN else "voided" if status == S_VOIDED else "finished")
        self.heading(f"{shift['cleaner'] or '(no name)'}  ·  {shift['dt']:%A %d %B %Y}", "  ·  ".join(sub))

        # the visit before, to compare with
        prev = None
        if store is not None:
            earlier = [s for s in store.shifts().values() if s["dt"] < shift["dt"] and
                       CleanerStore.shift_status(s) == S_DONE]
            prev = max(earlier, key=lambda s: s["dt"], default=None)
        prev_rooms = room_results(prev) if prev else {}

        # three figures across the top
        tiles = tk.Frame(self.body, bg=PANEL)
        tiles.pack(fill="x", pady=(S(14), 0))
        task_total = sum(len(ROOM_INFO.get(n, ("", "", []))[2]) for n, r in rooms.items())
        task_done = sum(len(ROOM_INFO.get(n, ("", "", []))[2]) - len(r["missed"]) for n, r in rooms.items()
                        if r["state"] in ("done", "part"))
        full = sum(1 for r in rooms.values() if r["state"] == "done")
        figures = [
            ("Time on site", f"{shift['time_in']} – {shift['time_out'] or 'now'}",
             hours_text(minutes) if minutes is not None else "still here" if status == S_IN else "not known"),
            ("Rooms done in full", f"{full} of {len(rooms)}" if rooms else "—",
             "checked room by room" if rooms else "paper checklist: summary only"),
            ("Tasks ticked off", f"{task_done} of {task_total}" if task_total else "—",
             f"{task_total - task_done} missed" if task_total and task_done < task_total else
             "every task done" if task_total else ""),
        ]
        for i, (title, value, small) in enumerate(figures):
            tiles.columnconfigure(i, weight=1, uniform="fig")
            card = uikit.Card(tiles, app, fill=PANEL_2, pad=0, radius=12, shadow=False)
            card.configure(width=S(150))  # a canvas asks for ~380 px by default, which made the window too wide
            card.grid(row=0, column=i, sticky="nsew", padx=(0 if i == 0 else S(8), 0))
            tk.Label(card.inner, text=title, font=(FONT, 9, "bold"), fg=MUTED, bg=PANEL_2,
                     anchor="w").pack(fill="x", padx=S(12), pady=(S(10), 0))
            tk.Label(card.inner, text=value, font=(FONT, 16, "bold"), fg=TEXT, bg=PANEL_2,
                     anchor="w").pack(fill="x", padx=S(12))
            tk.Label(card.inner, text=small, font=(FONT, 9), fg=MUTED, bg=PANEL_2,
                     anchor="w").pack(fill="x", padx=S(12), pady=(0, S(10)))

        area = tk.Frame(self.body, bg=PANEL)
        area.pack(fill="both", expand=True, pady=(S(14), 0))
        inner = _scroll_area(area, app, max(S(300), app.winfo_screenheight() - S(430)), self)
        if rooms:
            grid = tk.Frame(inner, bg=PANEL)
            grid.pack(fill="x")
            for i, (name, r) in enumerate(rooms.items()):
                grid.columnconfigure(i % 2, weight=1, uniform="room")
                self._room_tile(grid, app, name, r, prev_rooms.get(name)).grid(
                    row=i // 2, column=i % 2, sticky="nsew", padx=(0 if i % 2 == 0 else S(8), 0), pady=(0, S(8)))
        elif shift["tasks"] or shift["areas"]:
            box = tk.Frame(inner, bg=PANEL_2)
            box.pack(fill="x")
            for label, text in (("Areas", shift["areas"]), ("Recorded", shift["tasks"])):
                if text:
                    tk.Label(box, text=label, font=(FONT, 9, "bold"), fg=MUTED, bg=PANEL_2,
                             anchor="w").pack(fill="x", padx=S(14), pady=(S(10), 0))
                    tk.Label(box, text=text.replace("; ", ", "), font=(FONT, 11), fg=TEXT, bg=PANEL_2, anchor="w",
                             justify="left", wraplength=S(560)).pack(fill="x", padx=S(14), pady=(0, S(10)))
        else:
            tk.Label(inner, text="Still checked in: the rooms are recorded at check-out.", font=(FONT, 11),
                     fg=MUTED, bg=PANEL, anchor="w").pack(fill="x")

        # everything else that was recorded about the visit
        facts = []
        rec_dt = shift.get("recorded_at", shift["dt"])
        if rec_dt.strftime("%H:%M") != shift["time_in"]:
            facts.append(f"Check-in recorded at {rec_dt:%H:%M}, for {shift['time_in']}.")
        if shift["out_by"] and shift["out_by"] != shift["cleaner"]:
            facts.append(f"Checked out by {shift['out_by']}.")
        if shift["notes"]:
            facts.append(f"Note: {shift['notes']}")
        if shift["amended"]:
            facts.append(shift["amended"][0].upper() + shift["amended"][1:] + ".")
        if shift["voided_at"]:
            facts.append(f"Voided by {shift['voided_by']} on {day_text(shift['voided_at'])}: {shift['void_reason']}")
        if prev:
            facts.append(f"Visit before: {friendly_date(prev['dt'])} by {prev['cleaner']}, "
                         f"{(lambda t: t[:1].lower() + t[1:])(card_summary(prev['tasks'])) if prev['tasks'] else 'no rooms recorded'}.")
        for i, text in enumerate(facts):
            tk.Label(self.body, text=text, font=(FONT, 10), fg=RED if text.startswith("Voided") else MUTED, bg=PANEL,
                     anchor="w", justify="left", wraplength=S(600)).pack(fill="x", pady=(S(10) if i == 0 else S(2), 0))
        self.button_row("Close", cancel_text=None)
        self.minsize(S(620), S(300))

    def _room_tile(self, parent, app, name, r, before):
        import gatehouse as core
        S = app.S
        floor, label, tasks = ROOM_INFO.get(name, ("", name, []))
        word, colour_name = self.STATES[r["state"]]
        colour = getattr(core, colour_name)
        tile = tk.Frame(parent, bg=PANEL_2)
        tk.Frame(tile, bg=colour, width=S(4)).pack(side="left", fill="y")
        body = tk.Frame(tile, bg=PANEL_2)
        body.pack(side="left", fill="both", expand=True, padx=S(12), pady=S(10))
        top = tk.Frame(body, bg=PANEL_2)
        top.pack(fill="x")
        tk.Label(top, text=word, font=(FONT, 9, "bold"), fg=colour, bg=core.mix(PANEL_2, colour, 0.2),
                 padx=S(8), pady=S(2)).pack(side="right", anchor="n")
        tk.Label(top, text=label, font=(FONT, 11, "bold"), fg=TEXT, bg=PANEL_2, anchor="w").pack(fill="x")
        if floor:
            tk.Label(body, text=floor, font=(FONT, 9), fg=MUTED, bg=PANEL_2, anchor="w").pack(fill="x")
        lines = []
        if r["state"] == "done":
            lines.append(("✓", GREEN, f"All {plural(len(tasks), 'task')} done" if tasks else "Done"))
        elif r["state"] == "part":
            for t in tasks:
                lines.append(("✗", RED, t) if t in r["missed"] else ("✓", GREEN, t))
            for t in r["missed"]:
                if t not in tasks:
                    lines.append(("✗", RED, t))
        else:
            lines.append(("✗", colour, "Room not cleaned" if r["state"] == "not done" else "Door locked: not cleaned"))
        for mark, mark_colour, text in lines:
            row = tk.Frame(body, bg=PANEL_2)
            row.pack(fill="x", pady=(S(3), 0))
            tk.Label(row, text=mark, font=(FONT, 10, "bold"), fg=mark_colour, bg=PANEL_2, width=2,
                     anchor="nw").pack(side="left", anchor="n")
            tk.Label(row, text=text, font=(FONT, 10), fg=TEXT if mark == "✓" and r["state"] == "done" else
                     MUTED if mark == "✓" else TEXT, bg=PANEL_2, anchor="w", justify="left",
                     wraplength=S(240)).pack(side="left", fill="x", expand=True)
        if r["why"]:
            tk.Label(body, text=f"Reason: {r['why']}", font=(FONT, 10, "italic"), fg=AMBER, bg=PANEL_2, anchor="w",
                     justify="left", wraplength=S(250)).pack(fill="x", pady=(S(6), 0))
        if r["state"] != "done" and before and before["state"] != "done":
            tk.Label(body, text="Not done in full on the visit before either", font=(FONT, 9, "bold"), fg=RED,
                     bg=PANEL_2, anchor="w").pack(fill="x", pady=(S(6), 0))
        return tile


class CleanerReportsWindow(Dialog):
    """Cleaner → Reports, for office staff: visits, rooms, missed tasks, cleaners and supplies over any
    dates, as charts and tables."""

    def __init__(self, app, store):
        super().__init__(app, "Cleaner reports", resizable=True)
        import uikit
        import insights
        self.app, self.store = app, store
        S = app.S
        self.geometry(f"{S(1180)}x{S(760)}")
        self.minsize(S(900), S(600))
        self.heading("Cleaner reports", "Cleaning visits by the day they started, and supply requests by the day "
                                        "they were made. Voided entries aren't counted.")
        bar = tk.Frame(self.body, bg=PANEL)
        bar.pack(fill="x", pady=(16, 0))
        tk.Label(bar, text="From", font=(FONT, 10, "bold"), fg=MUTED, bg=PANEL).pack(side="left")
        self.from_entry = number_box(tk.Entry(bar, width=11, **entry_opts()), "date")
        self.from_entry.pack(side="left", padx=(6, 12), ipady=4)
        tk.Label(bar, text="To", font=(FONT, 10, "bold"), fg=MUTED, bg=PANEL).pack(side="left")
        self.to_entry = number_box(tk.Entry(bar, width=11, **entry_opts()), "date")
        self.to_entry.pack(side="left", padx=(6, 8), ipady=4)
        HoverButton(bar, text="Show", bg=TEAL, hover=TEAL_HOVER, font=(FONT, 10, "bold"),
                    command=self.run).pack(side="left", padx=(0, 16))
        today = date.today()
        month_start = today.replace(day=1)
        last_month_end = month_start - timedelta(days=1)
        for text, start, end in (("This week", today - timedelta(days=today.weekday()), today),
                                 ("This month", month_start, today),
                                 ("Last month", last_month_end.replace(day=1), last_month_end),
                                 ("Last 3 months", today - timedelta(days=90), today),
                                 ("All time", None, None)):
            HoverButton(bar, text=text, font=(FONT, 9, "bold"), padx=10, pady=4,
                        command=lambda s=start, e=end: self.set_range(s, e)).pack(side="left", padx=2)
        for e in (self.from_entry, self.to_entry):
            e.bind("<Return>", lambda ev: self.run())

        cards = tk.Frame(self.body, bg=PANEL)
        cards.pack(fill="x", pady=(16, 0))
        self.card_values = {}
        for i, (key, title) in enumerate([("visits", "Visits"), ("hours", "Time on site"),
                                          ("full", "Rooms done in full"), ("missed", "Rooms not done"),
                                          ("supplies", "Supply requests")]):
            cards.columnconfigure(i, weight=1, uniform="card")
            holder = uikit.Card(cards, app, fill=PANEL_2, pad=0, radius=12, shadow=False)
            holder.grid(row=0, column=i, sticky="nsew", padx=(0 if i == 0 else 6, 0))
            card = holder.inner
            tk.Label(card, text=title, font=(FONT, 9, "bold"), fg=MUTED, bg=PANEL_2,
                     anchor="w").pack(fill="x", padx=12, pady=(10, 0))
            val = tk.Label(card, text="0", font=(FONT, 16, "bold"), fg=TEXT, bg=PANEL_2, anchor="w")
            val.pack(fill="x", padx=12)
            val.sub = tk.Label(card, text="", font=(FONT, 8), fg=MUTED, bg=PANEL_2, anchor="w")
            val.sub.pack(fill="x", padx=12, pady=(0, 10))
            self.card_values[key] = val

        nb = ttk.Notebook(self.body)
        self.charts = insights.CleanerCharts(nb, app, self)
        nb.pack(fill="both", expand=True, pady=(16, 0))
        self.visit_tree = self._tree(nb, [("no", "Visit", 70, "w"), ("date", "Date", 100, "w"),
                                          ("cleaner", "Cleaner", 130, "w"), ("in", "In", 60, "w"),
                                          ("out", "Out", 60, "w"), ("time", "Time", 80, "e"),
                                          ("rooms", "Rooms", 360, "w"), ("notes", "Notes", 200, "w")])
        self.room_tree = self._tree(nb, [("room", "Room", 220, "w"), ("floor", "Floor", 110, "w"),
                                         ("checked", "Checked", 80, "e"), ("done", "Done in full", 100, "e"),
                                         ("part", "Part done", 90, "e"), ("not", "Not done", 90, "e"),
                                         ("locked", "Locked", 80, "e"), ("pct", "% in full", 90, "e")])
        self.supply_tree = self._tree(nb, [("no", "Request", 80, "w"), ("date", "Asked", 100, "w"),
                                           ("cleaner", "By", 120, "w"), ("items", "Items", 420, "w"),
                                           ("status", "Status", 100, "w"), ("days", "Days to deliver", 120, "e")])
        nb.add(self.charts, text="Charts")
        nb.add(self.visit_tree.master, text="Visits")
        nb.add(self.room_tree.master, text="Rooms")
        nb.add(self.supply_tree.master, text="Supplies")
        self.visit_tree.bind("<Double-1>", lambda e: self.open_visit())
        self.supply_tree.bind("<Double-1>", lambda e: self.open_supply())
        row = tk.Frame(self.visit_tree.master, bg=PANEL)
        row.pack(side="bottom", fill="x", pady=(8, 0), before=self.visit_tree)
        HoverButton(row, text="Details for the selected visit", font=(FONT, 10, "bold"),
                    command=self.open_visit).pack(side="left")
        tk.Label(row, text="or double-click a row", font=(FONT, 9), fg=DIM, bg=PANEL).pack(side="left", padx=8)

        foot = tk.Frame(self.body, bg=PANEL)
        foot.pack(side="bottom", fill="x", pady=(14, 0), before=nb)
        HoverButton(foot, text="Close", command=self.cancel).pack(side="right")
        HoverButton(foot, text="Export to Excel…", font=(FONT, 10, "bold"),
                    command=self.export).pack(side="left")
        self.set_range(month_start, today)

    def _tree(self, parent, columns):
        frame = tk.Frame(parent, bg=PANEL)
        tree = ttk.Treeview(frame, columns=[c[0] for c in columns], show="headings", style="Dark.Treeview",
                            selectmode="browse")
        for key, text, width, anchor in columns:
            tree.heading(key, text=text, anchor=anchor)
            tree.column(key, width=self.app.S(width), anchor=anchor, stretch=True)
        make_sortable(tree)
        sb = ttk.Scrollbar(frame, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        tree.pack(side="left", fill="both", expand=True)
        tree.tag_configure("odd", background=ROW_B)
        tree.tag_configure("even", background=ROW_A)
        return tree

    def set_range(self, start, end):
        if start is None:
            start = min((s["dt"].date() for s in self.store.shifts().values()), default=date.today())
            end = date.today()
        for entry, d in ((self.from_entry, start), (self.to_entry, end)):
            entry.delete(0, "end")
            entry.insert(0, d.strftime(UI_DATE_FMT))
        self.run()

    def _shifts_in(self, start, end):
        out = []
        for s in sorted(self.store.shifts().values(), key=lambda s: s["dt"]):
            if start <= s["dt"].date() <= end and CleanerStore.shift_status(s) != S_VOIDED:
                out.append(dict(s, minutes=shift_minutes(s),
                                rooms={n: (r["state"], r["missed"]) for n, r in room_results(s).items()}))
        return out

    def run(self):
        start, end = parse_ui_date(self.from_entry.get()), parse_ui_date(self.to_entry.get())
        if start is None or end is None:
            messagebox.showwarning("Reports", "Please enter dates as DD/MM/YYYY.", parent=self)
            return
        if start > end:
            start, end = end, start
        self.range = (start, end)
        shifts = self._shifts_in(start, end)
        before = self._shifts_in(start - (end - start) - timedelta(days=1), start - timedelta(days=1))
        reqs = [r for r in sorted(self.store.supply_requests(), key=lambda r: r["dt"])
                if r["status"] != R_VOIDED and start <= r["dt"].date() <= end]
        live_reqs = reqs
        self.shifts = shifts
        self.reqs = reqs

        timed = [s["minutes"] for s in shifts if s["minutes"]]
        results = [state for s in shifts for state, _ in s["rooms"].values()]
        cv = self.card_values
        cv["visits"].config(text=str(len(shifts)))
        cv["visits"].sub.config(text=f"{len({s['cleaner'] for s in shifts})} cleaner(s)" if shifts else "none")
        cv["hours"].config(text=hours_text(sum(timed)) if timed else "—")
        cv["hours"].sub.config(text=f"about {hours_text(sum(timed) / len(timed))} a visit" if timed else "")
        full = results.count("done")
        cv["full"].config(text=f"{full * 100 // len(results)}%" if results else "—")
        cv["full"].sub.config(text=f"{full} of {len(results)} room checks" if results else "no room checklists")
        missed = results.count("not done") + results.count("locked")
        cv["missed"].config(text=str(missed), fg=RED if missed else TEXT)
        cv["missed"].sub.config(text=f"plus {results.count('part')} part done" if results.count("part") else "")
        waiting = [r for r in live_reqs if r["status"] in (R_PENDING, R_ORDERED)]
        cv["supplies"].config(text=str(len(live_reqs)))
        cv["supplies"].sub.config(text=f"{len(waiting)} still waiting" if waiting else "all delivered"
                                  if live_reqs else "")

        def fill(tree, rows):
            tree.delete(*tree.get_children())
            for n, (iid, values) in enumerate(rows):
                tree.insert("", "end", iid=iid, values=values, tags=("odd" if n % 2 else "even",))
            tree.resort()

        fill(self.visit_tree, [(str(s["no"]), (shift_name(s["no"]), s["dt"].strftime("%d/%m/%Y"), s["cleaner"],
                                               s["time_in"], s["time_out"] or "still in",
                                               hours_text(s["minutes"]) if s["minutes"] is not None else "",
                                               card_summary(s["tasks"]) if s["tasks"] else "",
                                               " · ".join(x for x in (s["notes"], s["amended"]) if x)))
                               for s in reversed(shifts)])
        counts = {}
        for s in shifts:
            for room, (state, _) in s["rooms"].items():
                counts.setdefault(room, {"done": 0, "part": 0, "not done": 0, "locked": 0})[state] += 1
        order = [r[2] for r in CHECKLIST_ROOMS] + sorted(set(counts) - {r[2] for r in CHECKLIST_ROOMS})
        self.room_rows = [
            (ROOM_INFO.get(room, ("", room, []))[1], ROOM_INFO.get(room, ("",))[0],
             sum(c.values()), c["done"], c["part"], c["not done"], c["locked"],
             f"{c['done'] * 100 // sum(c.values())}%")
            for room in order if room in counts for c in (counts[room],)
        ]
        fill(self.room_tree, [(room, (ROOM_INFO.get(room, ("", room, []))[1], ROOM_INFO.get(room, ("",))[0],
                                      sum(c.values()), c["done"], c["part"], c["not done"], c["locked"],
                                      f"{c['done'] * 100 // sum(c.values())}%"))
                              for room in order if room in counts for c in (counts[room],)])
        fill(self.supply_tree, [(str(r["no"]), (req_name(r["no"]), r["dt"].strftime("%d/%m/%Y"), r["cleaner"],
                                                r["items"], r["status"].capitalize(),
                                                (r["delivered_at"].date() - r["dt"].date()).days
                                                if r["delivered_at"] else ""))
                                for r in reversed(reqs)])
        self.charts.update_data(shifts=shifts, requests=reqs, range=(start, end), previous=len(before))

    def open_visit(self):
        sel = self.visit_tree.selection()
        if not sel:
            messagebox.showinfo("Details", "Select a visit first.", parent=self)
            return
        shift = self.store.shifts().get(int(sel[0]))
        if shift:
            ShiftDetailDialog(self, shift, self.store, app=self.app).show()

    def open_supply(self):
        sel = self.supply_tree.selection()
        if not sel:
            return
        req = self.store.requests().get(int(sel[0]))
        if req:
            SupplyDetailDialog(self, req, app=self.app, view=getattr(self.app, "cleaner_view", None)).show()

    def export(self):
        start, end = self.range
        path = admin_save_path(
            self.app, self, title="Export cleaner report", defaultextension=".xlsx",
            initialfile=f"cleaner_report_{start:%Y-%m-%d}_to_{end:%Y-%m-%d}.xlsx",
            filetypes=[("Excel workbook", "*.xlsx")],
        )
        if not path:
            return
        try:
            import openpyxl
            from openpyxl.styles import Font
            wb = openpyxl.Workbook()
            ws_v = wb.active
            ws_v.title = "Visits"
            v_headers = ["Visit", "Date", "Cleaner", "Time In", "Time Out", "Time on Site", "Areas", "Checklist Summary", "Notes"]
            v_rows = [
                [shift_name(s["no"]), s["dt"].date(), s["cleaner"], s["time_in"], s["time_out"] or "still in",
                 hours_text(s["minutes"]) if s["minutes"] is not None else "", s["areas"],
                 card_summary(s["tasks"]) if s["tasks"] else "",
                 " · ".join(x for x in (s["notes"], s["amended"]) if x)]
                for s in self.shifts
            ]
            ws_r = wb.create_sheet("Rooms")
            r_headers = ["Room", "Floor", "Checked", "Done in Full", "Part Done", "Not Done", "Locked", "% in Full"]
            r_rows = [list(r) for r in getattr(self, "room_rows", ())]
            ws_s = wb.create_sheet("Supplies")
            s_headers = ["Request", "Date Asked", "Cleaner", "Items", "Status", "Days to Deliver", "Notes"]
            s_rows = [
                [req_name(r["no"]), r["dt"].date(), r["cleaner"], r["items"], r["status"].capitalize(),
                 (r["delivered_at"].date() - r["dt"].date()).days if r["delivered_at"] else "", r["notes"]]
                for r in getattr(self, "reqs", ())
            ]
            for ws, headers, rows in ((ws_v, v_headers, v_rows), (ws_r, r_headers, r_rows), (ws_s, s_headers, s_rows)):
                ws.append(headers)
                for cell in ws[1]:
                    cell.font = Font(bold=True)
                for row in rows:
                    ws.append(row)
                for j, head in enumerate(headers, start=1):
                    letter = openpyxl.utils.get_column_letter(j)
                    for (cell,) in ws.iter_rows(min_row=2, min_col=j, max_col=j):
                        if isinstance(cell.value, date):
                            cell.number_format = "dd/mm/yyyy"
                    width = max([len(str(head)), 8] + [len(str(c.value)) for (c,) in
                                                        ws.iter_rows(min_row=2, min_col=j, max_col=j)
                                                        if c.value is not None])
                    ws.column_dimensions[letter].width = min(width + 2, 50)
                ws.freeze_panes = "A2"
            wb.save(path)
            open_file(path)
        except Exception as e:
            messagebox.showerror("Export failed", f"Could not write the file (is it open in Excel?):\n\n{e}",
                                 parent=self)


class SupplyRequestDialog(Dialog):
    """Simple pop-up for requesting cleaning materials."""

    def __init__(self, parent, app, default_cleaner, names=()):
        super().__init__(parent, "Request cleaning supplies")
        self.app = app
        self.selected = set()
        S = app.S
        self.heading("Request cleaning supplies", "Enter your name, tap the items you need, then press Send request.")

        self.label("Your name")
        self.name_box = ttk.Combobox(self.body, font=(FONT, 12), values=list(names))
        self.name_box.set(default_cleaner)
        self.name_box.pack(fill="x", ipady=4)
        if not default_cleaner:
            self._initial_focus = self.name_box

        grid = tk.Frame(self.body, bg=PANEL)
        grid.pack(fill="x", pady=(S(14), S(10)))
        self.btns = {}
        for i, item in enumerate(COMMON_SUPPLIES):
            grid.columnconfigure(i % 3, weight=1, uniform="sup")
            btn = HoverButton(grid, text=item, font=(FONT, 10, "bold"), padx=10, pady=8,
                              command=lambda it=item: self.toggle(it))
            btn.grid(row=i // 3, column=i % 3, sticky="nsew", padx=3, pady=3)
            self.btns[item] = btn

        self.label("Other items or notes (optional)", top=8)
        self.custom = PlaceholderEntry(self.body, "e.g. 2 bottles of bleach for Ground Floor", width=44)
        self.custom.pack(fill="x", ipady=5)

        self.error = tk.Label(self.body, text="", font=(FONT, 10), fg=RED, bg=PANEL, anchor="w")
        self.error.pack(fill="x", pady=(8, 0))
        self.button_row("Send request", ORANGE, ORANGE_HOVER)

    def toggle(self, item):
        if item in self.selected:
            self.selected.remove(item)
            self.btns[item].set_colors(GREY_BTN, GREY_HOVER, TEXT)
        else:
            self.selected.add(item)
            self.btns[item].set_colors(ORANGE, ORANGE_HOVER, "#ffffff")

    def confirm(self):
        name = self.name_box.get().strip()
        if not name:
            self.error.config(text="Please enter your name.")
            self.name_box.focus_set()
            return
        items = sorted(self.selected)
        extra = self.custom.value()
        if not items and not extra:
            self.error.config(text="Tap at least one item above, or type what is needed.")
            return
        self.result = (name, ", ".join(items + ([extra] if extra else [])))
        self.close()


class SupplyStatusDialog(Dialog):
    """Simple pop-up for office staff to mark a supply request as Ordered or Delivered."""

    def __init__(self, parent, req):
        super().__init__(parent, "Update supply request")
        self.req = req
        self.heading(f"Supply request {req_name(req['no'])}", f"{req['items']}\nRequested by {req['cleaner']}")
        tk.Label(self.body, text="Only office staff can update supply requests.",
                 font=(FONT, 10, "bold"), fg=AMBER, bg=PANEL, anchor="w").pack(fill="x", pady=(12, 0))
        row = tk.Frame(self.body, bg=PANEL)
        row.pack(fill="x", pady=(18, 0))
        HoverButton(row, text="Cancel", command=self.cancel).pack(side="right")
        if req["status"] != R_DELIVERED:
            HoverButton(row, text="Mark delivered", bg="primary",
                        command=lambda: self._pick("delivered")).pack(side="right", padx=(0, 8))
        if req["status"] != R_ORDERED:
            HoverButton(row, text="Mark ordered",
                        command=lambda: self._pick("ordered")).pack(side="right", padx=(0, 8))

    def _pick(self, action):
        self.result = action
        self.close()


class SupplyDetailDialog(Dialog):
    """Full details of a supply request, with an Update status button for office staff."""

    BADGES = {
        R_PENDING: ("To order", ORANGE),
        R_ORDERED: ("Ordered · awaiting delivery", BLUE),
        R_DELIVERED: ("Delivered", GREEN),
        R_VOIDED: ("Voided", RED),
    }

    def __init__(self, parent, req, app=None, view=None):
        super().__init__(parent, "Supply request details", resizable=True)
        import gatehouse as core
        self.app = app or parent
        self.req = req
        self.view = view
        S = self.app.S
        self.minsize(S(520), S(320))

        top_head = tk.Frame(self.body, bg=PANEL)
        top_head.pack(fill="x")
        badge_text, badge_col = self.BADGES.get(req["status"], (req["status"].capitalize(), MUTED))
        tk.Label(top_head, text=badge_text, font=(FONT, 10, "bold"), fg=badge_col,
                 bg=core.mix(PANEL, badge_col, 0.2), padx=S(10), pady=S(3)).pack(side="right", anchor="n")
        tk.Label(top_head, text=f"Supply request {req_name(req['no'])}", font=(FONT, 15, "bold"),
                 fg=TEXT, bg=PANEL, anchor="w").pack(fill="x")
        tk.Label(self.body, text=f"Requested by {req['cleaner']} on {req['dt']:%A %d %B %Y at %H:%M}",
                 font=(FONT, 10), fg=MUTED, bg=PANEL, anchor="w").pack(fill="x", pady=(2, S(12)))

        box = tk.Frame(self.body, bg=PANEL_2)
        box.pack(fill="x", pady=(0, S(12)))
        tk.Frame(box, bg=badge_col, height=3).pack(fill="x")
        tk.Label(box, text="Items requested", font=(FONT, 9, "bold"), fg=MUTED, bg=PANEL_2,
                 anchor="w").pack(fill="x", padx=S(14), pady=(S(10), S(4)))
        items = [x.strip() for x in (req["items"] or "").split(",") if x.strip()]
        for item in items or [req["items"] or "—"]:
            row = tk.Frame(box, bg=PANEL_2)
            row.pack(fill="x", padx=S(14), pady=1)
            tk.Label(row, text="•", font=(FONT, 11, "bold"), fg=badge_col, bg=PANEL_2, width=2,
                     anchor="w").pack(side="left")
            tk.Label(row, text=item, font=(FONT, 11, "bold"), fg=TEXT, bg=PANEL_2,
                     anchor="w", justify="left", wraplength=S(440)).pack(side="left", fill="x", expand=True)
        tk.Frame(box, bg=PANEL_2, height=S(10)).pack()

        events = [
            ("Requested", f"{day_text(req['dt'])} {req['dt']:%H:%M} by {req['cleaner']}"),
        ]
        if req.get("emailed_at"):
            events.append(("Emailed", f"{day_text(req['emailed_at'])} {req['emailed_at']:%H:%M} by {req['emailed_by']}"))
        if req.get("ordered_at"):
            events.append(("Ordered", f"{day_text(req['ordered_at'])} {req['ordered_at']:%H:%M} by {req['ordered_by']}"))
        if req.get("delivered_at"):
            events.append(("Delivered", f"{day_text(req['delivered_at'])} {req['delivered_at']:%H:%M} by {req['delivered_by']}"))
        if req.get("voided_at"):
            events.append(("Voided", f"{day_text(req['voided_at'])} {req['voided_at']:%H:%M} by {req['voided_by']}"
                                     + (f" ({req['void_reason']})" if req.get("void_reason") else "")))
        if req.get("notes"):
            events.append(("Notes", req["notes"]))

        info_box = tk.Frame(self.body, bg=PANEL)
        info_box.pack(fill="x")
        for label, val in events:
            r_frame = tk.Frame(info_box, bg=PANEL)
            r_frame.pack(fill="x", pady=2)
            tk.Label(r_frame, text=f"{label}:", font=(FONT, 10, "bold"), fg=MUTED, bg=PANEL,
                     width=11, anchor="w").pack(side="left", anchor="n")
            tk.Label(r_frame, text=val, font=(FONT, 10), fg=RED if label == "Voided" else TEXT, bg=PANEL,
                     anchor="w", justify="left", wraplength=S(380)).pack(side="left", fill="x", expand=True)

        foot = tk.Frame(self.body, bg=PANEL)
        foot.pack(fill="x", pady=(S(18), 0))
        HoverButton(foot, text="Close", command=self.cancel).pack(side="right")
        locked = getattr(self.app, "cleaner_locked", False)
        if self.view is not None and req["status"] != R_VOIDED and (not locked or req["status"] != R_DELIVERED):
            HoverButton(foot, text="Update status…", bg=TEAL, hover=TEAL_HOVER, font=(FONT, 10, "bold"),
                        command=self._update_status).pack(side="left")

    def _update_status(self):
        view, req = self.view, self.req
        self.close()
        if view is not None:
            view._prompt_supply_status(req)


# --------------------------------------------------------------------------
# Main View (the "Cleaner" tab) — clean and uncluttered
# --------------------------------------------------------------------------

class CleanerView(tk.Frame):
    def __init__(self, master, app):
        super().__init__(master, bg=BG)
        self.app = app
        self.store = app.cleaner
        self.filter = "shifts"
        self.columnconfigure(1, weight=1)
        self.rowconfigure(0, weight=1)
        self._build_form()
        self._build_main()
        self.clear_form()
        self.refresh()

    def _section(self, parent, number, title, top=16):
        row = tk.Frame(parent, bg=PANEL)
        row.pack(fill="x", pady=(top, 6))
        tk.Label(row, text=number, font=(FONT, 9, "bold"), fg=BG, bg=MUTED, width=2).pack(side="left")
        tk.Label(row, text=title, font=(FONT, 11, "bold"), fg=MUTED, bg=PANEL).pack(side="left", padx=8)
        return row

    @staticmethod
    def _paint(buttons, chosen):
        for opt, btn in buttons.items():
            if opt == chosen:
                btn.set_colors(TEAL, TEAL_HOVER, "#ffffff")
            else:
                btn.set_colors(GREY_BTN, GREY_HOVER, TEXT)

    # ---- left: simple check-in / check-out + request supplies button ---------
    def _build_form(self):
        S = self.app.S
        side = tk.Frame(self, bg=PANEL, width=S(400))
        side.grid(row=0, column=0, sticky="ns")
        side.pack_propagate(False)
        p = tk.Frame(side, bg=PANEL)
        p.pack(fill="both", expand=True, padx=S(24), pady=S(18))

        head = tk.Frame(p, bg=PANEL)
        head.pack(fill="x")
        tk.Label(head, text="Cleaner", font=(FONT, 16, "bold"), fg=TEXT, bg=PANEL).pack(side="left")

        # Shown when a cleaner is currently checked in
        self.active_box = tk.Frame(p, bg=PANEL_2, highlightthickness=1, highlightbackground=LIME)
        self.active_title = tk.Label(self.active_box, text="", font=(FONT, 13, "bold"), fg=LIME, bg=PANEL_2, anchor="w")
        self.active_title.pack(fill="x", padx=14, pady=(12, 2))
        self.active_sub = tk.Label(self.active_box, text="", font=(FONT, 10), fg=TEXT, bg=PANEL_2,
                                   anchor="w", justify="left", wraplength=S(320))
        self.active_sub.pack(fill="x", padx=14, pady=(0, 10))
        self.checkout_btn = HoverButton(
            self.active_box, text="Complete checklist & Check out…", bg="primary",
            fg="#ffffff", font=(FONT, 13, "bold"), pady=12, command=self.check_out_active,
        )
        self.checkout_btn.pack(fill="x", padx=14, pady=(0, 14))

        # Check-in inputs
        self.checkin_fields = tk.Frame(p, bg=PANEL)
        self._section(self.checkin_fields, "1", "Cleaner's name", top=14)
        self.cleaner_box = ttk.Combobox(self.checkin_fields, font=(FONT, 12))
        self.cleaner_box.pack(fill="x", ipady=4)
        for ev in ("<KeyRelease>", "<<ComboboxSelected>>"):
            self.cleaner_box.bind(ev, lambda e: self.update_form())

        self._section(self.checkin_fields, "2", "Note (optional)", top=16)
        self.shift_note = PlaceholderEntry(self.checkin_fields, "Optional note")
        self.shift_note.pack(fill="x", ipady=5)

        self.checkin_btn = HoverButton(
            self.checkin_fields, text="Check in", bg="primary",
            font=(FONT, 14, "bold"), pady=12, command=self.check_in,
        )
        self.checkin_btn.pack(fill="x", pady=(S(20), 0))

        # Bottom: Request cleaning supplies button
        bottom = tk.Frame(p, bg=PANEL)
        bottom.pack(fill="x", side="bottom")
        tk.Frame(bottom, bg=BORDER, height=1).pack(fill="x", pady=(0, S(14)))
        tk.Label(bottom, text="Need cleaning materials?", font=(FONT, 10, "bold"), fg=MUTED,
                 bg=PANEL, anchor="w").pack(fill="x", pady=(0, 6))
        HoverButton(
            bottom, text="Request cleaning supplies…",
            font=(FONT, 12, "bold"), pady=10, command=self.request_supplies,
        ).pack(fill="x")

    def clear_form(self):
        self.cleaner_box.set("")
        self._fill_suggestions()
        self.shift_note.clear()
        self.update_form()

    def _fill_suggestions(self):
        """Past names in the drop-down. The box itself stays empty: with no PIN to catch it, a name
        filled in for them would log a shift under the wrong cleaner."""
        cleaners = []
        for s in sorted(self.store.shifts().values(), key=lambda x: x["dt"], reverse=True):
            c = s["cleaner"].strip()
            if c and c not in cleaners:
                cleaners.append(c)
        for st in self.app.cfg.get("staff", []):
            if st.get("cleaner") and st["name"] not in cleaners:
                cleaners.insert(0, st["name"])
        self.cleaner_box["values"] = cleaners

    def update_form(self):
        if hasattr(self, "checkin_btn"):
            self.checkin_btn.set_enabled(bool(self.cleaner_box.get().strip()))

    def reset(self):
        self.clear_form()
        self.search.clear()
        self.set_filter("shifts")

    # ---- right: 3 clean summary cards & simple history list ------------------
    def _build_main(self):
        S = self.app.S
        main = tk.Frame(self, bg=BG)
        main.grid(row=0, column=1, sticky="nsew", padx=S(24), pady=S(14))
        main.columnconfigure(0, weight=1)
        main.rowconfigure(2, weight=1)

        cards = tk.Frame(main, bg=BG)
        cards.grid(row=0, column=0, sticky="ew", pady=(0, 12))
        self.cards = {}
        card_specs = [
            ("status", "Status now", GREEN, "visits"),
            ("month", "Shifts this month", TEAL, "visits"),
            ("supplies", "Supplies requested", AMBER, "supplies"),
        ]
        for i, (key, title, accent, target_mode) in enumerate(card_specs):
            cards.columnconfigure(i, weight=1, uniform="card")
            import uikit
            holder = uikit.Card(cards, self.app, fill=PANEL, pad=2, radius=14, shadow=False,
                                on_click=lambda m=target_mode: self.set_mode(m))
            holder.grid(row=0, column=i, sticky="nsew", padx=(0 if i == 0 else S(12), 0))
            card = holder.inner
            tk.Frame(card, bg=uikit.core.mix(PANEL, TEXT, 0.08), height=2).pack(fill="x")
            tk.Label(card, text=title, font=(FONT, 10, "bold"), fg=MUTED, bg=PANEL,
                     anchor="w").pack(fill="x", padx=16, pady=(8, 0))
            value = uikit.StatValue(card, text="0", font=(FONT, 20, "bold"), fg=TEXT, bg=PANEL, anchor="w")
            value.pack(fill="x", padx=16)
            sub = tk.Label(card, text="", font=(FONT, 10), fg=MUTED, bg=PANEL, anchor="w")
            sub.pack(fill="x", padx=16, pady=(0, 8))
            holder.finish()
            self.cards[key] = (value, sub)

        bar = tk.Frame(main, bg=BG)
        bar.grid(row=1, column=0, sticky="ew", pady=(0, 10))
        self.filter_buttons = {}
        for key, text in (("shifts", "Checklists"), ("supplies", "Supply requests"), ("all", "All")):
            btn = HoverButton(bar, text=text, font=(FONT, 10, "bold"), padx=12, pady=5,
                              command=lambda k=key: self.set_filter(k))
            btn.pack(side="left", padx=(0, 6))
            self.filter_buttons[key] = btn

        # office-only actions, in one menu (hidden when a cleaner is using the app)
        from gatehouse import more_button
        more = more_button(bar, [("Amend times…", self.amend_selected), ("Update supply…", self.update_supply_selected),
                                 ("Export", self.export), None, ("Void", self.void_selected, "danger")])
        more.pack(side="right", padx=(6, 0))
        reports = HoverButton(bar, text="Reports", font=(FONT, 10, "bold"), command=self.open_reports)
        reports.pack(side="right", padx=(6, 0))
        email = HoverButton(bar, text="Email supplies…", font=(FONT, 10, "bold"), command=self.email_supplies)
        email.pack(side="right", padx=(6, 0))
        self.staff_btns = [more, reports, email]

        self.search = PlaceholderEntry(bar, "Search…", width=18)
        self.search.pack(side="right", padx=(6, 4), ipady=4)
        self.search.bind("<KeyRelease>", lambda e: self.refresh_table())

        table = tk.Frame(main, bg=PANEL)
        table.grid(row=2, column=0, sticky="nsew")
        self.list_cards = CardList(table, self.app, on_open=self._on_card_open)
        self.list_cards.pack(fill="both", expand=True)
        self.empty_label = EmptyState(table, self.app, "cleaner")
        self.set_filter("shifts")

    def set_filter(self, key):
        key = {"visits": "shifts", "week": "shifts", "last": "shifts", "rooms": "shifts", "pending": "supplies"}.get(key, key)
        self.filter = key
        self._paint(self.filter_buttons, key)
        self.refresh_table()
        self.list_cards.scroll_top()

    set_mode = set_filter

    def refresh(self):
        # Hide office-only management buttons when opened in Cleaner-only mode
        for b in self.staff_btns:
            if getattr(self.app, "cleaner_locked", False):
                b.pack_forget()
            elif not b.winfo_manager():
                b.pack(side="right", padx=(6, 0), before=self.search)
        self.refresh_active_state()
        self.refresh_cards()
        self.refresh_table()
        self._fill_suggestions()
        self.update_form()

    def refresh_active_state(self):
        in_now = self.store.in_now()
        today = date.today()
        today_in = [s for s in in_now if s["dt"].date() == today]
        forgotten = [s for s in in_now if s["dt"].date() < today]
        self.active_box.pack_forget()
        self.checkin_fields.pack_forget()
        if today_in:
            s = today_in[-1]
            self.active_box.config(highlightbackground=LIME)
            self.active_title.config(text=f"●  {s['cleaner']} is checked in", fg=LIME)
            self.active_sub.config(text=f"Checked in {friendly_date(s['dt'])} at {s['time_in']}")
            self.checkout_btn.pack(fill="x", padx=14, pady=(0, 14))
            self.active_box.pack(fill="x", pady=(16, 0))
        elif forgotten:
            s = forgotten[-1]
            self.active_box.config(highlightbackground=AMBER)
            self.active_title.config(text=f"⚠  Unclosed shift from {day_text(s['dt'])}", fg=AMBER)
            self.active_sub.config(
                text=f"{s['cleaner']} checked in at {s['time_in']} on {day_text(s['dt'])} and never checked out. "
                     "Office staff can close or amend it via More ▾ → Amend times."
            )
            if getattr(self.app, "cleaner_locked", False):
                self.checkout_btn.pack_forget()
            else:
                self.checkout_btn.pack(fill="x", padx=14, pady=(0, 14))
            self.active_box.pack(fill="x", pady=(16, 0))
            self.checkin_fields.pack(fill="x")
        else:
            self.checkin_fields.pack(fill="x")

    def refresh_cards(self):
        shifts = [s for s in self.store.shifts().values() if not s["voided_at"]]
        today = date.today()
        in_now = self.store.in_now()
        today_in = [s for s in in_now if s["dt"].date() == today]
        forgotten = [s for s in in_now if s["dt"].date() < today]
        val, sub = self.cards["status"]
        if today_in:
            s = today_in[-1]
            val.config(text="Checked in", fg=LIME)
            sub.config(text=f"{s['cleaner']} since {s['time_in']}", fg=MUTED)
        elif forgotten:
            s = forgotten[-1]
            val.config(text="Unclosed shift", fg=AMBER)
            sub.config(text=f"{s['cleaner']} from {day_text(s['dt'])} ({s['time_in']})", fg=AMBER)
        else:
            done_shifts = sorted((s for s in shifts if s["out_at"]), key=lambda x: (x["dt"], x["no"]))
            val.config(text="Checked out", fg=TEXT)
            sub.config(text=f"Last cleaned {day_text(done_shifts[-1]['dt'])} by {done_shifts[-1]['cleaner']}"
                       if done_shifts else "No shifts yet", fg=MUTED)

        month_shifts = [s for s in shifts if s["dt"].date() >= today.replace(day=1)]
        val, sub = self.cards["month"]
        val.config(text=str(len(month_shifts)))
        sub.config(text=f"{len(shifts)} total shifts recorded")

        pending = self.store.pending_requests()
        to_order = sum(1 for r in pending if r["status"] == R_PENDING)
        on_order = len(pending) - to_order
        val, sub = self.cards["supplies"]
        val.config(text=str(len(pending)), fg=ORANGE if to_order else BLUE if on_order else TEXT)
        parts = ([f"{to_order} to order"] if to_order else []) + ([f"{on_order} awaiting delivery"] if on_order else [])
        sub.config(text="  ·  ".join(parts) if parts else "Nothing outstanding",
                   fg=AMBER if to_order else BLUE if on_order else MUTED)

    def _add_shift_card(self, s):
        status = self.store.shift_status(s)
        hours = f"{s['time_in']} – {s['time_out']}" if s["time_out"] else f"Checked in at {s['time_in']}"
        title = f"{s['cleaner']}  ·  {day_text(s['dt'])}"
        detail = f"{hours}  ·  {card_summary(s['tasks']) if s['tasks'] else 'In progress'}"
        if s["notes"]:
            detail += f"  ·  {s['notes']}"
        if s["amended"]:
            detail += f"  ·  {s['amended']}"
        if status == S_IN:
            badge, color = "Checked in", LIME
        elif status == S_DONE:
            badge, color = f"Done · {s['time_out']}", GREEN
        else:
            badge, color = "Voided", DIM
            detail += f"  ·  voided: {s['void_reason']}"
        self.list_cards.add(
            f"S-{s['no']}", title, (detail,), badge, color,
            quiet=status == S_DONE, faded=status == S_VOIDED, flagged=s["tampered"],
        )

    def _add_request_card(self, r):
        st = r["status"]
        title = f"Supplies: {r['items']}"
        when = f"Requested {friendly_date(r['dt'])} {r['dt']:%H:%M} by {r['cleaner']}"
        if st in (R_PENDING, R_ORDERED) and r["emailed_at"]:
            when += f"  ·  emailed {day_text(r['emailed_at'])} by {r['emailed_by']}"
        if st == R_PENDING:
            badge, color, quiet = "To order", ORANGE, False
        elif st == R_ORDERED:
            badge, color, quiet = "Ordered · awaiting delivery", BLUE, False
            if r["ordered_at"]:
                when += f"  ·  ordered {day_text(r['ordered_at'])} by {r['ordered_by']}"
        elif st == R_DELIVERED:
            badge, color, quiet = "Delivered", GREEN, True
            if r["delivered_at"]:
                when += f"  ·  delivered {day_text(r['delivered_at'])} by {r['delivered_by']}"
        else:
            badge, color, quiet = "Voided", DIM, True
            when += f"  ·  voided: {r['void_reason']}"
        self.list_cards.add(
            f"R-{r['no']}", title, (when,), badge, color,
            quiet=quiet, faded=st == R_VOIDED, flagged=r["tampered"],
        )

    def refresh_table(self):
        query = self.search.value().lower()
        selected = self.list_cards.selection()
        self.list_cards.clear()
        show_filter_counts(self.filter_buttons, {"supplies": len(self.store.pending_requests())})
        combined = []
        if self.filter in ("shifts", "all"):
            for s in self.store.shifts().values():
                st = self.store.shift_status(s)
                if self.filter == "shifts" and st == S_VOIDED:
                    continue
                hay = (shift_name(s["no"]), s["dt"].strftime("%d/%m/%Y"), s["cleaner"],
                       s["time_in"], s["time_out"], s["tasks"], s["notes"])
                if query and not any(query in str(x).lower() for x in hay):
                    continue
                combined.append((s["dt"], s["no"], "shift", s))
        if self.filter in ("supplies", "all"):
            for r in self.store.requests().values():
                if self.filter == "supplies" and r["status"] == R_VOIDED:
                    continue
                hay = (req_name(r["no"]), r["dt"].strftime("%d/%m/%Y"), r["cleaner"],
                       r["items"], r["notes"], r["status"])
                if query and not any(query in str(x).lower() for x in hay):
                    continue
                combined.append((r["dt"], r["no"], "req", r))

        combined.sort(key=lambda x: (x[0], x[1]), reverse=True)
        if self.filter == "supplies":  # outstanding first (to order, then awaiting delivery), then the rest
            rank = {R_PENDING: 0, R_ORDERED: 1}
            combined.sort(key=lambda x: rank.get(x[3]["status"], 2))
        for _, _, kind, item in combined:
            if kind == "shift":
                self._add_shift_card(item)
            else:
                self._add_request_card(item)

        self.list_cards.finish()
        self.list_cards.selection_set([i for i in selected if self.list_cards.exists(i)])
        if combined:
            self.empty_label.place_forget()
        else:
            self.empty_label.config(text="No matching records." if query else {
                "shifts": "No cleaning checklists logged yet.",
                "supplies": "No supply requests logged yet.",
                "all": "No records yet.",
            }[self.filter])
            self.empty_label.place(relx=0.5, rely=0.5, anchor="center")

    def _selected_item(self, what):
        sel = self.list_cards.selection()
        if not sel:
            msg = ("Select a supply request in the list first" if "supply" in what.lower()
                   else "Select a visit in the list first" if "amend" in what.lower()
                   else "Select a visit or supply request in the list first")
            self.app.set_message(msg, AMBER)
            return None, None
        kind, no_str = sel[0].split("-", 1)
        no = int(no_str)
        if kind == "S":
            return "shift", self.store.shifts().get(no)
        return "req", self.store.requests().get(no)

    def _on_card_open(self):
        kind, item = self._selected_item("Cleaner")
        if kind == "shift" and item and self.store.shift_status(item) == S_IN:
            self._do_check_out(item)
        elif not item:
            return
        elif kind == "req":  # also in cleaner-only mode: marking ordered / delivered asks for a staff PIN
            if item["status"] in (R_DELIVERED, R_VOIDED):
                SupplyDetailDialog(self.app, item, app=self.app, view=self).show()
            else:
                self.update_supply_selected()
        elif not getattr(self.app, "cleaner_locked", False):
            ShiftDetailDialog(self.app, item, self.store).show()

    def _pin(self, title, heading, lines, **kw):
        dlg = PinDialog(self.app, self.app, title, heading, lines, **kw)
        result = dlg.show()
        if not result:
            self.app._pin_locked_out(dlg)
        return result

    def _done(self, text, color=GREEN):
        self.refresh()
        self.app.set_message(text, color)

    # ---- actions -------------------------------------------------------------
    def check_in(self):
        cleaner = self.cleaner_box.get().strip()
        if not cleaner:
            return
        n = self.store.next_shift()
        now_str = datetime.now().strftime("%H:%M")
        notes = self.shift_note.value()
        row = {
            "Type": C_IN, "Ref No": n, "Cleaner": cleaner, "Time In": now_str,
            "Staff": cleaner, "Notes": notes,
        }
        if self.store.write([row], self.app):
            self.cleaner_box.set("")
            self.shift_note.clear()
            self.set_filter("shifts")
            self._done(f"✓ {cleaner} checked in at {now_str}")

    def check_out_active(self):
        in_now = self.store.in_now()
        if not in_now:
            return
        today_in = [s for s in in_now if s["dt"].date() == date.today()]
        self._do_check_out(today_in[-1] if today_in else in_now[-1])

    def _do_check_out(self, shift):
        if self.store.shift_status(shift) != S_IN:
            return
        locked = getattr(self.app, "cleaner_locked", False)
        if locked and shift["dt"].date() != date.today():
            messagebox.showinfo(
                "Check out", f"{shift['cleaner']} checked in on {day_text(shift['dt'])} and never checked out.\n\n"
                "Ask office staff to check this shift out with the right time.", parent=self.app)
            return
        res = CheckOutDialog(self.app, self.app, shift, time_locked=locked).show()
        if not res:
            return
        staff_name = shift["cleaner"]
        if res["time_edited"]:  # only office staff can enter a time other than now
            result = self._pin(
                "Cleaner check out",
                f"{shift['cleaner']}  ·  Check out ({shift['time_in']}–{res['time_out']})",
                ["Changing the time out needs an office staff PIN.", res["tasks"], res["notes"]],
                confirm_text="Confirm & check out",
            )
            if not result:
                return
            staff_name = result[0]["name"]
        row = {
            "Type": C_OUT, "Ref No": shift["no"], "Cleaner": shift["cleaner"],
            "Time In": shift["time_in"], "Time Out": res["time_out"],
            "Areas": res["areas"], "Tasks Done": res["tasks"],
            "Staff": staff_name, "Notes": res["notes"],
        }
        if self.store.write([row], self.app):
            self._done(f"✓ {shift['cleaner']} checked out at {res['time_out']}")

    def request_supplies(self):
        in_now = self.store.in_now()
        cleaner = in_now[-1]["cleaner"] if in_now else self.cleaner_box.get().strip()
        res = SupplyRequestDialog(self.app, self.app, cleaner, self.cleaner_box["values"]).show()
        if not res:
            return
        cleaner, items = res
        n = self.store.next_request()
        row = {
            "Type": C_REQ, "Ref No": n, "Cleaner": cleaner,
            "Items": items, "Status": R_PENDING, "Staff": cleaner,
        }
        if self.store.write([row], self.app):
            self.set_filter("supplies")
            self._done(f"✓ Supply request logged: {items}", ORANGE)

    def email_supplies(self):
        """Office staff (PIN) email the office manager the supply requests still to be ordered, or the
        one selected in the list. Not shown to the cleaner."""
        if getattr(self.app, "cleaner_locked", False):
            return
        to = supplies_email(self.app.cfg)
        if not valid_email(to["to"]):
            messagebox.showinfo("Email supplies", "Add the office manager's email address first:\n\n"
                                "Settings > Supplies email.", parent=self.app)
            return
        reqs = []
        sel = self.list_cards.selection()
        if sel and sel[0].startswith("R-"):
            r = self.store.requests().get(int(sel[0][2:]))
            if r and r["status"] in (R_PENDING, R_ORDERED):
                reqs = [r]
        if not reqs:
            reqs = sorted((r for r in self.store.requests().values() if r["status"] == R_PENDING),
                          key=lambda x: x["dt"])
        if not reqs:
            messagebox.showinfo("Email supplies", "There are no supply requests waiting to be ordered.\n\n"
                                "To email one that's already been ordered, select it in the list first.",
                                parent=self.app)
            return
        what = (f"{req_name(reqs[0]['no'])}: {reqs[0]['items']}" if len(reqs) == 1
                else f"{len(reqs)} requests still to be ordered")
        result = self._pin(
            "Email supplies",
            f"Email supply request{'s' if len(reqs) > 1 else ''} to {to['name']}",
            [f"To: {to['to']}" + (f"   Cc: {to['cc']}" if to["cc"] else ""), what]
            + [f"{req_name(r['no'])}  ·  {r['items']}  ·  {r['cleaner']}, {friendly_date(r['dt'])}"
               for r in reqs[:6]] + ([f"… and {len(reqs) - 6} more"] if len(reqs) > 6 else []),
            confirm_text="Send email", confirm_bg=ORANGE, confirm_hover=ORANGE_HOVER,
        )
        if not result:
            return
        staff_name = result[0]["name"]
        subject, body = supplies_email_text(reqs, staff_name, to["name"])
        try:
            how = send_email(to["to"], subject, body, to["cc"])
        except Exception as e:
            messagebox.showerror("Email supplies", f"Could not send the email:\n\n{e}\n\n"
                                 "Check Outlook is set up on this PC, or try Settings > Supplies email > "
                                 "Send a test email.", parent=self.app)
            return
        note = (f"Emailed to {to['name']} <{to['to']}>" if how == "sent"
                else f"Email to {to['name']} <{to['to']}> opened in the mail app")
        rows = [{
            "Type": C_MAIL, "Ref No": r["no"], "Cleaner": r["cleaner"], "Items": r["items"],
            "Status": r["status"], "Staff": staff_name, "Notes": note,
        } for r in reqs]
        if self.store.write(rows, self.app):
            self.set_filter("supplies")
            if how == "sent":
                self._done(f"✓ Emailed {what} to {to['name']}", GREEN)
            else:
                self._done(f"Email opened in the mail app – press Send there to reach {to['name']}", AMBER)

    def update_supply_selected(self):
        kind, r = self._selected_item("Update supply")
        if not r:
            return
        if kind != "req":
            self.app.set_message("Select a supply request in the list first", AMBER)
            return
        if r["status"] not in (R_PENDING, R_ORDERED):
            SupplyDetailDialog(self.app, r, app=self.app, view=self).show()
            return
        self._prompt_supply_status(r)

    def _prompt_supply_status(self, r):
        action = SupplyStatusDialog(self.app, r).show()
        if not action:
            return
        is_del = action == "delivered"
        result = self._pin(
            "Update supply request",
            f"Mark {req_name(r['no'])} as {action}",
            [f"Items: {r['items']}", f"Requested by {r['cleaner']}"],
            confirm_text=f"Mark {action}",
            confirm_bg=GREEN if is_del else ORANGE,
            confirm_hover=GREEN_HOVER if is_del else ORANGE_HOVER,
        )
        if result and self.store.write([{
            "Type": C_DEL if is_del else C_ORD, "Ref No": r["no"], "Cleaner": r["cleaner"],
            "Items": r["items"], "Status": R_DELIVERED if is_del else R_ORDERED,
            "Staff": result[0]["name"],
        }], self.app):
            self._done(f"✓ {req_name(r['no'])} marked as {action}", GREEN if is_del else BLUE)

    def amend_selected(self):
        """Office staff correct a shift's times when the cleaner forgot to check in or out."""
        kind, s = self._selected_item("Amend times")
        if not s:
            return
        if kind != "shift":
            self.app.set_message("Select a visit in the list first", AMBER)
            return
        if s["voided_at"]:
            messagebox.showinfo("Amend times", f"{shift_name(s['no'])} is voided.", parent=self.app)
            return
        done = bool(s["out_at"])

        def validate(v):
            t_in = parse_time(v["time_in"])
            if not t_in:
                return "Enter the time in as HH:MM, e.g. 09:30"
            raw_out = v.get("time_out", "").strip()
            if done or raw_out:
                t_out = parse_time(raw_out)
                if not t_out:
                    return "Enter the time out as HH:MM, e.g. 12:30"
                if t_out < t_in:
                    return "Time out cannot be before time in."
            elif s["dt"].date() == date.today() and t_in > (datetime.now().hour, datetime.now().minute):
                return "Time in cannot be later than now."
            return None

        fields = [
            {"key": "time_in", "label": "Time in (HH:MM)", "value": s["time_in"]},
            {"key": "time_out",
             "label": "Time out (HH:MM)" if done else "Time out (HH:MM, leave blank if still on site)",
             "value": s["time_out"]},
        ]
        res = FieldsDialog(
            self.app, "Amend times", f"Amend times  ·  {s['cleaner']}", fields, validate=validate,
            confirm_text="Next", sub=f"{s['dt']:%A %d %B %Y}. For when the cleaner forgot to check in or out.",
        ).show()
        if not res:
            return
        t_in = hhmm(parse_time(res["time_in"]))
        raw_out = res.get("time_out", "").strip()
        t_out = hhmm(parse_time(raw_out)) if raw_out else ""
        if t_in == s["time_in"] and t_out == s["time_out"]:
            messagebox.showinfo("Amend times", "The times are unchanged.", parent=self.app)
            return
        lines = [f"Time in: {s['time_in']} → {t_in}" if t_in != s["time_in"] else f"Time in: {t_in}"]
        if t_out or done:
            old_out = s["time_out"] or "(not checked out)"
            lines.append(f"Time out: {old_out} → {t_out}" if t_out != s["time_out"] else f"Time out: {t_out}")
        result = self._pin(
            "Amend times", f"Amend {shift_name(s['no'])}", lines,
            reason_label="Reason (e.g. forgot to check out)",
            confirm_text="Save times", confirm_bg=BLUE, confirm_hover=BLUE_HOVER,
        )
        if result and self.store.write([{
            "Type": C_AMEND, "Ref No": s["no"], "Cleaner": s["cleaner"],
            "Time In": t_in, "Time Out": t_out,
            "Staff": result[0]["name"], "Notes": result[1],
        }], self.app):
            self._done(f"✓ {shift_name(s['no'])} times amended by {result[0]['name']}", BLUE)

    def void_selected(self):
        kind, item = self._selected_item("Void")
        if not item:
            return
        is_req = kind == "req"
        code = req_name(item["no"]) if is_req else shift_name(item["no"])
        if item["voided_at"]:
            messagebox.showinfo("Void", f"{code} is already voided.", parent=self.app)
            return
        result = self._pin(
            "Void",
            f"Void {code}",
            [
                f"Cleaner: {item['cleaner']}",
                item["items"] if is_req else f"Date: {day_text(item['dt'])} ({item['time_in']}–{item['time_out'] or 'in'})",
                "Only for an entry made by mistake. It stays in the log, struck through.",
            ],
            allow=lambda s: None if (s["admin"] or s.get("checker")) else "Only an admin or checker can void an entry",
            reason_label="Reason (e.g. entered twice)",
            confirm_text=f"Void {code}",
            confirm_bg=RED, confirm_hover=RED_HOVER,
        )
        if result and self.store.write([{
            "Type": C_VOID, "Ref No": item["no"], "Cleaner": item["cleaner"],
            "Status": "supply" if is_req else "shift",
            "Staff": result[0]["name"], "Notes": result[1],
        }], self.app):
            self._done(f"{code} voided by {result[0]['name']}", AMBER)

    def open_reports(self):
        if getattr(self.app, "cleaner_locked", False):
            return
        CleanerReportsWindow(self.app, self.store).show()

    def export(self):
        path = admin_save_path(
            self.app, self.app, title="Export cleaner log & checklists", defaultextension=".xlsx",
            initialfile=f"Cleaner checklists {date.today():%Y-%m-%d}.xlsx",
            filetypes=[("Excel", "*.xlsx")],
        )
        if not path:
            return
        rows = []
        for s in sorted(self.store.shifts().values(), key=lambda x: x["no"]):
            st = self.store.shift_status(s)
            rows.append([
                shift_name(s["no"]), s["dt"].strftime("%d/%m/%Y"), s["cleaner"],
                s["time_in"], s["time_out"], s["areas"], s["tasks"],
                " · ".join(x for x in (s["notes"], s["amended"]) if x),
                "Voided" if st == S_VOIDED else "Completed" if st == S_DONE else "Checked in",
            ])
        for r in sorted(self.store.requests().values(), key=lambda x: x["no"]):
            rows.append([
                req_name(r["no"]), r["dt"].strftime("%d/%m/%Y"), r["cleaner"],
                r["dt"].strftime("%H:%M"), "", r["areas"], f"SUPPLY REQUEST: {r['items']}",
                r["notes"], r["status"].capitalize(),
            ])
        try:
            write_xlsx(
                path,
                ["Ref", "Date", "Cleaner", "Time in", "Time out", "Areas", "Checklist / Supplies", "Notes", "Status"],
                rows,
            )
            open_file(path)
        except Exception as e:
            messagebox.showerror("Export", f"Could not export:\n\n{e}", parent=self.app)
