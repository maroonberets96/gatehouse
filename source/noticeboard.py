"""
Notice board
============

The void properties, shown in big text on the idle screen under the clock, and kept up to date by any office staff member: Home > Notice board, or Edit notice board on the
idle screen. A staff PIN opens it; each change records who made it. A property comes off the
board when it is relet.

Data file, in data/:
  notice_board.csv   Property, Void Date, Target Relet, Updated By, Updated
"""

import os
import tkinter as tk
from datetime import date, datetime
from tkinter import messagebox, ttk

from gatehouse import (
    BLUE, BLUE_HOVER, DATA_DIR, FONT, GREEN, GREEN_HOVER, MUTED, PANEL, RED, RED_HOVER, ROW_A, ROW_B, TEXT,
    UI_DATE_FMT, Dialog, FieldsDialog, HoverButton, PinDialog, backup_log, make_sortable, parse_ui_date,
)
from logbook import load_list, save_list

NOTICE_PATH = os.path.join(DATA_DIR, "notice_board.csv")
NOTICE_COLUMNS = [("property", "Property"), ("void", "Void Date"), ("target", "Target Relet"),
                  ("by", "Updated By"), ("at", "Updated")]


def short_date(d):
    return f"{d:%a} {d.day} {d:%b %Y}" if d else "–"


class NoticeStore:
    def __init__(self, app):
        self.app = app
        if os.path.exists(NOTICE_PATH):
            backup_log(NOTICE_PATH, "notice_board")
        self.items = load_list(NOTICE_PATH, NOTICE_COLUMNS)

    def voids(self):
        """Every void, longest empty first, with its dates as dates."""
        out = []
        for i, it in enumerate(self.items):
            out.append(dict(it, index=i, void_date=parse_ui_date(it["void"]),
                            target_date=parse_ui_date(it["target"])))
        return sorted(out, key=lambda v: (v["void_date"] or date.max, v["property"].lower()))

    def save(self, parent):
        try:
            save_list(NOTICE_PATH, NOTICE_COLUMNS, self.items)
            return True
        except OSError as e:
            messagebox.showerror("Notice board", f"Could not save notice_board.csv (is it open in Excel?):"
                                                 f"\n\n{e}", parent=parent)
            self.items = load_list(NOTICE_PATH, NOTICE_COLUMNS)
            return False


def open_editor(app, parent=None):
    """Any office staff PIN opens the notice board editor."""
    parent = parent or app
    dlg = PinDialog(parent, app, "Notice board", "Edit the notice board",
                    ["Any office staff PIN.", "Void properties shown on the idle screen."],
                    confirm_text="Open", confirm_bg=BLUE, confirm_hover=BLUE_HOVER)
    result = dlg.show()
    if not result:
        app._pin_locked_out(dlg)
        return
    NoticeBoardWindow(app, result[0]["name"]).show()
    app.notice_changed()


class NoticeBoardWindow(Dialog):
    def __init__(self, app, staff_name):
        super().__init__(app, "Notice board", resizable=True)
        self.app, self.staff_name = app, staff_name
        self.store = app.notices
        S = app.S
        self.heading("Void properties",
                     "Shown on the idle screen. Add a property when it becomes void, and take it off when "
                     "it's relet.")
        frame = tk.Frame(self.body, bg=PANEL)
        frame.pack(fill="both", expand=True, pady=(14, 0))
        columns = [("property", "Property", 320), ("void", "Void date", 130), ("target", "Target relet", 130),
                   ("by", "Last updated", 200)]
        self.tree = ttk.Treeview(frame, columns=[c[0] for c in columns], show="headings",
                                 style="Dark.Treeview", selectmode="browse", height=10)
        for key, text, width in columns:
            self.tree.heading(key, text=text, anchor="w")
            self.tree.column(key, width=S(width), anchor="w")
        sb = ttk.Scrollbar(frame, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        self.tree.pack(side="left", fill="both", expand=True)
        self.tree.tag_configure("odd", background=ROW_B)
        self.tree.tag_configure("even", background=ROW_A)
        self.tree.tag_configure("late", foreground=RED)
        make_sortable(self.tree)
        self.tree.bind("<Double-1>", lambda e: self.edit())

        row = tk.Frame(self.body, bg=PANEL)
        row.pack(fill="x", pady=(14, 0))
        HoverButton(row, text="Add a void", bg=GREEN, hover=GREEN_HOVER, command=self.add).pack(side="left")
        HoverButton(row, text="Edit", command=self.edit).pack(side="left", padx=(8, 0))
        HoverButton(row, text="Relet: take off", bg=RED, hover=RED_HOVER,
                    command=self.remove).pack(side="left", padx=(8, 0))
        HoverButton(row, text="Close", command=self.cancel).pack(side="right")
        tk.Label(self.body, text=f"Changes are saved straight away as {staff_name}.", font=(FONT, 9),
                 fg=MUTED, bg=PANEL, anchor="w").pack(fill="x", pady=(8, 0))
        self.fill()

    def fill(self, select=None):
        self.tree.delete(*self.tree.get_children())
        today = date.today()
        for n, v in enumerate(self.store.voids()):
            late = v["target_date"] is not None and v["target_date"] < today
            by = f"{v['by']}, {v['at']}" if v["by"] else ""
            self.tree.insert("", "end", iid=str(v["index"]), tags=("odd" if n % 2 else "even",) + (("late",) if late else ()),
                             values=(v["property"], v["void"], v["target"] or "Not set", by))
        if select is not None and self.tree.exists(str(select)):
            self.tree.selection_set(str(select))
            self.tree.see(str(select))
        self.tree.resort()

    def _selected(self):
        sel = self.tree.selection()
        if not sel:
            messagebox.showinfo("Notice board", "Pick a property in the list first.", parent=self)
            return None
        return int(sel[0])

    def _ask(self, heading, item=None):
        item = item or {}
        today = date.today().strftime(UI_DATE_FMT)

        def validate(v):
            if not v["property"]:
                return "Please enter the property."
            if not parse_ui_date(v["void"]):
                return "Please enter the void date as dd/mm/yyyy, e.g. 01/12/2026."
            if v["target"] and not parse_ui_date(v["target"]):
                return "Please enter the target relet date as dd/mm/yyyy, or leave it empty."
            if v["target"] and parse_ui_date(v["target"]) < parse_ui_date(v["void"]):
                return "The target relet date is before the void date."
            return None

        return FieldsDialog(self, "Notice board", heading, [
            {"key": "property", "label": "Property", "value": item.get("property", "")},
            {"key": "void", "label": "Void date (dd/mm/yyyy)", "kind": "date", "value": item.get("void", today)},
            {"key": "target", "label": "Target relet (dd/mm/yyyy, can be left empty)", "kind": "date",
             "value": item.get("target", "")},
        ], validate=validate).show()

    def _stamp(self, values):
        return {"property": values["property"],
                "void": parse_ui_date(values["void"]).strftime(UI_DATE_FMT),
                "target": parse_ui_date(values["target"]).strftime(UI_DATE_FMT) if values["target"] else "",
                "by": self.staff_name, "at": datetime.now().strftime("%d/%m/%Y %H:%M")}

    def add(self):
        values = self._ask("Add a void property")
        if not values:
            return
        self.store.items.append(self._stamp(values))
        if self.store.save(self):
            self.fill(select=len(self.store.items) - 1)

    def edit(self):
        i = self._selected()
        if i is None:
            return
        values = self._ask("Edit void property", self.store.items[i])
        if not values:
            return
        self.store.items[i] = self._stamp(values)
        if self.store.save(self):
            self.fill(select=i)

    def remove(self):
        i = self._selected()
        if i is None:
            return
        name = self.store.items[i]["property"]
        if not messagebox.askyesno("Notice board", f"Take {name} off the notice board?", parent=self):
            return
        del self.store.items[i]
        if self.store.save(self):
            self.fill()

    def show(self):
        self.minsize(self.app.S(760), self.app.S(420))
        return super().show()
