"""
Search everything
=================

One box that looks through every log at once: laundry tokens and the cash drawer, rent receipts
and the rent tenant list, key slips, post, visitors and the cleaner's log. Opened with Ctrl+K (or
Ctrl+F) or the Search button in the top bar, by office staff only (not in Cleaner mode).

Every word typed must appear somewhere in an entry (name, flat, address, receipt or slip number,
company, notes...), so "smith 250" finds Mr Smith's £250 payment. Tap a result to open it: its
details window where there is one, otherwise its tab with the list searched for it.
"""

import tkinter as tk

import gatehouse as core
from gatehouse import FONT, CardList, Dialog, PlaceholderEntry, describe_items, fmt_money, friendly_date

LIMIT = 100  # results shown; more than this means the search needs another word


def _hay(*fields):
    return " ".join(str(f) for f in fields if f not in (None, "")).lower()


def _when(dt, today):
    return f"{friendly_date(dt, today)} {dt:%H:%M}"


def find(app, query):
    """Every entry matching all the words in query, newest first. Each is a dict: section (the
    tab's key), dt, title, lines, badge, faded, and go (opens it)."""
    words = query.lower().replace(",", " ").split()
    if not words:
        return []
    today = core.date.today()
    out = []

    def add(section, dt, hay, title, lines, badge="", faded=False, go=None, target=None):
        if all(w in hay for w in words):
            sub = lines[0] if lines else ""
            out.append(dict(section=section, dt=dt, title=title, sub=sub, lines=lines, badge=badge,
                            faded=faded, go=go, target=target))

    # laundry tokens and the cash drawer (one log)
    voided = app.voided_receipts()
    labels = {core.TYPE_SALE: "Token sale", core.TYPE_FREE_TOKEN: "Free token", core.TYPE_VOID: "Void",
              core.TYPE_NOSALE: "Drawer opened", core.TYPE_COUNT: "Cash counted", core.TYPE_PETTY: "Petty cash out",
              core.TYPE_PETTY_SETTLE: "Petty cash receipt handed in", core.TYPE_BANKED: "Token takings banked",
              core.TYPE_KEPT: "Kept in the drawer", core.TYPE_STOCK_IN: "Tokens delivered",
              core.TYPE_STOCK_COUNT: "Tokens counted"}
    laundry = (core.TYPE_SALE, core.TYPE_FREE_TOKEN, core.TYPE_STOCK_IN, core.TYPE_STOCK_COUNT)
    for r in app.records:
        if r["type"] not in labels:
            continue
        what = labels[r["type"]]
        section = "tokens" if r["type"] in laundry else "drawer"
        title = f"Flat {r['flat']}  ·  {r['name']}" if r["flat"] else what
        detail = describe_items(r["wash"], r["dry"]) if (r["wash"] or r["dry"]) else ""
        first = "  ·  ".join(x for x in (what if r["flat"] else "", detail, r["notes"]) if x)
        badge = fmt_money(r["total"]) if r["total"] else ""
        add(section, r["dt"],
            _hay(f"#{r['receipt']}", r["receipt"], r["type"], what, r["flat"], f"flat {r['flat']}", r["name"],
                 r["notes"], r["staff"], fmt_money(r["total"]), r["dt"].strftime("%d/%m/%Y")),
            title, (first, f"#{r['receipt']}  ·  {_when(r['dt'], today)}  ·  {r['staff']}"), badge,
            faded=r["receipt"] in voided, go=lambda n=r["receipt"]: _details(app, "entry", n))

    # rent receipts and the tenant list
    store = app.rent
    for p in store.payments().values():
        status = app.rent_view.status_text(p)
        kind = p["kind"] + (f" – {p['details']}" if p["details"] else "")
        add("rent", p["dt"],
            _hay(p["receipt"], p["name"], p["address"], p["ref"], kind, p["taken_by"], fmt_money(p["total"]),
                 status, "rent", p["dt"].strftime("%d/%m/%Y")),
            p["name"], (f"Rent receipt {p['receipt']}  ·  {kind}  ·  {p['address']}",
                        f"{_when(p['dt'], today)}  ·  taken by {p['taken_by']}  ·  {status}"),
            fmt_money(p["total"]), faded=bool(p["cancelled_at"]),
            go=lambda n=p["receipt"]: _details(app, "rent", n))
    tenant_hay = app.rent_module.tenant_haystacks(store.tenants, app.keys.properties)
    for t in store.tenants:
        gone = t.get("moved_out")
        add("rent", None, _hay(t["name"], t["address"], t["ref"], tenant_hay[id(t)], "tenant", "moved out" if gone else ""),
            t["name"], (("Former tenant  ·  " if gone else "Rent tenant  ·  ")
                        + "  ·  ".join(x for x in (t["address"], t["ref"] and f"ref {t['ref']}") if x),),
            "Moved out" if gone else "Tenant", faded=bool(gone),
            go=lambda name=t["name"]: _in_view(app, "rent", name))

    # key slips
    keys = app.keys_module
    for l in app.keys.loans().values():
        who = l["contractor"] + (f" ({l['company']})" if l["company"] else "")
        add("keys", l["dt"],
            _hay(keys.slip_name(l["slip"]), l["property"], l["prop_key"], keys.keys_display(l["keys"]), who,
                 l["phone"], l["reason"], l["issued_by"], keys.status_text(l), "keys", l["dt"].strftime("%d/%m/%Y")),
            l["property"], (f"Keys  ·  {keys.keys_display(l['keys'])}  ·  {who}",
                            f"{keys.slip_name(l['slip'])}  ·  issued {_when(l['dt'], today)} by {l['issued_by']}"),
            keys.status_text(l).split(" · ")[0], faded=bool(l["voided_at"]),
            go=lambda loan=l: _key_details(app, loan))

    # post
    post = app.post_module
    for it in app.post.items().values():
        title = f"Post for {it['to']}" if it["incoming"] else f"Post to {it['to'] or it['address']}"
        detail = "  ·  ".join(x for x in (it["item"], it["from"] and f"from {it['from']}", it["tracking"]) if x)
        add("post", it["dt"],
            _hay(post.item_name(it["no"]), it["to"], it["from"], it["address"], it["item"], it["tracking"],
                 it["subject"], it["staff"], post.status_text(it), "post", it["dt"].strftime("%d/%m/%Y")),
            title, (f"Post  ·  {detail}", f"{post.item_name(it['no'])}  ·  {_when(it['dt'], today)}"),
            post.status_text(it).split(" · ")[0], faded=bool(it["voided_at"]),
            go=lambda n=it["no"]: _in_view(app, "post", post.item_name(n), str(n)))

    # visitors
    visitors = app.visitors_module
    for v in app.visitors.visits().values():
        detail = "  ·  ".join(x for x in (v["visiting"] and f"visiting {v['visiting']}", v["car"] and f"car {v['car']}")
                              if x)
        add("visitors", v["dt"],
            _hay(visitors.visit_name(v["no"]), v["name"], v["company"], v["visiting"], v["car"], v["notes"],
                 v["staff"], "visitor", v["dt"].strftime("%d/%m/%Y")),
            v["name"] + (f"  ·  {v['company']}" if v["company"] else ""),
            (f"Visitor  ·  {detail}" if detail else "Visitor",
             f"{visitors.visit_name(v['no'])}  ·  in {_when(v['dt'], today)}"),
            visitors.status_text(v).split(" · ")[0], faded=bool(v["voided_at"]),
            go=lambda n=v["no"]: _in_view(app, "visitors", visitors.visit_name(n), str(n)))

    # the cleaner's log
    cleaner = app.cleaner_module
    for sh in app.cleaner.shifts().values():
        add("cleaner", sh["dt"],
            _hay(cleaner.shift_name(sh["no"]), sh["cleaner"], sh["tasks"], sh["notes"], "cleaner cleaning",
                 sh["dt"].strftime("%d/%m/%Y")),
            f"{sh['cleaner']}  ·  cleaning", (f"Cleaner  ·  {sh['tasks']}" if sh["tasks"] else "Cleaner",
                                             f"{cleaner.shift_name(sh['no'])}  ·  {_when(sh['dt'], today)}"),
            faded=bool(sh["voided_at"]),
            go=lambda s=sh: cleaner.ShiftDetailDialog(app, s, app.cleaner).show(),
            target=("cleaner_shift", sh))
    for r in app.cleaner.requests().values():
        ref = cleaner.req_name(r["no"])
        add("cleaner", r["dt"],
            _hay(ref, r["cleaner"], r["items"], r["notes"], r["status"], "supplies supply",
                 r["dt"].strftime("%d/%m/%Y")),
            "Cleaning supplies", (f"Supply request  ·  {r['items']}",
                                  f"{ref}  ·  {_when(r['dt'], today)}  ·  {r['cleaner']}"),
            r["status"].capitalize(), faded=r["status"] == cleaner.R_VOIDED,
            go=lambda n=r["no"], rf=ref: _in_view(app, "cleaner_supply", rf, f"R-{n}"),
            target=("cleaner_supply", ref))

    out.sort(key=lambda x: x["dt"] or core.datetime.max, reverse=True)  # tenants (no date) first
    return out


# ---- opening a result ------------------------------------------------------

def _details(app, kind, receipt):
    import insights
    if kind == "entry":
        insights.EntryDetails(app, app, receipt).show()
    else:
        insights.RentDetails(app, app, receipt).show()


def _key_details(app, loan):
    app.show_view("keys")
    app.keys_module.KeyDetailsWindow(app, app.key_view, loan).show()


def _in_view(app, section, text, select=None):
    """Opens the tab with everything showing and its search box set to text."""
    supply = section == "cleaner_supply"
    if supply:
        section = "cleaner"
    app.show_view(section)
    view = {"rent": app.rent_view, "post": app.post_view, "visitors": app.visitor_view,
            "cleaner": app.cleaner_view, "keys": app.key_view}[section]
    view.search.set(text)
    if supply:
        view.mode = "supplies"
        view.set_filter("supplies")
    else:
        view.set_filter("all")
    if select is not None:
        cards = getattr(view, {"post": "post_cards", "visitors": "visit_cards",
                               "cleaner": "list_cards"}.get(section, ""), None)
        if cards is not None and cards.exists(select):
            cards.selection_set([select])


class SearchDialog(Dialog):
    FILTERS = (
        ("all", "All"), ("tokens", "Laundry"), ("rent", "Rent"), ("drawer", "Drawer"),
        ("keys", "Keys"), ("post", "Post"), ("visitors", "Visitors"), ("cleaner", "Cleaner"),
    )

    def __init__(self, app):
        super().__init__(app, "Search", resizable=True)
        self.app = app
        S = app.S
        self.geometry(f"{S(920)}x{S(680)}")
        self.minsize(S(600), S(400))
        self.colors = {key: (color, name) for key, name, color, _ in app.sections()}
        self.heading("Search everything", "Names, flats, addresses, receipt or slip numbers, companies, notes. "
                                          "Every word must match, e.g. \"smith 250\".")
        self.box = PlaceholderEntry(self.body, "Type to search…", font=(FONT, 15))
        self.box.pack(fill="x", ipady=6, pady=(S(12), S(6)))
        self.box.bind("<KeyRelease>", self._typed)
        self.box.bind("<Return>", lambda e: self._open_first())

        self.filter = "all"
        self.filter_buttons = {}
        fbar = tk.Frame(self.body, bg=core.PANEL)
        fbar.pack(fill="x", pady=(0, S(6)))
        for key, text in self.FILTERS:
            btn = core.HoverButton(fbar, text=text, font=(FONT, 9, "bold"), padx=10, pady=4,
                                   command=lambda k=key: self.set_filter(k))
            btn.pack(side="left", padx=(0, S(4)))
            self.filter_buttons[key] = btn

        self.count = tk.Label(self.body, text="", font=(FONT, 10), fg=core.MUTED, bg=core.PANEL, anchor="w")
        self.count.pack(fill="x", pady=(0, S(6)))
        holder = tk.Frame(self.body, bg=core.PANEL)
        holder.pack(fill="both", expand=True)
        self.cards = CardList(holder, app, on_open=self._open_first)
        self.cards.pack(fill="both", expand=True)
        self.cards.selected = None
        self.cards.select = self._select_card
        orig_release = self.cards._release

        def _tap_release(e):
            iid = getattr(e.widget, "card_iid", None)
            dragged = self.cards._dragged
            orig_release(e)
            if not dragged and iid is not None:
                self._open(iid)

        self.cards._release = _tap_release
        for w in (self, self.box):
            w.bind("<Down>", lambda e: self._step(1))
            w.bind("<Up>", lambda e: self._step(-1))
        self.empty = core.EmptyState(holder, app, "home")
        self.empty.config(text="Start typing to search every log at once.")
        self.empty.place(relx=0.5, rely=0.45, anchor="center")
        self.results, self._job = {}, None
        self._paint_filters()
        self._initial_focus = self.box

    def _paint_filters(self):
        for k, btn in self.filter_buttons.items():
            if k == self.filter:
                color = self.colors.get(k, (core.TEAL, ""))[0] if k != "all" else core.TEAL
                btn.set_colors(color, color, "#ffffff")
            else:
                btn.set_colors(core.GREY_BTN, core.GREY_HOVER, core.TEXT)

    def set_filter(self, key):
        self.filter = key
        self._paint_filters()
        self._search()

    def _select_card(self, key):
        key = str(key)
        if not self.cards.exists(key):
            return
        while key not in self.cards.cards and self.cards.shown < len(self.cards.items):
            self.cards._build_page()
        self.cards.selected = key
        self.cards.selection_set([key])
        card = self.cards.cards.get(key)
        if card is not None and card.winfo_exists():
            self.cards.inner.update_idletasks()
            c = self.cards.canvas
            total_h = max(1, self.cards.inner.winfo_reqheight())
            vis_h = c.winfo_height()
            y0, y1 = card.winfo_y(), card.winfo_y() + card.winfo_height()
            top = c.canvasy(0)
            if y0 < top:
                c.yview_moveto(max(0.0, y0 / total_h))
            elif y1 > top + vis_h:
                c.yview_moveto(max(0.0, (y1 - vis_h) / total_h))

    def _step(self, delta):
        if not self.results:
            return "break"
        keys = list(self.results.keys())
        cur = self.cards.selected
        if cur not in self.results:
            idx = 0 if delta > 0 else len(keys) - 1
        else:
            idx = max(0, min(len(keys) - 1, keys.index(cur) + delta))
        self.cards.select(keys[idx])
        return "break"

    def _typed(self, e=None):
        if e is not None and e.keysym in ("Return", "Escape", "Up", "Down"):
            return
        if self._job is not None:
            self.after_cancel(self._job)
        self._job = self.after(160, self._search)

    def _search(self):
        self._job = None
        query = self.box.value()
        all_found = find(self.app, query) if query else []
        counts = {"all": len(all_found)} if all_found else {}
        for r in all_found:
            counts[r["section"]] = counts.get(r["section"], 0) + 1
        core.show_filter_counts(self.filter_buttons, counts)
        found = all_found if self.filter == "all" else [r for r in all_found if r["section"] == self.filter]
        self.cards.clear()
        self.cards.selected = None
        self.results = {}
        for n, r in enumerate(found[:LIMIT]):
            color, name = self.colors.get(r["section"], (core.MUTED, ""))
            iid = str(n)
            self.results[iid] = r
            badge = r["badge"] or name
            sub = r.get("sub") or (r["lines"][0] if r["lines"] else "")
            if name and not sub.startswith(name) and not sub.startswith(name.rstrip("s")):
                sub = f"{name} · {sub}" if sub else name
            lines = (sub,) + tuple(r["lines"][1:]) if r["lines"] else (sub,)
            self.cards.add(iid, r["title"], lines, badge, color, quiet=not r["badge"].startswith(("£", "-£")),
                           faded=r["faded"])
        self.cards.finish()
        self.cards.scroll_top()
        if not query:
            self.count.config(text="")
            self.empty.config(text="Start typing to search every log at once.")
        elif not found:
            self.count.config(text="")
            self.empty.config(text=f"Nothing matches \"{query}\".\nTry fewer words, or part of a name or number.")
        else:
            more = len(found) - LIMIT
            self.count.config(text=f"{len(found)} found" + (f": the newest {LIMIT} shown, add a word to narrow it"
                                                            if more > 0 else ""))
        if found:
            self.empty.place_forget()
        else:
            self.empty.place(relx=0.5, rely=0.45, anchor="center")

    def _open_first(self):
        if self._job is not None:
            self.after_cancel(self._job)
            self._search()
        target = self.cards.selected if getattr(self.cards, "selected", None) in self.results else "0"
        if target in self.results:
            self._open(target)

    def _open(self, iid):
        r = self.results.get(str(iid))
        if r is None:
            return
        target = r.get("target")
        if isinstance(target, tuple) and len(target) == 2 and target[0] == "cleaner_shift":
            self.close()
            self.app.after_idle(lambda s=target[1]: self.app.cleaner_module.ShiftDetailDialog(
                self.app, s, self.app.cleaner).show())
            return
        if r["go"] is None:
            return
        self.close()
        self.app.after_idle(r["go"])
