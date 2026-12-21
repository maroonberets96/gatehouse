"""
Rent & deposits
===============

Cash and cheque payments taken at the office, from receipt to bank:

  1. Taken    Any staff PIN. A numbered receipt (PDF) is saved and printed (see Settings → Receipts).
  2. Checked  A staff member marked as a checker (the office manager) counts the money and
              puts it in the safe. A checker can check their own payments, and a payment a
              checker took can also be checked by any other staff member.
  3. Banked   The payments paid in together become one deposit, with the bank date and the
              paying-in slip reference. The amount paid in must match their total.

A receipt can be cancelled (with a reason) until it is banked, by an admin or checker other than
the person who took it. Its number is never reused: the highest number issued is also kept in
config.json, so emptying or cutting the log can't bring old numbers back, and a number missing
from the log is flagged.

Change for cash: like a token sale, "Cash given" works out the change. Only then does the token
drawer open: the note goes in and the same amount comes out (the payment plus the change),
recorded as a NO SALE in the token log, so the drawer total is unchanged. Exact money and
cheques don't open it: rent cash goes with the receipt for checking, never in the drawer.

Data files, in data/ next to the .exe:
  rent_log.csv      every receipt, check, banking and cancellation (append-only, with the
                    same Check chain as sales_log.csv)
  rent_tenants.csv  Tenant Name, Address, Tenant Ref (the housing system's Ten Key; household
                    members share their tenancy's key), Prop Key (the property they rent) and
                    Status ("Moved out" for former tenants, kept so their history and arrears work)
and receipts/YYYY/ (next to data/) holds the PDF of every receipt exactly as issued.
A new receipt goes straight to the default printer (via the bundled SumatraPDF.exe); if
that fails it is opened to print by hand. Settings → Receipts can make it ask first, or never
print (for a test PC); the PDF is saved either way and the receipt number is shown instead.
banking/YYYY/ holds the banking sheet printed for each deposit, to keep with the paying-in slip.
"""

import csv
import os
import re
import subprocess
import sys
import tempfile
import time
import tkinter as tk
from datetime import date, datetime, timedelta
from tkinter import filedialog, messagebox, ttk

from gatehouse import (
    day_text,
    EmptyState, show_filter_counts,
    MatchList,
    CheckBox, RadioBox,
    AMBER, BACKUP_DIR, BASE_DIR, DATA_DIR, BG, BLUE, BORDER, CSV_DATE_FMT, DIM, FONT, GREEN, GREEN_HOVER, GREY_BTN, GREY_HOVER,
    MUTED, ORANGE, PANEL, PANEL_2, RED, RED_HOVER, ROW_A, ROW_B, TAMPERED_BG, TAMPERED_FG, TEAL, TYPE_COUNT, TYPE_KEPT,
    TEAL_HOVER, TEXT, TYPE_NOSALE, UI_DATE_FMT, YELLOW, LOGO_MARK_WIDTH, Dialog, FieldsDialog, HoverButton, PinDialog, admin_save_path,
    make_sortable, ORANGE_HOVER,
    PlaceholderEntry, append_csv_rows, backup_log, chain_hash, csv_money, entry_opts, find_logo, fmt_money,
    natural_key, parse_csv_datetime, parse_int, parse_pence, parse_ui_date, read_csv_rows, save_config,
    CardList, friendly_date, number_box, summarise, write_csv_export,
)

try:
    from PIL import Image
    from reportlab.lib.colors import Color, HexColor
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.units import mm
    from reportlab.lib.utils import ImageReader, simpleSplit
    from reportlab.pdfgen import canvas
except ImportError:  # payments are still recorded; only the PDF receipt is unavailable
    canvas = None


RENT_LOG_PATH = os.path.join(DATA_DIR, "rent_log.csv")
RENT_TENANTS_PATH = os.path.join(DATA_DIR, "rent_tenants.csv")
RECEIPTS_DIR = os.path.join(BASE_DIR, "receipts")
BANKING_DIR = os.path.join(BASE_DIR, "banking")

RENT_HEADERS = [
    "Entry No", "Date & Time", "Type", "Receipt No", "Tenant Name", "Tenant Ref", "Address", "For", "Details",
    "Cash (£)", "Cheque (£)", "Total (£)", "Staff", "Deposit No", "Bank Date", "Paying-in Ref", "Notes", "Check",
]
RENT_TENANT_HEADERS = ["Tenant Name", "Address", "Tenant Ref", "Prop Key", "Status"]
MOVED_OUT = "Moved out"
RENT_SALT = b"gatehouse/rent-chain/v1"

R_RECEIPT = "RECEIPT"
R_CHECKED = "CHECKED"
R_BANKED = "BANKED"
R_CANCELLED = "CANCELLED"
R_ACCEPTED = "LOG ACCEPTED"
RENT_TYPES = (R_RECEIPT, R_CHECKED, R_BANKED, R_CANCELLED, R_ACCEPTED)

PAYMENT_KINDS = ["Rent", "Arrears", "Rent + arrears", "Key deposit", "Deposit", "Other"]
DEFAULT_FIRST_RECEIPT = 6197  # the paper receipt book was used up to 6196; 6197-6199 are void on paper
DEFAULT_UNBANKED_DAYS = 7
# Settings → Receipts: print every new receipt, ask each time, or never (a test PC). The PDF is saved either way.
PRINT_MODES = (("always", "Always print"), ("ask", "Ask each time"), ("never", "Never print (save the PDF only)"))

S_AWAITING, S_IN_SAFE, S_BANKED, S_CANCELLED = "awaiting", "in_safe", "banked", "cancelled"
STATUS_TEXT = {S_AWAITING: "Awaiting check", S_IN_SAFE: "In safe", S_BANKED: "Banked", S_CANCELLED: "Cancelled"}

DEFAULT_ORG = {
    "name1": "OAKRIDGE",
    "name2": "HOUSING LTD",
    "address": "12 High Street, Anytown AB1 2CD",
    "contact": "Tel: 020 7946 0100    Fax: 020 7946 0101    Email: info@example.org",
}


# --------------------------------------------------------------------------
# Amounts in words (for "The sum of" on the receipt)
# --------------------------------------------------------------------------

_ONES = ["", "one", "two", "three", "four", "five", "six", "seven", "eight", "nine", "ten", "eleven",
         "twelve", "thirteen", "fourteen", "fifteen", "sixteen", "seventeen", "eighteen", "nineteen"]
_TENS = ["", "", "twenty", "thirty", "forty", "fifty", "sixty", "seventy", "eighty", "ninety"]


def _words(n):
    """British English: 1,305 -> 'one thousand three hundred and five'."""
    if n < 20:
        return _ONES[n]
    if n < 100:
        return _TENS[n // 10] + ("-" + _ONES[n % 10] if n % 10 else "")
    if n < 1000:
        rest = n % 100
        return _ONES[n // 100] + " hundred" + (" and " + _words(rest) if rest else "")
    for size, name in ((1_000_000, "million"), (1000, "thousand")):
        if n >= size:
            head, rest = divmod(n, size)
            if not rest:
                tail = ""
            elif rest < 100:
                tail = " and " + _words(rest)
            else:
                tail = " " + _words(rest)
            return _words(head) + " " + name + tail
    return str(n)


def amount_in_words(pence):
    pounds, p = divmod(abs(pence), 100)
    pennies = f"{_words(p)} {'penny' if p == 1 else 'pence'}"
    if not pounds and p:
        text = pennies
    else:
        text = f"{_words(pounds) or 'zero'} pound{'' if pounds == 1 else 's'}"
        text += f" and {pennies}" if p else " only"
    return text[0].upper() + text[1:]


# --------------------------------------------------------------------------
# Log: rows <-> entries, integrity chain
# --------------------------------------------------------------------------

def _csv_date(d):
    return d.strftime("%Y-%m-%d") if d else ""


def row_to_entry(row):
    entry = parse_int(row.get("Entry No"), default=None)
    dt = parse_csv_datetime(row.get("Date & Time"))
    rtype = (row.get("Type") or "").strip().upper()
    cash, cheque, total = (parse_pence(row.get(k, "")) for k in ("Cash (£)", "Cheque (£)", "Total (£)"))
    if entry is None or dt is None or rtype not in RENT_TYPES or None in (cash, cheque, total):
        return None
    bank_text = (row.get("Bank Date") or "").strip()
    bank_date = parse_ui_date(bank_text) if bank_text else None
    if bank_text and bank_date is None:
        return None
    return {
        "entry": entry, "dt": dt, "type": rtype,
        "receipt": parse_int(row.get("Receipt No"), default=None),
        "name": (row.get("Tenant Name") or "").strip(),
        "ref": (row.get("Tenant Ref") or "").strip(),
        "address": (row.get("Address") or "").strip(),
        "kind": (row.get("For") or "").strip(),
        "details": (row.get("Details") or "").strip(),
        "cash": cash, "cheque": cheque, "total": total,
        "staff": (row.get("Staff") or "").strip(),
        "deposit": (row.get("Deposit No") or "").strip(),
        "bank_date": bank_date,
        "slip": (row.get("Paying-in Ref") or "").strip(),
        "notes": (row.get("Notes") or "").strip(),
        "check": (row.get("Check") or "").strip(),
        "tampered": False,
    }


def entry_to_row(e):
    return [
        e["entry"], e["dt"].strftime(CSV_DATE_FMT), e["type"], "" if e["receipt"] is None else e["receipt"],
        e["name"], e["ref"], e["address"], e["kind"], e["details"], csv_money(e["cash"]), csv_money(e["cheque"]),
        csv_money(e["total"]), e["staff"], e["deposit"], _csv_date(e["bank_date"]), e["slip"], e["notes"],
        e.get("check", ""),
    ]


def entry_check(prev_check, e):
    """Values, not text, and times to the minute, so an Excel re-save is not a change.
    Excel also drops leading zeros (Ten Key 00174 -> 174), so those are ignored too."""
    return chain_hash(RENT_SALT, prev_check, [
        e["entry"], e["dt"].strftime("%Y-%m-%d %H:%M"), e["type"], "" if e["receipt"] is None else e["receipt"],
        e["name"], e["ref"].lstrip("0"), e["address"], e["kind"], e["details"], e["cash"], e["cheque"], e["total"],
        e["staff"], e["deposit"], _csv_date(e["bank_date"]), e["slip"], e["notes"],
    ])


def ensure_rent_log():
    if not os.path.exists(RENT_LOG_PATH) or os.path.getsize(RENT_LOG_PATH) == 0:
        write_csv_export(RENT_LOG_PATH, RENT_HEADERS, [])


def load_rent_log():
    """Returns (entries oldest first, unreadable rows, Check of the last row)."""
    entries, skipped, prev = [], 0, ""
    if not os.path.exists(RENT_LOG_PATH):
        return entries, skipped, prev
    for row in read_csv_rows(RENT_LOG_PATH)[1]:
        stored = (row.get("Check") or "").strip()
        e = row_to_entry(row)
        if e is None:
            skipped += 1
        else:
            e["tampered"] = stored != entry_check(prev, e)
            entries.append(e)
        prev = stored or prev
    entries.sort(key=lambda e: e["entry"])
    return entries, skipped, prev


def _atomic_replace(tmp, path):
    for attempt in range(5):
        try:
            os.replace(tmp, path)
            return
        except PermissionError:
            if attempt == 4:
                raise
            time.sleep(0.05)


def reseal_rent_log():
    rows = read_csv_rows(RENT_LOG_PATH)[1]
    os.makedirs(BACKUP_DIR, exist_ok=True)
    backup = os.path.join(BACKUP_DIR, f"rent_log_before_accept_{datetime.now():%Y-%m-%d_%H%M%S}.csv")
    with open(RENT_LOG_PATH, "rb") as src, open(backup, "wb") as dst:
        dst.write(src.read())
    prev, out = "", []
    for row in rows:
        e = row_to_entry(row)
        if e is None:
            out.append([row.get(h) or "" for h in RENT_HEADERS])
            continue
        e["check"] = prev = entry_check(prev, e)
        out.append(entry_to_row(e))
    tmp = RENT_LOG_PATH + ".tmp"
    write_csv_export(tmp, RENT_HEADERS, out)
    _atomic_replace(tmp, RENT_LOG_PATH)
    return backup


# --------------------------------------------------------------------------
# Tenants
# --------------------------------------------------------------------------

def load_rent_tenants():
    if not os.path.exists(RENT_TENANTS_PATH):
        return []
    tenants, seen = [], set()
    for row in read_csv_rows(RENT_TENANTS_PATH)[1]:
        t = {"name": (row.get("Tenant Name") or "").strip(), "address": (row.get("Address") or "").strip(),
             "ref": (row.get("Tenant Ref") or "").strip(), "prop": (row.get("Prop Key") or "").strip(),
             "moved_out": (row.get("Status") or "").strip().lower() == MOVED_OUT.lower()}
        if t["name"] and tenant_key(t) not in seen:
            seen.add(tenant_key(t))
            tenants.append(t)
    tenants.sort(key=lambda t: natural_key(t["name"]))
    return tenants


def tenant_key(t):
    return t["name"].lower(), t["address"].lower()


def save_rent_tenants(tenants):
    tmp = RENT_TENANTS_PATH + ".tmp"
    write_csv_export(tmp, RENT_TENANT_HEADERS, [[t["name"], t["address"], t.get("ref", ""), t.get("prop", ""),
                                                 MOVED_OUT if t.get("moved_out") else ""]
                                                for t in sorted(tenants, key=lambda t: natural_key(t["name"]))])
    _atomic_replace(tmp, RENT_TENANTS_PATH)


def _addr_words(text):
    return " ".join(re.sub(r"[^\w-]+", " ", text.lower()).split())


def is_common_parts(prop):
    return "common parts" in prop["name"].lower()


def property_for(t, properties):
    """The property a tenant rents: by its Prop Key, or else the property whose name their
    address starts with (the longest such name, so 'Rm 1' never claims 'Rm 13')."""
    if t.get("prop"):
        hit = next((p for p in properties if p["key"] and p["key"].lower() == t["prop"].lower()), None)
        if hit:
            return hit
    addr = _addr_words(t["address"])
    best = None
    for p in properties:
        name = _addr_words(p["name"])
        if name and not is_common_parts(p) and (addr == name or addr.startswith(name + " ")):
            if best is None or len(name) > len(_addr_words(best["name"])):
                best = p
    return best


def tenant_property_map(tenants, properties):
    """{id(tenant): their property or None}, like property_for for a whole list at once."""
    keyed = {p["key"].lower(): p for p in properties if p.get("key")}
    named = [(_addr_words(p["name"]), p) for p in properties if not is_common_parts(p)]
    out = {}
    for t in tenants:
        p = keyed.get(t.get("prop", "").lower())
        if p is None:
            addr = _addr_words(t["address"])
            hits = [(len(n), q) for n, q in named if n and (addr == n or addr.startswith(n + " "))]
            p = max(hits, key=lambda h: h[0])[1] if hits else None
        out[id(t)] = p
    return out


def tenant_haystacks(tenants, properties, prop_map=None):
    """{id(tenant): searchable text}: name, address, ref and their property's name, prop key and
    postcode, so 'rm 3 example', 'EXA01103' or 'AB1 2CD' all find whoever lives there."""
    prop_map = prop_map if prop_map is not None else tenant_property_map(tenants, properties)
    out = {}
    for t in tenants:
        p = prop_map.get(id(t))
        parts = [t["name"], t["address"], t["ref"], t["ref"].lstrip("0")]
        if p is not None:
            parts += [p["name"], p.get("key", ""), p.get("postcode", ""), p.get("postcode", "").replace(" ", "")]
        out[id(t)] = _addr_words(" ".join(parts))
    return out


def search_matches(hay, query):
    """Every word of the query starts a word of the text, in any order. A number must be the whole
    number, so 'rm 3 example' finds Rm 3 but not Rm 13 or postcode 3CD (leading zeros don't matter)."""
    tokens = hay.split()
    words = _addr_words(query).split()
    for w in words:
        if len(w) == 1 and len(words) > 1 and not w.isdigit():  # the 'A' in 'Flat A', not every word starting with a
            if w not in tokens:
                return False
        elif w.isdigit():
            n = w.lstrip("0") or "0"
            pat = re.compile(rf"0*{n}(?![0-9a-z])")
            if not any(pat.match(tok) for tok in tokens):
                return False
        elif not any(tok.startswith(w) for tok in tokens):
            return False
    return True


def property_address(prop):
    return ", ".join(x for x in (prop["name"], prop.get("postcode", "")) if x)


def occupancy(tenants, properties):
    """{id(property): [current tenants]} for every lettable property (not common parts)."""
    occ = {id(p): [] for p in properties if not is_common_parts(p)}
    for t in tenants:
        if not t.get("moved_out"):
            p = property_for(t, properties)
            if p is not None and id(p) in occ:
                occ[id(p)].append(t)
    return occ


ADDRESS_WORDS = ("room", "rm", "flat", "unit", "address", "property", "building", "house", "street", "road",
                 "block", "postcode", "scheme")
REF_HEADINGS = ("ten key", "tenant key", "tenant ref", "tenancy ref", "tenancy key", "tenant id", "tenant no",
                "tenant number")


def read_tenant_file(path):
    """Reads tenants from an Excel or CSV file, e.g. the housing system's tenant export.
    Finds the header row (the first with a 'name' column), joins every address-like column
    into one address, and takes the tenant reference from a column like 'Ten Key'.
    Returns [{"name", "address", "ref"}]."""
    if path.lower().endswith((".xlsx", ".xlsm")):
        import openpyxl
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        wb.active.reset_dimensions()  # exports like Omni's DataGrid record a wrong sheet size
        rows = [["" if v is None else str(v).strip() for v in r] for r in wb.active.iter_rows(values_only=True)]
        wb.close()
    else:
        with open(path, newline="", encoding="utf-8-sig", errors="replace") as f:
            rows = [[c.strip() for c in r] for r in csv.reader(f)]
    for i, row in enumerate(rows):
        heads = [h.lower() for h in row]
        if any("name" in h for h in heads):
            break
    else:
        raise ValueError("No column with 'name' in its heading was found.")

    def cols(pred):
        return [j for j, h in enumerate(heads) if pred(h)]

    full = cols(lambda h: "name" in h and not any(w in h for w in ("first", "fore", "sur", "last", "given")))
    first = cols(lambda h: any(w in h for w in ("first", "fore", "given")))
    last = cols(lambda h: any(w in h for w in ("surname", "last name", "family")))
    name_cols = full[:1] or (first[:1] + last[:1])
    ref_cols = cols(lambda h: h in REF_HEADINGS)
    prop_cols = cols(lambda h: h in ("property key", "prop key", "property code", "prop code"))
    # "Property Key" / "Prop Code" are system codes, not part of the address
    addr_cols = [j for j in cols(lambda h: any(w in h for w in ADDRESS_WORDS)
                                 and not any(w in h.split() for w in ("key", "ref", "id", "code", "no")))
                 if j not in name_cols + first + last + ref_cols + prop_cols]
    out = []
    for row in rows[i + 1:]:
        row = row + [""] * (len(heads) - len(row))
        name = " ".join(" ".join(row[j] for j in name_cols if row[j]).split())
        ref = row[ref_cols[0]] if ref_cols else ""
        address = ", ".join(row[j] for j in addr_cols if row[j])
        # Omni's DataGrid lists empty properties as tenant 'Void Property', key 'EMPTY', and has
        # ledger codes (BCC, Suspense) with no real address
        if prop_cols and not re.search(r"[0-9]", address):
            continue
        if name and name.lower() != "void property" and ref.upper() != "EMPTY":
            out.append({"name": name, "address": address,
                        "ref": ref, "prop": row[prop_cols[0]] if prop_cols else "", "moved_out": False})
    return out


# --------------------------------------------------------------------------
# Receipt PDF
# --------------------------------------------------------------------------

INK = "#1d1d22"
RECEIPT_RED = "#b3261e"
BRAND = "#ef8541"


def receipt_path(p):
    return os.path.join(RECEIPTS_DIR, p["dt"].strftime("%Y"), f"Receipt_{p['receipt']}.pdf")


def make_receipt_pdf(path, p, org, stamp=None):
    """Draws a receipt laid out like the paper book, twice on an A4 page: the tenant's copy at the
    top and the office copy (kept with the money for checking) below the cut line.
    stamp: None for the original, or e.g. 'COPY' / 'CANCELLED' across both."""
    if canvas is None:
        raise RuntimeError("The PDF library (reportlab) is not available.")
    W, H = A4
    c = canvas.Canvas(path, pagesize=A4)
    c.setTitle(f"Receipt {p['receipt']}")
    c.setAuthor(f"{org['name1']} {org['name2']}")

    def draw(top, copy_label, footnote):
        left, right = 20 * mm, W - 20 * mm
        ink = HexColor(INK)

        c.setStrokeColor(HexColor("#c9c9cf"))
        c.setLineWidth(0.8)
        c.roundRect(left - 7 * mm, top - 124 * mm, (right - left) + 14 * mm, 132 * mm, 3 * mm)

        # Header: mark, name, address
        x = left
        logo = find_logo()
        if logo and Image is not None:
            try:
                img = Image.open(logo).convert("RGBA")
                mark = img.crop((0, 0, LOGO_MARK_WIDTH, img.height))
                mh = 21 * mm
                mw = mh * mark.width / mark.height
                c.drawImage(ImageReader(mark), left, top - mh, mw, mh, mask="auto")
                x = left + mw + 5 * mm
            except Exception:
                pass  # a receipt without the logo is still a receipt
        c.setFillColor(ink)
        c.setFont("Times-Bold", 23)
        c.drawString(x, top - 8 * mm, org["name1"])
        c.setFont("Times-Bold", 12.5)
        c.drawString(x, top - 13.5 * mm, org["name2"])
        c.setFont("Helvetica", 7.6)
        c.drawString(x, top - 18 * mm, org["address"])
        c.drawString(x, top - 21.5 * mm, org["contact"])

        c.setFont("Times-Bold", 14)
        c.drawRightString(right - 27 * mm, top - 8 * mm, "No.")
        c.setFillColor(HexColor(RECEIPT_RED))
        c.setFont("Helvetica-Bold", 20)
        c.drawRightString(right, top - 8.5 * mm, str(p["receipt"]))
        if p.get("ref"):
            c.setFillColor(ink)
            c.setFont("Helvetica-Bold", 11)
            c.drawRightString(right, top - 15.5 * mm, p["ref"])
            c.setFont("Times-Bold", 9)
            c.drawRightString(right - c.stringWidth(p["ref"], "Helvetica-Bold", 11) - 2.5 * mm, top - 15.5 * mm,
                              "TENANT REF")

        c.setStrokeColor(ink)
        c.setLineWidth(0.9)
        c.line(left, top - 26 * mm, right, top - 26 * mm)
        c.setFillColor(ink)
        c.setFont("Times-Bold", 19)
        c.drawCentredString((left + right) / 2 - 12 * mm, top - 33.5 * mm, "RECEIPT")
        c.setFont("Times-Bold", 11)
        c.drawRightString(right - 26 * mm, top - 33.5 * mm, "DATE:")
        c.setFont("Helvetica", 12)
        c.drawRightString(right, top - 33.5 * mm, p["dt"].strftime("%d/%m/%Y"))
        c.line(left, top - 37 * mm, right, top - 37 * mm)

        def field(y, label, value, value_x=None, until=right, size=12):
            c.setFillColor(ink)
            c.setFont("Times-Bold", 10.5)
            c.drawString(left, y, label)
            vx = value_x or left + c.stringWidth(label, "Times-Bold", 10.5) + 3 * mm
            c.setStrokeColor(HexColor("#8a8a92"))
            c.setLineWidth(0.6)
            c.setDash(0.8, 1.6)
            c.line(vx, y - 1.4 * mm, until, y - 1.4 * mm)
            c.setDash()
            room = until - vx - 2 * mm
            while size > 9 and c.stringWidth(value, "Helvetica", size) > room:
                size -= 0.5  # shrink a long name or address to fit rather than cut it off
            c.setFont("Helvetica", size)
            lines = simpleSplit(value, "Helvetica", size, room) or [""]
            c.drawString(vx + 1.5 * mm, y + 0.3 * mm, lines[0])
            return lines[1:]

        y = top - 46 * mm
        c.setFont("Times-Bold", 10.5)
        c.drawString(left, y, "RECEIVED WITH THANKS FROM")
        y -= 9 * mm
        more = field(y, "MR/MRS/MISS", p["name"])
        if more:  # still too long at the smallest size: finish it on the line below
            y -= 5 * mm
            field(y, "", " ".join(more), value_x=left + 27 * mm)
        y -= 9 * mm
        more = field(y, "OF", p["address"])
        if more:
            y -= 5.5 * mm
            field(y, "", " ".join(more), value_x=left + 9 * mm)
        y -= 9 * mm
        what = p["kind"] + (f" – {p['details']}" if p["details"] else "")
        field(y, "FOR", what)
        y -= 9 * mm
        field(y, "THE SUM OF", amount_in_words(p["total"]), size=11)
        y -= 10 * mm
        mid = (left + right) / 2 + 8 * mm
        field(y, "CASH £", f"{p['cash'] / 100:,.2f}" if p["cash"] else "—", until=mid - 10 * mm)
        c.setFont("Times-Bold", 10.5)
        c.drawString(mid, y, "CHEQUE £")
        c.setStrokeColor(HexColor("#8a8a92"))
        c.setDash(0.8, 1.6)
        c.line(mid + 20 * mm, y - 1.4 * mm, right, y - 1.4 * mm)
        c.setDash()
        c.setFont("Helvetica", 12)
        c.drawString(mid + 21.5 * mm, y + 0.3 * mm, f"{p['cheque'] / 100:,.2f}" if p["cheque"] else "—")
        y -= 10 * mm
        field(y, "RECEIVED BY", p["taken_by"], until=right)

        # No handwritten signature: the receipt says so, and who issued it and when.
        disc_y = max(top - 119.5 * mm, min(y - 6.5 * mm, top - 115.5 * mm))
        c.setFillColor(ink)
        c.setFont("Helvetica-Bold", 8)
        c.drawString(left, disc_y, "This is a computer-generated receipt and is valid without a signature.")
        c.setFillColor(HexColor("#6b6b73"))
        c.setFont("Helvetica", 7.5)
        c.drawString(left, disc_y - 3.5 * mm, f"Issued by {p['taken_by']} on {p['dt']:%d/%m/%Y at %H:%M}. "
                                              + footnote)
        c.setFillColor(HexColor("#6b6b73"))
        c.setFont("Helvetica-Bold", 8)
        c.drawRightString(right, top + 2.5 * mm, copy_label)

        if stamp:
            c.saveState()
            c.translate(W / 2, top - 62 * mm)
            c.rotate(18)
            red = stamp == "CANCELLED"
            c.setFillColor(Color(0.70, 0.15, 0.12) if red else Color(0.45, 0.45, 0.5))
            c.setFillAlpha(0.22)
            c.setFont("Helvetica-Bold", 64)
            c.drawCentredString(0, -10, stamp)
            c.restoreState()

    draw(H - 18 * mm, "TENANT'S COPY", "Please keep this receipt for your records.")
    draw(H / 2 - 16 * mm, "OFFICE COPY", "Office copy: keep with the money until it is checked.")

    # cut line across the middle of the page, with "cut here" in a gap in it (on neither copy)
    c.setFont("Helvetica", 7)
    gap = c.stringWidth("cut here", "Helvetica", 7) / 2 + 2 * mm
    c.setStrokeColor(HexColor("#b0b0b8"))
    c.setDash(4, 3)
    c.line(10 * mm, H / 2, W / 2 - gap, H / 2)
    c.line(W / 2 + gap, H / 2, W - 10 * mm, H / 2)
    c.setDash()
    c.setFillColor(HexColor("#9a9aa2"))
    c.drawCentredString(W / 2, H / 2 - 2.4, "cut here")
    c.showPage()
    c.save()


# --------------------------------------------------------------------------
# A4 sheets: banking sheet and tenant statement
# --------------------------------------------------------------------------

SHEET_LEFT = 18  # mm margins; tables are 174 mm wide
SHEET_WIDTH = 174


def pdf_money(pence):
    return f"{pence / 100:,.2f}" if pence else "—"


def _letterhead(c, org, title, info):
    """Logo, organisation, and the title with label/value pairs on the right. Returns y below it."""
    W, H = A4
    left, right = SHEET_LEFT * mm, (SHEET_LEFT + SHEET_WIDTH) * mm
    top = H - 16 * mm
    ink = HexColor(INK)
    x = left
    logo = find_logo()
    if logo and Image is not None:
        try:
            img = Image.open(logo).convert("RGBA")
            mark = img.crop((0, 0, LOGO_MARK_WIDTH, img.height))
            mh = 16 * mm
            mw = mh * mark.width / mark.height
            c.drawImage(ImageReader(mark), left, top - mh, mw, mh, mask="auto")
            x = left + mw + 4 * mm
        except Exception:
            pass
    c.setFillColor(ink)
    c.setFont("Times-Bold", 18)
    c.drawString(x, top - 6 * mm, org["name1"])
    c.setFont("Times-Bold", 10)
    c.drawString(x, top - 10.5 * mm, org["name2"])
    c.setFont("Helvetica", 6.8)
    c.drawString(x, top - 14 * mm, org["address"])
    c.setFont("Helvetica-Bold", 15)
    c.drawRightString(right, top - 6 * mm, title)
    y = top - 11.5 * mm
    for label, value in info:
        c.setFont("Helvetica-Bold", 9.5)
        c.setFillColor(ink)
        c.drawRightString(right, y, value)
        c.setFont("Helvetica", 8.5)
        c.setFillColor(HexColor("#6b6b73"))
        c.drawRightString(right - c.stringWidth(value, "Helvetica-Bold", 9.5) - 2 * mm, y, label)
        y -= 4.6 * mm
    y = min(y + 1 * mm, top - 19 * mm) - 2 * mm
    c.setStrokeColor(ink)
    c.setLineWidth(0.9)
    c.line(left, y, right, y)
    return y - 8 * mm


def _table(c, y, columns, rows, total=None, new_page=None, struck=()):
    """columns: [(heading, width mm, 'l'|'r')]. Carries on over new pages: new_page() finishes
    the page and returns the y to continue from. struck: row indexes drawn crossed out.
    Returns the y below the table."""
    left = SHEET_LEFT * mm
    width = sum(w for _, w, _ in columns) * mm
    ink = HexColor(INK)

    def cells(y, values, font, size=8.5):
        c.setFont(font, size)
        x = left
        for (_, w, align), text in zip(columns, values):
            text = "" if text is None else str(text)
            room = w * mm - 3 * mm
            while len(text) > 1 and c.stringWidth(text, font, size) > room:
                text = text[:-2] + "…"
            if align == "r":
                c.drawRightString(x + w * mm - 1.5 * mm, y, text)
            else:
                c.drawString(x + 1.5 * mm, y, text)
            x += w * mm

    def heading(y):
        c.setFillColor(HexColor("#ececf0"))
        c.rect(left, y - 2.2 * mm, width, 6.6 * mm, stroke=0, fill=1)
        c.setFillColor(ink)
        cells(y, [h for h, _, _ in columns], "Helvetica-Bold", 8)
        return y - 7 * mm

    y = heading(y)
    for i, row in enumerate(rows):
        if y < 28 * mm and new_page:
            y = heading(new_page())
        if i % 2:
            c.setFillColor(HexColor("#f6f6f8"))
            c.rect(left, y - 2 * mm, width, 5.6 * mm, stroke=0, fill=1)
        gone = i in struck
        c.setFillColor(HexColor("#9a9aa2") if gone else ink)
        cells(y, row, "Helvetica")
        if gone:
            c.setStrokeColor(HexColor("#9a9aa2"))
            c.setLineWidth(0.5)
            c.line(left + 1.5 * mm, y + 1 * mm, left + width - 1.5 * mm, y + 1 * mm)
        y -= 5.6 * mm
    if total:
        if y < 26 * mm and new_page:
            y = heading(new_page())
        c.setStrokeColor(ink)
        c.setLineWidth(0.8)
        c.line(left, y + 3.4 * mm, left + width, y + 3.4 * mm)
        c.setFillColor(ink)
        cells(y - 1 * mm, total, "Helvetica-Bold", 9)
        y -= 7 * mm
    return y


def _sheet(path, title, doc_title, info, footer_text, org):
    """Starts an A4 sheet. Returns (canvas, new_page, footer): new_page() ends the current page
    (with its footer) and starts the next, returning the y to continue from."""
    W, H = A4
    c = canvas.Canvas(path, pagesize=A4)
    c.setTitle(doc_title)
    c.setAuthor(f"{org['name1']} {org['name2']}")

    def footer():
        c.setFont("Helvetica", 7)
        c.setFillColor(HexColor("#6b6b73"))
        c.drawString(SHEET_LEFT * mm, 12 * mm, footer_text)
        c.drawRightString((SHEET_LEFT + SHEET_WIDTH) * mm, 12 * mm, f"Page {c.getPageNumber()}")

    def new_page():
        footer()
        c.showPage()
        return _letterhead(c, org, title, info)

    return c, new_page, footer


def banking_sheet_path(d):
    return os.path.join(BANKING_DIR, d["bank_date"].strftime("%Y"), f"Banking_{d['deposit']}.pdf")


def make_banking_sheet_pdf(path, d, pays, org):
    """One page (or more) listing every receipt in a deposit, to keep with the paying-in slip."""
    if canvas is None:
        raise RuntimeError("The PDF library (reportlab) is not available.")
    info = [("Deposit", d["deposit"]), ("Paid in", d["bank_date"].strftime("%d/%m/%Y")),
            ("Paying-in ref", d["slip"] or "—"), ("Recorded by", d["banked_by"])]
    c, new_page, footer = _sheet(path, "BANKING SHEET", f"Banking sheet {d['deposit']}", info,
                         f"Banking sheet {d['deposit']} · printed {datetime.now():%d/%m/%Y %H:%M} "
                         "from the Gatehouse rent log", org)
    y = _letterhead(c, org, "BANKING SHEET", info)
    columns = [("Receipt", 16, "l"), ("Taken", 17, "l"), ("Tenant", 41, "l"), ("Ref", 20, "l"), ("For", 29, "l"),
               ("Cash £", 17, "r"), ("Cheque £", 17, "r"), ("Total £", 17, "r")]
    rows = [[p["receipt"], p["dt"].strftime("%d/%m/%y"), p["name"], p["ref"] or "new", p["kind"],
             pdf_money(p["cash"]), pdf_money(p["cheque"]), pdf_money(p["total"])] for p in pays]
    y = _table(c, y, columns, rows, new_page=new_page,
               total=["", "", f"{len(pays)} receipt{'s' if len(pays) != 1 else ''}", "", "TOTAL",
                      pdf_money(d["cash"]), pdf_money(d["cheque"]), pdf_money(d["total"])])

    cheque_pays = [p for p in pays if p["cheque"] > 0]
    if cheque_pays:
        if y < 45 * mm:
            y = new_page()
        y -= 3 * mm
        c.setFillColor(HexColor(INK))
        c.setFont("Helvetica-Bold", 9.5)
        c.drawString(SHEET_LEFT * mm, y, f"Cheques included ({len(cheque_pays)})")
        y -= 5 * mm
        chq_cols = [("Receipt", 20, "l"), ("Tenant", 58, "l"), ("Details / Cheque no.", 68, "l"), ("Cheque £", 28, "r")]
        chq_rows = [[p["receipt"], p["name"], p["details"] or "—", pdf_money(p["cheque"])] for p in cheque_pays]
        y = _table(c, y, chq_cols, chq_rows, new_page=new_page,
                   total=["", f"{len(cheque_pays)} cheque{'s' if len(cheque_pays) != 1 else ''}", "TOTAL CHEQUES",
                          pdf_money(d["cheque"])])

    if y < 70 * mm:
        y = new_page()
    ink = HexColor(INK)
    left = SHEET_LEFT * mm
    cheques = sum(1 for p in pays if p["cheque"])
    y -= 6 * mm
    for label, value, bold in (("Cash", fmt_money(d["cash"]), False),
                               (f"Cheques ({cheques})", fmt_money(d["cheque"]), False),
                               ("Total paid in", fmt_money(d["total"]), True)):
        c.setFillColor(ink)
        c.setFont("Helvetica-Bold" if bold else "Helvetica", 11 if bold else 10)
        c.drawString(left, y, label)
        c.drawRightString(left + 75 * mm, y, value)
        y -= 6 * mm
    c.setFont("Helvetica-Oblique", 9)
    c.drawString(left, y, amount_in_words(d["total"]))
    y -= 16 * mm
    c.setFont("Helvetica", 9.5)
    c.setStrokeColor(HexColor("#8a8a92"))
    c.setLineWidth(0.6)
    for label in ("Paid in at the bank by", "Checked against the paying-in slip by"):
        c.drawString(left, y, label)
        start = left + c.stringWidth(label, "Helvetica", 9.5) + 3 * mm
        c.line(start, y - 1 * mm, left + 118 * mm, y - 1 * mm)
        c.drawString(left + 124 * mm, y, "Date")
        c.line(left + 133 * mm, y - 1 * mm, left + SHEET_WIDTH * mm, y - 1 * mm)
        y -= 13 * mm
    footer()
    c.showPage()
    c.save()


def token_banking_path(b):
    return os.path.join(BANKING_DIR, b["rec"]["dt"].strftime("%Y"), f"Tokens_T{b['rec']['receipt']}.pdf")


def make_token_banking_sheet_pdf(path, b, petty_receipts, org):
    """Laundry token takings paid in: day by day since the drawer was last emptied, what should
    have been in it, and what was paid in. b: one entry from gatehouse.bankings()."""
    if canvas is None:
        raise RuntimeError("The PDF library (reportlab) is not available.")
    rec = b["rec"]
    ref = f"T{rec['receipt']}"
    info = [("Banking ref", ref), ("Paid in", rec["dt"].strftime("%d/%m/%Y")), ("Paying-in ref", b["slip"] or "—"),
            ("Banked by", rec["staff"])]
    c, new_page, footer = _sheet(path, "TOKEN BANKING SHEET", f"Token banking {ref}", info,
                                 f"Token banking {ref} · printed {datetime.now():%d/%m/%Y %H:%M} "
                                 "from the Gatehouse token log", org)
    y = _letterhead(c, org, "TOKEN BANKING SHEET", info)
    ink = HexColor(INK)
    left = SHEET_LEFT * mm
    rows = b["rows"]
    c.setFillColor(ink)
    c.setFont("Helvetica-Bold", 10.5)
    c.drawString(left, y, "Laundry token takings · Maple Court")
    c.setFont("Helvetica", 9)
    c.setFillColor(HexColor("#6b6b73"))
    period = (f"{rows[0]['dt']:%d/%m/%Y} to {rows[-1]['dt']:%d/%m/%Y}" if rows else "no transactions")
    c.drawString(left, y - 5 * mm, f"Everything since the drawer was last banked: {period}")
    y -= 14 * mm

    s = summarise(rows, petty_receipts)
    columns = [("Date", 34, "l"), ("Washing", 22, "r"), ("Dryer", 22, "r"), ("Sales", 22, "r"),
               ("Takings £", 26, "r"), ("Petty cash £", 24, "r"), ("Net £", 24, "r")]
    table = [[d.strftime("%a %d/%m/%Y"), w, dr, n, pdf_money(t), pdf_money(pc), pdf_money(t - pc)]
             for d, (w, dr, t, n, pc) in sorted(s["by_day"].items())]
    y = _table(c, y, columns, table, new_page=new_page,
               total=["TOTAL", s["wash"], s["dry"], s["sales"], pdf_money(s["total"]), pdf_money(s["petty"]),
                      pdf_money(s["total"] - s["petty"])])

    if y < 75 * mm:
        y = new_page()
    y -= 6 * mm
    diff = b["difference"]
    counts = sum(r["total"] for r in rows if r["type"] == TYPE_COUNT)
    kept_before = sum(r["total"] for r in rows if r["type"] == TYPE_KEPT)
    lines = [("Kept in the drawer at the last banking", fmt_money(kept_before), False)] if kept_before else []
    lines += [("Drawer count corrections (see the log)", ("+" if counts > 0 else "") + fmt_money(counts), False)] \
        if counts else []
    lines += [("Should have been in the drawer", fmt_money(b["expected"]), False)]
    if b["kept"]:
        lines.append(("Counted in the drawer", fmt_money(b["counted"]), False))
        if diff:
            lines.append(("Over" if diff > 0 else "Short", fmt_money(abs(diff)), True))
        lines += [("Left in the drawer", fmt_money(b["kept"]), False),
                  ("Paid in", fmt_money(b["paid"]), True)]
    else:
        lines.append(("Counted and paid in", fmt_money(b["paid"]), True))
        if diff:
            lines.append(("Over" if diff > 0 else "Short", fmt_money(abs(diff)), True))
    for label, value, bold in lines:
        c.setFillColor(HexColor(RECEIPT_RED) if label in ("Over", "Short") else ink)
        c.setFont("Helvetica-Bold" if bold else "Helvetica", 11 if bold else 10)
        c.drawString(left, y, label)
        c.drawRightString(left + 90 * mm, y, value)
        y -= 6 * mm
    c.setFillColor(ink)
    c.setFont("Helvetica-Oblique", 9)
    c.drawString(left, y, amount_in_words(b["paid"]))
    y -= 16 * mm
    c.setFont("Helvetica", 9.5)
    c.setStrokeColor(HexColor("#8a8a92"))
    c.setLineWidth(0.6)
    for label in ("Paid in at the bank by", "Checked against the paying-in slip by"):
        c.drawString(left, y, label)
        start = left + c.stringWidth(label, "Helvetica", 9.5) + 3 * mm
        c.line(start, y - 1 * mm, left + 118 * mm, y - 1 * mm)
        c.drawString(left + 124 * mm, y, "Date")
        c.line(left + 133 * mm, y - 1 * mm, left + SHEET_WIDTH * mm, y - 1 * mm)
        y -= 13 * mm
    footer()
    c.showPage()
    c.save()


def make_statement_pdf(path, tenant, pays, period, org):
    """Payments one tenancy made at the office. tenant: {"name", "address", "ref"}.
    Cancelled receipts are listed crossed out and not counted."""
    if canvas is None:
        raise RuntimeError("The PDF library (reportlab) is not available.")
    info = [("Tenant ref", tenant["ref"] or "—"), ("Period", period), ("Date", date.today().strftime("%d/%m/%Y"))]
    c, new_page, footer = _sheet(path, "STATEMENT OF PAYMENTS", f"Statement {tenant['name']}", info,
                         f"Printed {datetime.now():%d/%m/%Y %H:%M} from the Gatehouse rent log", org)
    y = _letterhead(c, org, "STATEMENT OF PAYMENTS", info)
    ink = HexColor(INK)
    left = SHEET_LEFT * mm
    for label, value in (("Tenant", tenant["name"]), ("Address", tenant["address"])):
        c.setFillColor(HexColor("#6b6b73"))
        c.setFont("Helvetica", 9)
        c.drawString(left, y, label)
        c.setFillColor(ink)
        c.setFont("Helvetica-Bold", 10.5)
        c.drawString(left + 20 * mm, y, value)
        y -= 6 * mm
    y -= 5 * mm
    columns = [("Receipt", 18, "l"), ("Date", 21, "l"), ("For", 76, "l"), ("Paid by", 36, "l"), ("Amount £", 23, "r")]
    rows, struck = [], set()
    for i, p in enumerate(pays):
        what = p["kind"] + (f" – {p['details']}" if p["details"] else "")
        if p["cancelled_at"]:
            what += " (cancelled)"
            struck.add(i)
        rows.append([p["receipt"], p["dt"].strftime("%d/%m/%Y"), what,
                     " + ".join(m for m, v in (("Cash", p["cash"]), ("Cheque", p["cheque"])) if v),
                     pdf_money(p["total"])])
    live = [p for p in pays if not p["cancelled_at"]]
    y = _table(c, y, columns, rows, new_page=new_page, struck=struck,
               total=["", "", f"TOTAL · {len(live)} payment{'s' if len(live) != 1 else ''}", "",
                      pdf_money(sum(p["total"] for p in live))])
    if live:
        by_kind = {}
        for p in live:
            k = p["kind"] or "Other"
            entry = by_kind.setdefault(k, [0, 0])
            entry[0] += 1
            entry[1] += p["total"]
        if y < (35 + 6 * len(by_kind)) * mm:
            y = new_page()
        y -= 3 * mm
        c.setFillColor(ink)
        c.setFont("Helvetica-Bold", 9.5)
        c.drawString(left, y, "Summary by payment type")
        y -= 5 * mm
        kind_cols = [("Payment for", 110, "l"), ("Payments", 32, "r"), ("Total £", 32, "r")]
        kind_rows = [[k, n, pdf_money(tot)] for k, (n, tot) in sorted(by_kind.items(), key=lambda kv: -kv[1][1])]
        y = _table(c, y, kind_cols, kind_rows, new_page=new_page)
    if y < 40 * mm:
        y = new_page()
    y -= 6 * mm
    c.setFillColor(HexColor("#6b6b73"))
    c.setFont("Helvetica", 8)
    for line in simpleSplit("This statement lists payments received at our office by cash or cheque only. It does "
                            "not include payments made any other way (e.g. bank transfer, standing order or housing "
                            "benefit) and is not a statement of your rent account balance.",
                            "Helvetica", 8, SHEET_WIDTH * mm):
        c.drawString(left, y, line)
        y -= 4 * mm
    footer()
    c.showPage()
    c.save()


def write_xlsx(path, headers, rows, money_cols=()):
    """Excel export. Text stays text (so Ten Key 00174 keeps its zeros), amounts are numbers
    formatted as £, dates are real dates."""
    import openpyxl
    from openpyxl.styles import Font
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(headers)
    for cell in ws[1]:
        cell.font = Font(bold=True)
    for row in rows:
        ws.append(row)
    for j, head in enumerate(headers, start=1):
        letter = openpyxl.utils.get_column_letter(j)
        for (cell,) in ws.iter_rows(min_row=2, min_col=j, max_col=j):
            if head in money_cols:
                cell.number_format = '"£"#,##0.00'
            elif isinstance(cell.value, date):
                cell.number_format = "dd/mm/yyyy"
        width = max([len(str(head)), 8] + [len(str(c.value)) for (c,) in
                                            ws.iter_rows(min_row=2, min_col=j, max_col=j) if c.value is not None])
        ws.column_dimensions[letter].width = min(width + 2, 50)
    ws.freeze_panes = "A2"
    wb.save(path)


def open_file(path):
    os.startfile(path)  # opens in the default PDF viewer, ready to print


PRINTER_EXE = "SumatraPDF.exe"  # bundled into the .exe; prints a PDF with no window


def find_printer_exe():
    for folder in (BASE_DIR, os.path.join(BASE_DIR, "source"), getattr(sys, "_MEIPASS", None)):
        if folder and os.path.exists(os.path.join(folder, PRINTER_EXE)):
            return os.path.join(folder, PRINTER_EXE)
    return None


def print_file(path, parent, what):
    """Sends a PDF straight to the default printer, without opening it. If it can't be printed
    (no printer, printer offline, SumatraPDF missing) the PDF is opened instead, to print by hand."""
    exe = find_printer_exe()

    def fall_back(problem):
        win = parent if (parent and parent.winfo_exists()) else None
        messagebox.showwarning("Printing", f"The {what} could not be printed automatically ({problem}).\n\n"
                               "It will open now so you can print it.", parent=win)
        open_file(path)

    if exe is None:
        fall_back("the printing program is missing")
        return
    try:
        proc = subprocess.Popen([exe, "-print-to-default", "-print-settings", "noscale", "-silent", path],
                                creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    except OSError as e:
        fall_back(str(e))
        return
    started = datetime.now()

    def check():  # polled so the screen doesn't freeze while it prints
        code = proc.poll()
        if code is None:
            if (datetime.now() - started).total_seconds() < 60:
                try:
                    if parent.winfo_exists():
                        parent.after(500, check)
                except tk.TclError:
                    pass
            else:
                proc.kill()
                fall_back("the printer did not respond")
        elif code != 0:
            fall_back("check the default printer is set up and switched on")

    try:
        if parent.winfo_exists():
            parent.after(500, check)
    except tk.TclError:
        pass


# --------------------------------------------------------------------------
# Store: the log plus derived payments
# --------------------------------------------------------------------------

class RentStore:
    def __init__(self, app):
        self.app = app
        ensure_rent_log()
        backup_log(RENT_LOG_PATH, "rent_log")
        self.entries, self.skipped, self.last_check = load_rent_log()
        self.tenants = load_rent_tenants()
        self._payments = None
        self.problems = self._check()

    # ---- integrity -------------------------------------------------------
    def _check(self):
        problems = []
        altered = [e["entry"] for e in self.entries if e["tampered"]]
        if altered:
            shown = ", ".join(f"#{n}" for n in altered[:12]) + (" …" if len(altered) > 12 else "")
            problems.append(f"{len(altered)} rent log entr{'y was' if len(altered) == 1 else 'ies were'} changed, "
                            f"added or removed outside the app: {shown}")
        tip = self.app.cfg.get("rent_log_tip")
        if tip and not any(e["entry"] == tip["entry"] and e["check"] == tip["check"] for e in self.entries):
            problems.append(f"Rent log entry #{tip['entry']}, the last one the app wrote, is missing or changed. "
                            "Entries may have been deleted from the end of the rent log.")
        missing = self.missing_receipts()
        if missing:
            shown = ", ".join(map(str, missing[:12])) + (" …" if len(missing) > 12 else "")
            problems.append(f"{len(missing)} receipt number{' is' if len(missing) == 1 else 's are'} missing from "
                            f"the rent log: {shown}. Receipts may have been deleted.")
        if not tip:
            self._set_tip()
        return problems

    def missing_receipts(self):
        """Numbers between the first receipt and the highest ever issued that aren't in the log,
        not counting any an admin has already accepted (Settings → Logs)."""
        used = {e["receipt"] for e in self.entries if e["type"] == R_RECEIPT and e["receipt"] is not None}
        top = max(used | {self.last_issued()})
        accepted_gaps = set(self.app.cfg.get("rent_accepted_gaps") or [])
        legacy_watermark = 0
        for e in self.entries:
            if e["type"] == R_ACCEPTED:
                notes = e.get("notes") or ""
                m_tag = re.search(r"\[accepted_gaps:\s*([^\]]*)\]", notes)
                m_text = re.search(r"Receipt numbers missing:\s*([0-9,\s]+)", notes)
                if m_tag:
                    accepted_gaps.update(int(x) for x in re.findall(r"\d+", m_tag.group(1)))
                elif m_text:
                    accepted_gaps.update(int(x) for x in re.findall(r"\d+", m_text.group(1)))
                elif "rent_accepted_gaps" not in self.app.cfg:
                    legacy_watermark = max(legacy_watermark, e["receipt"] or 0)
        start = max(min(used | {self.first_receipt()}), legacy_watermark + 1)
        return [n for n in range(start, top + 1) if n not in used and n not in accepted_gaps]

    def reverify(self):
        """Daily, on a PC left running: a dated backup, then the log read back and checked again."""
        backup_log(RENT_LOG_PATH, "rent_log")
        try:
            self.entries, self.skipped, self.last_check = load_rent_log()
        except OSError:
            return
        self._payments = None
        self.problems = self._check()

    def _set_tip(self):
        last = self.entries[-1] if self.entries else None
        self.app.cfg["rent_log_tip"] = {"entry": last["entry"], "check": last["check"]} if last else None
        self.app.cfg["rent_last_receipt"] = max([self.last_issued()] + [e["receipt"] for e in self.entries
                                                                          if e["type"] == R_RECEIPT and e["receipt"]])
        try:
            save_config(self.app.cfg)
        except OSError:
            pass

    def accept(self, admin_name, reason, parent):
        try:
            backup = reseal_rent_log()
        except OSError as e:
            messagebox.showerror("Rent log", f"Could not update rent_log.csv (is it open in Excel?):\n\n{e}",
                                 parent=parent)
            return False
        self.entries, self.skipped, self.last_check = load_rent_log()
        self._payments = None
        self.problems = []
        missing = self.missing_receipts()
        accepted_gaps = sorted(set(self.app.cfg.get("rent_accepted_gaps") or []) | set(missing))
        self.app.cfg["rent_accepted_gaps"] = accepted_gaps
        self._set_tip()
        gaps_tag = f" [accepted_gaps: {', '.join(map(str, missing)) if missing else 'none'}]"
        gone = f" Receipt numbers missing: {', '.join(map(str, missing))}." if missing else ""
        self.write([dict(type=R_ACCEPTED, staff=admin_name, receipt=self.next_receipt() - 1,
                         notes=f"{reason}.{gone}{gaps_tag} Flagged log kept as backups\\{os.path.basename(backup)}")],
                   parent)
        return True

    # ---- writing ---------------------------------------------------------
    def write(self, items, parent):
        """Appends entries (dicts of fields). All or nothing. Returns the entries, or None."""
        now = datetime.now().replace(microsecond=0)
        next_no = (self.entries[-1]["entry"] + 1) if self.entries else 1
        prev, new = self.last_check, []
        for i, item in enumerate(items):
            e = {"entry": next_no + i, "dt": now, "receipt": None, "name": "", "ref": "", "address": "", "kind": "",
                 "details": "", "cash": 0, "cheque": 0, "total": 0, "staff": "", "deposit": "",
                 "bank_date": None, "slip": "", "notes": "", "tampered": False}
            e.update(item)
            e["check"] = prev = entry_check(prev, e)
            new.append(e)
        try:
            append_csv_rows(RENT_LOG_PATH, RENT_HEADERS, [entry_to_row(e) for e in new])
        except PermissionError:
            messagebox.showerror("Could not save", "rent_log.csv is open in another program (probably Excel).\n\n"
                                 "Close it and try again. Nothing was recorded.", parent=parent)
            return None
        except OSError as err:
            messagebox.showerror("Could not save", f"Could not write to rent_log.csv:\n\n{err}\n\n"
                                 "Nothing was recorded.", parent=parent)
            return None
        self.entries.extend(new)
        self.last_check = prev
        self._payments = None
        self._set_tip()
        return new

    # ---- reading ---------------------------------------------------------
    def payments(self):
        """receipt number -> payment, built from the log's entries."""
        if self._payments is not None:
            return self._payments
        pays = {}
        for e in self.entries:
            if e["type"] == R_RECEIPT and e["receipt"] is not None:
                pays[e["receipt"]] = {
                    "receipt": e["receipt"], "dt": e["dt"], "name": e["name"], "ref": e["ref"],
                    "address": e["address"],
                    "kind": e["kind"], "details": e["details"], "cash": e["cash"], "cheque": e["cheque"],
                    "total": e["total"], "taken_by": e["staff"], "notes": e["notes"],
                    "checked_by": "", "checked_at": None, "banked_by": "", "banked_at": None, "deposit": "",
                    "bank_date": None, "slip": "", "cancelled_by": "", "cancelled_at": None, "cancel_reason": "",
                    "tampered": e["tampered"],
                }
        for e in self.entries:
            p = pays.get(e["receipt"])
            if p is None or e["type"] in (R_RECEIPT, R_ACCEPTED):
                continue
            p["tampered"] = p["tampered"] or e["tampered"]
            if e["type"] == R_CHECKED:
                p["checked_by"], p["checked_at"] = e["staff"], e["dt"]
            elif e["type"] == R_BANKED:
                p.update(banked_by=e["staff"], banked_at=e["dt"], deposit=e["deposit"], bank_date=e["bank_date"],
                         slip=e["slip"])
            elif e["type"] == R_CANCELLED:
                p.update(cancelled_by=e["staff"], cancelled_at=e["dt"], cancel_reason=e["notes"])
        self._payments = pays
        return pays

    @staticmethod
    def status(p):
        if p["cancelled_at"]:
            return S_CANCELLED
        if p["banked_at"]:
            return S_BANKED
        if p["checked_at"]:
            return S_IN_SAFE
        return S_AWAITING

    def first_receipt(self):
        return parse_int(self.app.cfg.get("rent_first_receipt"), DEFAULT_FIRST_RECEIPT) or DEFAULT_FIRST_RECEIPT

    def last_issued(self):
        """The highest receipt number ever issued, as remembered in config.json (0 if none)."""
        return parse_int(self.app.cfg.get("rent_last_receipt"), 0)

    def next_receipt(self):
        used = [e["receipt"] for e in self.entries if e["receipt"] is not None]
        return max([self.first_receipt(), self.last_issued() + 1] + [n + 1 for n in used])

    def next_deposit(self):
        used = [parse_int(e["deposit"].lstrip("D"), 0) for e in self.entries if e["type"] == R_BANKED]
        return f"D{max(used + [0]) + 1:04d}"

    def deposits(self):
        """deposit no -> summary, newest first."""
        deps = {}
        for p in self.payments().values():
            if p["deposit"] and not p["cancelled_at"]:
                d = deps.setdefault(p["deposit"], {"deposit": p["deposit"], "bank_date": p["bank_date"],
                                                   "slip": p["slip"], "banked_by": p["banked_by"],
                                                   "banked_at": p["banked_at"], "receipts": [], "cash": 0,
                                                   "cheque": 0, "total": 0})
                d["receipts"].append(p["receipt"])
                for k in ("cash", "cheque", "total"):
                    d[k] += p[k]
        return dict(sorted(deps.items(), key=lambda kv: kv[0], reverse=True))

    def payments_for(self, tenant):
        """A tenancy's payments, oldest first: everything under its Tenant Ref (household members
        share it), plus anything taken under the same name and address before it had a ref."""
        ref = tenant["ref"].lstrip("0")
        key = tenant_key(tenant)
        return sorted((p for p in self.payments().values()
                       if (ref and p["ref"].lstrip("0") == ref) or tenant_key(p) == key),
                      key=lambda p: p["receipt"])

    def org(self):
        org = dict(DEFAULT_ORG)
        org.update(self.app.cfg.get("receipt_org") or {})
        return org

    def unbanked_days(self):
        return int(self.app.cfg.get("rent_unbanked_days", DEFAULT_UNBANKED_DAYS))

    def print_mode(self):
        mode = self.app.cfg.get("receipt_print", "always")
        return mode if mode in dict(PRINT_MODES) else "always"


def is_checker(staff):
    return bool(staff.get("checker"))


def reprint_receipt(p, org, parent):
    """Opens a copy of a receipt, stamped COPY (or CANCELLED)."""
    stamp = "CANCELLED" if p["cancelled_at"] else "COPY"
    path = os.path.join(tempfile.gettempdir(), f"Receipt_{p['receipt']}_{stamp.lower()}.pdf")
    try:
        make_receipt_pdf(path, p, org, stamp=stamp)
        open_file(path)
    except Exception as e:
        messagebox.showerror("Reprint", f"Could not create the receipt:\n\n{e}", parent=parent)


def print_banking_sheet(store, deposit, parent, keep=True):
    """Opens the banking sheet for a deposit. keep: save it in banking/ (when first banked);
    otherwise it's a reprint made in the temp folder."""
    d = store.deposits()[deposit]
    pays = [store.payments()[n] for n in sorted(d["receipts"])]
    path = (banking_sheet_path(d) if keep else
            os.path.join(tempfile.gettempdir(), f"Banking_{d['deposit']}_copy.pdf"))
    try:
        os.makedirs(os.path.dirname(path), exist_ok=True)
        make_banking_sheet_pdf(path, d, pays, store.org())
        open_file(path)
    except Exception as e:
        messagebox.showwarning("Banking sheet", (f"Deposit {deposit} IS recorded, but the banking sheet could not "
                                                 f"be created or opened:\n\n{e}\n\nYou can print it later from "
                                                 "Reports → Deposits.") if keep else
                               f"Could not create the banking sheet:\n\n{e}", parent=parent)


# --------------------------------------------------------------------------
# Main view (the "Rent & deposits" tab)
# --------------------------------------------------------------------------

class RentView(tk.Frame):
    MATCH_ROWS = 5

    def __init__(self, master, app):
        super().__init__(master, bg=BG)
        self.app = app
        self.store = app.rent
        self.kind = None
        self.kind_buttons = {}
        self.filter = "open"
        self.columnconfigure(1, weight=1)
        self.rowconfigure(0, weight=1)
        self._build_form()
        self._build_main()
        self.clear_form()
        self.refresh()

    # ---- left: take a payment --------------------------------------------
    def _section(self, parent, number, title, top=16):
        row = tk.Frame(parent, bg=PANEL)
        row.pack(fill="x", pady=(top, 8))
        tk.Label(row, text=number, font=(FONT, 9, "bold"), fg=BG, bg=MUTED, width=2).pack(side="left")
        tk.Label(row, text=title, font=(FONT, 11, "bold"), fg=MUTED, bg=PANEL).pack(side="left", padx=8)
        return row

    def _build_form(self):
        S = self.app.S
        side = tk.Frame(self, bg=PANEL, width=S(420))
        side.grid(row=0, column=0, sticky="ns")
        side.pack_propagate(False)
        p = tk.Frame(side, bg=PANEL)
        p.pack(fill="both", expand=True, padx=S(22), pady=S(14))

        head = self._section(p, "1", "Tenant", top=0)
        clear = tk.Label(head, text="Clear", font=(FONT, 10, "underline"), fg=MUTED, bg=PANEL, cursor="hand2")
        clear.pack(side="right")
        clear.bind("<Button-1>", lambda e: self.clear_form())
        # One box finds the tenant by name, room, postcode or ref. Choosing one swaps the search for a
        # card with their property, ref and recent payments.
        self.tenant = None
        self.tenant_box = tk.Frame(p, bg=PANEL)
        self.tenant_box.pack(fill="x")
        self.search_frame = tk.Frame(self.tenant_box, bg=PANEL)
        self.name_entry = PlaceholderEntry(self.search_frame, "Search: name, room, postcode or tenant ref")
        self.name_entry.pack(fill="x", ipady=6)
        self.name_entry.bind("<KeyRelease>", self._on_search_key)
        self.name_entry.bind("<Down>", lambda e: self._focus_matches())
        self.name_entry.bind("<Return>", lambda e: self._pick_first())
        self.matches = MatchList(self.search_frame, self.app, self.MATCH_ROWS)
        self.matches.pack(fill="x", pady=(2, 0))
        self.matches.bind("<<ListboxSelect>>", lambda e: self._pick_match())
        self.matches.bind("<Return>", lambda e: self._pick_match(move_on=True))
        new_row = tk.Frame(self.search_frame, bg=PANEL)
        new_row.pack(fill="x", pady=(6, 0))
        self.new_btn = HoverButton(new_row, text="+  New tenant", font=(FONT, 10, "bold"), padx=12, pady=4,
                                   command=self.new_tenant)
        self.new_btn.pack(side="left")
        self.match_count = tk.Label(new_row, text="", font=(FONT, 9), fg=MUTED, bg=PANEL)
        self.match_count.pack(side="right")
        self.card = tk.Frame(self.tenant_box, bg=PANEL_2, highlightthickness=1, highlightbackground=TEAL,
                             highlightcolor=TEAL)
        self.search_frame.pack(fill="x")

        self._section(p, "2", "Payment for")
        grid = tk.Frame(p, bg=PANEL)
        grid.pack(fill="x")
        for i, kind in enumerate(PAYMENT_KINDS):
            grid.columnconfigure(i % 3, weight=1, uniform="kind")
            btn = HoverButton(grid, text=kind, font=(FONT, 10, "bold"), padx=0, pady=6,
                              command=lambda k=kind: self.set_kind(k))
            btn.grid(row=i // 3, column=i % 3, sticky="nsew", padx=2, pady=2)
            self.kind_buttons[kind] = btn
        self.details_entry = PlaceholderEntry(p, "Details (optional), e.g. October rent, cheque no.")
        self.details_entry.pack(fill="x", ipady=5, pady=(8, 0))

        self._section(p, "3", "Amount")
        amounts = tk.Frame(p, bg=PANEL)
        amounts.pack(fill="x")
        amounts.columnconfigure(1, weight=1)
        amounts.columnconfigure(3, weight=1)
        vcmd = (self.register(lambda s: all(ch in "0123456789.£" for ch in s)), "%P")
        self.cash_entry = self._amount_box(amounts, "Cash £", 0, vcmd)
        self.cheque_entry = self._amount_box(amounts, "Cheque £", 2, vcmd)

        total_row = tk.Frame(p, bg=PANEL)
        total_row.pack(fill="x", pady=(12, 8))
        tk.Label(total_row, text="Total", font=(FONT, 13), fg=MUTED, bg=PANEL).pack(side="left", anchor="s")
        self.total_label = tk.Label(total_row, text="£0.00", font=(FONT, 26, "bold"), fg=DIM, bg=PANEL)
        self.total_label.pack(side="right")
        self.problem_label = tk.Label(p, text="", font=(FONT, 11), fg=MUTED, bg=PANEL, anchor="w")
        self.problem_label.pack(fill="x")
        self.take_btn = HoverButton(p, text=self.take_text(), bg="primary",
                                    font=(FONT, 13, "bold"), pady=11, command=self.take_payment)
        self.take_btn.pack(fill="x", pady=(4, 0))

    def take_text(self):
        return "Take payment and print receipt" if self.store.print_mode() == "always" else "Take payment"

    def _amount_box(self, parent, label, col, vcmd):
        tk.Label(parent, text=label, font=(FONT, 11, "bold"), fg=MUTED, bg=PANEL).grid(
            row=0, column=col, sticky="w", padx=(0 if col == 0 else 12, 6))
        e = number_box(tk.Entry(parent, width=9, validate="key", validatecommand=vcmd, justify="right",
                                **entry_opts(font=(FONT, 15))))
        e.grid(row=0, column=col + 1, sticky="ew", ipady=3)
        e.bind("<KeyRelease>", lambda ev: self.update_total())
        return e

    # ---- tenant search ---------------------------------------------------
    def _properties(self):
        keys_store = getattr(self.app, "keys", None)
        return keys_store.properties if keys_store else []

    def _matching_tenants(self):
        """Current tenants; a search also finds those who have moved out (e.g. paying arrears), after them."""
        q = self.name_entry.value()
        tenants = self.store.tenants
        self._prop_map = tenant_property_map(tenants, self._properties())
        if not q.strip():
            return [t for t in tenants if not t.get("moved_out")]
        hay = tenant_haystacks(tenants, None, self._prop_map)
        found = [t for t in tenants if search_matches(hay[id(t)], q)]
        return sorted(found, key=lambda t: bool(t.get("moved_out")))

    def _where(self, t):
        """Where a tenant lives, short: their property's name, or the address as typed."""
        p = getattr(self, "_prop_map", {}).get(id(t))
        return p["name"] if p else t["address"]

    def _on_search_key(self, event):
        if event.keysym not in ("Down", "Up", "Return", "Tab"):
            self._update_matches()

    def _update_matches(self):
        if self.tenant is not None:  # e.g. the tenant list changed while a tenant is chosen
            if self.tenant not in self.store.tenants:
                self.set_tenant(None)
            else:
                self._fill_card()
            return
        self._shown = self._matching_tenants()
        self.matches.delete(0, "end")
        for t in self._shown:
            self.matches.insert("end", "  ·  ".join(x for x in (t["name"], self._where(t), t["ref"],
                                                               "moved out" if t.get("moved_out") else "") if x))
        q = self.name_entry.value().strip()
        if not self.store.tenants:
            self.matches.insert("end", "No tenant list yet. Press New tenant, or import", note=True)
            self.matches.insert("end", "Omni's DataGrid in Settings → Rent tenants.", note=True)
            self._shown = []
        elif not self._shown:
            self.matches.insert("end", "Nobody matches. Not on the list yet? Press New tenant.", note=True)
        self.match_count.config(text=(f"{len(self._shown)} found" if q else f"{len(self._shown)} tenants")
                                if self._shown else "")
        self.update_total()

    def _focus_matches(self):
        if self._shown:
            self.matches.focus_set()
            self.matches.selection_clear(0, "end")
            self.matches.selection_set(0)
            self.matches.activate(0)

    def _pick_first(self):
        if self._shown:
            self.set_tenant(self._shown[0])
            self.cash_entry.focus_set()

    def _pick_match(self, move_on=False):
        sel = self.matches.curselection()
        if not sel or sel[0] >= len(self._shown):
            return
        self.set_tenant(self._shown[sel[0]])
        self.details_entry.focus_set() if move_on else self.cash_entry.focus_set()

    def set_tenant(self, t):
        """Choose the tenant paying (None: back to the search)."""
        self.tenant = t
        if t is None:
            self.card.pack_forget()
            self.search_frame.pack(fill="x")
            self.name_entry.clear()
            self._update_matches()
            return
        self.search_frame.pack_forget()
        self._fill_card()
        self.card.pack(fill="x")
        self.update_total()

    def _fill_card(self):
        S, t = self.app.S, self.tenant
        for w in self.card.winfo_children():
            w.destroy()
        prop = property_for(t, self._properties())
        inner = tk.Frame(self.card, bg=PANEL_2)
        inner.pack(fill="both", expand=True, padx=S(14), pady=S(12))
        top = tk.Frame(inner, bg=PANEL_2)
        top.pack(fill="x")
        size = S(42)
        avatar = tk.Canvas(top, width=size, height=size, bg=PANEL_2, highlightthickness=0)
        avatar.pack(side="left", anchor="n")
        avatar.create_oval(1, 1, size - 1, size - 1, fill=AMBER if t.get("moved_out") else TEAL, width=0)
        initials = "".join(w[0] for w in t["name"].replace("&", " ").split()[:2]).upper()
        avatar.create_text(size // 2, size // 2, text=initials, fill="#ffffff", font=(FONT, 12, "bold"))
        text = tk.Frame(top, bg=PANEL_2)
        text.pack(side="left", fill="x", expand=True, padx=(S(12), 0))
        change = tk.Label(top, text="Change", font=(FONT, 10, "underline"), fg=MUTED, bg=PANEL_2, cursor="hand2")
        change.pack(side="right", anchor="n")
        change.bind("<Button-1>", lambda e: self.set_tenant(None))
        tk.Label(text, text=t["name"], font=(FONT, 14, "bold"), fg=TEXT, bg=PANEL_2, anchor="w", justify="left",
                 wraplength=S(260)).pack(fill="x")
        where = property_address(prop) if prop else (t["address"] or "No address")
        tk.Label(text, text=where, font=(FONT, 10), fg=MUTED, bg=PANEL_2, anchor="w", justify="left",
                 wraplength=S(260)).pack(fill="x")
        tags = tk.Frame(inner, bg=PANEL_2)
        tags.pack(fill="x", pady=(S(10), 0))

        def tag(txt, colour):
            tk.Label(tags, text=txt, font=(FONT, 9, "bold"), fg="#ffffff", bg=colour,
                     padx=S(7), pady=S(2)).pack(side="left", padx=(0, S(6)))

        tag(f"REF {t['ref']}" if t["ref"] else "NO REF YET", TEAL if t["ref"] else MUTED)
        if t.get("moved_out"):
            tag("MOVED OUT", AMBER)
        pays = [q for q in self.store.payments_for(t) if not q["cancelled_at"]]
        if pays:
            link = tk.Label(tags, text="History", font=(FONT, 10, "underline"), fg=TEAL, bg=PANEL_2, cursor="hand2")
            link.pack(side="right")
            link.bind("<Button-1>", lambda e: self.open_history())
            recent = tk.Frame(inner, bg=PANEL_2)
            recent.pack(fill="x", pady=(S(10), 0))
            tk.Label(recent, text=f"RECENT PAYMENTS  ·  {len(pays)} in all", font=(FONT, 8, "bold"), fg=MUTED,
                     bg=PANEL_2, anchor="w").pack(fill="x", pady=(0, S(2)))
            for q in reversed(pays[-3:]):
                row = tk.Frame(recent, bg=PANEL_2)
                row.pack(fill="x", pady=(S(2), 0))
                what = q["kind"] + (f" – {q['details']}" if q["details"] else "")
                tk.Label(row, text=(lambda d: d[:1].upper() + d[1:])(friendly_date(q["dt"].date())), font=(FONT, 10), fg=MUTED,
                         bg=PANEL_2, width=10, anchor="w").pack(side="left")
                tk.Label(row, text=what, font=(FONT, 10), fg=TEXT, bg=PANEL_2, anchor="w").pack(side="left")
                tk.Label(row, text=fmt_money(q["total"]), font=(FONT, 10, "bold"), fg=TEXT,
                         bg=PANEL_2).pack(side="right")
        else:
            tk.Label(inner, text="No payments at the office yet", font=(FONT, 9), fg=MUTED, bg=PANEL_2,
                     anchor="w").pack(fill="x", pady=(S(8), 0))
        if t.get("moved_out"):
            tk.Label(inner, text="Moved out: fine for arrears. Check the name if it's for a new tenancy.",
                     font=(FONT, 9), fg=AMBER, bg=PANEL_2, anchor="w", justify="left",
                     wraplength=S(330)).pack(fill="x", pady=(S(4), 0))

    def new_tenant(self):
        """A tenant not on the list yet: add them (name, ref, property), then they're chosen."""
        typed = self.name_entry.value().strip()
        res = tenant_form(self.app, self.app, "New tenant", name="" if any(c.isdigit() for c in typed) else typed)
        if not res:
            return
        t = dict(res, moved_out=False)
        self.store.tenants.append(t)
        self.store.tenants.sort(key=lambda x: natural_key(x["name"]))
        try:
            save_rent_tenants(self.store.tenants)
        except OSError as e:
            messagebox.showwarning("Tenants", f"Could not save the tenant list:\n\n{e}", parent=self.app)
        self.set_tenant(t)
        self.cash_entry.focus_set()

    def open_history(self):
        if self.tenant is not None:
            RentHistoryWindow(self.app, self.store, self.tenant).show()

    # ---- form state ------------------------------------------------------
    def set_kind(self, kind):
        self.kind = None if kind == self.kind else kind
        for k, btn in self.kind_buttons.items():
            if k == self.kind:
                btn.set_colors(TEAL, TEAL_HOVER, "#ffffff")
            else:
                btn.set_colors(GREY_BTN, GREY_HOVER, TEXT)
        self.update_total()

    def amounts(self):
        cash, cheque = parse_pence(self.cash_entry.get()), parse_pence(self.cheque_entry.get())
        return cash, cheque

    def form_problem(self):
        cash, cheque = self.amounts()
        if self.tenant is None:
            return "Choose the tenant, or press New tenant"
        if not self.kind:
            return "Choose what the payment is for"
        if cash is None or cheque is None:
            return "Amounts must be numbers, e.g. 300 or 300.50"
        if cash + cheque <= 0:
            return "Enter the cash and/or cheque amount"
        return None

    def update_total(self):
        if not hasattr(self, "take_btn"):
            return
        cash, cheque = self.amounts()
        total = (cash or 0) + (cheque or 0)
        self.total_label.config(text=fmt_money(total), fg=TEXT if total else DIM)
        problem = self.form_problem()
        self.problem_label.config(text=problem or f"Receipt no. {self.store.next_receipt()} will be issued")
        self.take_btn.set_enabled(problem is None)

    def reset(self):
        """Back to a fresh screen: empty form, no search, 'Not banked' filter."""
        self.clear_form()
        self.search.clear()
        self.set_filter("open")

    def clear_form(self):
        self.details_entry.clear()
        self.cash_entry.delete(0, "end")
        self.cheque_entry.delete(0, "end")
        self.set_tenant(None)
        self.kind = "Rent"
        self.set_kind(None)
        self._update_matches()

    # ---- right: status cards and payments table --------------------------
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
            ("awaiting", "Awaiting check", YELLOW, "awaiting"),
            ("safe", "In safe · not banked", AMBER, "in_safe"),
            ("today", "Taken today", GREEN, "all"),
            ("month", "Banked this month", BLUE, "banked"),
        ]
        for i, (key, title, accent, target_filter) in enumerate(card_specs):
            cards.columnconfigure(i, weight=1, uniform="card")
            import uikit
            holder = uikit.Card(cards, self.app, fill=PANEL, pad=2, radius=14, shadow=False,
                                on_click=lambda f=target_filter: self.set_filter(f))
            holder.grid(row=0, column=i, sticky="nsew", padx=(0 if i == 0 else S(12), 0))
            card = holder.inner
            accent = uikit.core.mix(PANEL, TEXT, 0.08)  # a quiet rule; it turns red only for a problem
            bar = tk.Frame(card, bg=accent, height=2)
            bar.pack(fill="x")
            tk.Label(card, text=title, font=(FONT, 10, "bold"), fg=MUTED, bg=PANEL,
                     anchor="w").pack(fill="x", padx=16, pady=(8, 0))
            value = uikit.StatValue(card, text="£0.00", font=(FONT, 20, "bold"), fg=TEXT, bg=PANEL, anchor="w")
            value.pack(fill="x", padx=16)
            sub = tk.Label(card, text="", font=(FONT, 10), fg=MUTED, bg=PANEL, anchor="w")
            sub.pack(fill="x", padx=16, pady=(0, 8))
            holder.finish()
            self.cards[key] = (value, sub, bar, accent)

        bar = tk.Frame(main, bg=BG)
        bar.grid(row=1, column=0, sticky="ew", pady=(0, 10))
        self.filter_buttons = {}
        for key, text in (("open", "Not banked"), ("awaiting", "Awaiting check"), ("in_safe", "In safe"),
                          ("banked", "Banked"), ("cancelled", "Cancelled"), ("all", "All")):
            btn = HoverButton(bar, text=text, font=(FONT, 9, "bold"), padx=10, pady=4,
                              command=lambda k=key: self.set_filter(k))
            btn.pack(side="left", padx=(0, 4))
            self.filter_buttons[key] = btn
        from gatehouse import more_button
        more_button(bar, [("Details", self.open_details),
                          ("Print tenant statement", self.statement_selected),
                          ("Reports", self.open_reports),
                          ("Tenants: move in / move out", self.open_tenants), None,
                          ("Cancel receipt", self.cancel_selected, "danger")]).pack(side="right", padx=(8, 0))
        for text, bg, cmd in [("Bank selected…", None, self.bank_selected),
                              ("Check and put in safe", "primary", self.check_selected)]:
            HoverButton(bar, text=text, bg=bg, font=(FONT, 10, "bold"),
                        command=cmd).pack(side="right", padx=(8, 0))
        self.search = PlaceholderEntry(bar, "Search…", width=18)
        self.search.pack(side="right", padx=(8, 4), ipady=4)
        self.search.bind("<KeyRelease>", lambda e: self.refresh_table())

        table = tk.Frame(main, bg=PANEL)
        table.grid(row=2, column=0, sticky="nsew")
        # several can be ticked at once, e.g. to check or bank a few payments together
        self.receipt_cards = CardList(table, self.app, on_open=self.open_details, multi=True)
        self.receipt_cards.pack(fill="both", expand=True)
        self.empty_label = EmptyState(table, self.app, "rent")
        self.set_filter("open")

    def set_filter(self, key):
        key = {"unchecked": "awaiting", "safe": "in_safe"}.get(key, key)
        self.filter = key
        for k, btn in self.filter_buttons.items():
            if k == key:
                btn.set_colors(TEAL, TEAL_HOVER, "#ffffff")
            else:
                btn.set_colors(GREY_BTN, GREY_HOVER, TEXT)
        self.refresh_table()
        self.receipt_cards.scroll_top()

    def refresh(self):
        self.take_btn.config(text=self.take_text())  # Settings → Receipts may have changed the print mode
        self.refresh_cards()
        self.refresh_table()
        self.update_total()

    def refresh_cards(self):
        pays = list(self.store.payments().values())
        today = date.today()
        by = {s: [p for p in pays if self.store.status(p) == s] for s in (S_AWAITING, S_IN_SAFE)}

        def summary(ps):
            if not ps:
                return "Nothing waiting"
            oldest = min(p["dt"] for p in ps)
            return f"{len(ps)} payment{'s' if len(ps) != 1 else ''} · oldest {day_text(oldest)}"

        for key, status in (("awaiting", S_AWAITING), ("safe", S_IN_SAFE)):
            ps = by[status]
            value, sub, bar, accent = self.cards[key]
            value.config(text=fmt_money(sum(p["total"] for p in ps)))
            sub.config(text=summary(ps), fg=MUTED)
            if key == "safe" and ps:
                days = (today - min(p["dt"] for p in ps).date()).days
                late = days > self.store.unbanked_days()
                sub.config(text=f"{summary(ps)} ({days} day{'s' if days != 1 else ''})", fg=AMBER if late else MUTED)
                bar.config(bg=RED if late else accent)
            else:
                bar.config(bg=accent)
        taken = [p for p in pays if p["dt"].date() == today and not p["cancelled_at"]]
        value, sub, _, _ = self.cards["today"]
        value.config(text=fmt_money(sum(p["total"] for p in taken)))
        sub.config(text=f"{len(taken)} receipt{'s' if len(taken) != 1 else ''}")
        month = [d for d in self.store.deposits().values()
                 if d["bank_date"] and d["bank_date"] >= today.replace(day=1)]
        value, sub, _, _ = self.cards["month"]
        value.config(text=fmt_money(sum(d["total"] for d in month)))
        sub.config(text=f"{len(month)} deposit{'s' if len(month) != 1 else ''}")

    def status_text(self, p):
        s = self.store.status(p)
        if s == S_AWAITING:
            return "Awaiting check"
        if s == S_IN_SAFE:
            return f"In safe · checked by {p['checked_by']} {day_text(p['checked_at'])}"
        if s == S_BANKED:
            return f"Banked {day_text(p['bank_date'])} · {p['deposit']} · {p['banked_by']}"
        return f"Cancelled · {p['cancel_reason']}"

    def _add_card(self, p, status, kind, method):
        """One receipt as a card: who paid and how much, what for, then the receipt and where the
        money is now, with that in the badge."""
        ref = f"ref {p['ref']}" if p["ref"] else "new tenant"
        when = (f"Receipt {p['receipt']}  ·  {friendly_date(p['dt'])} {p['dt']:%H:%M}  ·  {method}  ·  "
                f"taken by {p['taken_by']}")
        if status == S_AWAITING:
            badge, color = "Awaiting check", AMBER
        elif status == S_IN_SAFE:
            badge, color = "In safe", ORANGE
            when += f"  ·  checked by {p['checked_by']} {friendly_date(p['checked_at'])}"
        elif status == S_BANKED:
            badge, color = "Banked", GREEN
            when += f"  ·  banked {friendly_date(p['bank_date'])} ({p['deposit']}) by {p['banked_by']}"
        else:
            badge, color = "Cancelled", DIM
            when += f"  ·  cancelled: {p['cancel_reason']}"
        self.receipt_cards.add(p["receipt"], f"{p['name']}  ·  {fmt_money(p['total'])}",
                          (f"{kind}  ·  {p['address']}  ·  {ref}", when), badge, color,
                          quiet=status in (S_BANKED, S_CANCELLED), faded=status == S_CANCELLED,
                          flagged=p["tampered"])

    def refresh_table(self):
        query = self.search.value().lower()
        selected = self.receipt_cards.selection()
        self.receipt_cards.clear()
        statuses = [self.store.status(p) for p in self.store.payments().values()]
        show_filter_counts(self.filter_buttons, {
            "open": statuses.count(S_AWAITING) + statuses.count(S_IN_SAFE),
            "awaiting": statuses.count(S_AWAITING), "in_safe": statuses.count(S_IN_SAFE)})
        wanted = {"open": (S_AWAITING, S_IN_SAFE), "awaiting": (S_AWAITING,), "in_safe": (S_IN_SAFE,),
                  "banked": (S_BANKED,), "cancelled": (S_CANCELLED,),
                  "all": (S_AWAITING, S_IN_SAFE, S_BANKED, S_CANCELLED)}[self.filter]
        shown = 0
        for p in sorted(self.store.payments().values(), key=lambda p: p["receipt"], reverse=True):
            status = self.store.status(p)
            if status not in wanted:
                continue
            method = " + ".join(m for m, v in (("Cash", p["cash"]), ("Cheque", p["cheque"])) if v)
            kind = p["kind"] + (f" – {p['details']}" if p["details"] else "")
            values = (p["receipt"], p["dt"].strftime("%d/%m/%Y"), p["name"], p["ref"] or "new", p["address"], kind,
                      fmt_money(p["total"]), method, p["taken_by"], self.status_text(p))
            if query and not any(query in str(v).lower() for v in values):
                continue
            self._add_card(p, status, kind, method)
            shown += 1
        self.receipt_cards.finish()
        self.receipt_cards.selection_set([i for i in selected if self.receipt_cards.exists(i)])
        if shown:
            self.empty_label.place_forget()
        else:
            self.empty_label.config(text="No matching payments." if query else {
                "open": "Nothing waiting to be checked or banked.", "awaiting": "Nothing waiting to be checked.",
                "in_safe": "Nothing in the safe waiting to be banked.", "banked": "Nothing banked yet.",
                "cancelled": "No cancelled receipts.", "all": "No payments yet."}[self.filter])
            self.empty_label.place(relx=0.5, rely=0.5, anchor="center")

    def selected_payments(self):
        pays = self.store.payments()
        return [pays[int(i)] for i in self.receipt_cards.selection() if int(i) in pays]

    # ---- actions ---------------------------------------------------------
    def take_payment(self):
        if self.form_problem():
            return
        cash, cheque = self.amounts()
        tenant = self.tenant
        name, address, ref = tenant["name"], tenant["address"], tenant["ref"]
        details = self.details_entry.value()
        receipt = self.store.next_receipt()
        paid = " + ".join(f"{m} {fmt_money(v)}" for m, v in (("Cash", cash), ("Cheque", cheque)) if v)
        dlg = PinDialog(self.app, self.app, "Take payment", f"Receipt {receipt}  ·  {fmt_money(cash + cheque)}",
                        [name + (f"  ·  ref {ref}" if ref else "  ·  no tenant ref yet"), address,
                         self.kind + (f" – {details}" if details else ""), paid],
                        confirm_text=("Take payment & print receipt" if self.store.print_mode() == "always"
                                      else "Take payment"), cash_due=cash or None)
        result = dlg.show()
        if not result:
            self.app._pin_locked_out(dlg)
            return
        staff, _ = result
        change = dlg.change_pence
        notes = f"Cash given {fmt_money(dlg.given_pence)}, change {fmt_money(change)}" if change else ""
        saved = self.store.write([dict(type=R_RECEIPT, receipt=receipt, name=name, ref=ref, address=address,
                                       kind=self.kind,
                                       details=details, cash=cash, cheque=cheque, total=cash + cheque,
                                       staff=staff["name"], notes=notes)], self.app)
        if not saved:
            return
        p = self.store.payments()[receipt]
        self.clear_form()
        self.set_filter("open")
        self.refresh()
        self.app.refresh_warning()
        drawer_ok = True
        if change:
            # Rent cash doesn't go in the token drawer, so it opens only to give change: the note goes in
            # and the payment plus the change come out, so the drawer total doesn't change. Recorded as a
            # no-sale so every opening is in the token log.
            rec = self.app.record_event(TYPE_NOSALE, "", "", 0, 0, 0, staff["name"], parent=self.app, notes=(
                f"Change for rent receipt {receipt}: {fmt_money(dlg.given_pence)} in, {fmt_money(cash)} with the "
                f"receipt + {fmt_money(change)} change out"))
            drawer_ok = rec is not None and self.app._open_drawer_after(rec, "change for the rent payment")
        self._issue_receipt(p)
        self.app.celebrate(fmt_money(p["total"]), f"Receipt {receipt} · {name}")
        if change:
            self.app.set_message(f"✓ Receipt {receipt}: {fmt_money(p['total'])} from {name}  ·  PUT THE "
                                 f"{fmt_money(dlg.given_pence)} IN THE DRAWER, TAKE OUT {fmt_money(cash)} FOR THE "
                                 f"RECEIPT AND GIVE {fmt_money(change)} CHANGE"
                                 + ("" if drawer_ok else "  (drawer did not open)"), GREEN if drawer_ok else YELLOW)
        else:
            self.app.set_message(f"✓ Receipt {receipt}: {fmt_money(p['total'])} from {name}. Put the money with the "
                                 "receipt copy for checking." + ("" if drawer_ok else "  (drawer did not open)"),
                                 GREEN if drawer_ok else YELLOW)

    def _issue_receipt(self, p):
        path = receipt_path(p)
        try:
            os.makedirs(os.path.dirname(path), exist_ok=True)
            make_receipt_pdf(path, p, self.store.org())
        except Exception as e:
            messagebox.showwarning("Receipt", f"Payment {p['receipt']} IS recorded, but the receipt could not be "
                                   f"created:\n\n{e}\n\nSelect it and press Reprint to try again.",
                                   parent=self.app)
            return
        mode = self.store.print_mode()
        if mode == "ask":
            printing = messagebox.askyesno("Receipt", f"Receipt {p['receipt']} is recorded.\n\n"
                                           "Print the receipt?", parent=self.app)
        else:
            printing = mode == "always"
        if printing:
            print_file(path, self.app, f"receipt {p['receipt']} (it IS recorded)")
        else:
            messagebox.showinfo("Receipt", f"Receipt number:  {p['receipt']}\n\nTell the tenant this number and "
                                "write it on the money for checking. Reprint it any time from the list.",
                                parent=self.app)

    def open_details(self):
        """Everything about the one payment selected (double-tap a card), with Reprint inside."""
        sel = self.selected_payments()
        if len(sel) != 1:
            self.app.set_message("Select a receipt in the list first", AMBER)
            return
        import insights
        insights.RentDetails(self.app, self.app, sel[0]["receipt"]).show()

    def reprint_selected(self):
        sel = self.selected_payments()
        if len(sel) != 1:
            self.app.set_message("Select a receipt in the list first", AMBER)
            return
        reprint_receipt(sel[0], self.store.org(), self.app)

    def open_pdf_selected(self):
        sel = self.selected_payments()
        if len(sel) != 1:
            self.app.set_message("Select a receipt in the list first", AMBER)
            return
        reprint_receipt(sel[0], self.store.org(), self.app)

    def history_selected(self):
        sel = self.selected_payments()
        if len(sel) != 1:
            self.app.set_message("Select a receipt in the list first", AMBER)
            return
        p = sel[0]
        RentHistoryWindow(self.app, self.store, {"name": p["name"], "address": p["address"], "ref": p["ref"]}).show()

    def statement_selected(self):
        sel = self.selected_payments()
        if len(sel) != 1:
            self.app.set_message("Select a receipt in the list first", AMBER)
            return
        p = sel[0]
        tenant = {"name": p["name"], "address": p["address"], "ref": p["ref"]}
        pays = self.store.payments_for(tenant)
        if not pays:
            self.app.set_message("No payments found for this tenant", AMBER)
            return
        start = min(x["dt"].date() for x in pays)
        end = date.today()
        period = f"{day_text(start)} – {day_text(end)}"
        safe_name = "".join(ch for ch in tenant["name"] if ch.isalnum() or ch in " -")[:40].strip()
        path = os.path.join(tempfile.gettempdir(), f"Statement_{safe_name or 'tenant'}_{end:%Y-%m-%d}.pdf")
        try:
            make_statement_pdf(path, tenant, pays, period, self.store.org())
            open_file(path)
        except Exception as e:
            messagebox.showerror("Statement", f"Could not create the statement:\n\n{e}", parent=self.app)

    def check_selected(self):
        sel = [p for p in self.selected_payments() if self.store.status(p) == S_AWAITING]
        if not sel:
            self.app.set_message("Select a receipt in the list first (Awaiting check)", AMBER)
            return
        takers = {p["taken_by"] for p in sel}
        total = sum(p["total"] for p in sel)
        cash, cheque = sum(p["cash"] for p in sel), sum(p["cheque"] for p in sel)
        # A checker may check their own payments; when a checker took it, anyone else may check it too.
        checkers = {s["name"] for s in self.app.cfg["staff"] if is_checker(s)}
        taken_by_checkers = takers <= checkers

        def allow(staff):
            if staff["name"] in takers and not is_checker(staff):
                return "You took one of these payments, so someone else must check it"
            if not is_checker(staff) and not taken_by_checkers:
                return "That PIN is not set up to check payments"
            return None

        receipts = ", ".join(str(p["receipt"]) for p in sel[:8]) + (" …" if len(sel) > 8 else "")
        dlg = PinDialog(self.app, self.app, "Check payments",
                        f"Check {len(sel)} payment{'s' if len(sel) != 1 else ''}  ·  {fmt_money(total)}",
                        [f"Receipts {receipts}", f"Cash {fmt_money(cash)}  ·  Cheques {fmt_money(cheque)}",
                         "Count the money against the receipts, then put it in the safe."],
                        allow=allow, confirm_text="Checked · put in safe", confirm_bg=ORANGE, confirm_hover=ORANGE_HOVER)
        result = dlg.show()
        if not result:
            self.app._pin_locked_out(dlg)
            return
        staff, _ = result
        if self.store.write([dict(type=R_CHECKED, receipt=p["receipt"], name=p["name"], total=p["total"],
                                  staff=staff["name"], notes="Checked and put in the safe") for p in sel], self.app):
            self.refresh()
            self.app.set_message(f"✓ {len(sel)} payment{'s' if len(sel) != 1 else ''} ({fmt_money(total)}) checked "
                                 f"by {staff['name']} and in the safe", GREEN)

    def bank_selected(self):
        sel = [p for p in self.selected_payments() if self.store.status(p) == S_IN_SAFE]
        skipped = [p for p in self.selected_payments() if self.store.status(p) == S_AWAITING]
        if not sel:
            messagebox.showinfo("Bank", "Select the payments being paid in (In safe). Payments must be checked "
                                "before they can be banked.", parent=self.app)
            return
        if skipped:
            messagebox.showinfo("Bank", f"{len(skipped)} selected payment(s) haven't been checked yet, so they are "
                                "left out.", parent=self.app)
        total = sum(p["total"] for p in sel)
        cash, cheque = sum(p["cash"] for p in sel), sum(p["cheque"] for p in sel)

        def validate(v):
            d = parse_ui_date(v["date"])
            if d is None:
                return "Enter the bank date as DD/MM/YYYY."
            if d > date.today():
                return "The bank date can't be in the future."
            if d < min(p["dt"].date() for p in sel):
                return "The bank date is before one of the payments was taken."
            amount = parse_pence(v["amount"])
            if amount != total:
                return (f"The paying-in slip must match the payments selected: {fmt_money(total)}. "
                        "Check the selection and the slip.")
            return None

        res = FieldsDialog(self.app, "Bank payments", f"Bank {len(sel)} payment{'s' if len(sel) != 1 else ''}", [
            {"key": "date", "kind": "date", "label": "Date paid in at the bank", "value": date.today().strftime(UI_DATE_FMT)},
            {"key": "slip", "label": "Paying-in slip reference (optional)"},
            {"key": "amount", "label": f"Total on the paying-in slip (£)", "kind": "money"},
        ], validate=validate, confirm_text="Next",
            sub=f"Selected: {fmt_money(total)}  (cash {fmt_money(cash)}, cheques {fmt_money(cheque)}). "
                "Enter the slip total to confirm it matches.").show()
        if not res:
            return
        deposit = self.store.next_deposit()
        bank_date = parse_ui_date(res["date"])
        dlg = PinDialog(self.app, self.app, "Bank payments", f"Deposit {deposit}  ·  {fmt_money(total)}",
                        [f"{len(sel)} payments paid in on {day_text(bank_date)}",
                         f"Paying-in slip: {res['slip'] or '(no reference)'}"],
                        confirm_text="Record banking", confirm_bg=TEAL, confirm_hover=TEAL_HOVER)
        result = dlg.show()
        if not result:
            self.app._pin_locked_out(dlg)
            return
        staff, _ = result
        if self.store.write([dict(type=R_BANKED, receipt=p["receipt"], name=p["name"], total=p["total"],
                                  staff=staff["name"], deposit=deposit, bank_date=bank_date, slip=res["slip"])
                             for p in sel], self.app):
            self.refresh()
            self.app.set_message(f"✓ Deposit {deposit}: {len(sel)} payments, {fmt_money(total)} banked "
                                 f"{day_text(bank_date)} by {staff['name']}. Keep the banking sheet with the slip",
                                 GREEN)
            print_banking_sheet(self.store, deposit, self.app)

    def cancel_selected(self):
        sel = self.selected_payments()
        if len(sel) != 1:
            self.app.set_message("Select a receipt in the list first", AMBER)
            return
        p = sel[0]
        status = self.store.status(p)
        if status == S_CANCELLED:
            messagebox.showinfo("Cancel receipt", f"Receipt {p['receipt']} is already cancelled.", parent=self.app)
            return
        if status == S_BANKED:
            messagebox.showinfo("Cancel receipt", f"Receipt {p['receipt']} has been banked, so it can't be cancelled "
                                "here. The accountants need to correct it.", parent=self.app)
            return
        where = ("It has been checked, so take the money back out of the safe."
                 if status == S_IN_SAFE else "Give the money back or keep it aside.")
        dlg = PinDialog(self.app, self.app, "Cancel receipt", f"Cancel receipt {p['receipt']}",
                        [f"{p['name']}  ·  {fmt_money(p['total'])}", f"{p['kind']} on {day_text(p['dt'])}",
                         f"The number is not reused. {where}"],
                        allow=lambda s: "You took this payment, so someone else must cancel it"
                        if s["name"] == p["taken_by"] else None if (s["admin"] or is_checker(s)) else
                        "Only an admin or checker can cancel receipts",
                        reason_label="Reason (e.g. wrong amount, reissued as next receipt)",
                        confirm_text="Cancel receipt", confirm_bg=RED, confirm_hover=RED_HOVER)
        result = dlg.show()
        if not result:
            self.app._pin_locked_out(dlg)
            return
        staff, reason = result
        if self.store.write([dict(type=R_CANCELLED, receipt=p["receipt"], name=p["name"], total=p["total"],
                                  staff=staff["name"], notes=reason)], self.app):
            self.refresh()
            self.app.set_message(f"Receipt {p['receipt']} cancelled by {staff['name']}", YELLOW)

    def open_reports(self):
        RentReportsWindow(self.app, self.store).show()

    def open_tenants(self):
        RentTenantsWindow(self.app).show()


class RentTenantsWindow(Dialog):
    """The tenant list for any staff member: add, edit, move out and move back in.
    Removing and importing stay in Settings (admins)."""

    def __init__(self, app):
        super().__init__(app, "Tenants", resizable=True)
        self.app = app
        S = app.S
        self.geometry(f"{S(1000)}x{min(S(760), self.winfo_screenheight() - S(80))}")
        self.minsize(S(820), S(520))
        self.heading("Tenants", "When a tenant leaves, press Move out. Then Add the new tenant and pick the property.")
        foot = tk.Frame(self.body, bg=PANEL)
        foot.pack(side="bottom", fill="x", pady=(14, 0))
        HoverButton(foot, text="Close", command=self.cancel).pack(side="right")
        inner = tk.Frame(self.body, bg=PANEL)
        inner.pack(fill="both", expand=True, pady=(14, 0))
        build_tenants_tab(self, inner, admin=False)

    def _tree(self, parent, columns):
        from gatehouse import SettingsWindow
        return SettingsWindow._tree(self, parent, columns)

    @staticmethod
    def _note(parent, text):
        from gatehouse import SettingsWindow
        SettingsWindow._note(parent, text)


# --------------------------------------------------------------------------
# Tenant history
# --------------------------------------------------------------------------

class RentHistoryWindow(Dialog):
    """Every payment for one tenancy, with reprints and a printable statement."""

    def __init__(self, app, store, tenant):
        super().__init__(app, "Tenant history", resizable=True)
        self.app = app
        self.store = store
        self.tenant = tenant
        self.all_pays = store.payments_for(tenant)
        S = app.S
        self.geometry(f"{S(1040)}x{S(660)}")
        self.minsize(S(880), S(520))
        self.heading(f"{tenant['name']}  ·  {tenant['address']}",
                     (f"Tenant ref {tenant['ref']}. Includes everyone on this tenancy. " if tenant["ref"] else
                      "New tenant (no ref yet). ") + "Cancelled receipts are struck through and not counted. "
                     "Double-click a payment to reprint its receipt.")

        bar = tk.Frame(self.body, bg=PANEL)
        bar.pack(fill="x", pady=(14, 0))
        tk.Label(bar, text="From", font=(FONT, 10, "bold"), fg=MUTED, bg=PANEL).pack(side="left")
        self.from_entry = number_box(tk.Entry(bar, width=11, **entry_opts()), "date")
        self.from_entry.pack(side="left", padx=(6, 12), ipady=4)
        tk.Label(bar, text="To", font=(FONT, 10, "bold"), fg=MUTED, bg=PANEL).pack(side="left")
        self.to_entry = number_box(tk.Entry(bar, width=11, **entry_opts()), "date")
        self.to_entry.pack(side="left", padx=(6, 8), ipady=4)
        HoverButton(bar, text="Show", bg=TEAL, hover=TEAL_HOVER, font=(FONT, 10, "bold"),
                    command=self.run).pack(side="left", padx=(0, 16))
        today = date.today()
        for text, start, end in (("All", None, None),
                                 ("Last 12 months", today - timedelta(days=364), today),
                                 ("This year", today.replace(month=1, day=1), today),
                                 ("Last year", date(today.year - 1, 1, 1), date(today.year - 1, 12, 31))):
            HoverButton(bar, text=text, font=(FONT, 9, "bold"), padx=10, pady=4,
                        command=lambda s=start, e=end: self.set_range(s, e)).pack(side="left", padx=2)
        for e in (self.from_entry, self.to_entry):
            e.bind("<Return>", lambda ev: self.run())

        cards = tk.Frame(self.body, bg=PANEL)
        cards.pack(fill="x", pady=(14, 0))
        self.card_values = {}
        for i, (key, title, accent) in enumerate([("paid", "Paid", GREEN), ("count", "Payments", MUTED),
                                                   ("last", "Last payment", MUTED), ("open", "Not banked yet", ORANGE)]):
            cards.columnconfigure(i, weight=1, uniform="card")
            import uikit
            holder = uikit.Card(cards, self.app, fill=PANEL_2, pad=0, radius=12, shadow=False)
            holder.grid(row=0, column=i, sticky="nsew", padx=(0 if i == 0 else 6, 0))
            card = holder.inner
            tk.Frame(card, bg=PANEL_2, height=3).pack(fill="x")
            tk.Label(card, text=title, font=(FONT, 9, "bold"), fg=MUTED, bg=PANEL_2,
                     anchor="w").pack(fill="x", padx=12, pady=(8, 0))
            val = tk.Label(card, text="", font=(FONT, 15, "bold"), fg=TEXT, bg=PANEL_2, anchor="w")
            val.pack(fill="x", padx=12, pady=(0, 8))
            self.card_values[key] = val

        frame = tk.Frame(self.body, bg=PANEL)
        frame.pack(fill="both", expand=True, pady=(14, 0))
        columns = [("receipt", "Receipt", 70, "w"), ("date", "Date", 90, "w"), ("name", "Paid by", 170, "w"),
                   ("kind", "For", 190, "w"), ("method", "Cash / cheque", 110, "w"), ("total", "Amount", 90, "e"),
                   ("taken", "Taken by", 100, "w"), ("status", "Status", 150, "w")]
        self.tree = ttk.Treeview(frame, columns=[c[0] for c in columns], show="headings", style="Dark.Treeview",
                                 selectmode="browse")
        for key, text, width, anchor in columns:
            self.tree.heading(key, text=text, anchor=anchor)
            self.tree.column(key, width=S(width), anchor=anchor, stretch=key in ("name", "kind"))
        make_sortable(self.tree)
        sb = ttk.Scrollbar(frame, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        self.tree.pack(side="left", fill="both", expand=True)
        self.tree.tag_configure("even", background=ROW_A)
        self.tree.tag_configure("odd", background=ROW_B)
        self.tree.tag_configure(S_AWAITING, foreground=YELLOW)
        self.tree.tag_configure(S_CANCELLED, foreground=DIM, font=(FONT, 10, "overstrike"))
        self.tree.bind("<Double-1>", lambda e: self.reprint())
        self.empty_label = tk.Label(frame, text="No payments in this period.", font=(FONT, 11), fg=MUTED, bg=ROW_A)

        foot = tk.Frame(self.body, bg=PANEL)
        foot.pack(side="bottom", fill="x", pady=(14, 0), before=frame)
        HoverButton(foot, text="Close", command=self.cancel).pack(side="right")
        HoverButton(foot, text="Print statement", bg=TEAL, hover=TEAL_HOVER, font=(FONT, 10, "bold"),
                    command=self.statement).pack(side="left")
        HoverButton(foot, text="Reprint receipt", font=(FONT, 10, "bold"),
                    command=self.reprint).pack(side="left", padx=6)
        HoverButton(foot, text="Export to Excel…", font=(FONT, 10, "bold"),
                    command=self.export).pack(side="left")
        self.set_range(None, None)

    def set_range(self, start, end):
        if start is None:
            start = min((p["dt"].date() for p in self.all_pays), default=date.today())
            end = date.today()
        for entry, d in ((self.from_entry, start), (self.to_entry, end)):
            entry.delete(0, "end")
            entry.insert(0, d.strftime(UI_DATE_FMT))
        self.run()

    def run(self):
        start, end = parse_ui_date(self.from_entry.get()), parse_ui_date(self.to_entry.get())
        if start is None or end is None:
            messagebox.showwarning("Tenant history", "Please enter dates as DD/MM/YYYY.", parent=self)
            return
        if start > end:
            start, end = end, start
        self.range = (start, end)
        self.pays = [p for p in self.all_pays if start <= p["dt"].date() <= end]
        live = [p for p in self.pays if not p["cancelled_at"]]
        self.card_values["paid"].config(text=fmt_money(sum(p["total"] for p in live)))
        self.card_values["count"].config(text=str(len(live)))
        self.card_values["last"].config(text=live[-1]["dt"].strftime("%d/%m/%Y") if live else "—")
        unbanked = [p for p in live if not p["banked_at"]]
        self.card_values["open"].config(text=fmt_money(sum(p["total"] for p in unbanked)))

        self.tree.delete(*self.tree.get_children())
        for i, p in enumerate(reversed(self.pays)):
            status = RentStore.status(p)
            self.tree.insert("", "end", iid=str(p["receipt"]), values=(
                p["receipt"], p["dt"].strftime("%d/%m/%Y"), p["name"],
                p["kind"] + (f" – {p['details']}" if p["details"] else ""),
                " + ".join(m for m, v in (("Cash", p["cash"]), ("Cheque", p["cheque"])) if v),
                fmt_money(p["total"]), p["taken_by"],
                STATUS_TEXT[status] + (f" {p['deposit']}" if status == S_BANKED else "")),
                tags=("odd" if i % 2 else "even", status))
        self.tree.resort()
        if self.pays:
            self.empty_label.place_forget()
        else:
            self.empty_label.place(relx=0.5, rely=0.5, anchor="center")

    def reprint(self):
        sel = self.tree.selection()
        if not sel:
            messagebox.showinfo("Reprint", "Select a payment to reprint its receipt.", parent=self)
            return
        reprint_receipt(self.store.payments()[int(sel[0])], self.store.org(), self)

    def _period(self):
        start, end = self.range
        return f"{day_text(start)} – {day_text(end)}"

    def statement(self):
        if not self.pays:
            messagebox.showinfo("Statement", "There are no payments in this period.", parent=self)
            return
        safe_name = "".join(ch for ch in self.tenant["name"] if ch.isalnum() or ch in " -")[:40].strip()
        path = os.path.join(tempfile.gettempdir(), f"Statement_{safe_name or 'tenant'}_{date.today():%Y-%m-%d}.pdf")
        try:
            make_statement_pdf(path, self.tenant, self.pays, self._period(), self.store.org())
            open_file(path)
        except Exception as e:
            messagebox.showerror("Statement", f"Could not create the statement:\n\n{e}", parent=self)

    def export(self):
        start, end = self.range
        path = admin_save_path(
            self.app, self, title="Export to Excel", defaultextension=".xlsx", filetypes=[("Excel workbook", "*.xlsx")],
            initialfile=f"payments_{self.tenant['ref'] or 'new'}_{start:%Y-%m-%d}_to_{end:%Y-%m-%d}.xlsx")
        if not path:
            return
        try:
            write_xlsx(path, RentReportsWindow.PAY_HEADERS, [RentReportsWindow.pay_row(p) for p in self.pays],
                       RentReportsWindow.PAY_MONEY)
        except Exception as e:
            messagebox.showerror("Export failed", f"Could not write the file (is it open in Excel?):\n\n{e}",
                                 parent=self)
            return
        messagebox.showinfo("Exported", f"Saved {len(self.pays)} rows to:\n{path}", parent=self)


# --------------------------------------------------------------------------
# Reports
# --------------------------------------------------------------------------

class RentReportsWindow(Dialog):
    def __init__(self, app, store):
        super().__init__(app, "Rent reports", resizable=True)
        self.app = app
        self.store = store
        S = app.S
        self.geometry(f"{S(1220)}x{S(760)}")  # wide enough for the Payments columns, Status included
        self.minsize(S(900), S(600))
        self.heading("Rent reports", "Payments by the date they were taken; deposits by the date they were banked. "
                                     "Cancelled receipts are listed but not counted.")
        self.body.winfo_children()[-1].config(wraplength=S(900))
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
        for text, start, end in (("Today", today, today),
                                 ("This week", today - timedelta(days=today.weekday()), today),
                                 ("This month", month_start, today),
                                 ("Last month", last_month_end.replace(day=1), last_month_end),
                                 ("All time", None, None)):
            HoverButton(bar, text=text, font=(FONT, 9, "bold"), padx=10, pady=4,
                        command=lambda s=start, e=end: self.set_range(s, e)).pack(side="left", padx=2)
        for e in (self.from_entry, self.to_entry):
            e.bind("<Return>", lambda ev: self.run())

        cards = tk.Frame(self.body, bg=PANEL)
        cards.pack(fill="x", pady=(16, 0))
        self.card_values = {}
        for i, (key, title, accent) in enumerate([("taken", "Received", GREEN), ("cash", "Cash", GREEN),
                                                   ("cheque", "Cheques", GREEN), ("banked", "Banked", TEAL),
                                                   ("count", "Receipts", MUTED), ("cancelled", "Cancelled", RED)]):
            cards.columnconfigure(i, weight=1, uniform="card")
            import uikit
            holder = uikit.Card(cards, self.app, fill=PANEL_2, pad=0, radius=12, shadow=False)
            holder.grid(row=0, column=i, sticky="nsew", padx=(0 if i == 0 else 6, 0))
            card = holder.inner
            tk.Frame(card, bg=PANEL_2, height=3).pack(fill="x")
            tk.Label(card, text=title, font=(FONT, 9, "bold"), fg=MUTED, bg=PANEL_2,
                     anchor="w").pack(fill="x", padx=12, pady=(8, 0))
            val = tk.Label(card, text="0", font=(FONT, 16, "bold"), fg=TEXT, bg=PANEL_2, anchor="w")
            val.pack(fill="x", padx=12)
            val.sub = tk.Label(card, text="", font=(FONT, 8), fg=MUTED, bg=PANEL_2, anchor="w")
            val.sub.pack(fill="x", padx=12, pady=(0, 8))
            self.card_values[key] = val

        import insights
        nb = ttk.Notebook(self.body)
        self.charts = insights.RentCharts(nb, app, self)
        nb.pack(fill="both", expand=True, pady=(16, 0))
        self.pay_tree = self._tree(nb, [("receipt", "Receipt", 70, "w"), ("date", "Taken", 90, "w"),
                                        ("name", "Tenant", 170, "w"), ("ref", "Ref", 60, "w"),
                                        ("address", "Address", 190, "w"),
                                        ("kind", "For", 160, "w"), ("cash", "Cash", 80, "e"),
                                        ("cheque", "Cheque", 80, "e"), ("total", "Total", 90, "e"),
                                        ("status", "Status", 150, "w")])
        self.dep_tree = self._tree(nb, [("deposit", "Deposit", 80, "w"), ("date", "Bank date", 100, "w"),
                                        ("slip", "Paying-in ref", 140, "w"), ("by", "Banked by", 120, "w"),
                                        ("count", "Receipts", 80, "e"), ("cash", "Cash", 90, "e"),
                                        ("cheque", "Cheques", 90, "e"), ("total", "Total", 100, "e")])
        self.kind_tree = self._tree(nb, [("kind", "For", 200, "w"), ("count", "Receipts", 100, "e"),
                                         ("total", "Total", 120, "e")])
        nb.add(self.charts, text="Charts")
        nb.add(self.pay_tree.master, text="Payments")
        nb.add(self.dep_tree.master, text="Deposits")
        nb.add(self.kind_tree.master, text="By type")
        self.pay_tree.bind("<Double-1>", self.open_payment)
        bar = tk.Frame(self.pay_tree.master, bg=PANEL)
        bar.pack(side="bottom", fill="x", pady=(8, 0), before=self.pay_tree)
        HoverButton(bar, text="Details for the selected payment", font=(FONT, 10, "bold"),
                    command=self.open_payment).pack(side="left")
        tk.Label(bar, text="or double-click a row", font=(FONT, 9), fg=DIM, bg=PANEL).pack(side="left", padx=8)
        bar = tk.Frame(self.dep_tree.master, bg=PANEL)
        bar.pack(side="bottom", fill="x", pady=(8, 0), before=self.dep_tree)
        tk.Label(bar, text="Select a deposit, then use the buttons below to export it or print its banking sheet.",
                 font=(FONT, 9), fg=DIM, bg=PANEL).pack(side="left")

        foot = tk.Frame(self.body, bg=PANEL)
        foot.pack(side="bottom", fill="x", pady=(14, 0), before=nb)
        HoverButton(foot, text="Close", command=self.cancel).pack(side="right")
        HoverButton(foot, text="Export payments…", font=(FONT, 10, "bold"),
                    command=self.export_payments).pack(side="left")
        HoverButton(foot, text="Export deposits…", font=(FONT, 10, "bold"),
                    command=self.export_deposits).pack(side="left", padx=6)
        HoverButton(foot, text="Export selected deposit for accounts…", font=(FONT, 10, "bold"), bg=TEAL,
                    hover=TEAL_HOVER, command=self.export_one_deposit).pack(side="left")
        HoverButton(foot, text="Banking sheet…", font=(FONT, 10, "bold"),
                    command=self.banking_sheet).pack(side="left", padx=6)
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
        tree.tag_configure("cancelled", foreground=DIM, font=(FONT, 10, "overstrike"))
        return tree

    def set_range(self, start, end):
        if start is None:
            pays = self.store.payments().values()
            start = min((p["dt"].date() for p in pays), default=date.today())
            end = date.today()
        for entry, d in ((self.from_entry, start), (self.to_entry, end)):
            entry.delete(0, "end")
            entry.insert(0, d.strftime(UI_DATE_FMT))
        self.run()

    def run(self):
        start, end = parse_ui_date(self.from_entry.get()), parse_ui_date(self.to_entry.get())
        if start is None or end is None:
            messagebox.showwarning("Reports", "Please enter dates as DD/MM/YYYY.", parent=self)
            return
        if start > end:
            start, end = end, start
        self.range = (start, end)
        self.pays = [p for p in sorted(self.store.payments().values(), key=lambda p: p["receipt"])
                     if start <= p["dt"].date() <= end]
        live = [p for p in self.pays if not p["cancelled_at"]]
        self.deps = [d for d in self.store.deposits().values() if d["bank_date"] and start <= d["bank_date"] <= end]
        self.card_values["taken"].config(text=fmt_money(sum(p["total"] for p in live)))
        self.card_values["cash"].config(text=fmt_money(sum(p["cash"] for p in live)))
        self.card_values["cheque"].config(text=fmt_money(sum(p["cheque"] for p in live)))
        self.card_values["banked"].config(text=fmt_money(sum(d["total"] for d in self.deps)))
        self.card_values["count"].config(text=str(len(live)))
        self.card_values["cancelled"].config(text=str(len(self.pays) - len(live)))
        # compared with the same number of days just before
        import insights
        days = (end - start).days + 1
        p_start, p_end = start - timedelta(days=days), start - timedelta(days=1)
        before = [p for p in self.store.payments().values()
                  if p_start <= p["dt"].date() <= p_end and not p["cancelled_at"]]
        prev = sum(p["total"] for p in before) if before else None
        for key, label in self.card_values.items():
            label.sub.config(text="")
        if prev:
            self.card_values["taken"].sub.config(text=insights.pct_change(sum(p["total"] for p in live), prev)
                                                 .replace("on the period before", "vs before"))
        self.charts.update_data(pays=self.pays, range=self.range, previous=prev)

        self.pay_tree.delete(*self.pay_tree.get_children())
        for i, p in enumerate(reversed(self.pays)):
            status = RentStore.status(p)
            self.pay_tree.insert("", "end", iid=str(p["receipt"]), values=(
                p["receipt"], p["dt"].strftime("%d/%m/%Y"), p["name"], p["ref"] or "new", p["address"],
                p["kind"] + (f" – {p['details']}" if p["details"] else ""), fmt_money(p["cash"]),
                fmt_money(p["cheque"]), fmt_money(p["total"]),
                STATUS_TEXT[status] + (f" {p['deposit']}" if status == S_BANKED else "")),
                tags=("odd" if i % 2 else "even",) + (("cancelled",) if status == S_CANCELLED else ()))

        self.dep_tree.delete(*self.dep_tree.get_children())
        for i, d in enumerate(self.deps):
            self.dep_tree.insert("", "end", iid=d["deposit"], values=(
                d["deposit"], d["bank_date"].strftime("%d/%m/%Y"), d["slip"], d["banked_by"], len(d["receipts"]),
                fmt_money(d["cash"]), fmt_money(d["cheque"]), fmt_money(d["total"])),
                tags=("odd" if i % 2 else "even",))

        kinds = {}
        for p in live:
            k = kinds.setdefault(p["kind"], [0, 0])
            k[0] += 1
            k[1] += p["total"]
        self.kind_tree.delete(*self.kind_tree.get_children())
        for i, (kind, (n, t)) in enumerate(sorted(kinds.items(), key=lambda kv: -kv[1][1])):
            self.kind_tree.insert("", "end", values=(kind, n, fmt_money(t)), tags=("odd" if i % 2 else "even",))
        self.pay_tree.resort()
        self.dep_tree.resort()
        self.kind_tree.resort()

    def open_payment(self, event=None):
        row = self.pay_tree.identify_row(event.y) if event is not None else (self.pay_tree.selection() or [""])[0]
        if not row:
            if event is None:
                messagebox.showinfo("Details", "Select a payment on the Payments tab first.", parent=self)
            return
        import insights
        insights.RentDetails(self, self.app, int(row)).show()

    def _save(self, name, headers, rows, money_cols=()):
        path = admin_save_path(self.app, self, title="Export to Excel", initialfile=name,
                               defaultextension=".xlsx", filetypes=[("Excel workbook", "*.xlsx")])
        if not path:
            return
        try:
            write_xlsx(path, headers, rows, money_cols)
        except Exception as e:
            messagebox.showerror("Export failed", f"Could not write the file (is it open in Excel?):\n\n{e}",
                                 parent=self)
            return
        messagebox.showinfo("Exported", f"Saved {len(rows)} rows to:\n{path}", parent=self)

    PAY_HEADERS = ["Receipt No", "Date Taken", "Tenant Name", "Tenant Ref", "Address", "For", "Details", "Cash (£)",
                   "Cheque (£)", "Total (£)", "Taken By", "Checked By", "Status", "Deposit No", "Bank Date",
                   "Paying-in Ref", "Banked By", "Cancel Reason"]
    PAY_MONEY = ("Cash (£)", "Cheque (£)", "Total (£)")

    @staticmethod
    def pay_row(p):
        return [p["receipt"], p["dt"].date(), p["name"], p["ref"], p["address"], p["kind"], p["details"],
                p["cash"] / 100, p["cheque"] / 100, p["total"] / 100, p["taken_by"], p["checked_by"],
                STATUS_TEXT[RentStore.status(p)], p["deposit"], p["bank_date"], p["slip"], p["banked_by"],
                p["cancel_reason"]]

    def export_payments(self):
        start, end = self.range
        self._save(f"rent_payments_{start:%Y-%m-%d}_to_{end:%Y-%m-%d}.xlsx", self.PAY_HEADERS,
                   [self.pay_row(p) for p in self.pays], self.PAY_MONEY)

    def export_deposits(self):
        start, end = self.range
        self._save(f"rent_deposits_{start:%Y-%m-%d}_to_{end:%Y-%m-%d}.xlsx",
                   ["Deposit No", "Bank Date", "Paying-in Ref", "Banked By", "Receipts", "Cash (£)", "Cheques (£)",
                    "Total (£)"],
                   [[d["deposit"], d["bank_date"], d["slip"], d["banked_by"], " ".join(map(str, d["receipts"])),
                     d["cash"] / 100, d["cheque"] / 100, d["total"] / 100] for d in self.deps],
                   ("Cash (£)", "Cheques (£)", "Total (£)"))

    def banking_sheet(self):
        sel = self.dep_tree.selection()
        if not sel:
            messagebox.showinfo("Banking sheet", "Select a deposit on the Deposits tab first.", parent=self)
            return
        print_banking_sheet(self.store, sel[0], self, keep=False)

    def export_one_deposit(self):
        sel = self.dep_tree.selection()
        if not sel:
            messagebox.showinfo("Export deposit", "Select a deposit on the Deposits tab first.", parent=self)
            return
        d = self.store.deposits()[sel[0]]
        pays = self.store.payments()
        rows = [self.pay_row(pays[n]) for n in sorted(d["receipts"])]
        rows.append(["TOTAL", None, "", "", "", "", "", d["cash"] / 100, d["cheque"] / 100, d["total"] / 100,
                     "", "", "", d["deposit"], d["bank_date"], d["slip"], d["banked_by"], ""])
        self._save(f"deposit_{d['deposit']}_{d['bank_date']:%Y-%m-%d}.xlsx", self.PAY_HEADERS, rows, self.PAY_MONEY)


# --------------------------------------------------------------------------
# Settings tabs (added to the shared Settings window)
# --------------------------------------------------------------------------

def tenant_form(parent, app, heading, t=None, name=""):
    """Add or edit a tenant: name, ref and their property (searched; empty ones first).
    Returns {"name", "ref", "address", "prop"} or None."""
    store, props = app.rent, app.keys.properties

    def property_picker(dlg, body, vars):
        """The property is picked from the list (never typed), so every address is spelt as in Omni.
        Only with no property list at all can an address be typed."""
        current = property_for(t, props) if t else None
        vars["address"] = tk.StringVar(value=property_address(current) if current else (t["address"] if t else ""))
        vars["prop"] = tk.StringVar(value=current["key"] if current else "")
        if not props:
            dlg.label("Address (no property list yet: import Omni's DataGrid in Settings → Rent tenants)")
            tk.Entry(body, textvariable=vars["address"], width=36, **entry_opts()).pack(fill="x", ipady=5)
            return
        occ = occupancy([x for x in store.tenants if x is not t], props)
        lettable = sorted((q for q in props if not is_common_parts(q)),
                          key=lambda q: (bool(occ[id(q)]), natural_key(q["name"])))
        dlg.label("Property: pick from the list (empty ones first; type to narrow it down)")
        search = PlaceholderEntry(body, "Room, building, postcode or prop key")
        search.pack(fill="x", ipady=5)
        box = MatchList(body, app, 7)
        box.pack(fill="x", pady=(2, 0))
        listed = []
        chosen = tk.Label(body, text="", font=(FONT, 11, "bold"), anchor="w", justify="left", bg=PANEL,
                          wraplength=400)
        chosen.pack(fill="x", pady=(8, 0))
        note = tk.Label(body, text="", font=(FONT, 9), fg=AMBER, bg=PANEL, anchor="w", justify="left",
                        wraplength=400)
        note.pack(fill="x")

        def show_choice():
            key = vars["prop"].get()
            x = next((q for q in props if q["key"] == key), None) if key else None
            if x is not None:
                chosen.config(text="✓  " + property_address(x), fg=TEAL)
                who = ", ".join(o["name"] for o in occ.get(id(x), []))
                note.config(text=f"{who} is still down as living here. Move them out first, unless they share it."
                            if who else "")
            elif vars["address"].get():
                chosen.config(text=vars["address"].get(), fg=MUTED)
                note.config(text="This address isn't on the property list. Pick their property above to fix it.")
            else:
                chosen.config(text="No property picked yet", fg=MUTED)
                note.config(text="")

        def refresh(_e=None):
            q = search.value()
            listed[:] = [x for x in lettable if search_matches(
                _addr_words(f"{x['name']} {x['key']} {x['postcode']} {x['postcode'].replace(' ', '')}"), q)]
            box.delete(0, "end")
            for x in listed:
                who = ", ".join(o["name"] for o in occ[id(x)])
                box.insert("end", "  ·  ".join(v for v in (x["name"], x["postcode"],
                                                          f"lived in by {who}" if who else "empty") if v))
            if not listed:
                box.insert("end", "No property matches. Try the room number or the street.", note=True)
            key = vars["prop"].get()
            hit = next((i for i, x in enumerate(listed) if x["key"] == key), None)
            if hit is not None:
                box.selection_set(hit)

        def pick(_e=None):
            sel = box.curselection()
            if not sel or sel[0] >= len(listed):
                return
            x = listed[sel[0]]
            vars["address"].set(property_address(x))
            vars["prop"].set(x["key"])
            show_choice()

        def into_list(_e=None):
            if listed:
                box.focus_set()
                box.selection_set(0)
                box.activate(0)

        search.bind("<KeyRelease>", lambda e: refresh() if e.keysym not in ("Down", "Up", "Return", "Tab") else None)
        search.bind("<Down>", into_list)
        box.bind("<<ListboxSelect>>", pick)
        box.bind("<Return>", pick)
        refresh()
        show_choice()

    def check(v):
        if not v["name"]:
            return "Please enter the tenant's name."
        if not v["address"]:
            return "Pick their property from the list."
        return None

    return FieldsDialog(parent, "Tenant", heading, [
        {"key": "name", "label": "Tenant name", "value": t["name"] if t else name},
        {"key": "ref", "label": "Tenant ref (Ten Key in Omni; blank if not set up yet)", "value": t["ref"] if t else ""},
    ], validate=check, build_extra=property_picker).show()


def build_tenants_tab(win, p, admin=True):
    """Settings → Rent tenants, and the staff Tenants window (admin=False: no Remove or Import). A tenant who leaves is marked as moved out rather than removed,
    so their history and any arrears payments still work, and their property shows as empty
    for the next tenant."""
    store = win.app.rent
    find = PlaceholderEntry(p, "Search: name, room, building, postcode or ref")
    find.pack(fill="x", ipady=5, pady=(0, 10))
    find.bind("<KeyRelease>", lambda e: fill())
    tree = win._tree(p, [("name", "Tenant name", 240), ("address", "Address", 340), ("ref", "Tenant ref", 100),
                         ("status", "Status", 100)])
    make_sortable(tree)
    show_former = tk.BooleanVar(value=False)
    shown = []

    def properties():
        return win.app.keys.properties

    def fill(select=None):
        tree.delete(*tree.get_children())
        q = find.value()
        hay = tenant_haystacks(store.tenants, properties()) if q.strip() else {}
        shown[:] = [t for t in store.tenants if (show_former.get() or not t.get("moved_out"))
                    and (not hay or search_matches(hay[id(t)], q))]
        for i, t in enumerate(shown):
            iid = tree.insert("", "end", iid=str(i), values=(t["name"], t["address"] or "—", t["ref"] or "—",
                                                             MOVED_OUT if t.get("moved_out") else "Current"),
                              tags=("odd" if i % 2 else "even",))
            if t is select:
                tree.selection_set(iid)
                tree.see(iid)
        tree.resort()
        former = sum(1 for t in store.tenants if t.get("moved_out"))
        count.config(text=f"{len(store.tenants) - former} current" + (f"  ·  {former} moved out" if former else ""))
        update_move_button()

    def selected(quiet=False):
        sel = tree.selection()
        if not sel:
            if not quiet:
                messagebox.showinfo("Tenants", "Select a tenant first.", parent=win)
            return None
        return shown[int(sel[0])]

    def save(select=None):
        store.tenants.sort(key=lambda t: natural_key(t["name"]))
        try:
            save_rent_tenants(store.tenants)
        except OSError as e:
            messagebox.showerror("Tenants", f"Could not save rent_tenants.csv:\n\n{e}", parent=win)
        fill(select)
        win.app.rent_view._update_matches()

    def dialog(heading, t=None):
        return tenant_form(win, win.app, heading, t)

    def edit():
        t = selected()
        if t:
            res = dialog("Edit tenant", t)
            if res:
                t.update(res)
                save(t)

    def add():
        res = dialog("Add tenant")
        if res:
            t = dict(res, moved_out=False)
            store.tenants.append(t)
            save(t)

    def move():
        t = selected()
        if not t:
            return
        where = t["address"] or "their property"
        if t.get("moved_out"):
            if messagebox.askyesno("Move back in", f"Put {t['name']} back on the list as a current tenant of "
                                   f"{where}?", parent=win):
                t["moved_out"] = False
                save(t)
            return
        if messagebox.askyesno("Move out", f"Mark {t['name']} as moved out of {where}?\n\n"
                               "They come off the tenant list, but can still be found by searching to take "
                               "arrears, and their payment history stays. The property shows as empty when you "
                               "add the next tenant.", parent=win):
            t["moved_out"] = True
            save(t if show_former.get() else None)

    def update_move_button(_e=None):
        t = selected(quiet=True)
        move_btn.config(text="Move back in" if t and t.get("moved_out") else "Move out")

    def remove():
        t = selected()
        if t and messagebox.askyesno("Remove tenant", f"Remove {t['name']} from the list completely?\n"
                                     "Their past payments stay in the log. To keep them findable for arrears, "
                                     "use Move out instead.", parent=win):
            store.tenants.remove(t)
            save()

    def import_file():
        path = filedialog.askopenfilename(parent=win, title="Import tenants",
                                          filetypes=[("Excel or CSV", "*.xlsx *.xlsm *.csv"), ("All files", "*.*")])
        if not path:
            return
        try:
            found = read_tenant_file(path)
        except Exception as e:
            messagebox.showerror("Import", f"Could not read the file:\n\n{e}", parent=win)
            return
        found = list({tenant_key(t): t for t in found}.values())
        # Omni's DataGrid has the properties too: update the property list from the same file
        file_props = new_props = gone_props = None
        if any(t["prop"] for t in found):
            try:
                file_props = win.app.keys_module.read_property_file(path)
            except Exception:
                file_props = None
            if file_props:
                key_of = lambda q: (q["key"] or q["name"]).lower()
                have = {key_of(q) for q in properties()}
                in_file = {key_of(q) for q in file_props}
                new_props = [q for q in file_props if key_of(q) not in have]
                gone_props = [q for q in properties() if key_of(q) not in in_file]
        with_props = new_props is not None
        by_key = {tenant_key(t): t for t in store.tenants}
        by_ref = {}
        for t in store.tenants:
            if t["ref"]:
                by_ref.setdefault(t["ref"].lstrip("0").upper(), []).append(t)
        props = file_props if with_props else properties()
        prop_keys = {id(t): (property_for(t, props) or {}).get("key", "").lower() for t in store.tenants}
        new, matches, seen = [], [], set()
        for f in found:  # by ref first, then name and address, then name and property (address written differently)
            olds = by_ref.get(f["ref"].lstrip("0").upper(), []) if f["ref"] else []
            olds = olds or ([by_key[tenant_key(f)]] if tenant_key(f) in by_key else [])
            if not olds and f["prop"]:
                olds = [t for t in store.tenants if t["name"].lower() == f["name"].lower()
                        and prop_keys[id(t)] == f["prop"].lower()]
            if olds:
                matches += [(o, f) for o in olds]
                seen.update(id(o) for o in olds)
            else:
                new.append(f)
        updates = sum(1 for o, f in matches
                      if (f["ref"] and o["ref"] != f["ref"]) or (f["prop"] and o.get("prop") != f["prop"]))
        # only tenants with a ref can be known to have left; ones typed in without a ref are left alone
        gone = [t for t in store.tenants if id(t) not in seen and t["ref"] and not t.get("moved_out")]
        back = sum(1 for o, _ in matches if o.get("moved_out"))
        sample = "\n".join("  " + "  ·  ".join(x for x in (t["name"], t["address"] or "(no address)", t["ref"]) if x)
                           for t in found[:4])
        choice = messagebox.askyesnocancel(
            "Import tenants" + (" and properties" if with_props else ""),
            f"The file has {len(found)} tenants ({sum(1 for t in found if t['ref'])} with a tenant ref)"
            + (f" and {len(file_props)} properties" if with_props else "") + f". For example:\n\n{sample}\n\n"
            f"YES: this is the full list from the housing system (e.g. Omni's DataGrid). Add the {len(new)} new "
            f"tenant(s), update {updates} ref(s) or properties, and mark the {len(gone)} tenant(s) not in the "
            f"file as moved out"
            + (f"; {back} moved-out tenant(s) in the file go back on the list" if back else "")
            + (f". The property list becomes the file's: {len(new_props)} new, {len(gone_props)} no longer "
               f"in Omni removed" if with_props else "") + ".\n\n"
            f"NO: only add the {len(new)} new tenant(s)"
            + (f" and {len(new_props)} new properties" if with_props else "")
            + f", and update {updates} ref(s) or properties.\n\n"
            "CANCEL: change nothing.", parent=win)
        if choice is None:
            return
        if with_props:
            if choice:
                win.app.keys.properties[:] = file_props
            else:
                win.app.keys.properties.extend(new_props)
            try:
                win.app.keys.save_properties()
            except OSError as e:
                messagebox.showerror("Properties", f"Could not save properties.csv:\n\n{e}", parent=win)
            win.app.key_view._update_props()
        for o, f in matches:
            if f["ref"]:
                o["ref"] = f["ref"]
            if f["prop"]:
                o["prop"] = f["prop"]
            if choice:
                o["moved_out"] = False
        store.tenants.extend(new)
        if choice:
            for t in gone:
                t["moved_out"] = True
        save()

    btns = tk.Frame(p, bg=PANEL)
    btns.pack(fill="x", pady=(12, 0))
    HoverButton(btns, text="Edit", bg=TEAL, hover=TEAL_HOVER, font=(FONT, 10, "bold"), command=edit).pack(side="left")
    HoverButton(btns, text="Add", font=(FONT, 10, "bold"), command=add).pack(side="left", padx=(8, 0))
    move_btn = HoverButton(btns, text="Move out", font=(FONT, 10, "bold"), command=move)
    move_btn.pack(side="left", padx=(8, 0))
    for text, cmd in (("Remove", remove), ("Import from Excel…", import_file)) if admin else ():
        HoverButton(btns, text=text, font=(FONT, 10, "bold"), command=cmd).pack(side="left", padx=(8, 0))
    count = tk.Label(btns, text="", font=(FONT, 10), fg=MUTED, bg=PANEL)
    count.pack(side="right")
    CheckBox(btns, text="Show moved out", variable=show_former, command=lambda: fill(selected(quiet=True)),
             font=(FONT, 10), fg=TEXT, bg=PANEL, selectcolor=PANEL_2, activebackground=PANEL,
             activeforeground=TEXT, bd=0, highlightthickness=0).pack(side="right", padx=(0, 14))
    tree.bind("<Double-1>", lambda e: edit())
    tree.bind("<<TreeviewSelect>>", update_move_button)
    win._note(p, "Used to fill in the name, address and tenant ref when taking a payment. When a tenant leaves, "
                 "press Move out: they come off the list but can still be found to take arrears. Then Add the new "
                 "tenant and pick the property; empty properties are listed first."
                 + (" Staff can also do this from Rent → More → Tenants. Import Omni's DataGrid export to update the "
                    "tenants and Settings → Properties together; a tenant export or any sheet with a 'name' column "
                    "also works." if admin else ""))
    fill()


def build_receipts_tab(win, p):
    """Settings → Receipts: what is printed on the receipt, and numbering."""
    store = win.app.rent
    org = store.org()
    entries = {}
    for key, label in (("name1", "Organisation name (large)"), ("name2", "Second line"), ("address", "Address"),
                       ("contact", "Phone / email line")):
        win._label(p, label, top=0 if key == "name1" else 10)
        e = tk.Entry(p, width=70, **entry_opts())
        e.insert(0, org[key])
        e.pack(fill="x", ipady=4)
        entries[key] = e
    row = tk.Frame(p, bg=PANEL)
    row.pack(fill="x", pady=(10, 0))
    tk.Label(row, text="Warn when cash has been in the safe unbanked for more than", font=(FONT, 10), fg=MUTED,
             bg=PANEL).pack(side="left")
    days = tk.Entry(row, width=4, justify="center", **entry_opts())
    days.insert(0, str(store.unbanked_days()))
    days.pack(side="left", padx=6, ipady=3)
    tk.Label(row, text="days", font=(FONT, 10), fg=MUTED, bg=PANEL).pack(side="left")
    row = tk.Frame(p, bg=PANEL)
    row.pack(fill="x", pady=(10, 0))
    tk.Label(row, text="Print new receipts:", font=(FONT, 10), fg=MUTED, bg=PANEL).pack(side="left", padx=(0, 10))
    print_var = tk.StringVar(value=store.print_mode())
    for value, text in PRINT_MODES:
        RadioBox(row, text=text, value=value, variable=print_var, font=(FONT, 10), fg=TEXT, bg=PANEL,
                       selectcolor=PANEL_2, activebackground=PANEL, activeforeground=TEXT, bd=0,
                       highlightthickness=0).pack(side="left", padx=(0, 14))

    def save():
        new_org = {k: e.get().strip() for k, e in entries.items()}
        if not new_org["name1"]:
            messagebox.showwarning("Receipts", "The organisation name can't be empty.", parent=win)
            return
        n = parse_int(days.get(), 0)
        if n < 1:
            messagebox.showwarning("Receipts", "Enter a number of days, e.g. 7.", parent=win)
            return
        win.app.cfg["receipt_org"] = new_org
        win.app.cfg["rent_unbanked_days"] = n
        win.app.cfg["receipt_print"] = print_var.get()
        win.app.save_cfg()
        win.app.rent_view.refresh()
        messagebox.showinfo("Receipts", "Saved. New receipts will use these details.", parent=win)

    def preview():
        sample = {"receipt": store.next_receipt(), "dt": datetime.now(), "name": "Sample Tenant", "ref": "00000",
                  "address": "Rm 1, 12 High Street", "kind": "Rent", "details": "October", "cash": 30000,
                  "cheque": 0, "total": 30000, "taken_by": win.admin["name"]}
        path = os.path.join(tempfile.gettempdir(), "Receipt_preview.pdf")
        try:
            make_receipt_pdf(path, sample, {k: e.get().strip() for k, e in entries.items()}, stamp="SAMPLE")
            open_file(path)
        except Exception as e:
            messagebox.showerror("Preview", f"Could not create the preview:\n\n{e}", parent=win)

    btns = tk.Frame(p, bg=PANEL)
    btns.pack(fill="x", pady=(16, 0))
    HoverButton(btns, text="Save", bg=TEAL, hover=TEAL_HOVER, command=save).pack(side="left")
    HoverButton(btns, text="Preview receipt", command=preview).pack(side="left", padx=8)
    win._note(p, f"Receipts are numbered automatically. The next one is {store.next_receipt()}. Numbers are never "
                 "reused, even when a receipt is cancelled. Every receipt is saved as a PDF in the 'receipts' folder, "
                 "exactly as issued; reprints are marked COPY.")
