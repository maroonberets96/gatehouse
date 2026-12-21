"""
Gatehouse
=================

The office's app, in tabs that share staff, PINs, settings and backups but keep their
money and logs completely separate:

  Laundry tokens   point of sale for Maple Court's laundry tokens (this file)
  Drawer           the token cash drawer: cash in it now, no sale / change, count, petty cash,
                   banking (DrawerView, this file)
  Rent & deposits  rent, arrears and deposits from receipt to bank (rent.py)
  Keys             keys lent to contractors, from issue to return (keys.py, on logbook.py)
  Post             special post in (CEO/DCEO letters, handed over) and out (post.py, on logbook.py)
  Visitors         the visitor book: signed in and out by staff (visitors.py, on logbook.py)
  Cleaner          cleaner check-in/out, cleaning checklists and supply requests (cleaner.py)

Laundry tokens:
  * Washing tokens (default £1.00) and dryer tokens (default £0.50)
  * Tenants are picked from tenants.csv (flat number + name)
  * Every transaction needs a staff PIN; the staff member is recorded
  * Opens a cash drawer through a USB trigger box (virtual COM port)
  * Petty cash: an advance taken out of the drawer (amount and reason), open until it's settled
    with the receipt total; the change goes back in the drawer (or an overspend is paid out)
  * Append-only audit log in sales_log.csv (voids are new rows, never edits)
  * Daily totals, reports by day / by flat / petty cash, CSV export
  * Daily backups of the sales log in the backups folder

Folder layout (the folder holding the .exe; when run from source, the folder above source/):
  Gatehouse.exe
  data/
    config.json      settings, prices, staff (PINs are stored hashed)
    tenants.csv      Maple Court flats: Flat, Tenant Name
    sales_log.csv    every sale, void, petty cash payment and no-sale drawer opening
                     (petty cash rows have a negative total: cash leaving the drawer;
                     PETTY SETTLED rows, Ref = the advance, have the change returned as the total),
                     cash taken out for banking (BANKED, negative total; the drawer figure restarts),
                     then any cash left in the drawer as a float (KEPT IN DRAWER, positive total),
                     plus token stock received and counted (no money: total 0)
    (rent files: see rent.py; key files: keys.py; post_log.csv: post.py; visitor_log.csv: visitors.py)
  receipts/          rent receipts as issued (PDF); "petty cash" holds receipt photos from the camera
  banking/           banking sheet for each rent deposit (PDF)
  reports/           monthly summary for each month (PDF, monthly.py)
  keys/              key slips printed for contractors to sign (PDF)
  backups/           one copy of each log per day, last 60 kept
  source/            this file, rent.py, keys.py, post.py, visitors.py, logbook.py, logo, icon and build_exe.bat
"""

import csv
import ctypes
import glob
import hashlib
import hmac
import json
import os
import re
import secrets
import shutil
import subprocess
import sys
import tempfile
import time
import traceback
import tkinter as tk
import tkinter.font as tkfont
from datetime import date, datetime, timedelta
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from tkinter import filedialog, messagebox, ttk

try:
    import serial
    from serial.tools import list_ports
except ImportError:  # the app still runs (and logs sales) without pyserial
    serial = None
    list_ports = None

try:
    from PIL import Image, ImageTk
except ImportError:  # the logo is then scaled with Tk's own (coarser) PNG support
    Image = ImageTk = None


# --------------------------------------------------------------------------
# Constants
# --------------------------------------------------------------------------

APP_TITLE = "Gatehouse"
# Shown on the lock screen and the status bar. The last number goes up with each release; the first only for
# a big change staff would notice (2.0 was the Cleaner tab, reports and the end-of-day check).
APP_VERSION = "2.17"
DEFAULT_FLAT_COUNT = 29
DEFAULT_PIN = "1234"


def app_dir():
    """The folder staff open: the .exe, or the folder above source/ when run as a script."""
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(SOURCE_DIR)


SOURCE_DIR = os.path.dirname(os.path.abspath(__file__))
BASE_DIR = app_dir()
DATA_DIR = os.path.join(BASE_DIR, "data")
CONFIG_PATH = os.path.join(DATA_DIR, "config.json")
TENANTS_PATH = os.path.join(DATA_DIR, "tenants.csv")
SALES_PATH = os.path.join(DATA_DIR, "sales_log.csv")
BACKUP_DIR = os.path.join(BASE_DIR, "backups")
# Photos of petty cash receipts taken with the PC's camera: <year>\PettyCash_<petty #>_<hand-in #>_<n>.jpg
PETTY_PHOTO_DIR = os.path.join(BASE_DIR, "receipts", "petty cash")
ERROR_LOG_PATH = os.path.join(DATA_DIR, "error.log")
# Files that older versions kept next to the .exe; moved into data/ on start-up.
DATA_FILES = ("config.json", "tenants.csv", "sales_log.csv", "rent_log.csv", "rent_tenants.csv",
              "cleaner_log.csv", "error.log")
LOGO_FILE = "brand_logo_white.png"
LOGO_MARK_WIDTH = 134  # the house mark is the left 134 px of the logo; used as the window icon
BACKUPS_TO_KEEP = 60

SALES_HEADERS = [
    "Receipt No", "Date & Time", "Type", "Flat", "Tenant Name",
    "Washing Qty", "Dryer Qty", "Total (£)", "Staff", "Ref Receipt", "Notes", "Check",
]
# Each row's Check is a hash of the row plus the previous row's Check, so a row changed,
# added or removed outside the app (e.g. in Excel) no longer matches. This catches edits
# by hand; it can't stop someone who reads this source code and recomputes the hashes.
CHAIN_SALT = b"maple-token-shop/log-chain/v1"
TENANT_HEADERS = ["Flat", "Tenant Name"]

TYPE_SALE = "SALE"
TYPE_VOID = "VOID"
TYPE_FREE_TOKEN = "FREE TOKEN"    # a token given free to replace one stuck in a machine: Total = 0, stock goes down
TYPE_NOSALE = "NO SALE"
TYPE_COUNT = "DRAWER COUNT"       # cash counted: Total = counted minus expected, so the drawer figure matches
TYPE_PETTY = "PETTY CASH"         # a petty cash advance: Total = minus the cash taken out
# An advance settled with its receipt: Ref = the advance, Total = the change put back (minus an
# overspend paid out), so what was spent is the advance plus this.
TYPE_PETTY_SETTLE = "PETTY SETTLED"
TYPE_ACCEPTED = "LOG ACCEPTED"  # an admin accepted a log that was changed outside the app
TYPE_STOCK_IN = "STOCK IN"        # tokens received into the office (Washing/Dryer Qty = tokens added)
TYPE_STOCK_COUNT = "STOCK COUNT"  # tokens counted by hand (Qty = counted minus expected)
STOCK_TYPES = (TYPE_STOCK_IN, TYPE_STOCK_COUNT)
# Cash taken out of the drawer and paid into the bank (token takings account). Total = minus the
# cash taken out. The drawer figure restarts from 0 here, so what should be in it is everything since.
TYPE_BANKED = "BANKED"
# Cash counted at banking but left in the drawer (e.g. £50 kept as a float). Written straight
# after its BANKED row; Total = the cash left, so it opens the next banking period.
TYPE_KEPT = "KEPT IN DRAWER"
DEFAULT_LOW_STOCK = 50
DEFAULT_BANK_LIMITS = {"drawer": 200, "rent": 1500}  # £; Home highlights money waiting to be banked above this
DEFAULT_IDLE_MINUTES = 3
NOTICE_PART_SECONDS = 10  # a notice board too long for the idle screen shows each part this long
MAX_DRAWER_PENCE = 1_000_000  # £10,000: more than the drawer could ever hold, so a typing slip
CHECK_DRAWER_PENCE = 200_000  # £2,000: a count above this (or this far out) is asked about first
DEFAULT_MAX_FLOAT = 50  # £ staff may leave in the drawer when banking (0 = must bank it all)

# ESC/POS "kick drawer" command. The trigger box fires on any byte, and this
# also works if a receipt printer is ever put in between.
DRAWER_KICK = b"\x1b\x70\x00\x19\xfa"
BAUD_RATES = ["9600", "19200", "38400", "57600", "115200"]

CSV_DATE_FMT = "%Y-%m-%d %H:%M:%S"
CSV_DATE_FALLBACKS = ["%Y-%m-%d %H:%M", "%d/%m/%Y %H:%M:%S", "%d/%m/%Y %H:%M"]
UI_DATE_FMT = "%d/%m/%Y"

PIN_ITERATIONS = 120_000
MAX_PIN_ATTEMPTS = 3

# Themes. The names below are the dark theme; apply_theme() swaps them all before any window is
# built (and before rent.py, keys.py and post.py import them), so a theme change needs a restart.
THEMES = {
    "dark": dict(
        BG="#121214", PANEL="#1e1e24", PANEL_2="#26262e", BORDER="#34343f", STATUS_BG="#18181c",
        TEXT="#f5f5f7", MUTED="#9a9aa5", DIM="#8d8d98", TEAL="#00adb5", TEAL_HOVER="#14c6cf",
        ORANGE="#ff5722", ORANGE_HOVER="#ff7449", GREEN="#22a45d", GREEN_HOVER="#2bbd6d", RED="#e5484d",
        RED_HOVER="#ef6a6e", YELLOW="#f5c451", AMBER="#f0a13c", AMBER_HOVER="#f5b35c", PURPLE="#8b6cf0",
        PURPLE_HOVER="#a18af5", BLUE="#4f7cf3", BLUE_HOVER="#6c93f6", PINK="#e0529c", PINK_HOVER="#e873b0",
        LIME="#8cc63f", LIME_HOVER="#a2d65c", INPUT_BORDER="#45454f", PLACEHOLDER="#7d7d88",
        TAMPERED_BG="#4a1f24",
        TAMPERED_FG="#ffc9cb", GREY_BTN="#34343e", GREY_HOVER="#44444f", DISABLED_BG="#2a2a31",
        ROW_A="#1e1e24", ROW_B="#23232a"),
    "light": dict(
        BG="#eef0f4", PANEL="#ffffff", PANEL_2="#f1f3f7", BORDER="#d3d7e0", STATUS_BG="#e2e5ec",
        TEXT="#1b1c21", MUTED="#5d6070", DIM="#696c77", TEAL="#00949b", TEAL_HOVER="#00aab2",
        ORANGE="#e8491a", ORANGE_HOVER="#f25f33", GREEN="#1b8f4f", GREEN_HOVER="#22a45d", RED="#d33a40",
        RED_HOVER="#e0555a", YELLOW="#a86b00", AMBER="#c46a00", AMBER_HOVER="#d97c0f", PURPLE="#6e4fe0",
        PURPLE_HOVER="#8466ea", BLUE="#2f63e0", BLUE_HOVER="#4a78e8", PINK="#c2367f", PINK_HOVER="#d04e93",
        LIME="#5c8a14", LIME_HOVER="#6d9e1f", INPUT_BORDER="#bfc4cf", PLACEHOLDER="#7c8090",
        TAMPERED_BG="#fde1e2",
        TAMPERED_FG="#9b1c22", GREY_BTN="#e1e4ea", GREY_HOVER="#d2d6de", DISABLED_BG="#eceef2",
        ROW_A="#ffffff", ROW_B="#f6f7fa"),
}
globals().update(THEMES["dark"])


def apply_theme(name):
    globals().update(THEMES.get(name, THEMES["dark"]))
FONT = "Segoe UI"

# Settings → General → Touch screen. On: no hover effects, an on-screen keyboard when a box is
# tapped, a number pad for PINs, and taller buttons (those need a restart, like the colours).
TOUCH = False


def apply_touch(on):
    global TOUCH
    TOUCH = bool(on)


# --------------------------------------------------------------------------
# Helpers: money, text, PINs
# --------------------------------------------------------------------------

def mix(a, b, t):
    """The colour t of the way from hex colour a to hex colour b."""
    a, b = a.lstrip("#"), b.lstrip("#")
    return "#%02x%02x%02x" % tuple(round(int(a[i:i + 2], 16) + (int(b[i:i + 2], 16) - int(a[i:i + 2], 16)) * t)
                                   for i in (0, 2, 4))


def style_title_bar(win):
    """Colours a window's title bar to match the app (Windows 11; older Windows just keeps its own)."""
    try:
        win.update_idletasks()
        hwnd = ctypes.windll.user32.GetParent(win.winfo_id()) or win.winfo_id()
        dwm = ctypes.windll.dwmapi
        dark = ctypes.c_int(1 if int(PANEL[1:3], 16) < 0x80 else 0)
        dwm.DwmSetWindowAttribute(hwnd, 20, ctypes.byref(dark), ctypes.sizeof(dark))  # dark mode frame
        for attr, color in ((35, PANEL), (36, TEXT), (34, PANEL)):  # caption, caption text, border
            ref = ctypes.c_int(int(color[5:7] + color[3:5] + color[1:3], 16))  # COLORREF is 0x00BBGGRR
            dwm.DwmSetWindowAttribute(hwnd, attr, ctypes.byref(ref), ctypes.sizeof(ref))
    except Exception:
        pass  # cosmetic only


DEFAULT_OFFICE_HOURS = ((9, 0), (17, 0))


def parse_clock(text):
    """'09:00', '900', '0900' or '9.00' -> (9, 0), or None."""
    m = re.fullmatch(r"(\d{1,2})[:.]?(\d\d)", str(text or "").strip())
    if not m:
        return None
    h, mi = int(m.group(1)), int(m.group(2))
    return (h, mi) if h < 24 and mi < 60 else None


def fmt_money(pence):
    sign = "-" if pence < 0 else ""
    return f"{sign}£{abs(pence) / 100:,.2f}"


def csv_money(pence):
    return f"{pence / 100:.2f}"


def parse_pence(text):
    """'£1.50' / '1.5' / '-2' -> pence as int, or None if not a number."""
    s = str(text).replace("£", "").strip()
    if not s:
        return 0
    if "," in s:
        if not re.fullmatch(r"-?\d{1,3}(,\d{3})+(\.\d{1,2})?", s):
            return None
        s = s.replace(",", "")
    try:
        d = Decimal(s)
        if not d.is_finite():
            return None
        return int((d * 100).quantize(Decimal("1"), rounding=ROUND_HALF_UP))
    except (InvalidOperation, ValueError, OverflowError):
        return None


def parse_int(text, default=0):
    try:
        return int(Decimal(str(text).strip() or "0"))
    except (InvalidOperation, ValueError, OverflowError):
        return default


def natural_key(text):
    return [int(t) if t.isdigit() else t.lower() for t in re.split(r"(\d+)", str(text))]


def describe_items(wash, dry):
    parts = []
    if wash:
        parts.append(f"{abs(wash)} × washing")
    if dry:
        parts.append(f"{abs(dry)} × dryer")
    return ", ".join(parts) if parts else "no tokens"


def hash_pin(pin, salt=None):
    salt = salt or secrets.token_hex(16)
    digest = hashlib.pbkdf2_hmac("sha256", pin.encode(), bytes.fromhex(salt), PIN_ITERATIONS)
    return salt, digest.hex()


def pin_matches(pin, staff):
    _, digest = hash_pin(pin, staff["salt"])
    return hmac.compare_digest(digest, staff["pin_hash"])


def valid_pin_format(pin):
    return pin.isdigit() and 4 <= len(pin) <= 8


def parse_ui_date(text):
    text = text.strip()
    for fmt in (UI_DATE_FMT, "%Y-%m-%d", "%d-%m-%Y", "%d.%m.%Y"):
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            pass
    return None


# --------------------------------------------------------------------------
# Storage: config, tenants, sales log, backups
# --------------------------------------------------------------------------

def safe_replace(src, dst, retries=5, delay=0.05):
    """Replaces dst with src, retrying briefly if Windows or OneDrive has dst locked."""
    for attempt in range(retries):
        try:
            os.replace(src, dst)
            return
        except PermissionError:
            if attempt == retries - 1:
                raise
            time.sleep(delay)


def atomic_write_json(path, data):
    tmp = path + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(data, f, indent=2)
    safe_replace(tmp, path)


def make_staff(name, pin, admin, checker=False, cleaner=False):
    salt, digest = hash_pin(pin)
    return {"name": name, "salt": salt, "pin_hash": digest, "admin": bool(admin), "checker": bool(checker),
            "cleaner": bool(cleaner)}


def load_config():
    """Returns (config, warning_or_None)."""
    cfg = {
        "com_port": "COM3",
        "baud_rate": 9600,
        "drawer_enabled": True,
        "price_washing_pence": 100,
        "price_dryer_pence": 50,
        "staff": [],
    }
    warning = None
    if os.path.exists(CONFIG_PATH):
        try:
            with open(CONFIG_PATH, encoding="utf-8") as f:
                cfg.update(json.load(f))
        except (OSError, ValueError) as e:
            broken = f"{CONFIG_PATH}.broken-{datetime.now():%Y%m%d-%H%M%S}"
            try:
                shutil.move(CONFIG_PATH, broken)
            except OSError:
                pass
            warning = (f"config.json could not be read ({e}).\n\nIt has been moved to:\n{broken}\n\n"
                       f"Default settings are being used and the admin PIN is {DEFAULT_PIN}.")
    if not cfg["staff"]:
        cfg["staff"] = [make_staff("Admin", DEFAULT_PIN, True)]
    save_config(cfg)
    return cfg, warning


def save_config(cfg):
    atomic_write_json(CONFIG_PATH, cfg)


def load_tenants():
    if not os.path.exists(TENANTS_PATH):
        tenants = [{"flat": str(i), "name": ""} for i in range(1, DEFAULT_FLAT_COUNT + 1)]
        save_tenants(tenants)
        return tenants
    tenants, seen = [], set()
    with open(TENANTS_PATH, newline="", encoding="utf-8-sig") as f:
        for row in csv.DictReader(f):
            flat = (row.get("Flat") or "").strip()
            if flat and flat.lower() not in seen:
                seen.add(flat.lower())
                name = (row.get("Tenant Name") or row.get("Name") or "").strip()
                tenants.append({"flat": flat, "name": name})
    tenants.sort(key=lambda t: natural_key(t["flat"]))
    return tenants


def save_tenants(tenants):
    tmp = TENANTS_PATH + ".tmp"
    with open(tmp, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(TENANT_HEADERS)
        for t in sorted(tenants, key=lambda t: natural_key(t["flat"])):
            w.writerow([t["flat"], t["name"]])
    safe_replace(tmp, TENANTS_PATH)


def ensure_sales_log():
    if not os.path.exists(SALES_PATH) or os.path.getsize(SALES_PATH) == 0:
        with open(SALES_PATH, "w", newline="", encoding="utf-8-sig") as f:
            csv.writer(f).writerow(SALES_HEADERS)


def parse_csv_datetime(text):
    text = (text or "").strip()
    for fmt in [CSV_DATE_FMT] + CSV_DATE_FALLBACKS:
        try:
            return datetime.strptime(text, fmt)
        except ValueError:
            pass
    return None


def row_to_record(row):
    receipt = parse_int(row.get("Receipt No"), default=None)
    dt = parse_csv_datetime(row.get("Date & Time"))
    total = parse_pence(row.get("Total (£)", ""))
    if receipt is None or dt is None or total is None:
        return None
    rtype = (row.get("Type") or TYPE_SALE).strip().upper()
    if rtype not in (TYPE_SALE, TYPE_VOID, TYPE_FREE_TOKEN, TYPE_NOSALE, TYPE_COUNT, TYPE_PETTY, TYPE_PETTY_SETTLE,
                     TYPE_ACCEPTED, TYPE_BANKED, TYPE_KEPT) + STOCK_TYPES:
        return None
    return {
        "receipt": receipt,
        "dt": dt,
        "type": rtype,
        "flat": (row.get("Flat") or "").strip(),
        "name": (row.get("Tenant Name") or "").strip(),
        "wash": parse_int(row.get("Washing Qty")),
        "dry": parse_int(row.get("Dryer Qty")),
        "total": total,
        "staff": (row.get("Staff") or "").strip(),
        "ref": parse_int(row.get("Ref Receipt"), default=None) if (row.get("Ref Receipt") or "").strip() else None,
        "notes": (row.get("Notes") or "").strip(),
        "check": (row.get("Check") or "").strip(),
        "tampered": False,
    }


def record_to_row(rec):
    return [
        rec["receipt"], rec["dt"].strftime(CSV_DATE_FMT), rec["type"], rec["flat"], rec["name"],
        rec["wash"], rec["dry"], csv_money(rec["total"]), rec["staff"],
        rec["ref"] if rec["ref"] is not None else "", rec["notes"], rec.get("check", ""),
    ]


def row_check(prev_check, rec):
    """Hash of the row's values (not its text), so Excel re-formatting dates or dropping
    '.00' from amounts on save doesn't count as a change. Times are compared to the minute
    because Excel drops the seconds. The 'C' prefix stops Excel turning it into a number."""
    return chain_hash(CHAIN_SALT, prev_check, [
        rec["receipt"], rec["dt"].strftime("%Y-%m-%d %H:%M"), rec["type"], rec["flat"], rec["name"],
        rec["wash"], rec["dry"], rec["total"], rec["staff"], "" if rec["ref"] is None else rec["ref"], rec["notes"]])


def chain_hash(salt, prev_check, fields):
    data = salt + prev_check.encode() + b"\x1e" + "\x1f".join(map(str, fields)).encode("utf-8")
    return "C" + hashlib.sha256(data).hexdigest()[:16].upper()


def read_csv_rows(path):
    """Returns (headers, non-blank rows as dicts)."""
    with open(path, newline="", encoding="utf-8-sig") as f:
        reader = csv.DictReader(f)
        rows = [row for row in reader
                if any((v or "").strip() for v in row.values() if isinstance(v, str))]
        return reader.fieldnames or [], rows


def read_sales_rows():
    return read_csv_rows(SALES_PATH)


def upgrade_sales_log():
    """Adds the Check column to a log written by an older version, sealing the rows as they
    are now. A copy of the old file is kept in backups. Returns True if it upgraded."""
    if not os.path.exists(SALES_PATH):
        return False
    if "Check" in read_sales_rows()[0]:
        return False
    reseal_sales_log("before_check_column")
    return True


def reseal_sales_log(backup_label):
    """Recalculates every Check, accepting the log as it is now. The file as it was is copied
    to backups first. Returns the backup's path."""
    headers, rows = read_sales_rows()
    os.makedirs(BACKUP_DIR, exist_ok=True)
    backup = os.path.join(BACKUP_DIR, f"sales_log_{backup_label}_{datetime.now():%Y-%m-%d_%H%M%S}.csv")
    shutil.copy2(SALES_PATH, backup)
    prev, out = "", []
    for row in rows:
        rec = row_to_record(row)
        if rec is None:  # unreadable: keep it as it was, unsealed
            out.append([row.get(h) or "" for h in SALES_HEADERS])
            continue
        rec["check"] = prev = row_check(prev, rec)
        out.append(record_to_row(rec))
    tmp = SALES_PATH + ".tmp"
    write_csv_export(tmp, SALES_HEADERS, out)
    safe_replace(tmp, SALES_PATH)
    return backup


def load_records():
    """Returns (records sorted oldest first, number of unreadable rows, Check of the last row).
    Rows whose Check doesn't match are marked rec["tampered"] = True."""
    records, skipped, prev = [], 0, ""
    if not os.path.exists(SALES_PATH):
        return records, skipped, prev
    for row in read_sales_rows()[1]:
        stored = (row.get("Check") or "").strip()
        rec = row_to_record(row)
        if rec is None:
            skipped += 1
        else:
            rec["tampered"] = stored != row_check(prev, rec)
            records.append(rec)
        prev = stored or prev  # a row added by hand (no Check) flags only itself
    records.sort(key=lambda r: r["receipt"])
    return records, skipped, prev


def append_record(rec):
    """Raises OSError (e.g. PermissionError when Excel has the file open)."""
    append_csv_rows(SALES_PATH, SALES_HEADERS, [record_to_row(rec)])


def append_csv_rows(path, headers, rows):
    """Appends rows to a CSV log, creating it with headers if needed. Raises OSError."""
    if not os.path.exists(path) or os.path.getsize(path) == 0:
        write_csv_export(path, headers, [])
    try:
        with open(path, "rb") as f:
            f.seek(-1, os.SEEK_END)
            needs_newline = f.read(1) not in (b"\n", b"\r")
    except OSError:
        needs_newline = False
    with open(path, "a", newline="", encoding="utf-8") as f:
        if needs_newline:
            f.write("\r\n")
        csv.writer(f).writerows(rows)


def backup_log(path, prefix):
    """One dated copy per day in backups/, keeping the last BACKUPS_TO_KEEP."""
    if not os.path.exists(path):
        return
    try:
        os.makedirs(BACKUP_DIR, exist_ok=True)
        dst = os.path.join(BACKUP_DIR, f"{prefix}_{date.today():%Y-%m-%d}.csv")
        if not os.path.exists(dst):
            shutil.copy2(path, dst)
        old = sorted(glob.glob(os.path.join(BACKUP_DIR, f"{prefix}_????-??-??.csv")))
        for old_path in old[:-BACKUPS_TO_KEEP]:
            os.remove(old_path)
    except OSError:
        pass  # a failed backup must never stop the shop opening


def prepare_data_dir():
    """Creates data/ and moves in any data files an older version left next to the .exe."""
    os.makedirs(DATA_DIR, exist_ok=True)
    for name in DATA_FILES:
        old, new = os.path.join(BASE_DIR, name), os.path.join(DATA_DIR, name)
        if os.path.exists(old) and not os.path.exists(new):
            shutil.move(old, new)


def find_logo():
    """A logo next to the .exe wins (so it can be swapped); otherwise the one in source/ or
    the copy bundled into the .exe."""
    for folder in (BASE_DIR, SOURCE_DIR, getattr(sys, "_MEIPASS", None)):
        if folder and os.path.exists(os.path.join(folder, LOGO_FILE)):
            return os.path.join(folder, LOGO_FILE)
    return None


def write_csv_export(path, headers, rows):
    with open(path, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(headers)
        w.writerows(rows)


# --------------------------------------------------------------------------
# Cash drawer
# --------------------------------------------------------------------------

def available_ports():
    if list_ports is None:
        return []
    try:
        return sorted(list_ports.comports(), key=lambda p: natural_key(p.device))
    except Exception:
        return []


def fire_drawer(port, baud, enabled=True):
    """Returns (ok, message). Never raises."""
    if not enabled:
        return True, "Drawer is switched off in Settings"
    if serial is None:
        return False, "The serial library (pyserial) is not available."
    if not port:
        return False, "No COM port is set. Choose one in Settings."
    try:
        with serial.Serial(port=port, baudrate=int(baud), timeout=1, write_timeout=2) as conn:
            conn.write(DRAWER_KICK)
            conn.flush()
        return True, f"Drawer opened ({port})"
    except Exception as e:  # unplugged, wrong port, port busy, driver error...
        return False, f"{port}: {e}"


# --------------------------------------------------------------------------
# Widgets
# --------------------------------------------------------------------------

def entry_opts(**kw):
    # bd: a flat border is drawn in the box's own colour, so it works as padding round the text
    opts = dict(bg=PANEL_2, fg=TEXT, insertbackground=TEXT, relief="flat", bd=3, highlightthickness=1,
                highlightbackground=INPUT_BORDER, highlightcolor=TEAL, font=(FONT, 11),
                disabledbackground=PANEL, disabledforeground=MUTED, readonlybackground=PANEL)
    opts.update(kw)
    return opts


def center_window(win, parent):
    win.update_idletasks()
    w, h = win.winfo_reqwidth(), win.winfo_reqheight()
    px, py = parent.winfo_rootx(), parent.winfo_rooty()
    pw, ph = parent.winfo_width(), parent.winfo_height()
    x = max(0, px + (pw - w) // 2)
    y = max(0, py + (ph - h) // 3)
    win.geometry(f"+{x}+{y}")


_font_cache = {}


def _font_of(spec):
    key = str(spec)
    if key not in _font_cache:
        _font_cache[key] = tkfont.Font(font=spec)
    return _font_cache[key]


def wrap_lines(text, font, wrap):
    """The lines Tk will show text in, wrapped at wrap pixels (0: only at newlines)."""
    out = []
    for para in str(text).split("\n"):
        if not wrap or font.measure(para) <= wrap:
            out.append(para)
            continue
        line = ""
        for word in para.split(" "):
            trial = f"{line} {word}" if line else word
            if line and font.measure(trial) > wrap:
                out.append(line)
                line = word
            else:
                line = trial
        out.append(line)
    return out


class HoverButton(tk.Button):
    """A button with rounded corners. bg can be a role instead of a colour: "primary" (the one main
    action on a screen, in the accent colour) or "danger" (void, cancel: grey with red text, so it
    doesn't shout until it's needed; the confirm button in its dialog is the solid red one).
    The rounded face is a picture drawn at the button's real size, with the text on top; bg/hover
    colour changes redraw it. Buttons with an icon (the top bar) or radius=0 stay flat rectangles."""

    def __init__(self, master, bg=None, hover=None, fg=None, font=None, radius=None, **kw):
        # colours are looked up now, not as defaults, so they follow the theme
        if bg == "primary":
            bg, hover, fg = TEAL, TEAL_HOVER, "#ffffff"
        elif bg == "danger":
            bg, hover, fg = GREY_BTN, GREY_HOVER, RED
        bg, hover, fg = bg or GREY_BTN, hover or GREY_HOVER, fg or TEXT
        opts = dict(bg=bg, fg=fg, activebackground=hover, activeforeground=fg, relief="flat", bd=0,
                    highlightthickness=0, cursor="hand2", font=font or (FONT, 11, "bold"),
                    disabledforeground=mix(DIM, MUTED, 0.4), padx=14, pady=8)
        opts.update(kw)
        if TOUCH:  # at least about 40 px tall, so a fingertip can't miss it
            opts["pady"] = max(opts["pady"], 10)
        self._round = None
        if "image" not in kw and radius != 0:
            try:
                import uikit
                page = master.cget("bg")
                if uikit.Image is not None:
                    self._round = radius or True
            except (ImportError, tk.TclError):
                pass
        start_disabled = False
        if self._round:
            self._fill = bg
            # Tk hatches the text of a disabled button that has a picture, so "disabled" is drawn
            # here instead: the widget stays normal, greyed, and ignores taps (see configure)
            self._disabled, self._dis_fg = False, opts["disabledforeground"]
            start_disabled = str(opts.pop("state", "normal")) == "disabled"
            self._padx, self._pady = opts.pop("padx"), opts.pop("pady")
            self._chars = opts.pop("width", None)
            self._wrap = opts.get("wraplength", 0)
            self._down = False
            # the corners show the page behind; the face is the picture
            opts.update(bg=page, activebackground=page, compound="center", padx=0, pady=0)
        super().__init__(master, **opts)
        self._bg, self._hover, self._fg = bg, hover, fg
        self.bind("<Enter>", self._on_enter, add="+")
        self.bind("<Leave>", self._on_leave, add="+")
        if self._round:
            self._resize()
            self._paint()
            self.bind("<Configure>", lambda e: self._paint(), add="+")
            self.bind("<ButtonPress-1>", self._press, add="+")
            self.bind("<ButtonRelease-1>", self._release, add="+")
            self.bind("<KeyPress-space>", lambda e: "break" if self._disabled else None, add="+")
            if start_disabled:
                self.configure(state="disabled")

    # ---- the rounded face ----------------------------------------------------
    def configure(self, cnf=None, **kw):
        if not getattr(self, "_round", None) or isinstance(cnf, str) or (cnf is None and not kw):
            return super().configure(cnf, **kw)
        if cnf:
            kw = {**cnf, **kw}
        repaint = resize = False
        for name in ("bg", "background"):
            if name in kw:
                self._fill = kw.pop(name)
                repaint = True
        kw.pop("activebackground", None)
        if "state" in kw:
            self._disabled = str(kw.pop("state")) == "disabled"
            kw["fg"] = self._dis_fg if self._disabled else kw.get("fg", self._fg)
            kw.setdefault("cursor", "arrow" if self._disabled else "hand2")
            repaint = True
        for name in ("padx", "pady"):
            if name in kw:
                setattr(self, "_" + name, kw.pop(name))
                resize = True
        if "width" in kw:
            self._chars = kw.pop("width")
            resize = True
        if "wraplength" in kw:
            self._wrap = kw["wraplength"]
        resize = resize or any(k in kw for k in ("text", "font", "wraplength"))
        result = super().configure(**kw) if kw else None
        if resize:
            self._resize()
        if resize or repaint or "state" in kw:
            self._paint()
        return result

    config = configure

    def cget(self, key):
        if key == "state" and getattr(self, "_round", None):
            return "disabled" if self._disabled else "normal"
        return super().cget(key)

    __getitem__ = cget

    def _resize(self):
        """Asks for the size the text needs plus the padding: with a picture set, Tk takes
        width and height in pixels."""
        f = _font_of(self.cget("font"))
        lines = wrap_lines(self.cget("text"), f, int(str(self._wrap or 0).rstrip("p") or 0))
        text_w = max((f.measure(line) for line in lines), default=0)
        if self._chars:
            text_w = max(text_w, int(self._chars) * f.measure("0"))
        w = text_w + 2 * int(self._padx) + 4
        h = f.metrics("linespace") * len(lines) + 2 * int(self._pady) + 2
        tk.Button.configure(self, width=w, height=h)

    def _paint(self, fill=None):
        import uikit
        try:
            w, h = self.winfo_width(), self.winfo_height()
            if w <= 1 or h <= 1:
                w, h = int(tk.Button.cget(self, "width")), int(tk.Button.cget(self, "height"))
            radius = max(6, min(12, round(h * 0.24)))
            img = uikit.pill_image(w, h, fill or self._fill, radius)
            if img is not None:
                tk.Button.configure(self, image=img)
                self._face = img
        except tk.TclError:
            pass  # the button was destroyed in the meantime

    def _press(self, _):
        if self._disabled:
            return "break"  # stops Tk's own press, so the release doesn't run the command
        self._down = True
        self._paint(mix(self._fill, "#000000", 0.18))

    def _release(self, _):
        if self._down:
            self._down = False
            self._paint()

    def _on_enter(self, _):
        # a tap never sends the matching <Leave>, so on a touch screen the hover colour would stick
        if not TOUCH and str(self["state"]) != "disabled":
            self.config(bg=self._hover)

    def _on_leave(self, _):
        if str(self["state"]) != "disabled":
            self.config(bg=self._bg)

    def set_colors(self, bg, hover, fg=None):
        fg = fg or TEXT
        self._bg, self._hover, self._fg = bg, hover, fg
        if str(self["state"]) != "disabled":
            self.config(bg=bg, activebackground=hover, fg=fg, activeforeground=fg)

    def set_enabled(self, enabled):
        if enabled:
            self.config(state="normal", bg=self._bg, fg=self._fg, activebackground=self._hover,
                        activeforeground=self._fg, cursor="hand2")
        elif getattr(self, "_round", None) and self._bg not in (GREY_BTN, GREY_HOVER, STATUS_BG, PANEL, PANEL_2):
            # a coloured (main) button keeps a faded version of its colour, so it still reads as the
            # main action, just not ready yet
            self._dis_fg = mix(self._fg, PANEL, 0.4)
            self.config(state="disabled", bg=mix(self._bg, PANEL, 0.7), cursor="arrow")
        else:
            if getattr(self, "_round", None):
                self._dis_fg = mix(DIM, MUTED, 0.4)
            self.config(state="disabled", bg=DISABLED_BG, cursor="arrow")


def _style_choice(self, round_):
    """Draws a Checkbutton's or Radiobutton's box as a picture in the app's colours."""
    try:
        import uikit
        bg = self.cget("bg")
        size = max(16, int(_font_of(self.cget("font")).metrics("linespace") * 0.85))
        off, on = (uikit.tick_image(size, state, TEAL, PANEL_2, INPUT_BORDER, round_=round_)
                   for state in (False, True))
        dim = [uikit.tick_image(size, state, mix(TEAL, bg, 0.55), mix(PANEL_2, bg, 0.5), mix(INPUT_BORDER, bg, 0.5),
                                round_=round_) for state in (False, True)]
    except (ImportError, tk.TclError, ValueError):  # ValueError: a named colour mix() can't read
        return
    if off is None:
        return
    # no indicator: the pictures are the box, and the "selected" colour is just the background
    self.configure(indicatoron=False, image=off, selectimage=on, compound="left", selectcolor=bg,
                   activebackground=bg, offrelief="flat", overrelief="flat", relief="flat", bd=0,
                   highlightthickness=0, cursor="hand2")
    self._boxes, self._dim_boxes, self._off = (off, on), dim, False
    # switched off (see CheckBox.configure): a tap does nothing
    self.bind("<Button-1>", lambda e: "break" if self._off else None)


class CheckBox(tk.Checkbutton):
    """A tick box drawn in the app's colours: a rounded box that fills with the accent colour and a
    white tick. Takes the same options as tk.Checkbutton."""

    def __init__(self, master, **kw):
        super().__init__(master, **kw)
        _style_choice(self, False)

    def configure(self, cnf=None, **kw):
        # Tk hatches a disabled picture, which looks broken: keep it "normal" but faded, and ignore taps
        if "state" in kw and getattr(self, "_boxes", None):
            self._off = kw.pop("state") == "disabled"
            off, on = self._dim_boxes if self._off else self._boxes
            kw.update(image=off, selectimage=on, cursor="arrow" if self._off else "hand2")
        return super().configure(cnf, **kw)

    config = configure


class RadioBox(tk.Radiobutton):
    """A round choice button in the app's colours. Takes the same options as tk.Radiobutton."""

    def __init__(self, master, **kw):
        super().__init__(master, **kw)
        _style_choice(self, True)


def fit_text(text, font, width):
    """text cut short with '…' so it fits in width pixels."""
    f = _font_of(font)
    if f.measure(text) <= width:
        return text
    lo, hi = 0, len(text)
    while lo < hi:
        mid = (lo + hi + 1) // 2
        if f.measure(text[:mid].rstrip() + "…") <= width:
            lo = mid
        else:
            hi = mid - 1
    return text[:lo].rstrip() + "…" if lo else ""


class MatchList(tk.Canvas):
    """The matches under a search box, one row each: the name in bold, then the rest (address,
    postcode, reference) in grey, cut short with '…' instead of running off the edge. A line
    inserted with note=True (e.g. "Not on the list") is shown quietly.
    Used like the tk.Listbox it replaced: insert("end", text), delete(0, "end"), curselection(),
    selection_set(i), selection_clear(...), activate(i). A tap sends <<ListboxSelect>>; Up and Down
    move through it and the caller binds Return. Scrolls with the wheel or by dragging."""

    SEP = "  ·  "

    def __init__(self, master, app, rows):
        S = app.S
        self.app, self.row_h, self.rows = app, S(36 if TOUCH else 25), rows
        super().__init__(master, height=rows * self.row_h, bg=PANEL_2, bd=0, highlightthickness=1,
                         highlightbackground=PANEL_2, highlightcolor=TEAL, takefocus=1, cursor="hand2")
        self.items, self.sel, self.hover, self.top = [], None, None, 0
        self._job = self._press_y = None
        self._dragged = False
        self.bind("<Configure>", lambda e: self._draw())
        self.bind("<ButtonPress-1>", self._press)
        self.bind("<B1-Motion>", self._drag)
        self.bind("<ButtonRelease-1>", self._release)
        self.bind("<Motion>", lambda e: self._set_hover(self._row_at(e.y)))
        self.bind("<Leave>", lambda e: self._set_hover(None))
        self.bind("<MouseWheel>", lambda e: self._scroll(-int(e.delta / 120) * self.row_h))
        self.bind("<Up>", lambda e: self._step(-1))
        self.bind("<Down>", lambda e: self._step(1))

    # ---- the Listbox calls the screens use ----------------------------------
    def delete(self, first, last=None):
        self.items, self.sel, self.hover, self.top = [], None, None, 0
        self._later()

    def insert(self, _index, text, note=False):
        """note: a message (e.g. "Not on the list"), shown quietly in italics."""
        self.items.append((str(text), note))
        self._later()

    def curselection(self):
        return () if self.sel is None else (self.sel,)

    def selection_clear(self, *_):
        self.sel = None
        self._later()

    def selection_set(self, i):
        self.sel = int(i) if 0 <= int(i) < len(self.items) else None
        self._see(self.sel)
        self._later()

    def activate(self, i):
        self._see(int(i))

    def size(self):
        return len(self.items)

    # ---- drawing -------------------------------------------------------------
    def _later(self):
        if self._job is None:
            self._job = self.after_idle(self._draw)

    def _draw(self):
        self._job = None
        try:
            self.delete_all()
        except tk.TclError:
            return
        w, h, S = self.winfo_width(), self.winfo_height(), self.app.S
        if w < 20:
            return
        first = self.top // self.row_h
        bold, plain, note = (FONT, 11, "bold"), (FONT, 10), (FONT, 10, "italic")
        for i in range(first, min(len(self.items), first + h // self.row_h + 2)):
            y = i * self.row_h - self.top
            text, is_note = self.items[i]
            if i == self.sel:
                tk.Canvas.create_rectangle(self, 2, y + 1, w - 2, y + self.row_h - 1, fill=TEAL, width=0)
            elif i == self.hover and not is_note:
                tk.Canvas.create_rectangle(self, 2, y + 1, w - 2, y + self.row_h - 1,
                                           fill=mix(PANEL_2, TEXT, 0.07), width=0)
            on = i == self.sel
            x, mid, room = S(10), y + self.row_h // 2, w - S(24)
            if is_note:
                tk.Canvas.create_text(self, x, mid, text=fit_text(text, note, room), anchor="w", font=note,
                                      fill="#ffffff" if on else MUTED)
                continue
            name, _, rest = text.partition(self.SEP)
            name = fit_text(name, bold, room)
            tk.Canvas.create_text(self, x, mid, text=name, anchor="w", font=bold, fill="#ffffff" if on else TEXT)
            x += _font_of(bold).measure(name) + S(10)
            rest = fit_text(rest.replace(self.SEP, "  ·  "), plain, room - x + S(10))
            if rest:
                tk.Canvas.create_text(self, x, mid, text=rest, anchor="w", font=plain,
                                      fill=mix("#ffffff", TEAL, 0.25) if on else MUTED)
        total = len(self.items) * self.row_h
        if total > h:  # a thin bar shows there is more to scroll to
            bar = max(S(20), h * h // total)
            y = (h - bar) * self.top // max(1, total - h)
            tk.Canvas.create_rectangle(self, w - S(5), y + 2, w - S(2), y + bar - 2, fill=GREY_HOVER, width=0)

    def delete_all(self):
        tk.Canvas.delete(self, "all")

    # ---- touch, mouse and keys ---------------------------------------------
    def _row_at(self, y):
        i = (self.top + y) // self.row_h
        return i if 0 <= i < len(self.items) else None

    def _set_hover(self, i):
        if i != self.hover:
            self.hover = i
            self._later()

    def _scroll(self, dy):
        most = max(0, len(self.items) * self.row_h - self.winfo_height())
        top = max(0, min(most, self.top + dy))
        if top != self.top:
            self.top = top
            self._later()

    def _see(self, i):
        if i is None:
            return
        h = self.winfo_height() if self.winfo_height() > 1 else self.rows * self.row_h
        if i * self.row_h < self.top:
            self._scroll(i * self.row_h - self.top)
        elif (i + 1) * self.row_h > self.top + h:
            self._scroll((i + 1) * self.row_h - self.top - h)

    def _step(self, d):
        if self.items:
            self.selection_set(max(0, min(len(self.items) - 1, (-1 if self.sel is None else self.sel) + d)))
        return "break"

    def _press(self, e):
        self.focus_set()
        self._press_y, self._last_y, self._dragged = e.y, e.y, False

    def _drag(self, e):
        if self._press_y is None:
            return
        if not self._dragged and abs(e.y - self._press_y) < self.app.S(8):
            return
        self._dragged = True
        self._scroll(self._last_y - e.y)
        self._last_y = e.y

    def _release(self, e):
        if self._press_y is not None and not self._dragged:
            i = self._row_at(e.y)
            if i is not None:
                self.sel = i
                self._draw()
                self.event_generate("<<ListboxSelect>>")
        self._press_y = None


def show_filter_counts(buttons, counts):
    """Adds how many are in a filter to its button, e.g. "Overdue  2", so staff see what's waiting
    without opening each one. counts: {filter key: n}; a filter left out, or with none, shows
    just its name."""
    for key, btn in buttons.items():
        base = getattr(btn, "base_text", None)
        if base is None:
            base = btn.base_text = btn.cget("text")
        n = counts.get(key)
        text = f"{base}  {n}" if n else base
        if btn.cget("text") != text:
            btn.config(text=text)


class EmptyState(tk.Frame):
    """What a list shows when there's nothing in it: the section's icon in a soft circle and a line
    saying so. Used like the label it replaced: config(text=...), place() and place_forget()."""

    def __init__(self, master, app, section):
        bg = master.cget("bg")
        super().__init__(master, bg=bg)
        S = app.S
        color = {k: c for k, _, c, _ in app.sections()}.get(section, MUTED)
        icon = app.icon(section, color, 28)
        if icon is not None:
            import uikit
            size = S(76)
            ring = tk.Canvas(self, width=size, height=size, bg=bg, highlightthickness=0, bd=0)
            self._circle = uikit.pill_image(size, size, mix(bg, color, 0.16), size // 2)
            if self._circle is not None:
                ring.create_image(0, 0, image=self._circle, anchor="nw")
            ring.create_image(size // 2, size // 2, image=icon)
            ring.pack()
        self.label = tk.Label(self, text="", font=(FONT, 12), fg=MUTED, bg=bg, justify="center",
                              wraplength=S(460))
        self.label.pack(pady=(S(12), 0))

    def configure(self, cnf=None, **kw):
        if "text" in kw:
            self.label.configure(text=kw.pop("text"))
        if cnf or kw:
            return super().configure(cnf, **kw)

    config = configure


def more_button(parent, items, text="More  ▾"):
    """One button that opens a short menu, so a toolbar shows only its main action.
    items: (label, command) pairs, (label, command, "danger") for void/cancel (shown in red),
    or None for a divider."""
    menu = tk.Menu(parent, tearoff=False, bg=PANEL_2, fg=TEXT, activebackground=TEAL, activeforeground="#ffffff",
                   font=(FONT, 12 if TOUCH else 10), bd=0, relief="flat")
    for item in items:
        if item is None:
            menu.add_separator()
            continue
        label, command = item[0], item[1]
        danger = len(item) > 2 and item[2] == "danger"
        menu.add_command(label=f"   {label}   ", command=command, foreground=RED if danger else TEXT,
                         activeforeground="#ffffff", activebackground=RED if danger else TEAL)
    btn = HoverButton(parent, text=text, font=(FONT, 10, "bold"))
    btn.config(command=lambda: menu.tk_popup(btn.winfo_rootx(), btn.winfo_rooty() + btn.winfo_height() + 2))
    btn.menu = menu
    return btn


def _sort_key(text):
    """Sorts what a table shows: amounts as numbers, dd/mm/yyyy dates as dates, K0012 or 6201 in
    number order, anything else alphabetically. Blanks go last."""
    t = str(text).strip()
    if not t or t in ("—", "-"):
        return (3, ())
    m = re.fullmatch(r"(-?)£([\d,]+\.\d\d)", t.split("  ")[0])
    if m:
        return (0, (float(m.group(2).replace(",", "")) * (-1 if m.group(1) else 1),))
    m = re.match(r"(\d\d)/(\d\d)/(\d{4})(?: (\d\d):(\d\d))?", t)
    if m:
        d, mo, y, h, mi = m.groups()
        return (1, (int(y), int(mo), int(d), int(h or 0), int(mi or 0)))
    return (2, tuple(natural_key(t)))


def make_sortable(tree):
    """Click a column heading to sort by it; click again to reverse. The sort is kept when the
    table refreshes: call tree.resort() at the end of each refresh."""
    state = {"col": None, "rev": False}
    titles = {c: tree.heading(c, "text") for c in tree["columns"]}

    def resort():
        col = state["col"]
        if col is None:
            return
        rows = sorted(tree.get_children(""), key=lambda i: _sort_key(tree.set(i, col)), reverse=state["rev"])
        for n, iid in enumerate(rows):
            tree.move(iid, "", n)
            tags = [t for t in tree.item(iid, "tags") if t not in ("odd", "even")]
            tree.item(iid, tags=["odd" if n % 2 else "even"] + tags)

    def click(col):
        state["rev"] = not state["rev"] if state["col"] == col else False
        state["col"] = col
        for c, title in titles.items():
            tree.heading(c, text=title + ((" ▼" if state["rev"] else " ▲") if c == col else ""))
        resort()

    for c in titles:
        tree.heading(c, command=lambda c=c: click(c))
    tree.resort = resort


class PlaceholderEntry(tk.Entry):
    def __init__(self, master, placeholder, **kw):
        super().__init__(master, **entry_opts(**kw))
        self._placeholder = placeholder
        self._showing = False
        self.bind("<FocusIn>", self._focus_in, add="+")
        self.bind("<FocusOut>", self._focus_out, add="+")
        self.bind("<Escape>", self._on_escape, add="+")
        self._show_placeholder()

    def _on_escape(self, _):
        if self.value():
            self.clear()
            self.event_generate("<KeyRelease>")
            return "break"

    def _show_placeholder(self):
        if not self.get():
            self._showing = True
            self.insert(0, self._placeholder)
            self.config(fg=PLACEHOLDER)

    def _focus_in(self, _):
        self.drop_placeholder()

    def drop_placeholder(self):
        if self._showing:
            self.delete(0, "end")
            self.config(fg=TEXT)
            self._showing = False

    def _focus_out(self, _):
        self._show_placeholder()

    def value(self):
        return "" if self._showing else self.get().strip()

    def set(self, text):
        self.delete(0, "end")
        self._showing = False
        self.config(fg=TEXT)
        self.insert(0, text)
        if not text and self.focus_get() is not self:
            self._show_placeholder()

    def clear(self):
        self.delete(0, "end")
        self._showing = False
        self.config(fg=TEXT)
        if self.focus_get() is not self:
            self._show_placeholder()


class TokenStepper(tk.Frame):
    MAX_QTY = 99

    def __init__(self, master, title, color, hover, on_change):
        super().__init__(master, bg=PANEL_2)
        self.qty = 0
        self.stock = None  # tokens in the office; a sale can't be for more (None: stock not tracked)
        self._on_change = on_change
        tk.Frame(self, bg=color, width=4).pack(side="left", fill="y")
        self.plus = HoverButton(self, text="+", bg=color, hover=hover, font=(FONT, 16, "bold"),
                                width=3, pady=2, command=lambda: self.change(1))
        self.plus.pack(side="right", padx=(4, 10), pady=10)
        self.qty_label = tk.Label(self, text="0", width=3, font=(FONT, 17, "bold"), fg=TEXT, bg=PANEL_2)
        self.qty_label.pack(side="right")
        self.minus = HoverButton(self, text="−", font=(FONT, 16, "bold"), width=3, pady=2,
                                 command=lambda: self.change(-1))
        self.minus.pack(side="right", padx=(10, 4), pady=10)
        info = tk.Frame(self, bg=PANEL_2)
        info.pack(side="left", fill="both", expand=True, padx=12, pady=8)
        tk.Label(info, text=title, font=(FONT, 12, "bold"), fg=TEXT, bg=PANEL_2, anchor="w").pack(fill="x")
        self.price_label = tk.Label(info, text="", font=(FONT, 10), fg=MUTED, bg=PANEL_2, anchor="w")
        self.price_label.pack(fill="x")
        self.stock_label = tk.Label(info, text="", font=(FONT, 9), fg=MUTED, bg=PANEL_2, anchor="w")

    def set_price(self, pence):
        self.price_label.config(text=f"{fmt_money(pence)} each")

    def set_stock(self, count, low):
        """count: tokens in stock, or None when stock isn't tracked."""
        self.stock = None if count is None else max(0, count)
        if count is None:
            self.stock_label.pack_forget()
        elif self.stock == 0:
            self.stock_label.config(text="Out of stock", fg=RED)
            self.stock_label.pack(fill="x")
        else:
            self.stock_label.config(text=f"{count} in stock" + ("  ·  low" if count < low else ""),
                                    fg=AMBER if count < low else MUTED)
            self.stock_label.pack(fill="x")
        if self.qty > self.limit():
            self.set(self.qty)  # stock went down (e.g. a count) below what's in the basket
        else:
            self.plus.set_enabled(self.qty < self.limit())

    def limit(self):
        return self.MAX_QTY if self.stock is None else min(self.MAX_QTY, self.stock)

    def change(self, delta):
        self.set(self.qty + delta)

    def set(self, qty):
        self.qty = max(0, min(self.limit(), qty))
        self.qty_label.config(text=str(self.qty), fg=TEXT if self.qty else MUTED)
        self.minus.set_enabled(self.qty > 0)
        self.plus.set_enabled(self.qty < self.limit())
        self._on_change()


# --------------------------------------------------------------------------
# Touch screen: on-screen keyboard, number pad, drag to scroll
# --------------------------------------------------------------------------

TEXT_CLASSES = ("Entry", "TEntry", "TCombobox", "Text")


def is_text_box(w):
    """True for a box that can be typed in now (not disabled or read-only)."""
    try:
        if w.winfo_class() not in TEXT_CLASSES:
            return False
        if w.winfo_class() in ("TEntry", "TCombobox"):
            return not w.instate(["disabled"]) and not w.instate(["readonly"])
        return str(w.cget("state")) == "normal"
    except (tk.TclError, AttributeError):
        return False


def _see_insert(w):
    """Scrolls a long entry so the cursor stays in view, as Tk does for real key presses."""
    try:
        if w.winfo_class() == "Entry":
            w.tk.call("tk::EntrySeeInsert", w)
        else:
            w.tk.call("ttk::entry::See", w, "insert")
    except tk.TclError:
        pass


def type_into(w, text):
    """Types text into a box as a key press would: replaces any selection, then fires <KeyRelease>
    so search boxes and totals update as they do from the keyboard."""
    try:
        # the on-screen keyboard can take focus for a moment as it appears, and an empty box then
        # shows its grey hint again: typed into, the letter would be lost with the hint
        if getattr(w, "_showing", False):
            w.drop_placeholder()
        if w.winfo_class() == "Text":
            if w.tag_ranges("sel"):
                w.delete("sel.first", "sel.last")
            w.insert("insert", text)
            w.see("insert")
        else:
            if w.selection_present():
                w.delete("sel.first", "sel.last")
            w.insert("insert", text)
            _see_insert(w)
        w.event_generate("<KeyRelease>")
    except tk.TclError:
        pass


def backspace_in(w):
    try:
        if getattr(w, "_showing", False):  # only the grey hint is in the box: nothing to delete
            return
        if w.winfo_class() == "Text":
            if w.tag_ranges("sel"):
                w.delete("sel.first", "sel.last")
            else:
                w.delete("insert-1c")
        elif w.selection_present():
            w.delete("sel.first", "sel.last")
        elif w.index("insert") > 0:
            w.delete(w.index("insert") - 1)
        w.event_generate("<KeyRelease>")
    except tk.TclError:
        pass


class TouchKeyboard:
    """Pops up when a text box is tapped (Settings → General → Touch screen). Windows' own touch
    keyboard doesn't notice Tk's boxes, so it can't be relied on to appear.
    The keyboard window belongs to the tapped box's window, so it still works inside a dialog that
    has the grab, and goes when that dialog closes. It sits at the bottom of the screen beside the
    form the box is in, so it doesn't cover the form's other boxes. Where there's no room beside
    (a dialog in the middle of the screen) it goes full width at the bottom, or at the top if it
    would cover the box.
    A box marked with number_box() gets a small number pad beside its form instead: the extra key
    is "." for money, "/" for a date and a space for a phone number."""

    ROWS = [list("1234567890") + ["⌫"],
            list("qwertyuiop") + ["'"],
            list("asdfghjkl") + ["@", "Enter"],
            ["⇧"] + list("zxcvbnm") + [",", ".", "-"],
            ["£", "/", "&", "Space", "_", "#", "Hide"]]
    WIDE = {"⌫": 2, "Enter": 2, "⇧": 2, "Space": 6, "Hide": 2}
    PAD_EXTRA = {"money": ".", "date": "/", "phone": "Space"}

    def pad_rows(self, kind):
        return [list("123"), list("456"), list("789"), [self.PAD_EXTRA.get(kind, ""), "0", "⌫"], ["Hide", "Enter"]]

    def __init__(self, app):
        self.app = app
        self.win = None
        self.mode = None  # None: the full keyboard; otherwise the number_box() kind
        self.target = None
        self.shift = False
        self.letter_keys = []
        for cls in TEXT_CLASSES:
            app.bind_class(cls, "<ButtonRelease-1>", self._tapped, add="+")
        app.bind_all("<FocusIn>", self._focus_moved, add="+")
        # any button, not just <ButtonPress-1>: on one bind tag Tk runs only the most specific
        # match, so that would stop App._note_activity (also on <ButtonPress>) seeing taps
        app.bind_all("<ButtonPress>", self._pressed, add="+")

    def _tapped(self, event):
        w = event.widget
        if TOUCH and is_text_box(w) and not getattr(w, "numpad", False):
            self.show(w)

    def _pressed(self, event):
        """A tap outside the keyboard puts it away, as on a phone. A tap on a box that takes typing
        keeps it: _tapped moves it to that box when the finger lifts."""
        w = event.widget
        if self.win is None or event.num != 1 or isinstance(w, str):  # str: a list Tk made itself, e.g. a dropdown's
            return
        try:
            if w.winfo_toplevel() is self.win or (is_text_box(w) and not getattr(w, "numpad", False)):
                return
        except tk.TclError:
            return
        self.hide()

    def _focus_moved(self, _):
        # Tk also sends <FocusIn> to the frames around a box, so look at where focus ends up
        if self.win is not None:
            self.app.after_idle(self._check_focus)

    def _check_focus(self):
        if self.win is None or not self.win.winfo_exists():
            return
        try:
            w = self.app.focus_get()
        except (tk.TclError, KeyError):  # e.g. focus in a file dialog
            return
        # a window getting focus (e.g. the keyboard appearing) isn't a box being left
        if w is None or isinstance(w, (tk.Tk, tk.Toplevel)) or str(w).startswith(str(self.win)):
            return
        if w is not self.target and (not is_text_box(w) or getattr(w, "numpad", False)
                                     or w.winfo_toplevel() is not self.win.master):
            self.hide()

    def show(self, target):
        self.target = target
        top = target.winfo_toplevel()
        mode = getattr(target, "numeric", None)
        if self.win is None or not self.win.winfo_exists() or self.win.master is not top or mode != self.mode:
            self.hide()
            self.mode = mode
            self._build(top)
        self._place()
        self.win.deiconify()
        self.win.lift()

    def hide(self):
        if self.win is not None:
            try:
                self.win.destroy()
            except tk.TclError:
                pass
        self.win = None

    def _build(self, top):
        S = self.app.S
        self.win = win = tk.Toplevel(top, bg=BG, highlightthickness=1, highlightbackground=BORDER)
        win.withdraw()
        win.overrideredirect(True)
        win.attributes("-topmost", True)
        self.letter_keys = []
        for keys in self.pad_rows(self.mode) if self.mode else self.ROWS:
            row = tk.Frame(win, bg=BG)
            row.pack(fill="x", padx=S(4), pady=(S(4), 0))
            for i, key in enumerate(keys):
                row.columnconfigure(i, weight=self.WIDE.get(key, 1), uniform="key")
                if not key:
                    continue
                accent = key in ("Enter", "Hide")
                btn = HoverButton(row, text=key, font=(FONT, 18 if self.mode else 15, "bold" if accent else "normal"),
                                  bg=TEAL if key == "Enter" else GREY_BTN,
                                  hover=TEAL_HOVER if key == "Enter" else GREY_HOVER,
                                  fg="#ffffff" if key == "Enter" else TEXT, padx=0, pady=S(10),
                                  takefocus=0, command=lambda k=key: self._press(k))
                btn.grid(row=0, column=i, sticky="nsew", padx=S(2))
                if key.isalpha() and len(key) == 1:
                    self.letter_keys.append(btn)
        tk.Frame(win, bg=BG, height=S(4)).pack()
        self.shift = False
        win.update_idletasks()
        try:  # don't take focus from the box being typed in when a key is tapped
            hwnd = ctypes.windll.user32.GetParent(win.winfo_id())
            style = ctypes.windll.user32.GetWindowLongW(hwnd, -20)  # GWL_EXSTYLE
            ctypes.windll.user32.SetWindowLongW(hwnd, -20, style | 0x08000000)  # WS_EX_NOACTIVATE
        except (AttributeError, OSError):
            pass

    def _column(self, t):
        """Left and right screen edges of the form the box is in: on the main window the panel
        holding it (e.g. the Rent form down the left), in a dialog the whole dialog."""
        top = t.winfo_toplevel()
        col = top
        if top is self.app:
            w = t
            while w is not top and w.winfo_width() < top.winfo_width() // 2:
                col, w = w, w.master
        return col.winfo_rootx(), col.winfo_rootx() + col.winfo_width()

    def _beside(self, t, w, sw):
        """x for a window w wide beside the box's form, so it covers none of the form's other
        boxes: to its right, else its left. None if there's no room either side."""
        left, right = self._column(t)
        gap = self.app.S(10)
        if sw - right - gap >= w:
            return right + gap
        if left - gap >= w:
            return left - gap - w
        return None

    def _place(self):
        win, t = self.win, self.target
        sw, sh = win.winfo_screenwidth(), win.winfo_screenheight()
        win.update_idletasks()
        h = win.winfo_reqheight()
        if self.mode:  # the number pad goes beside the form, level with the box
            w, gap = self.app.S(300), self.app.S(6)
            x = self._beside(t, w, sw)
            if x is not None:
                y = min(max(0, t.winfo_rooty() + t.winfo_height() // 2 - h // 2), sh - h)
            else:  # no room beside: just below the box, or above it
                x = min(max(0, t.winfo_rootx()), sw - w)
                y = t.winfo_rooty() + t.winfo_height() + gap
                if y + h > sh:
                    y = max(0, t.winfo_rooty() - h - gap)
            win.geometry(f"{w}x{h}+{x}+{y}")
            return
        # the keyboard goes along the bottom beside the form, so the boxes under this one stay
        # in view; a narrower keyboard is fine, down to about three-quarters of full width
        full = self.app.S(1180)
        left, right = self._column(t)
        gap = self.app.S(10)
        if self._beside(t, self.app.S(880), sw) is not None:
            if sw - right - gap >= self.app.S(880):
                w = min(full, sw - right - gap)
                x = right + gap
            else:
                w = min(full, left - gap)
                x = left - gap - w
            win.geometry(f"{w}x{h}+{x}+{sh - h}")
            return
        w = min(sw, full)
        y = sh - h
        top = t.winfo_toplevel()
        if top is not self.app:  # move a dialog up so its OK/Cancel buttons aren't under the keys
            overlap = top.winfo_rooty() + top.winfo_height() - y
            if overlap > 0:
                top.geometry(f"+{top.winfo_x()}+{max(0, top.winfo_y() - overlap)}")
                top.update_idletasks()
        if t.winfo_rooty() + t.winfo_height() > y - self.app.S(10):
            y = 0
        win.geometry(f"{w}x{h}+{(sw - w) // 2}+{y}")

    def _press(self, key):
        t = self.target
        if self.win is None or t is None or not t.winfo_exists():
            self.hide()
            return
        if key == "Hide":
            self.hide()
            return
        t.focus_set()
        if key == "⇧":
            self._set_shift(not self.shift)
        elif key == "⌫":
            backspace_in(t)
        elif key == "Enter":
            t.event_generate("<Return>")
        else:
            type_into(t, " " if key == "Space" else key.upper() if self.shift else key)
            if self.shift and key.isalpha():
                self._set_shift(False)

    def _set_shift(self, on):
        self.shift = on
        for btn in self.letter_keys:
            btn.config(text=btn.cget("text").upper() if on else btn.cget("text").lower())


def easter(year):
    """Easter Sunday (Gregorian), for Good Friday and Easter Monday."""
    a, b, c = year % 19, year // 100, year % 100
    d, e = b // 4, b % 4
    g = (8 * b + 13) // 25
    h = (19 * a + b - d - g + 15) % 30
    j, k = c // 4, c % 4
    m = (a + 11 * h) // 319
    r = (2 * e + 2 * j - k - h + m + 32) % 7
    month = (h - m + r + 90) // 25
    return date(year, month, (h - m + r + month + 19) % 32)


def bank_holidays(year):
    """England & Wales bank holidays (the regular ones; one-off extra days aren't included)."""
    def first_monday(month):
        d = date(year, month, 1)
        return d + timedelta(days=(7 - d.weekday()) % 7)

    def last_monday(month):
        d = date(year, month + 1, 1) - timedelta(days=1)
        return d - timedelta(days=d.weekday())

    new_year = date(year, 1, 1)
    new_year += timedelta(days={5: 2, 6: 1}.get(new_year.weekday(), 0))
    e = easter(year)
    xmas, boxing = date(year, 12, 25), date(year, 12, 26)
    if xmas.weekday() == 5:      # Saturday: Mon and Tue off
        xmas, boxing = date(year, 12, 27), date(year, 12, 28)
    elif xmas.weekday() == 6:    # Sunday: Boxing Day Mon, Christmas Tue
        xmas = date(year, 12, 27)
    elif xmas.weekday() == 4:    # Friday: Boxing Day (Sat) moves to Mon
        boxing = date(year, 12, 28)
    return [(new_year, "New Year's Day"), (e - timedelta(days=2), "Good Friday"),
            (e + timedelta(days=1), "Easter Monday"), (first_monday(5), "Early May bank holiday"),
            (last_monday(5), "Spring bank holiday"), (last_monday(8), "Summer bank holiday"),
            (xmas, "Christmas Day"), (boxing, "Boxing Day")]


def next_bank_holiday(today):
    for day, name in sorted(bank_holidays(today.year) + bank_holidays(today.year + 1)):
        if day >= today:
            return day, name
    return None


def friendly_date(d, today=None):
    """'today', 'yesterday', 'tomorrow', or e.g. 'Thu 1 Oct' (with the year if it isn't this year)."""
    today = today or date.today()
    if isinstance(d, datetime):
        d = d.date()
    name = {0: "today", -1: "yesterday", 1: "tomorrow"}.get((d - today).days)
    if name:
        return name
    text = f"{d:%a} {d.day} {d:%b}"
    return text if d.year == today.year else f"{text} {d.year}"


def day_text(d, today=None):
    """A date in words, the same way on every screen: 'Fri 9 Oct', with the year only when it isn't
    this year. Tables and exports keep dd/mm/yyyy, which sorts and fits in a column."""
    today = today or date.today()
    if isinstance(d, datetime):
        d = d.date()
    text = f"{d:%a} {d.day} {d:%b}"
    return text if d.year == today.year else f"{text} {d.year}"


class CardList(tk.Frame):
    """A list of cards in place of a table's rows: a bold first line, one or two quieter lines under
    it, a coloured bar down the left and a status badge on the right. Tall enough to tap, and it
    scrolls by dragging (finger or mouse) as well as with the wheel and scrollbar.
    Fill it with clear(), add() for each row, then finish(). Only the first PAGE cards are built;
    a "Show more" button at the end builds the next lot, so long lists stay quick.
    selection(), selection_set() and exists() work like a Treeview's. Normally one card is selected
    at a time; with multi=True each tap ticks or unticks a card, with "Select all" and "Clear" above
    the list (e.g. to bank several payments together).
    tap_again_opens: tapping the card that is already selected opens it (on_open), which is easier
    on a touch screen than a double tap. Only for lists where opening just shows details."""

    PAGE = 60

    def __init__(self, master, app, on_open=None, multi=False, tap_again_opens=False):
        super().__init__(master, bg=PANEL)
        self.app, self.on_open, self.multi = app, on_open, multi
        self.tap_again_opens = tap_again_opens and not multi and on_open is not None
        S = app.S
        if multi:
            head = tk.Frame(self, bg=PANEL)
            head.pack(side="top", fill="x", pady=(0, S(6)))
            self.count_label = tk.Label(head, text="", font=(FONT, 10), fg=MUTED, bg=PANEL)
            self.count_label.pack(side="left")
            for text, command in (("Clear", lambda: self.selection_set([])), ("Select all", self.select_all)):
                HoverButton(head, text=text, font=(FONT, 9, "bold"), padx=10, pady=3,
                            command=command).pack(side="right", padx=(6, 0))
        self.canvas = tk.Canvas(self, bg=PANEL, highlightthickness=0, bd=0, yscrollincrement=1)
        sb = ttk.Scrollbar(self, orient="vertical", command=self.canvas.yview)
        self.canvas.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y", padx=(S(6), 0))
        self.canvas.pack(side="left", fill="both", expand=True)
        self.inner = tk.Frame(self.canvas, bg=PANEL)
        self._window = self.canvas.create_window(0, 0, window=self.inner, anchor="nw")
        self.inner.bind("<Configure>", lambda e: self.canvas.configure(scrollregion=self.canvas.bbox("all")))
        self.canvas.bind("<Configure>", lambda e: self.canvas.itemconfigure(self._window, width=e.width))
        # every widget in the list gets this tag, so a press anywhere on a card selects or drags it
        self.tag = f"CardList{id(self)}"
        for seq, fn in (("<ButtonPress-1>", self._press), ("<B1-Motion>", self._drag),
                        ("<ButtonRelease-1>", self._release), ("<Double-1>", self._double),
                        ("<MouseWheel>", self._wheel)):
            self.bind_class(self.tag, seq, fn)
        self._wire(self.canvas, None)
        self._wire(self.inner, None)
        self.items, self.cards, self.chosen, self.shown = [], {}, [], 0
        self._drag_from = self._dragged = None
        self._opened = False

    # ---- filling ---------------------------------------------------------
    def clear(self):
        for w in self.inner.winfo_children():
            w.destroy()
        self.items, self.cards, self.shown = [], {}, 0

    def add(self, iid, title, lines=(), badge="", color=None, quiet=False, faded=False, flagged=False):
        """color: the left bar and badge. quiet: the badge is just coloured text, for something
        finished with (e.g. returned) so it doesn't shout like what still needs doing. faded: greys
        the title (e.g. voided). flagged: changed outside the app (the log's warning colours)."""
        self.items.append(dict(iid=str(iid), title=title, lines=[l for l in lines if l], badge=badge,
                               color=color or GREY_BTN, quiet=quiet, faded=faded, flagged=flagged))

    def finish(self):
        self._build_page()
        self.chosen = [i for i in self.chosen if self.exists(i)]
        self._show_count()

    def scroll_top(self):
        self.canvas.yview_moveto(0)

    def _build_page(self):
        for w in self.inner.winfo_children():
            if getattr(w, "more_button", False):
                w.destroy()
        for item in self.items[self.shown:self.shown + self.PAGE]:
            self._build_card(item)
        self.shown = min(len(self.items), self.shown + self.PAGE)
        left = len(self.items) - self.shown
        if left:
            more = HoverButton(self.inner, text=f"Show more ({left} older)", font=(FONT, 10, "bold"),
                               command=self._build_page)
            more.more_button = True
            more.pack(fill="x", pady=(0, self.app.S(6)))
            self._wire(more, None)

    def _build_card(self, item):
        S = self.app.S
        import uikit
        bg = TAMPERED_BG if item["flagged"] else PANEL_2
        # a rounded card with the status colour as a strip down its left side
        holder = uikit.Card(self.inner, self.app, fill=bg, radius=10, pad=0, shadow=False, left=item["color"])
        holder.pack(fill="x", pady=(0, S(4)))
        card = holder.inner
        badge = item["badge"]
        if badge and re.fullmatch(r"[+-]?-?£[\d,]+\.\d\d", badge):
            # an amount reads best as plain figures, not a coloured pill on every row
            fg = DIM if item["faded"] else RED if item["color"] == RED else TEXT
            tk.Label(card, text=badge, font=(FONT, 12, "bold"), fg=fg, bg=bg).pack(
                side="right", anchor="n", padx=S(16), pady=S(6))
        elif badge:
            # a status: soft tint of its colour, or just coloured text once it's finished with
            tk.Label(card, text=badge, font=(FONT, 10, "bold"), fg=item["color"],
                     bg=bg if item["quiet"] else mix(bg, item["color"], 0.2),
                     padx=S(10), pady=S(2)).pack(side="right", anchor="n", padx=S(14), pady=S(7))
        body = tk.Frame(card, bg=bg)
        body.pack(side="left", fill="both", expand=True, padx=(S(10), S(8)), pady=S(1))
        title_fg = TAMPERED_FG if item["flagged"] else DIM if item["faded"] else TEXT
        tk.Label(body, text=item["title"], font=(FONT, 12, "bold"), fg=title_fg, bg=bg,
                 anchor="w").pack(fill="x")
        for i, line in enumerate(item["lines"]):
            fg = TAMPERED_FG if item["flagged"] else MUTED if i == 0 else DIM
            tk.Label(body, text=line, font=(FONT, 10), fg=fg, bg=bg, anchor="w").pack(fill="x")
        self.cards[item["iid"]] = holder
        if item["iid"] in self.chosen:
            self._paint(item["iid"], True)
        # body is one of card's children: wiring it twice would make a tap tick and untick at once
        for w in (holder, card, *card.winfo_children(), *body.winfo_children()):
            self._wire(w, item["iid"])

    def _wire(self, w, iid):
        w.card_iid = iid
        w.bindtags((self.tag,) + w.bindtags())

    # ---- selection -------------------------------------------------------
    def selection(self):
        return tuple(i for i in self.chosen if self.exists(i))

    def selection_set(self, iids):
        iids = [iids] if isinstance(iids, str) else [str(i) for i in iids]
        for i in self.chosen:
            self._paint(i, False)
        self.chosen = [i for i in iids if self.exists(i)][:None if self.multi else 1]
        for i in self.chosen:
            self._paint(i, True)
        self._show_count()

    def select_all(self):
        self.selection_set([item["iid"] for item in self.items])

    def exists(self, iid):
        return any(item["iid"] == str(iid) for item in self.items)

    def select(self, iid):
        """A tap: picks the card, or with multi ticks or unticks it."""
        iid = str(iid)
        if not self.multi:
            self.selection_set([iid])
        elif iid in self.chosen:
            self.selection_set([i for i in self.chosen if i != iid])
        else:
            self.selection_set(self.chosen + [iid])

    def _show_count(self):
        if self.multi:
            n = len(self.chosen)
            self.count_label.config(text=f"{n} selected" if n else "", fg=TEXT)

    def _paint(self, iid, on):
        if iid not in self.cards:
            return
        try:
            self.cards[iid].set_outline(TEAL if on else None)
        except tk.TclError:
            pass

    # ---- touch and mouse -------------------------------------------------
    def _press(self, e):
        self._drag_from, self._last_y, self._dragged = e.y_root, e.y_root, False

    def _drag(self, e):
        if self._drag_from is None:
            return
        if not self._dragged and abs(e.y_root - self._drag_from) < self.app.S(8):
            return  # a tap wobbles a little: only a real move scrolls
        self._dragged = True
        self.canvas.yview_scroll(self._last_y - e.y_root, "units")
        self._last_y = e.y_root

    def _release(self, e):
        iid = getattr(e.widget, "card_iid", None)
        if not self._dragged and not self._opened and iid is not None:
            if self.tap_again_opens and str(iid) in self.chosen:
                self.on_open()
            else:
                self.select(iid)
        self._drag_from, self._opened = None, False

    def _double(self, e):
        iid = getattr(e.widget, "card_iid", None)
        if iid is not None and self.on_open and not self.tap_again_opens:  # the second tap opens it anyway
            self.selection_set([iid])
            self._opened = True  # the second tap's release mustn't untick it again
            self.on_open()

    def _wheel(self, e):
        self.canvas.yview_scroll(int(-e.delta / 120 * self.app.S(60)), "units")


def number_box(w, kind="money"):
    """Marks a box as taking numbers: on a touch screen it gets a number pad, not the keyboard.
    kind: 'money', 'number', 'date', 'phone' or 'pin'."""
    w.numeric = kind
    return w


def add_number_pad(parent, target, decimal=False):
    """A big 0–9 pad for a touch screen. target() gives the box to type into. Returns the pad."""
    pad = tk.Frame(parent, bg=PANEL)
    keys = list("123456789") + (["."] if decimal else [""]) + ["0", "⌫"]
    for i, key in enumerate(keys):
        pad.columnconfigure(i % 3, weight=1, uniform="pad")
        if not key:
            continue
        HoverButton(pad, text=key, font=(FONT, 18, "bold"), padx=0, pady=8, takefocus=0,
                    command=lambda k=key: _number_key(target(), k)).grid(
            row=i // 3, column=i % 3, sticky="nsew", padx=3, pady=3)
    return pad


def _number_key(w, key):
    if w is None:
        return
    w.focus_set()
    if key == "⌫":
        backspace_in(w)
    else:
        type_into(w, key)


def enable_drag_scroll(app):
    """Lists scroll when dragged with a finger (or the mouse), a row at a time. A tap still just
    selects: the list only moves once the finger has gone a row's height."""
    def row_height(tree):
        style = tree.cget("style") or "Treeview"
        try:
            return max(8, int(ttk.Style(tree).lookup(style, "rowheight") or 20))
        except (tk.TclError, ValueError):
            return 20

    def start(e):
        # dragging a heading or column edge resizes columns, as before
        on_rows = e.widget.identify_region(e.x, e.y) not in ("heading", "separator")
        e.widget._drag = [e.y, 0] if on_rows else None

    def move(e):
        drag = getattr(e.widget, "_drag", None)
        if drag is None:
            return
        drag[1] += e.y - drag[0]
        drag[0] = e.y
        rh = row_height(e.widget)
        while abs(drag[1]) >= rh:
            step = -1 if drag[1] > 0 else 1  # finger moves down: show earlier rows
            e.widget.yview_scroll(step, "units")
            drag[1] += rh * step

    app.bind_class("Treeview", "<ButtonPress-1>", start, add="+")
    app.bind_class("Treeview", "<B1-Motion>", move, add="+")


# --------------------------------------------------------------------------
# Dialogs
# --------------------------------------------------------------------------

class Dialog(tk.Toplevel):
    """Dark modal dialog base. Call show() to block until closed."""

    def __init__(self, parent, title, resizable=False):
        super().__init__(parent)
        self.parent = parent
        self.result = None
        self.withdraw()
        self.title(title)
        self.configure(bg=PANEL)
        self.resizable(resizable, resizable)
        self.transient(parent)
        self.protocol("WM_DELETE_WINDOW", self.cancel)
        self.bind("<Escape>", lambda e: self.cancel())
        self.body = tk.Frame(self, bg=PANEL)
        self.body.pack(fill="both", expand=True, padx=26, pady=22)
        self._initial_focus = None

    def heading(self, text, sub=None):
        tk.Label(self.body, text=text, font=(FONT, 15, "bold"), fg=TEXT, bg=PANEL,
                 anchor="w", justify="left").pack(fill="x")
        if sub:
            lab = tk.Label(self.body, text=sub, font=(FONT, 10), fg=MUTED, bg=PANEL, anchor="w",
                           justify="left", wraplength=420)
            lab.pack(fill="x", pady=(2, 0))
            # wrap at the window's width, so a wide window doesn't break the line after a few words
            lab.bind("<Configure>", lambda e: lab.config(wraplength=max(300, e.width - 4)))

    def label(self, text, top=14):
        tk.Label(self.body, text=text, font=(FONT, 10, "bold"), fg=MUTED, bg=PANEL,
                 anchor="w").pack(fill="x", pady=(top, 4))

    def button_row(self, confirm_text, confirm_bg=None, confirm_hover=None, cancel_text="Cancel"):
        confirm_bg, confirm_hover = confirm_bg or TEAL, confirm_hover or TEAL_HOVER
        row = tk.Frame(self.body, bg=PANEL)
        row.pack(fill="x", pady=(18, 0))
        HoverButton(row, text=confirm_text, bg=confirm_bg, hover=confirm_hover,
                    command=self.confirm).pack(side="right")
        if cancel_text:
            HoverButton(row, text=cancel_text, command=self.cancel).pack(side="right", padx=(0, 8))
        self.bind("<Return>", self._on_return)
        return row

    def _entries(self, root=None):
        root = root or self.body
        out = []
        for w in root.winfo_children():
            if isinstance(w, tk.Entry) and not getattr(w, "is_denom", False) and not getattr(w, "optional_entry", False):
                try:
                    if w.winfo_ismapped() and str(w.cget("state")) == "normal":
                        out.append(w)
                except tk.TclError:
                    pass
            out.extend(self._entries(w))
        return out

    def _on_return(self, _event=None):
        try:
            focused = self.focus_get()
        except (tk.TclError, KeyError):
            focused = None
        if isinstance(focused, tk.Entry) and not getattr(focused, "is_denom", False):
            entries = self._entries()
            if focused in entries:
                for nxt in entries[entries.index(focused) + 1:]:
                    val = nxt.value() if isinstance(nxt, PlaceholderEntry) else nxt.get().strip()
                    if not val:
                        nxt.focus_set()
                        return "break"
            elif getattr(focused, "optional_entry", False):
                for nxt in entries:
                    val = nxt.value() if isinstance(nxt, PlaceholderEntry) else nxt.get().strip()
                    if not val:
                        nxt.focus_set()
                        return "break"
        self.confirm()

    def show(self):
        center_window(self, self.parent)
        style_title_bar(self)
        self.deiconify()
        self.lift()
        self.grab_set()
        (self._initial_focus or self).focus_force()
        self.wait_window()
        return self.result

    def confirm(self):
        self.close()

    def cancel(self):
        self.result = None
        self.close()

    def close(self):
        try:
            self.grab_release()
        except tk.TclError:
            pass
        self.destroy()
        if isinstance(self.parent, tk.Toplevel) and self.parent.winfo_exists():
            self.parent.grab_set()
            self.parent.focus_force()


class PinDialog(Dialog):
    """Asks for a staff PIN (optionally an amount and a reason). result = (staff, reason).
    When amount_label is given, the amount entered is in self.amount_pence.
    allow(staff) can return a reason to refuse that person, e.g. "not a checker".
    cash_due (pence) adds an optional "cash given" box that works out the change: self.given_pence
    and self.change_pence afterwards (None if left empty, i.e. the exact money)."""

    def __init__(self, parent, app, title, heading, lines, admin_only=False, reason_label=None,
                 confirm_text="Confirm", confirm_bg=None, confirm_hover=None, amount_label=None,
                 allow=None, reason_value="", cash_due=None, amount_max=None, amount_max_text=None,
                 check_label=None, check_default=False):
        super().__init__(parent, title)
        self.amount_max, self.amount_max_text = amount_max, amount_max_text
        confirm_bg, confirm_hover = confirm_bg or GREEN, confirm_hover or GREEN_HOVER
        self.app = app
        self.admin_only = admin_only
        self.allow = allow
        self.attempts = 0
        self.locked_out = False
        self.heading(heading)
        box = tk.Frame(self.body, bg=PANEL_2)
        box.pack(fill="x", pady=(12, 0))
        for i, line in enumerate(lines):
            tk.Label(box, text=line, font=(FONT, 11, "bold" if i == 0 else "normal"),
                     fg=TEXT if i == 0 else MUTED, bg=PANEL_2, anchor="w", justify="left",
                     wraplength=380).pack(fill="x", padx=14, pady=(10 if i == 0 else 0, 0))
        tk.Frame(box, bg=PANEL_2, height=10).pack()
        self.amount = None
        self.amount_pence = None
        if amount_label:
            self.label(amount_label)
            self.amount = tk.Entry(self.body, width=12, **entry_opts(font=(FONT, 16)))
            self.amount.pack(fill="x", ipady=3)
        self.cash_due = cash_due
        self.given = None
        self.given_pence = self.change_pence = None
        if cash_due is not None:
            self.label("Cash given (£)  ·  leave empty if it's the exact money")
            row = tk.Frame(self.body, bg=PANEL)
            row.pack(fill="x")
            self.given_var = tk.StringVar()
            self.given = tk.Entry(row, width=8, textvariable=self.given_var, **entry_opts(font=(FONT, 16)))
            self.given.optional_entry = True
            self.given.pack(side="left", fill="x", expand=True, ipady=3)
            for pounds in (5, 10, 20, 50):
                if pounds * 100 > cash_due:
                    HoverButton(row, text=f"£{pounds}", font=(FONT, 12, "bold"),
                                command=lambda p=pounds: self.given_var.set(str(p))).pack(side="left", padx=(6, 0))
            self.change_label = tk.Label(self.body, text="", font=(FONT, 16, "bold"), fg=MUTED, bg=PANEL,
                                         anchor="w")
            self.change_label.pack(fill="x", pady=(6, 0))
            self.given_var.trace_add("write", lambda *a: self._show_change())
        self.reason = None
        if reason_label:
            self.label(reason_label)
            self.reason = tk.Entry(self.body, width=40, **entry_opts())
            self.reason.insert(0, reason_value)
            self.reason.pack(fill="x", ipady=5)
        self.check_var = tk.BooleanVar(value=bool(check_default))
        self.checked = bool(check_default)
        if check_label:
            CheckBox(self.body, text=check_label, variable=self.check_var, font=(FONT, 11), fg=TEXT,
                     bg=PANEL, selectcolor=PANEL_2, activebackground=PANEL, activeforeground=TEXT,
                     anchor="w", bd=0, highlightthickness=0).pack(fill="x", pady=(12, 0))
        self.label("Admin PIN" if admin_only else "Staff PIN")
        vcmd = (self.register(lambda p: p == "" or (p.isdigit() and len(p) <= 8)), "%P")
        self.pin = tk.Entry(self.body, show="•", width=10, justify="center", validate="key",
                            validatecommand=vcmd, **entry_opts(font=(FONT, 20)))
        self.pin.pack(fill="x", ipady=4)
        if TOUCH:  # the pad types into whichever number box was last tapped
            numeric = [w for w in (self.amount, self.given, self.pin) if w is not None]
            self.number_box = self.amount or self.pin  # cash given is optional: start on the PIN
            for w in numeric:
                w.numpad = True  # no on-screen keyboard for these: the pad is here
                w.bind("<FocusIn>", lambda e, w=w: setattr(self, "number_box", w), add="+")
            add_number_pad(self.body, lambda: self.number_box,
                           decimal=len(numeric) > 1).pack(fill="x", pady=(10, 0))
        self.error = tk.Label(self.body, text="", font=(FONT, 10), fg=RED, bg=PANEL, anchor="w",
                              justify="left", wraplength=380)
        self.error.pack(fill="x", pady=(6, 0))
        self.button_row(confirm_text, confirm_bg, confirm_hover)
        self._initial_focus = next(w for w in (self.amount, self.given, self.reason, self.pin) if w is not None)
        if TOUCH:  # the cursor starts where the pad types
            self._initial_focus = self.number_box

    def _show_change(self):
        given = parse_pence(self.given_var.get())
        if not self.given_var.get().strip():
            self.change_label.config(text="", fg=MUTED)
        elif given is None:
            self.change_label.config(text="Enter an amount, e.g. 50", fg=RED)
        elif given < self.cash_due:
            self.change_label.config(text=f"Not enough: {fmt_money(self.cash_due - given)} short", fg=RED)
        else:
            self.change_label.config(text=f"Change to give: {fmt_money(given - self.cash_due)}", fg=GREEN)

    def confirm(self):
        if self.given is not None and self.given_var.get().strip():
            given = parse_pence(self.given_var.get())
            if given is None or given < self.cash_due:
                self.error.config(text=f"Cash given must be at least {fmt_money(self.cash_due)}, "
                                       "or leave it empty for the exact money.")
                self.given.focus_set()
                return
            self.given_pence, self.change_pence = given, given - self.cash_due
        if self.amount is not None:
            pence = parse_pence(self.amount.get())
            if not pence or pence < 0:
                self.error.config(text="Please enter an amount, e.g. 5.00")
                self.amount.focus_set()
                return
            if self.amount_max is not None and pence > self.amount_max:
                self.error.config(text=self.amount_max_text or f"The most allowed is {fmt_money(self.amount_max)}.")
                self.amount.focus_set()
                return
            self.amount_pence = pence
        reason = self.reason.get().strip() if self.reason is not None else ""
        if self.reason is not None and not reason:
            self.error.config(text="Please enter a reason.")
            self.reason.focus_set()
            return
        staff = self.app.find_staff(self.pin.get())
        if staff is None:
            problem = "Incorrect PIN"
        elif self.admin_only and not staff["admin"]:
            problem = "That PIN does not have admin rights"
        elif staff.get("cleaner") and not staff["admin"]:
            problem = "A Cleaner PIN can't be used here"
        else:
            problem = self.allow(staff) if self.allow else None
        if problem is None:
            self.checked = bool(self.check_var.get())
            self.result = (staff, reason)
            self.close()
            return
        self.attempts += 1
        if self.attempts >= MAX_PIN_ATTEMPTS:
            self.locked_out = True
            self.cancel()
            return
        left = MAX_PIN_ATTEMPTS - self.attempts
        self.error.config(text=f"{problem}. {left} attempt{'s' if left != 1 else ''} left.")
        self.pin.delete(0, "end")
        self.pin.focus_set()


def admin_save_path(app, parent, **kw):
    """A Save As box is a small file browser (it can open, rename and delete files, data\\ included),
    so on the front-desk PC only an admin may open one. Returns the path chosen, or ''."""
    dlg = PinDialog(parent, app, "Export", "Save to a file", ["An admin PIN is needed to save files."],
                    admin_only=True, confirm_text="Continue", confirm_bg=TEAL, confirm_hover=TEAL_HOVER)
    if not dlg.show():
        app._pin_locked_out(dlg)
        return ""
    return filedialog.asksaveasfilename(parent=parent, **kw)


DENOMINATIONS = [
    ("£50", 5000), ("£20", 2000), ("£10", 1000), ("£5", 500),
    ("£2", 200), ("£1", 100), ("50p", 50), ("20p", 20),
    ("10p", 10), ("5p", 5), ("2p", 2), ("1p", 1),
]


def add_denomination_counter(parent, target_var):
    """Collapsible 'Count notes & coins ▾' breakdown that sums quantities into target_var."""
    holder = tk.Frame(parent, bg=PANEL)
    holder.pack(fill="x", pady=(6, 0))
    top_row = tk.Frame(holder, bg=PANEL)
    top_row.pack(fill="x")
    panel = tk.Frame(holder, bg=PANEL_2, padx=10, pady=8)
    qty_vars = []

    def recalc(*_):
        if not any(v.get().strip() for v, _ in qty_vars):
            return
        total_pence = 0
        for v, pence in qty_vars:
            q = parse_int(v.get(), default=0)
            if q > 0:
                total_pence += q * pence
        target_var.set(csv_money(total_pence))

    def clear_counts():
        for v, _ in qty_vars:
            v.set("")
        target_var.set("")

    for i, (label, pence) in enumerate(DENOMINATIONS):
        r, c = divmod(i, 4)
        panel.columnconfigure(c, weight=1, uniform="denom")
        cell = tk.Frame(panel, bg=PANEL_2)
        cell.grid(row=r, column=c, sticky="ew", padx=4, pady=3)
        tk.Label(cell, text=label, font=(FONT, 9, "bold"), fg=MUTED, bg=PANEL_2,
                 width=4, anchor="e").pack(side="left", padx=(0, 4))
        v = tk.StringVar()
        v.trace_add("write", recalc)
        e = number_box(tk.Entry(cell, textvariable=v, width=5, justify="right", **entry_opts(bg=PANEL)), "number")
        e.is_denom = True
        e.pack(side="left", fill="x", expand=True, ipady=2)
        qty_vars.append((v, pence))

    clear_btn = HoverButton(top_row, text="Clear counts", font=(FONT, 9), padx=8, pady=2,
                            takefocus=0, command=clear_counts)

    def toggle():
        if panel.winfo_ismapped():
            panel.pack_forget()
            clear_btn.pack_forget()
            btn.config(text="Count notes & coins ▾")
        else:
            panel.pack(fill="x", pady=(6, 0))
            clear_btn.pack(side="right")
            btn.config(text="Count notes & coins ▴")
            first_entry = panel.winfo_children()[0].winfo_children()[1]
            first_entry.focus_set()

    btn = HoverButton(top_row, text="Count notes & coins ▾", font=(FONT, 9, "bold"),
                      padx=10, pady=3, takefocus=0, command=toggle)
    btn.pack(side="left")
    return holder


class FieldsDialog(Dialog):
    """Small form. fields: dicts with key, label, kind, value. kind: 'text', 'pin' or 'check', or
    'money', 'number', 'date' or 'phone' (a text box that gets the number pad on a touch screen)."""

    def __init__(self, parent, title, heading, fields, validate=None, confirm_text="Save", sub=None,
                 build_extra=None):
        super().__init__(parent, title)
        self.validate = validate
        self.fields = fields
        self.vars = {}
        self.heading(heading, sub)
        pin_vcmd = (self.register(lambda p: p == "" or (p.isdigit() and len(p) <= 8)), "%P")
        for f in fields:
            kind = f.get("kind", "text")
            if kind == "check":
                var = tk.BooleanVar(value=bool(f.get("value")))
                CheckBox(self.body, text=f["label"], variable=var, font=(FONT, 11), fg=TEXT,
                               bg=PANEL, selectcolor=PANEL_2, activebackground=PANEL,
                               activeforeground=TEXT, anchor="w", bd=0,
                               highlightthickness=0).pack(fill="x", pady=(14, 0))
            else:
                var = tk.StringVar(value=f.get("value", ""))
                self.label(f["label"])
                extra = dict(show="•", validate="key", validatecommand=pin_vcmd) if kind == "pin" else {}
                entry = tk.Entry(self.body, textvariable=var, width=36, **extra, **entry_opts())
                entry.pack(fill="x", ipady=5)
                if kind in ("pin", "money", "number", "date", "phone"):
                    number_box(entry, kind)
                if f.get("denom"):
                    add_denomination_counter(self.body, var)
                if self._initial_focus is None:
                    self._initial_focus = entry
            self.vars[f["key"]] = var
        if build_extra is not None:
            build_extra(self, self.body, self.vars)
        self.error = tk.Label(self.body, text="", font=(FONT, 10), fg=RED, bg=PANEL, anchor="w",
                              justify="left", wraplength=380)
        self.error.pack(fill="x", pady=(8, 0))
        self.button_row(confirm_text)

    def confirm(self):
        values = {}
        for key, var in self.vars.items():
            v = var.get()
            values[key] = v.strip() if isinstance(v, str) else v
        if self.validate:
            problem = self.validate(values)
            if problem:
                self.error.config(text=problem)
                return
        self.result = values
        self.close()


def clean_shop(text):
    """A shop name safe to keep in the log's receipt list, which is split on commas."""
    return re.sub(r"\s*[,;]\s*", " - ", text).strip(" -")


def days_waiting(rec, today=None):
    return ((today or date.today()) - rec["dt"].date()).days


def waiting_text(days):
    return "taken today" if days <= 0 else "taken yesterday" if days == 1 else f"waiting {days} days"


def past_shops(records):
    """Shops named on earlier receipts, most used first (spelled as last written)."""
    import insights
    counts, spelling = {}, {}
    for r in records:
        if r["type"] == TYPE_PETTY_SETTLE:
            for shop, _ in insights.settle_receipts(r["notes"]):
                key = shop.strip().lower()
                if key:
                    counts[key] = counts.get(key, 0) + 1
                    spelling[key] = shop.strip()
    return [spelling[k] for k in sorted(counts, key=lambda k: -counts[k])]


class PhotoPreview(Dialog):
    """A receipt scan full size. result = "retake", "remove" or None (keep it)."""

    def __init__(self, parent, photo):
        super().__init__(parent, "Receipt photo")
        self.heading("Receipt photo", "Check you can read the shop and the total.")
        img = photo.copy()
        img.thumbnail((640, 560))
        self._img = ImageTk.PhotoImage(img)
        tk.Label(self.body, image=self._img, bg=PANEL_2, bd=0).pack(pady=(12, 0))
        row = tk.Frame(self.body, bg=PANEL)
        row.pack(fill="x", pady=(18, 0))
        HoverButton(row, text="Keep", bg="primary", command=self.cancel).pack(side="right")
        HoverButton(row, text="Retake", command=lambda: self.pick("retake")).pack(side="right", padx=(0, 8))
        HoverButton(row, text="Remove photo", bg="danger",
                    command=lambda: self.pick("remove")).pack(side="right", padx=(0, 8))

    def pick(self, what):
        self.result = what
        self.close()


class HandInDialog(Dialog):
    """Handing in petty cash receipts, all on one screen: which petty cash it's for (cards showing
    how long each has waited), one line per shop receipt (where from, amount, an optional photo)
    with shops used before offered as you type, and the change worked out as you go.
    result = (petty cash record, [{"shop", "pence", "photo"}])."""

    def __init__(self, parent, app, waiting, picked=None):
        super().__init__(parent, "Hand in receipt")
        import uikit
        self.app, self.S = app, app.S
        S = self.S
        self.rec = None
        self.heading("Hand in receipt")
        self.label("Which petty cash is it for?" if len(waiting) > 1 else "Petty cash")
        grid = tk.Frame(self.body, bg=PANEL)
        grid.pack(fill="x")
        cols = 1 if len(waiting) == 1 else 2
        grid.columnconfigure(tuple(range(cols)), weight=1, uniform="petty")
        self.cards = {}
        today = date.today()
        for i, rec in enumerate(waiting):
            days = days_waiting(rec, today)
            late = days >= 2
            card = uikit.Card(grid, app, fill=PANEL_2, radius=12, pad=10, shadow=False,
                              left=AMBER if late else PURPLE, on_click=lambda r=rec: self.pick(r))
            card.grid(row=i // cols, column=i % cols, sticky="nsew",
                      padx=(0 if i % cols == 0 else S(4), 0 if i % cols == cols - 1 else S(4)), pady=(0, S(8)))
            top = tk.Frame(card.inner, bg=PANEL_2)
            top.pack(fill="x")
            tk.Label(top, text=f"#{rec['receipt']}   {fmt_money(-rec['total'])}", font=(FONT, 13, "bold"),
                     fg=TEXT, bg=PANEL_2).pack(side="left")
            tk.Label(top, text=waiting_text(days), font=(FONT, 9, "bold"), fg=AMBER if late else MUTED,
                     bg=mix(PANEL_2, AMBER, 0.16) if late else PANEL_2, padx=6 if late else 0,
                     pady=1).pack(side="right")
            tk.Label(card.inner, text=rec["notes"], font=(FONT, 10), fg=TEXT, bg=PANEL_2, anchor="w",
                     justify="left", wraplength=S(250 if cols == 2 else 520)).pack(fill="x", pady=(S(2), 0))
            tk.Label(card.inner, text=f"Taken by {rec['staff']} · {day_text(rec['dt'])} {rec['dt']:%H:%M}", font=(FONT, 9),
                     fg=MUTED, bg=PANEL_2, anchor="w").pack(fill="x")
            self.cards[rec["receipt"]] = card.finish()

        self.label("Receipts")
        self.rows_frame = tk.Frame(self.body, bg=PANEL)
        self.rows_frame.pack(fill="x")
        self.rows = []
        self.shops = past_shops(app.records)
        self.shop_target = None
        self.chips = tk.Frame(self.body, bg=PANEL)
        self.chips.pack(fill="x")
        HoverButton(self.body, text="+  Add another receipt", font=(FONT, 10, "bold"), padx=10, pady=4,
                    command=self.add_row).pack(anchor="w", pady=(S(6), 0))

        box = uikit.Card(self.body, app, fill=PANEL_2, radius=14, pad=14, shadow=False)
        box.pack(fill="x", pady=(S(16), 0))
        self.summary = tk.Label(box.inner, text="", font=uikit.display_font(self, 20, "semibold"), fg=MUTED,
                                bg=PANEL_2, anchor="w", justify="left")
        self.summary.pack(fill="x")
        self.summary_sub = tk.Label(box.inner, text="", font=(FONT, 10), fg=MUTED, bg=PANEL_2, anchor="w",
                                    justify="left", wraplength=S(520))
        self.summary_sub.pack(fill="x")
        self.error = tk.Label(self.body, text="", font=(FONT, 10), fg=RED, bg=PANEL, anchor="w",
                              justify="left", wraplength=S(520))
        self.error.pack(fill="x", pady=(6, 0))
        self.button_row("Next", PURPLE, PURPLE_HOVER)
        self.add_row()
        start = next((r for r in waiting if picked and r["receipt"] == picked["receipt"]), None)
        if start is None and len(waiting) == 1:
            start = waiting[0]
        if start is not None:
            self.pick(start)
        else:
            self.update_summary()
        self._initial_focus = self.rows[0]["shop"]

    # ---- which petty cash
    def pick(self, rec):
        self.rec = rec
        for receipt, card in self.cards.items():
            card.set_outline(TEAL if receipt == rec["receipt"] else None)
        self.error.config(text="")
        self.update_summary()

    # ---- receipt lines
    def add_row(self):
        frame = tk.Frame(self.rows_frame, bg=PANEL)
        frame.pack(fill="x", pady=(0, 6))
        row = {"frame": frame, "photo": None, "thumb": None}
        row["shop"] = PlaceholderEntry(frame, "Where from? e.g. Tesco", width=24)
        row["shop"].pack(side="left", fill="x", expand=True, ipady=5)
        row["shop"].bind("<FocusIn>", lambda e: self.show_shops(row), add="+")
        row["shop"].bind("<KeyRelease>", lambda e: self.show_shops(row), add="+")
        row["amount"] = number_box(PlaceholderEntry(frame, "£ amount", width=9))
        row["amount"].pack(side="left", padx=(6, 0), ipady=5)
        row["amount"].bind("<KeyRelease>", lambda e: self.update_summary(), add="+")
        row["photo_btn"] = HoverButton(frame, text="📷 Scan", font=(FONT, 10, "bold"), padx=10, pady=4,
                                       command=lambda: self.photo_clicked(row))
        row["photo_btn"].pack(side="left", padx=(6, 0))
        row["file_btn"] = HoverButton(frame, text="📎 File", font=(FONT, 10, "bold"), padx=10, pady=4,
                                      command=lambda: self.attach_file(row))
        row["file_btn"].pack(side="left", padx=(6, 0))
        HoverButton(frame, text="✕", font=(FONT, 10, "bold"), padx=8, pady=4,
                    command=lambda: self.remove_row(row)).pack(side="left", padx=(6, 0))
        self.rows.append(row)
        if len(self.rows) > 1:
            row["shop"].focus_set()
        self.update_summary()

    def remove_row(self, row):
        if len(self.rows) == 1:
            return
        row["frame"].destroy()
        self.rows.remove(row)
        if self.shop_target is row:
            self.shop_target = None
            self._clear_chips()
        self.update_summary()

    # ---- shops used before, offered as chips under the lines
    def _clear_chips(self):
        for w in self.chips.winfo_children():
            w.destroy()

    def show_shops(self, row):
        self.shop_target = row
        self._clear_chips()
        typed = row["shop"].value().lower()
        matches = [s for s in self.shops if typed in s.lower() and s.lower() != typed][:6]
        if not matches:
            return
        tk.Label(self.chips, text="Used before:", font=(FONT, 9), fg=MUTED, bg=PANEL).pack(side="left",
                                                                                          pady=(2, 4))
        for shop in matches:
            HoverButton(self.chips, text=shop, font=(FONT, 9, "bold"), padx=10, pady=3, takefocus=0,
                        command=lambda s=shop: self.use_shop(s)).pack(side="left", padx=(6, 0), pady=(2, 4))

    def use_shop(self, shop):
        row = self.shop_target
        if row is None or row not in self.rows:
            return
        row["shop"].set(shop)
        self._clear_chips()
        row["amount"].focus_set()

    # ---- photos: a thumbnail on the line once scanned; tap it to look, retake or remove
    def photo_clicked(self, row):
        if row["photo"] is None:
            self.take_photo(row)
            return
        what = PhotoPreview(self, row["photo"]).show()
        if what == "retake":
            self.take_photo(row)
        elif what == "remove":
            self.set_photo(row, None)

    def take_photo(self, row):
        photo = CameraDialog(self).show()
        if photo is not None:
            self.set_photo(row, photo)

    def attach_file(self, row):
        if Image is None:
            messagebox.showwarning("Receipt photo", "Image support (Pillow) is not available.", parent=self)
            return
        path = filedialog.askopenfilename(
            parent=self,
            title="Attach receipt image",
            filetypes=[("Image files", "*.jpg *.jpeg *.png *.bmp *.webp")],
        )
        if not path:
            return
        try:
            with Image.open(path) as im:
                photo = im.convert("RGB")
                photo.thumbnail((1600, 1600))
        except Exception as e:
            messagebox.showwarning("Receipt photo", f"Could not open that image file:\n\n{e}", parent=self)
            return
        self.set_photo(row, photo)

    def set_photo(self, row, photo):
        row["photo"] = photo
        btn = row["photo_btn"]
        if photo is None:
            row["thumb"] = None
            btn.config(image="", text="📷 Scan", compound="none")
            btn.set_colors(GREY_BTN, GREY_HOVER, TEXT)
            return
        thumb = photo.convert("RGB")
        h = self.S(26)
        thumb.thumbnail((h * 3, h))
        row["thumb"] = ImageTk.PhotoImage(thumb)
        btn.config(image=row["thumb"], text=" ✓", compound="left")
        btn.set_colors(GREEN, GREEN_HOVER, "#ffffff")

    # ---- the running total
    def update_summary(self):
        amounts = [parse_pence(r["amount"].value()) for r in self.rows]
        spent = sum(p for p in amounts if p and p > 0)
        if self.rec is None:
            self.summary.config(text="Pick the petty cash above", fg=MUTED)
            self.summary_sub.config(text=f"Spent so far {fmt_money(spent)}" if spent else "")
            return
        taken = -self.rec["total"]
        back = taken - spent
        of = f"Spent {fmt_money(spent)} of {fmt_money(taken)} taken"
        if not spent:
            self.summary.config(text="Enter the amount on each receipt", fg=MUTED)
            self.summary_sub.config(text=f"Write #{self.rec['receipt']} on each receipt and keep them with the "
                                         "petty cash receipts.")
        elif back > 0:
            self.summary.config(text=f"Put {fmt_money(back)} change back", fg=GREEN)
            self.summary_sub.config(text=of)
        elif back == 0:
            self.summary.config(text="No change to put back", fg=GREEN)
            self.summary_sub.config(text=of)
        else:
            self.summary.config(text=f"Pay {fmt_money(-back)} to {self.rec['staff']}", fg=AMBER)
            self.summary_sub.config(text=f"{of} · the extra is paid from the drawer")

    def confirm(self):
        if self.rec is None:
            self.error.config(text="Tap the petty cash these receipts are for.")
            return
        out = []
        for n, r in enumerate(self.rows, 1):
            shop, text = clean_shop(r["shop"].value()), r["amount"].value()
            if not shop and not text and r["photo"] is None and len(self.rows) > 1:
                continue  # an extra line left empty
            pence = parse_pence(text)
            if not shop:
                self.error.config(text=f"Receipt {n}: where is it from?")
                r["shop"].focus_set()
                return
            if not pence or pence < 0:
                self.error.config(text=f"Receipt {n}: enter the amount on the receipt, e.g. 12.50")
                r["amount"].focus_set()
                return
            out.append({"shop": shop, "pence": pence, "photo": r["photo"]})
        self.result = (self.rec, out)
        self.close()


RECEIPT_GUIDE = (0.32, 0.03, 0.68, 0.97)  # the box the receipt is held in: left, top, right, bottom (of the frame)


def guide_box(width, height):
    left, top, right, bottom = RECEIPT_GUIDE
    return int(width * left), int(height * top), int(width * right), int(height * bottom)


def scan_receipt(cv2, frame):
    """Turns a camera frame into a scan of the receipt: only what's inside the guide box is kept
    (never the person holding it), the receipt's edges are found and straightened if they can be,
    and shadows are flattened so the paper is white. Returns (greyscale PIL Image, edges found)."""
    import numpy as np  # comes with cv2
    x0, y0, x1, y1 = guide_box(frame.shape[1], frame.shape[0])
    grey = cv2.cvtColor(frame[y0:y1, x0:x1], cv2.COLOR_BGR2GRAY)
    corners = find_receipt(cv2, np, grey)
    if corners is not None:
        s, d = corners.sum(axis=1), np.diff(corners, axis=1).ravel()
        tl, br, tr, bl = corners[s.argmin()], corners[s.argmax()], corners[d.argmin()], corners[d.argmax()]
        width = int(max(np.linalg.norm(tr - tl), np.linalg.norm(br - bl)))
        height = int(max(np.linalg.norm(bl - tl), np.linalg.norm(br - tr)))
        target = np.array([[0, 0], [width - 1, 0], [width - 1, height - 1], [0, height - 1]], dtype="float32")
        grey = cv2.warpPerspective(grey, cv2.getPerspectiveTransform(np.array([tl, tr, br, bl]), target),
                                   (width, height))
    background = cv2.medianBlur(cv2.dilate(grey, np.ones((7, 7), np.uint8)), 21)
    return Image.fromarray(cv2.divide(grey, background, scale=255)), corners is not None


def find_receipt(cv2, np, grey):
    """The receipt's four corners in the picture, or None if no clear receipt-shaped outline is
    found. Looks for its outline, then for bright paper, and only accepts a shape that is mostly
    a filled rectangle covering a good part of the box."""
    blur = cv2.GaussianBlur(grey, (5, 5), 0)
    outline = cv2.morphologyEx(cv2.Canny(blur, 40, 120), cv2.MORPH_CLOSE, np.ones((9, 9), np.uint8))
    paper = cv2.threshold(blur, 0, 255, cv2.THRESH_BINARY + cv2.THRESH_OTSU)[1]
    paper = cv2.morphologyEx(paper, cv2.MORPH_CLOSE, np.ones((25, 25), np.uint8))
    for mask in (outline, paper):
        contours = cv2.findContours(mask, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)[0]
        if not contours:
            continue
        contour = cv2.convexHull(max(contours, key=cv2.contourArea))
        area = cv2.contourArea(contour)
        rect = cv2.minAreaRect(contour)
        (w, h) = rect[1]
        if not 0.2 * grey.size <= area <= 0.97 * grey.size or min(w, h) < 60 or area < 0.85 * w * h:
            continue
        quad = cv2.approxPolyDP(contour, 0.02 * cv2.arcLength(contour, True), True)
        return (quad if len(quad) == 4 else cv2.boxPoints(rect)).reshape(4, 2).astype("float32")
    return None


class CameraDialog(Dialog):
    """Scans a receipt with the PC's camera: a live view with a box to hold the receipt in, and
    only the receipt is kept (see scan_receipt). result = the scan (PIL Image)."""
    PREVIEW = (720, 405)

    def __init__(self, parent):
        super().__init__(parent, "Scan receipt")
        self.cam = self.frame = self.shot = self._job = None
        self.heading("Scan the receipt", "Hold the receipt flat inside the white box, close to the camera, then "
                                         "press Take photo. Only what's inside the box is kept.")
        box = tk.Frame(self.body, bg="#000000", width=self.PREVIEW[0], height=self.PREVIEW[1])
        box.pack(pady=(12, 0))
        box.pack_propagate(False)
        self.view = tk.Label(box, text="Starting the camera…", font=(FONT, 11), fg="#9a9aa5", bg="#000000")
        self.view.pack(fill="both", expand=True)
        self.hint = tk.Label(self.body, text="", font=(FONT, 10), fg=AMBER, bg=PANEL, anchor="w", justify="left",
                             wraplength=self.PREVIEW[0])
        self.hint.pack(fill="x", pady=(6, 0))
        self.dark_frames = 0
        row = tk.Frame(self.body, bg=PANEL)
        row.pack(fill="x", pady=(18, 0))
        HoverButton(row, text="Cancel", command=self.cancel).pack(side="right")
        self.take_btn = HoverButton(row, text="Take photo", bg=TEAL, hover=TEAL_HOVER, fg="#ffffff",
                                    command=self.take)
        self.take_btn.pack(side="right", padx=(0, 8))
        self.use_btn = HoverButton(row, text="Use photo", bg="primary",
                                   command=self.confirm)
        self.bind("<Return>", lambda e: self.confirm() if self.shot is not None else self.take())
        self.after(100, self.start)

    def start(self):
        try:
            import cv2
        except ImportError:
            cv2 = None
        if cv2 is None or Image is None:
            self._fail("The camera can't be used in this version of the app.")
            return
        self.cv2 = cv2
        cam = cv2.VideoCapture(0, cv2.CAP_DSHOW)
        if not cam.isOpened():
            cam.release()
            self._fail("No camera was found, or another program is using it.")
            return
        cam.set(cv2.CAP_PROP_FRAME_WIDTH, 1280)
        cam.set(cv2.CAP_PROP_FRAME_HEIGHT, 720)
        self.cam = cam
        self._tick()

    def _fail(self, problem):
        messagebox.showwarning("Camera", problem + "\n\nYou can still hand in the receipt without a photo.",
                               parent=self)
        self.cancel()

    def _tick(self):
        ok, frame = self.cam.read()
        if ok:
            self.frame = frame
            # dim everything outside the box the receipt goes in
            x0, y0, x1, y1 = guide_box(frame.shape[1], frame.shape[0])
            view = self.cv2.convertScaleAbs(frame, alpha=0.35)
            view[y0:y1, x0:x1] = frame[y0:y1, x0:x1]
            self.cv2.rectangle(view, (x0, y0), (x1, y1), (255, 255, 255), 3)
            self._show(Image.fromarray(self.cv2.cvtColor(view, self.cv2.COLOR_BGR2RGB)))
            # a black picture for a few seconds: the camera is covered or Windows is blocking it
            self.dark_frames = self.dark_frames + 1 if frame.mean() < 8 else 0
            self.hint.config(text="The picture is black. Check the camera's privacy cover or switch is open, and in "
                                  "Windows Settings > Privacy & security > Camera, that desktop apps may use the camera."
                             if self.dark_frames > 75 else "")
        self._job = self.after(40, self._tick)

    def _show(self, image):
        preview = image.copy()
        preview.thumbnail(self.PREVIEW)
        self._preview = ImageTk.PhotoImage(preview)
        self.view.config(image=self._preview, text="")

    def take(self):
        if self.frame is None:
            return
        if self.shot is None:  # freeze the picture
            self.after_cancel(self._job)
            self._job = None
            self.shot = scan_receipt(self.cv2, self.frame)[0]
            self._show(self.shot)
            self.hint.config(text="Can you read the total? If not, press Retake and hold the receipt closer, "
                                  "all of it inside the box.", fg=MUTED)
            self.take_btn.config(text="Retake")
            self.use_btn.pack(side="right", padx=(0, 8))
        else:
            self.shot = None
            self.hint.config(text="", fg=AMBER)
            self.use_btn.pack_forget()
            self.take_btn.config(text="Take photo")
            self._tick()

    def confirm(self):
        if self.shot is not None:
            self.result = self.shot
            self.close()

    def close(self):
        if self._job:
            self.after_cancel(self._job)
            self._job = None
        if self.cam is not None:
            self.cam.release()
            self.cam = None
        super().close()


# --------------------------------------------------------------------------
# Reports window
# --------------------------------------------------------------------------

def is_free_token(r):
    """True for a free token or a void of one. A sale always has a total, so a void that moves
    tokens but no money can only be of a free token."""
    return r["type"] == TYPE_FREE_TOKEN or (r["type"] == TYPE_VOID and r["total"] == 0 and bool(r["wash"] or r["dry"]))


def summarise(records, petty_receipts=frozenset()):
    """Token takings and petty cash are kept apart. petty_receipts is the set of receipt
    numbers that are petty cash (advances and settlements), so voids of them count against
    petty cash, not takings. Change returned on settling reduces petty cash on the day it came back.
    Free tokens are counted on their own ("free"): they aren't sold, so they stay out of everything else.
    by_day values are [washing, dryer, takings, sales, petty cash]."""
    s = {"wash": 0, "dry": 0, "total": 0, "sales": 0, "voids": 0, "nosales": 0, "free": 0,
         "petty": 0, "petty_count": 0, "by_day": {}, "by_flat": {}}
    for r in records:
        if r["type"] == TYPE_NOSALE:
            s["nosales"] += 1
            continue
        if is_free_token(r):
            s["free"] += r["wash"] + r["dry"]  # a void's quantities are negative
            continue
        if r["type"] in (TYPE_ACCEPTED, TYPE_BANKED, TYPE_KEPT, TYPE_COUNT) or r["type"] in STOCK_TYPES:
            continue  # a drawer count or a float kept corrects the cash in the drawer; it isn't takings
        day = s["by_day"].setdefault(r["dt"].date(), [0, 0, 0, 0, 0])
        if r["type"] in (TYPE_PETTY, TYPE_PETTY_SETTLE) or (r["type"] == TYPE_VOID and r["ref"] in petty_receipts):
            s["petty"] -= r["total"]  # advances are negative; change returned and voids positive
            day[4] -= r["total"]
            if r["type"] == TYPE_PETTY:
                s["petty_count"] += 1
            continue
        if r["type"] == TYPE_SALE:
            s["sales"] += 1
        else:
            s["voids"] += 1
        s["wash"] += r["wash"]
        s["dry"] += r["dry"]
        s["total"] += r["total"]
        day[0] += r["wash"]
        day[1] += r["dry"]
        day[2] += r["total"]
        day[3] += 1 if r["type"] == TYPE_SALE else 0
        flat = s["by_flat"].setdefault(r["flat"], {"name": r["name"], "wash": 0, "dry": 0, "total": 0})
        flat["wash"] += r["wash"]
        flat["dry"] += r["dry"]
        flat["total"] += r["total"]
        if r["name"]:
            flat["name"] = r["name"]
    return s


def token_stock(records):
    """Tokens in the office: received, plus count corrections, minus sold or given free, plus voided ones.
    Counted from the first stock entry on, so sales before stock was set up don't count.
    Returns None until there is a stock entry, else {"wash": n, "dry": n}."""
    start = next((r["receipt"] for r in records if r["type"] in STOCK_TYPES), None)
    if start is None:
        return None
    stock = {"wash": 0, "dry": 0}
    for r in records:
        if r["receipt"] < start:
            continue
        if r["type"] in STOCK_TYPES:
            sign = 1
        elif r["type"] in (TYPE_SALE, TYPE_FREE_TOKEN) or (r["type"] == TYPE_VOID and r["ref"] is not None
                                                           and r["ref"] >= start):
            sign = -1  # a void's quantities are negative, so it puts the tokens back
        else:
            continue
        stock["wash"] += sign * r["wash"]
        stock["dry"] += sign * r["dry"]
    return stock


def drawer_expected(records):
    """Cash that should be in the drawer now: what was kept in it at the last banking, plus every
    sale, void, petty cash payment and count correction since."""
    last = max((i for i, r in enumerate(records) if r["type"] == TYPE_BANKED), default=-1)
    return sum(r["total"] for r in records[last + 1:] if r["type"] != TYPE_BANKED)


def petty_advances(records):
    """Every petty cash advance by receipt number, oldest first: {"rec", "settled", "voided"}.
    settled is the settlement row (a voided settlement doesn't count), so an advance is open
    until it is settled with its receipt or voided. Spent = -(rec total + settled total)."""
    voided = {r["ref"] for r in records if r["type"] == TYPE_VOID and r["ref"] is not None}
    out = {r["receipt"]: {"rec": r, "settled": None, "voided": r["receipt"] in voided}
           for r in records if r["type"] == TYPE_PETTY}
    for r in records:
        if r["type"] == TYPE_PETTY_SETTLE and r["ref"] in out and r["receipt"] not in voided:
            out[r["ref"]]["settled"] = r
    return out


def open_advances(records):
    return [a["rec"] for a in petty_advances(records).values() if not a["voided"] and a["settled"] is None]


def petty_photo_path(settle, n):
    return os.path.join(PETTY_PHOTO_DIR, settle["dt"].strftime("%Y"),
                        f"PettyCash_{settle['ref']}_{settle['receipt']}_{n}.jpg")


def petty_photos(settle):
    """The receipt photos saved when this petty cash receipt was handed in."""
    return sorted(glob.glob(petty_photo_path(settle, "*")), key=natural_key)


def bankings(records):
    """Every banking, oldest first, with the transactions it covered (starting with any cash kept
    at the banking before): {"rec", "rows", "expected", "paid", "kept", "counted", "difference", "slip"}.
    kept = cash left in the drawer, from the KEPT IN DRAWER row straight after the BANKED row."""
    out, since = [], []
    for i, r in enumerate(records):
        if r["type"] == TYPE_BANKED:
            expected = sum(x["total"] for x in since)
            nxt = records[i + 1] if i + 1 < len(records) else None
            kept = nxt["total"] if nxt and nxt["type"] == TYPE_KEPT else 0
            counted = -r["total"] + kept
            out.append({"rec": r, "rows": since, "expected": expected, "paid": -r["total"], "kept": kept,
                        "counted": counted, "difference": counted - expected, "slip": banking_slip(r)})
            since = []
        else:
            since.append(r)
    return out


def banking_note(slip, expected, counted, paid):
    diff = counted - expected
    text = f"Slip {slip}" if slip else "No slip ref"
    text += f" · expected {fmt_money(expected)}, counted {fmt_money(counted)}"
    if diff:
        text += f" ({'over' if diff > 0 else 'short'} {fmt_money(abs(diff))})"
    if counted != paid:
        text += f" · banked {fmt_money(paid)}, kept {fmt_money(counted - paid)} in the drawer"
    return text


def banking_slip(rec):
    first = rec["notes"].split(" · ")[0]
    return first[5:] if first.startswith("Slip ") else ""


class ReportsWindow(Dialog):
    def __init__(self, app):
        super().__init__(app, "Reports", resizable=True)
        self.app = app
        self.geometry(f"{app.S(1140)}x{app.S(680)}")
        self.minsize(app.S(1080), app.S(560))
        self.heading("Reports", "Laundry takings, petty cash and banking for the dates you pick. Voids are "
                                "taken off; petty cash is kept apart from takings.")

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
        presets = [
            ("Today", today, today),
            ("This week", today - timedelta(days=today.weekday()), today),
            ("This month", month_start, today),
            ("Last month", last_month_end.replace(day=1), last_month_end),
            ("All time", None, None),
        ]
        for text, start, end in presets:
            HoverButton(bar, text=text, font=(FONT, 9, "bold"), padx=10, pady=4,
                        command=lambda s=start, e=end: self.set_range(s, e)).pack(side="left", padx=2)
        self.from_entry.bind("<Return>", lambda e: self.run())
        self.to_entry.bind("<Return>", lambda e: self.run())

        cards = tk.Frame(self.body, bg=PANEL)
        cards.pack(fill="x", pady=(16, 0))
        self.card_values = {}
        for i, (key, title, accent) in enumerate([
            ("wash", "Washing tokens", TEAL), ("dry", "Dryer tokens", ORANGE),
            ("total", "Takings", GREEN), ("petty", "Petty cash", PURPLE), ("sales", "Sales", MUTED),
            ("voids", "Voids", RED), ("nosales", "No-sale opens", YELLOW), ("free", "Free tokens", ORANGE),
        ]):
            cards.columnconfigure(i, weight=1, uniform="card")
            import uikit
            holder = uikit.Card(cards, self.app, fill=PANEL_2, pad=0, radius=12, shadow=False)
            holder.grid(row=0, column=i, sticky="nsew", padx=(0 if i == 0 else 6, 0))
            card = holder.inner
            tk.Frame(card, bg=accent, height=3).pack(fill="x")
            tk.Label(card, text=title, font=(FONT, 9, "bold"), fg=MUTED, bg=PANEL_2,
                     anchor="w").pack(fill="x", padx=12, pady=(8, 0))
            val = tk.Label(card, text="0", font=(FONT, 17, "bold"), fg=TEXT, bg=PANEL_2, anchor="w")
            val.pack(fill="x", padx=12)
            val.sub = tk.Label(card, text="", font=(FONT, 8), fg=MUTED, bg=PANEL_2, anchor="w")
            val.sub.pack(fill="x", padx=12, pady=(0, 8))
            self.card_values[key] = val

        import insights
        nb = ttk.Notebook(self.body)
        self.charts = insights.LaundryCharts(nb, app, self)
        nb.pack(fill="both", expand=True, pady=(16, 0))
        self.day_tree = self._make_tree(nb, [("date", "Date", 140, "w"), ("wash", "Washing", 100, "e"),
                                             ("dry", "Dryer", 100, "e"), ("sales", "Sales", 100, "e"),
                                             ("total", "Takings", 120, "e"), ("petty", "Petty cash", 110, "e"),
                                             ("net", "Net cash", 110, "e")])
        self.flat_tree = self._make_tree(nb, [("flat", "Flat", 80, "w"), ("name", "Tenant", 240, "w"),
                                              ("wash", "Washing", 100, "e"), ("dry", "Dryer", 100, "e"),
                                              ("total", "Spent", 120, "e")])
        self.petty_tree = self._make_tree(nb, [("receipt", "#", 60, "w"), ("datetime", "Date & time", 140, "w"),
                                               ("amount", "Taken", 90, "e"), ("spent", "Spent", 90, "e"),
                                               ("back", "Change back", 100, "e"), ("notes", "What for", 300, "w"),
                                               ("staff", "Staff", 120, "w"), ("status", "Status", 150, "w")])
        self.petty_tree.tag_configure("voided", foreground=DIM, font=(FONT, 10, "overstrike"))
        self.bank_tree = self._make_tree(nb, [("ref", "Ref", 70, "w"), ("date", "Paid in", 140, "w"),
                                              ("expected", "Should have been", 130, "e"),
                                              ("paid", "Paid in", 110, "e"), ("kept", "Kept in drawer", 120, "e"),
                                              ("diff", "Difference", 110, "e"),
                                              ("slip", "Paying-in ref", 130, "w"), ("staff", "Banked by", 120, "w")])
        self.bank_tree.configure(selectmode="browse")
        self.bank_tree.tag_configure("off", foreground=AMBER)
        self.day_tree.configure(selectmode="browse")
        self.petty_tree.configure(selectmode="browse")
        nb.add(self.charts, text="Charts")
        nb.add(self.day_tree.master, text="By day")
        nb.add(self.flat_tree.master, text="By flat")
        nb.add(self.petty_tree.master, text="Petty cash")
        nb.add(self.bank_tree.master, text="Banking")
        # double-click a row, or (easier with a finger) select it and press the button under the table
        for tree, text, command in (
                (self.day_tree, "Show that day's entries", self._open_day),
                (self.flat_tree, "History for the selected flat", self._open_flat_history),
                (self.petty_tree, "Details for the selected petty cash", self._open_petty),
                (self.bank_tree, "Details for the selected banking", self._open_banking)):
            tree.bind("<Double-1>", command)
            bar = tk.Frame(tree.master, bg=PANEL)
            bar.pack(side="bottom", fill="x", pady=(8, 0), before=tree)
            HoverButton(bar, text=text, font=(FONT, 10, "bold"), command=command).pack(side="left")
            if tree is self.bank_tree:
                HoverButton(bar, text="Banking sheet", font=(FONT, 10, "bold"),
                            command=self.banking_sheet).pack(side="left", padx=6)

        foot = tk.Frame(self.body, bg=PANEL)
        # packed before the tabs, so a short window shrinks the table rather than hiding these buttons
        foot.pack(side="bottom", fill="x", pady=(14, 0), before=nb)
        HoverButton(foot, text="Close", command=self.cancel).pack(side="right")
        menu = tk.Menu(self, tearoff=False, bg=PANEL_2, fg=TEXT, activebackground=TEAL, activeforeground="#ffffff",
                       font=(FONT, 12 if TOUCH else 10), bd=0)
        for text, command in (("Every transaction", self.export_transactions), ("Totals by day", self.export_by_day),
                              ("Totals by flat", self.export_by_flat), ("Petty cash", self.export_petty),
                              ("Banking", self.export_banking)):
            menu.add_command(label=f"  {text}  ", command=command)
        export = HoverButton(foot, text="Export to Excel  ▾", font=(FONT, 10, "bold"))
        export.config(command=lambda: menu.tk_popup(export.winfo_rootx(),
                                                    export.winfo_rooty() - menu.winfo_reqheight()))
        export.pack(side="left")

        self.set_range(month_start, today)

    def _make_tree(self, parent, columns):
        frame = tk.Frame(parent, bg=PANEL)
        tree = ttk.Treeview(frame, columns=[c[0] for c in columns], show="headings", style="Dark.Treeview")
        for key, text, width, anchor in columns:
            tree.heading(key, text=text, anchor=anchor)
            tree.column(key, width=self.app.S(width), anchor=anchor, stretch=True)
        sb = ttk.Scrollbar(frame, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        tree.pack(side="left", fill="both", expand=True)
        tree.tag_configure("odd", background=ROW_B)
        tree.tag_configure("even", background=ROW_A)
        tree.tag_configure("total", font=(FONT, 10, "bold"))
        make_sortable(tree)
        return tree

    def set_range(self, start, end):
        if start is None:
            recs = self.app.records
            start = recs[0]["dt"].date() if recs else date.today()
            end = date.today()
        for entry, d in ((self.from_entry, start), (self.to_entry, end)):
            entry.delete(0, "end")
            entry.insert(0, d.strftime(UI_DATE_FMT))
        self.run()

    def current_range(self):
        start, end = parse_ui_date(self.from_entry.get()), parse_ui_date(self.to_entry.get())
        if start is None or end is None:
            messagebox.showwarning("Reports", "Please enter dates as DD/MM/YYYY.", parent=self)
            return None
        if start > end:
            start, end = end, start
        return start, end

    def run(self):
        rng = self.current_range()
        if rng is None:
            return
        self.range = rng
        start, end = rng
        self.rows = [r for r in self.app.records if start <= r["dt"].date() <= end]
        self.summary = s = summarise(self.rows, self.app.petty_receipts())
        self.card_values["wash"].config(text=str(s["wash"]))
        self.card_values["dry"].config(text=str(s["dry"]))
        self.card_values["total"].config(text=fmt_money(s["total"]))
        self.card_values["petty"].config(text=fmt_money(s["petty"]))
        self.card_values["sales"].config(text=str(s["sales"]))
        self.card_values["voids"].config(text=str(s["voids"]))
        self.card_values["nosales"].config(text=str(s["nosales"]))
        self.card_values["free"].config(text=str(s["free"]))
        # the same number of days just before, for the "▲ 12%" under each figure
        days = (end - start).days + 1
        p_start, p_end = start - timedelta(days=days), start - timedelta(days=1)
        prev_rows = [r for r in self.app.records if p_start <= r["dt"].date() <= p_end]
        prev = summarise(prev_rows, self.app.petty_receipts()) if prev_rows else None
        import insights
        for key, label in self.card_values.items():
            change = insights.pct_change(s[key], prev[key]) if prev else ""
            label.sub.config(text=change.replace("on the period before", "vs before")
                             .replace("same as the period before", "same as before"))
        self.charts.update_data(rows=self.rows, summary=s, range=rng, previous=prev)

        self.day_tree.delete(*self.day_tree.get_children())
        for i, (d, (w, dr, t, n, pc)) in enumerate(sorted(s["by_day"].items(), reverse=True)):
            self.day_tree.insert("", "end", values=(d.strftime("%a %d/%m/%Y"), w, dr, n, fmt_money(t),
                                                    fmt_money(pc), fmt_money(t - pc)),
                                 tags=("odd" if i % 2 else "even",))

        self.petty_tree.delete(*self.petty_tree.get_children())
        money = lambda p: "" if p is None else fmt_money(p)
        for i, (rec, taken, spent, back, status) in enumerate(reversed(self.petty_rows())):
            self.petty_tree.insert("", "end", values=(rec["receipt"], rec["dt"].strftime("%d/%m/%Y %H:%M"),
                                                      money(taken), money(spent), money(back), rec["notes"],
                                                      rec["staff"], status),
                                   tags=("odd" if i % 2 else "even",) + (("voided",) if status == "Voided" else ()))

        self.bankings = [b for b in bankings(self.app.records) if start <= b["rec"]["dt"].date() <= end]
        self.bank_tree.delete(*self.bank_tree.get_children())
        for i, b in enumerate(reversed(self.bankings)):
            diff = b["difference"]
            self.bank_tree.insert("", "end", iid=str(b["rec"]["receipt"]), values=(
                f"T{b['rec']['receipt']}", b["rec"]["dt"].strftime("%d/%m/%Y %H:%M"), fmt_money(b["expected"]),
                fmt_money(b["paid"]), fmt_money(b["kept"]) if b["kept"] else "—", (f"{'over' if diff > 0 else 'short'} {fmt_money(abs(diff))}" if diff else "—"),
                b["slip"], b["rec"]["staff"]), tags=("odd" if i % 2 else "even",) + (("off",) if diff else ()))

        current_names = {t["flat"]: t["name"] for t in self.app.tenants}
        self.flat_tree.delete(*self.flat_tree.get_children())
        flats = sorted(s["by_flat"].items(), key=lambda kv: natural_key(kv[0]))
        for i, (flat, v) in enumerate(flats):
            name = current_names.get(flat) or v["name"]
            self.flat_tree.insert("", "end", iid=flat, values=(flat, name, v["wash"], v["dry"], fmt_money(v["total"])),
                                  tags=("odd" if i % 2 else "even",))
        for tree in (self.day_tree, self.petty_tree, self.bank_tree, self.flat_tree):
            tree.resort()

    def _picked_row(self, tree, event, what):
        """The row double-clicked, or (from a button) the selected one."""
        if event is not None:
            return tree.identify_row(event.y)
        rows = tree.selection()
        if not rows:
            messagebox.showinfo("Reports", f"Pick {what} first.", parent=self)
            return ""
        return rows[0]

    def _open_flat_history(self, event=None):
        flat = self._picked_row(self.flat_tree, event, "a flat on the By flat tab")
        if flat:
            TenantHistoryWindow(self, self.app, flat).show()

    def _open_petty(self, event=None):
        row = self._picked_row(self.petty_tree, event, "a petty cash advance on the Petty cash tab")
        if row:
            import insights
            insights.EntryDetails(self, self.app, int(self.petty_tree.item(row, "values")[0])).show()

    def _open_banking(self, event=None):
        row = self._picked_row(self.bank_tree, event, "a banking on the Banking tab")
        if row:
            import insights
            insights.EntryDetails(self, self.app, int(row)).show()

    def _open_day(self, event=None):
        row = self._picked_row(self.day_tree, event, "a day on the By day tab")
        if not row:
            return
        d = datetime.strptime(self.day_tree.item(row, "values")[0], "%a %d/%m/%Y").date()
        recs = [r for r in self.rows if r["dt"].date() == d and r["type"] not in STOCK_TYPES + (TYPE_ACCEPTED,)]
        import insights
        insights.EntryListWindow(self, self.app, f"{d:%A %d %B %Y}", "Everything recorded that day, newest "
                                 "first. Tap an entry twice for its details.", recs).show()

    def _ask_path(self, kind):
        start, end = self.range
        name = f"maple_tokens_{kind}_{start:%Y-%m-%d}_to_{end:%Y-%m-%d}.csv"
        return admin_save_path(self.app, self, title="Export to CSV", initialfile=name,
                               defaultextension=".csv", filetypes=[("CSV (Excel)", "*.csv")])

    def _export(self, kind, headers, rows):
        path = self._ask_path(kind)
        if not path:
            return
        try:
            write_csv_export(path, headers, rows)
        except OSError as e:
            messagebox.showerror("Export failed", f"Could not write the file:\n\n{e}", parent=self)
            return
        messagebox.showinfo("Exported", f"Saved {len(rows)} rows to:\n{path}", parent=self)

    def export_transactions(self):
        self._export("transactions", SALES_HEADERS, [record_to_row(r) for r in self.rows])

    def export_by_day(self):
        s = self.summary
        rows = [[d.strftime("%Y-%m-%d"), w, dr, n, csv_money(t), csv_money(pc), csv_money(t - pc)]
                for d, (w, dr, t, n, pc) in sorted(s["by_day"].items())]
        rows.append(["TOTAL", s["wash"], s["dry"], s["sales"], csv_money(s["total"]),
                     csv_money(s["petty"]), csv_money(s["total"] - s["petty"])])
        self._export("by_day", ["Date", "Washing Qty", "Dryer Qty", "Sales", "Takings (£)",
                                "Petty Cash (£)", "Net Cash (£)"], rows)

    def petty_rows(self):
        """Petty cash taken in the range, oldest first: (rec, taken, spent, change back, status).
        Spent and change back are None until the receipt is handed in (they may be dated later)."""
        advances = petty_advances(self.app.records)
        out = []
        for r in self.rows:
            if r["type"] != TYPE_PETTY:
                continue
            a, taken = advances[r["receipt"]], -r["total"]
            settled = a["settled"]
            if a["voided"]:
                out.append((r, taken, None, None, "Voided"))
            elif settled is None:
                out.append((r, taken, None, None, "Open: no receipt yet"))
            else:
                status = f"Receipt in #{settled['receipt']} · {day_text(settled['dt'])}"
                photos = len(petty_photos(settled))
                if photos:
                    status += f" · {photos} photo{'s' if photos != 1 else ''}"
                out.append((r, taken, taken - settled["total"], settled["total"], status))
        return out

    def export_petty(self):
        money = lambda p: "" if p is None else csv_money(p)
        rows = [[rec["receipt"], rec["dt"].strftime(CSV_DATE_FMT), money(taken), money(spent), money(back),
                 rec["notes"], rec["staff"], status] for rec, taken, spent, back, status in self.petty_rows()]
        rows.append(["TOTAL", "", "", "", "", f"net petty cash {csv_money(self.summary['petty'])} after change "
                     "returned and voids", "", ""])
        self._export("petty_cash", ["Receipt No", "Date & Time", "Taken (£)", "Spent (£)", "Change Back (£)",
                                    "What For", "Staff", "Status"], rows)

    def export_banking(self):
        rows = [[f"T{b['rec']['receipt']}", b["rec"]["dt"].strftime(CSV_DATE_FMT), csv_money(b["expected"]),
                 csv_money(b["paid"]), csv_money(b["kept"]), csv_money(b["difference"]), b["slip"], b["rec"]["staff"]]
                for b in self.bankings]
        rows.append(["TOTAL", "", csv_money(sum(b["expected"] for b in self.bankings)),
                     csv_money(sum(b["paid"] for b in self.bankings)), "",
                     csv_money(sum(b["difference"] for b in self.bankings)), "", ""])
        self._export("banking", ["Banking Ref", "Date & Time", "Should Have Been (£)", "Paid In (£)",
                                 "Kept In Drawer (£)", "Difference (£)", "Paying-in Ref", "Banked By"], rows)

    def banking_sheet(self):
        sel = self.bank_tree.selection()
        if not sel:
            messagebox.showinfo("Banking sheet", "Select a banking on the Banking tab first.", parent=self)
            return
        self.app.print_token_banking(int(sel[0]), keep=False, parent=self)

    def export_by_flat(self):
        current_names = {t["flat"]: t["name"] for t in self.app.tenants}
        rows = [[flat, current_names.get(flat) or v["name"], v["wash"], v["dry"], csv_money(v["total"])]
                for flat, v in sorted(self.summary["by_flat"].items(), key=lambda kv: natural_key(kv[0]))]
        rows.append(["TOTAL", "", self.summary["wash"], self.summary["dry"], csv_money(self.summary["total"])])
        self._export("by_flat", ["Flat", "Tenant Name", "Washing Qty", "Dryer Qty", "Spent (£)"], rows)


# --------------------------------------------------------------------------
# Tenant history window
# --------------------------------------------------------------------------

class TenantHistoryWindow(Dialog):
    """Everything bought for one flat. The flat can have had several tenants, so each
    row shows the name recorded at the time."""

    def __init__(self, parent, app, flat):
        super().__init__(parent, f"Flat {flat}", resizable=True)
        self.app = app
        self.flat = flat
        self.geometry(f"{app.S(1140)}x{app.S(620)}")  # wide enough for the table's columns, Notes included
        self.minsize(app.S(820), app.S(480))
        name = app.tenant_name(flat) or "(no name on file)"
        self.heading(f"Flat {flat}  ·  {name}", "All purchases and free tokens for this flat, newest first. Voided "
                                                 "ones are struck through and not counted.")
        self.rows = [r for r in app.records if r["flat"] == flat and r["type"] in (TYPE_SALE, TYPE_VOID, TYPE_FREE_TOKEN)]
        voided = app.voided_receipts()
        s = summarise(self.rows)
        month = date.today().replace(day=1)
        this_month = summarise([r for r in self.rows if r["dt"].date() >= month])
        sales = [r for r in self.rows if r["type"] == TYPE_SALE and r["receipt"] not in voided]
        last = sales[-1]["dt"].strftime("%d/%m/%Y") if sales else "never"

        cards = tk.Frame(self.body, bg=PANEL)
        cards.pack(fill="x", pady=(16, 0))
        for i, (title, value, accent) in enumerate([
            ("Spent (all time)", fmt_money(s["total"]), GREEN), ("This month", fmt_money(this_month["total"]), GREEN),
            ("Washing tokens", str(s["wash"]), TEAL), ("Dryer tokens", str(s["dry"]), ORANGE),
            ("Purchases", str(len(sales)), MUTED), ("Last purchase", last, MUTED),
        ]):
            cards.columnconfigure(i, weight=1, uniform="card")
            import uikit
            holder = uikit.Card(cards, self.app, fill=PANEL_2, pad=0, radius=12, shadow=False)
            holder.grid(row=0, column=i, sticky="nsew", padx=(0 if i == 0 else 6, 0))
            card = holder.inner
            tk.Frame(card, bg=accent, height=3).pack(fill="x")
            tk.Label(card, text=title, font=(FONT, 9, "bold"), fg=MUTED, bg=PANEL_2,
                     anchor="w").pack(fill="x", padx=12, pady=(8, 0))
            tk.Label(card, text=value, font=(FONT, 14, "bold"), fg=TEXT, bg=PANEL_2,
                     anchor="w").pack(fill="x", padx=12, pady=(0, 8))

        frame = tk.Frame(self.body, bg=PANEL)
        frame.pack(fill="both", expand=True, pady=(16, 0))
        columns = [("receipt", "#", 60, "w"), ("datetime", "Date & time", 140, "w"), ("type", "Type", 120, "w"),
                   ("name", "Tenant at the time", 190, "w"), ("wash", "Washing", 80, "e"), ("dry", "Dryer", 70, "e"),
                   ("total", "Total", 90, "e"), ("staff", "Staff", 110, "w"), ("notes", "Notes", 200, "w")]
        tree = ttk.Treeview(frame, columns=[c[0] for c in columns], show="headings", style="Dark.Treeview")
        for key, text, width, anchor in columns:
            tree.heading(key, text=text, anchor=anchor)
            tree.column(key, width=app.S(width), anchor=anchor, stretch=key in ("name", "notes"))
        sb = ttk.Scrollbar(frame, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        tree.pack(side="left", fill="both", expand=True)
        tree.tag_configure("even", background=ROW_A)
        tree.tag_configure("odd", background=ROW_B)
        tree.tag_configure("void", foreground=RED)
        tree.tag_configure("voided", foreground=DIM, font=(FONT, 10, "overstrike"))
        make_sortable(tree)
        tree.bind("<Double-1>", lambda e: self._open(tree, e))
        for i, r in enumerate(reversed(self.rows)):
            is_voided = r["type"] in (TYPE_SALE, TYPE_FREE_TOKEN) and r["receipt"] in voided
            tags = ("odd" if i % 2 else "even",) + (("void",) if r["type"] == TYPE_VOID else
                                                    ("voided",) if is_voided else ())
            tree.insert("", "end", iid=f"{r['receipt']}-{i}", values=(r["receipt"], r["dt"].strftime("%d/%m/%Y %H:%M"),
                                           f"{r['type']} (voided)" if is_voided else r["type"], r["name"], r["wash"],
                                           r["dry"], fmt_money(r["total"]), r["staff"], r["notes"]), tags=tags)
        if not self.rows:
            tk.Label(frame, text="No purchases for this flat yet.", font=(FONT, 11), fg=MUTED,
                     bg=ROW_A).place(relx=0.5, rely=0.5, anchor="center")

        foot = tk.Frame(self.body, bg=PANEL)
        foot.pack(side="bottom", fill="x", pady=(14, 0), before=frame)  # gets its room first: the list gives way and scrolls
        HoverButton(foot, text="Close", command=self.cancel).pack(side="right")
        HoverButton(foot, text="Export to CSV…", font=(FONT, 10, "bold"), command=self.export).pack(side="left")
        HoverButton(foot, text="Details", font=(FONT, 10, "bold"),
                    command=lambda: self._open(tree, None)).pack(side="left", padx=6)

    def _open(self, tree, event):
        row = tree.identify_row(event.y) if event is not None else (tree.selection() or [""])[0]
        if not row:
            if event is None:
                messagebox.showinfo("Details", "Select a purchase first.", parent=self)
            return
        import insights
        insights.EntryDetails(self, self.app, int(row.split("-")[0])).show()

    def export(self):
        path = admin_save_path(self.app, self, title="Export to CSV",
                               initialfile=f"maple_flat_{self.flat}_history.csv",
                               defaultextension=".csv", filetypes=[("CSV (Excel)", "*.csv")])
        if not path:
            return
        try:
            write_csv_export(path, SALES_HEADERS, [record_to_row(r) for r in self.rows])
        except OSError as e:
            messagebox.showerror("Export failed", f"Could not write the file:\n\n{e}", parent=self)
            return
        messagebox.showinfo("Exported", f"Saved {len(self.rows)} rows to:\n{path}", parent=self)


# --------------------------------------------------------------------------
# Token stock window
# --------------------------------------------------------------------------

def parse_count(text):
    """A whole number of tokens, 0 or more, or None."""
    text = str(text).strip()
    return int(text) if text.isdigit() else None


def stock_since_count(records):
    """How token_stock got to its figure: the level at the last count and every movement after it.
    Each of start, received, sold, back (voided sales) and free (net of voids) is {"wash": n, "dry": n},
    so expected = start + received - sold + back - free. since is the last count's record, if any;
    rows are the log entries after it. None until there is a stock entry."""
    first = next((r["receipt"] for r in records if r["type"] in STOCK_TYPES), None)
    if first is None:
        return None
    blank = lambda: {"wash": 0, "dry": 0}
    p = {"since": None, "start": blank(), "received": blank(), "sold": blank(), "back": blank(), "free": blank(),
         "rows": []}
    for r in records:
        if r["receipt"] < first:
            continue
        if r["type"] == TYPE_STOCK_COUNT:
            level = {k: p["start"][k] + p["received"][k] - p["sold"][k] + p["back"][k] - p["free"][k] + r[k]
                     for k in ("wash", "dry")}
            p.update(since=r, start=level, received=blank(), sold=blank(), back=blank(), free=blank(), rows=[])
            continue
        p["rows"].append(r)
        for k in ("wash", "dry"):
            if r["type"] == TYPE_STOCK_IN:
                p["received"][k] += r[k]
            elif r["type"] == TYPE_SALE:
                p["sold"][k] += r[k]
            elif r["type"] == TYPE_FREE_TOKEN:
                p["free"][k] += r[k]
            elif r["type"] == TYPE_VOID and r["ref"] is not None and r["ref"] >= first:
                if is_free_token(r):
                    p["free"][k] += r[k]  # a void's quantities are negative
                else:
                    p["back"][k] -= r[k]
    return p


def count_clues(records, period, diff, prices):
    """What to check when a stock count doesn't match, strongest first. diff and prices are
    {"wash": n, "dry": n}: counted minus expected, and the price in pence. These are leads from the
    log: it can't show what really happened, so the wording stays "if" and "may"."""
    names = {"wash": "washing", "dry": "dryer"}
    short = {k: -diff[k] for k in names if diff[k] < 0}
    over = {k: diff[k] for k in names if diff[k] > 0}
    rows = period["rows"]
    in_period = {r["receipt"] for r in rows}
    strong, clues = [], []

    if diff["wash"] and diff["wash"] == -diff["dry"]:
        strong.append(f"Washing and dryer are out by the same number ({abs(diff['wash'])}) in opposite directions. "
                      "A sale may have been recorded as the wrong type of token, or the two piles mixed up.")

    # cash that came up over or short in the same period, from drawer counts and bankings
    drawer = (sum(r["total"] for r in rows if r["type"] == TYPE_COUNT)
              + sum(b["difference"] for b in bankings(records) if b["rec"]["receipt"] in in_period))
    missing = sum(n * prices[k] for k, n in short.items())
    extra = sum(n * prices[k] for k, n in over.items())
    if drawer > 0 and not over and missing == drawer:
        strong.append(f"The cash came up {fmt_money(drawer)} over since the last count, exactly what the missing "
                      "tokens cost. A sale may have been paid for but not recorded.")
    elif drawer < 0 and not short and extra == -drawer:
        strong.append(f"The cash came up {fmt_money(-drawer)} short since the last count, exactly what the extra "
                      "tokens cost. A sale may have been recorded when nothing was paid or handed over.")
    elif drawer:
        clues.append(f"The cash also came up {fmt_money(abs(drawer))} {'over' if drawer > 0 else 'short'} since the "
                     "last count, though not by the same amount as the tokens.")

    if short:
        for r in rows:
            moved = {k: -r[k] for k in names if r["type"] == TYPE_VOID and r[k] < 0}
            if not any(k in short for k in moved) or r["ref"] is None:
                continue
            what = "Free token" if is_free_token(r) else "Sale"
            text = (f"{what} #{r['ref']} was voided on {day_text(r['dt'])}, which put "
                    f"{describe_items(moved.get('wash', 0), moved.get('dry', 0))} back into stock.")
            if moved == short:
                strong.append(text + " That is exactly the gap: check the tokens really came back.")
            else:
                clues.append(text + " Check they really came back.")
        if "wash" in short:
            clues.append("A free washing token may have been given for a stuck coin without pressing "
                         "Washing token stuck?")
        clues.append("Tokens may have been handed over without being recorded, or a sale recorded for fewer "
                     "tokens than were given.")
        opens = [r for r in rows if r["type"] == TYPE_NOSALE and "count" not in r["notes"].lower()]
        if opens:
            who = sorted({r["staff"] for r in opens})
            clues.append(f"The drawer holding the tokens was opened without a sale {len(opens)} "
                         f"time{'s' if len(opens) != 1 else ''} ({', '.join(who)}). Each one is in the Drawer log "
                         "with its reason.")
    if over:
        clues.append("A delivery may not have been recorded, or recorded for fewer tokens than arrived.")
        clues.append("A sale may have been recorded for more tokens than were handed over.")
        clues.append("Stuck tokens taken back out of a machine and returned to the office would also show as extra.")
    for r in rows:
        if r["type"] == TYPE_STOCK_IN and short:
            clues.append(f"Delivery #{r['receipt']} on {day_text(r['dt'])} was recorded as "
                         f"{describe_items(r['wash'], r['dry'])}. Check that against the delivery note.")
    return (strong + clues)[:6]


class StockMismatchDialog(Dialog):
    """Shown before a stock count that doesn't match is saved: how the expected figure was reached
    and what to check. result = "again" or "record" (None if cancelled); self.note = what was typed."""

    def __init__(self, parent, period, counted, expected, clues, note):
        super().__init__(parent, "Stock count")
        self.note = note
        self.heading("The count doesn't add up", "The app can't be certain what happened, but this is how it reached "
                                                 "its figure and what to check. Nothing is saved yet.")
        table = tk.Frame(self.body, bg=PANEL_2)
        table.pack(fill="x", pady=(12, 0))
        table.columnconfigure(0, weight=1)
        since = period["since"]
        lines = [(f"Last count ({day_text(since['dt'])})" if since else "Starting from", period["start"], ""),
                 ("Received", period["received"], "+"), ("Sold", period["sold"], "−"),
                 ("Voided sales put back", period["back"], "+"), ("Free tokens given", period["free"], "−")]
        shown = [ln for i, ln in enumerate(lines) if i == 0 or any(ln[1].values())]
        diff = {k: counted[k] - expected[k] for k in counted}
        rows = [("", {"wash": "Washing", "dry": "Dryer"}, MUTED, False)]
        rows += [(label, {k: f"{sign}{v[k]}" if v[k] else ("0" if not sign else "") for k in v}, MUTED, False)
                 for label, v, sign in shown]
        rows += [("The app expected", expected, TEXT, True), ("You counted", counted, TEXT, True),
                 ("Difference", {k: f"{v:+d}" if v else "0" for k, v in diff.items()}, AMBER, True)]
        for i, (label, values, color, bold) in enumerate(rows):
            font = (FONT, 10, "bold" if bold or i == 0 else "normal")
            pad = (8 if i == 0 else 0, 8 if i == len(rows) - 1 else 2)
            tk.Label(table, text=label, font=font, fg=color, bg=PANEL_2, anchor="w").grid(
                row=i, column=0, sticky="ew", padx=(14, 8), pady=pad)
            for c, key in enumerate(("wash", "dry"), 1):
                tk.Label(table, text=str(values[key]), font=font, fg=color, bg=PANEL_2, anchor="e", width=9).grid(
                    row=i, column=c, sticky="e", padx=(0, 14 if c == 2 else 0), pady=pad)
        self.label("What to check")
        for text in ["Count the tokens again first, to rule out a miscount."] + clues:
            tk.Label(self.body, text=f"•  {text}", font=(FONT, 10), fg=TEXT, bg=PANEL, anchor="w", justify="left",
                     wraplength=500).pack(fill="x", pady=(0, 3))
        self.label("If you found the cause, note it here (optional)")
        self.note_box = tk.Entry(self.body, width=40, **entry_opts())
        self.note_box.insert(0, note)
        self.note_box.pack(fill="x", ipady=5)
        row = self.button_row("Count again")
        HoverButton(row, text="Record this count", font=(FONT, 10, "bold"),
                    command=self.record).pack(side="left")

    def confirm(self):
        self.result = "again"
        self.close()

    def record(self):
        self.note = self.note_box.get().strip()
        self.result = "record"
        self.close()


class StockWindow(Dialog):
    """Tokens in the office. Deliveries and hand counts go in the sales log (with a PIN like
    everything else); the level is worked out from them and the sales."""

    def __init__(self, app):
        super().__init__(app, "Token stock", resizable=True)
        self.app = app
        self.geometry(f"{app.S(1040)}x{app.S(600)}")
        self.minsize(app.S(760), app.S(480))
        self.heading("Token stock", "Tokens in the office: tokens received, minus tokens sold. Count them now and "
                                    "then; the count corrects the figure and any difference is recorded.")
        cards = tk.Frame(self.body, bg=PANEL)
        cards.pack(fill="x", pady=(16, 0))
        self.cards = {}
        for i, (key, title, accent) in enumerate([("wash", "Washing tokens", TEAL), ("dry", "Dryer tokens", ORANGE),
                                                   ("count", "Last counted", MUTED)]):
            cards.columnconfigure(i, weight=1, uniform="card")
            import uikit
            holder = uikit.Card(cards, self.app, fill=PANEL_2, pad=0, radius=12, shadow=False)
            holder.grid(row=0, column=i, sticky="nsew", padx=(0 if i == 0 else 6, 0))
            card = holder.inner
            bar = tk.Frame(card, bg=accent, height=3)
            bar.pack(fill="x")
            tk.Label(card, text=title, font=(FONT, 9, "bold"), fg=MUTED, bg=PANEL_2,
                     anchor="w").pack(fill="x", padx=12, pady=(8, 0))
            value = tk.Label(card, text="", font=(FONT, 17, "bold"), fg=TEXT, bg=PANEL_2, anchor="w")
            value.pack(fill="x", padx=12)
            sub = tk.Label(card, text="", font=(FONT, 9), fg=MUTED, bg=PANEL_2, anchor="w")
            sub.pack(fill="x", padx=12, pady=(0, 8))
            self.cards[key] = (value, sub, bar, accent)

        foot = tk.Frame(self.body, bg=PANEL)
        foot.pack(side="bottom", fill="x", pady=(14, 0))  # before the table, so the table gives way
        HoverButton(foot, text="Close", command=self.cancel).pack(side="right")
        HoverButton(foot, text="Tokens received…", bg=TEAL, hover=TEAL_HOVER, font=(FONT, 10, "bold"),
                    command=self.received).pack(side="left")
        HoverButton(foot, text="Stock count…", font=(FONT, 10, "bold"),
                    command=self.count).pack(side="left", padx=8)

        frame = tk.Frame(self.body, bg=PANEL)
        frame.pack(fill="both", expand=True, pady=(16, 0))
        columns = [("receipt", "#", 60, "w"), ("datetime", "Date & time", 140, "w"), ("type", "Type", 120, "w"),
                   ("wash", "Washing", 80, "e"), ("dry", "Dryer", 70, "e"), ("staff", "Staff", 110, "w"),
                   ("notes", "Notes", 280, "w")]
        self.tree = ttk.Treeview(frame, columns=[c[0] for c in columns], show="headings", style="Dark.Treeview")
        for key, text, width, anchor in columns:
            self.tree.heading(key, text=text, anchor=anchor)
            self.tree.column(key, width=app.S(width), anchor=anchor, stretch=key == "notes")
        sb = ttk.Scrollbar(frame, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        self.tree.pack(side="left", fill="both", expand=True)
        self.tree.tag_configure("even", background=ROW_A)
        self.tree.tag_configure("odd", background=ROW_B)
        make_sortable(self.tree)
        self.empty_label = tk.Label(frame, text="Stock isn't being tracked yet. Start with a stock count of the "
                                                "tokens in the office.", font=(FONT, 11), fg=MUTED, bg=ROW_A)
        self.fill()

    def fill(self):
        stock = token_stock(self.app.records)
        low = self.app.low_stock_levels()
        for key in ("wash", "dry"):
            value, sub, bar, accent = self.cards[key]
            if stock is None:
                value.config(text="—")
                sub.config(text="Not tracked yet", fg=MUTED)
                continue
            is_low = stock[key] < low[key]
            value.config(text=str(stock[key]))
            sub.config(text=f"Low below {low[key]}" if not is_low else "Low: order more", fg=AMBER if is_low else MUTED)
            bar.config(bg=RED if is_low else accent)
        counts = [r for r in self.app.records if r["type"] == TYPE_STOCK_COUNT]
        value, sub, _, _ = self.cards["count"]
        value.config(text=day_text(counts[-1]["dt"]) if counts else "Never")
        sub.config(text=f"by {counts[-1]['staff']}" if counts else "")

        self.tree.delete(*self.tree.get_children())
        rows = [r for r in self.app.records if r["type"] in STOCK_TYPES]
        for i, r in enumerate(reversed(rows)):
            signed = r["type"] == TYPE_STOCK_COUNT
            self.tree.insert("", "end", values=(
                r["receipt"], r["dt"].strftime("%d/%m/%Y %H:%M"), r["type"].title(),
                f"{r['wash']:+d}" if signed else r["wash"], f"{r['dry']:+d}" if signed else r["dry"],
                r["staff"], r["notes"]), tags=("odd" if i % 2 else "even",))
        self.tree.resort()
        if rows:
            self.empty_label.place_forget()
        else:
            self.empty_label.place(relx=0.5, rely=0.5, anchor="center")

    def _ask_quantities(self, title, heading, sub, note_label, allow_zero):
        def validate(v):
            wash, dry = parse_count(v["wash"]), parse_count(v["dry"])
            if wash is None or dry is None:
                return "Enter whole numbers of tokens, e.g. 200 (0 if none)."
            if not allow_zero and wash + dry == 0:
                return "Enter how many tokens were received."
            return None

        res = FieldsDialog(self, title, heading, [
            {"key": "wash", "label": "Washing tokens", "kind": "number"},
            {"key": "dry", "label": "Dryer tokens", "kind": "number"},
            {"key": "note", "label": note_label},
        ], validate=validate, confirm_text="Next", sub=sub).show()
        if not res:
            return None
        return parse_count(res["wash"]), parse_count(res["dry"]), res["note"]

    def _confirm(self, title, heading, lines, confirm_text, bg, hover):
        dlg = PinDialog(self, self.app, title, heading, lines, confirm_text=confirm_text, confirm_bg=bg,
                        confirm_hover=hover)
        result = dlg.show()
        if not result:
            self.app._pin_locked_out(dlg)
            return None
        return result[0]

    def received(self):
        """The delivery is counted first; the drawer opens once it's recorded, to put the tokens in."""
        res = self._ask_quantities("Tokens received", "Tokens received", "Tokens added to the office's stock.",
                                   "Note (optional), e.g. delivery from the supplier", allow_zero=False)
        if not res:
            return
        wash, dry, note = res
        staff = self._confirm("Tokens received", f"Add {describe_items(wash, dry)}", [
            "Added to the token stock. The drawer then opens so you can put them in.", note or "No note"],
            "Add to stock", TEAL, TEAL_HOVER)
        rec = staff and self.app.record_event(TYPE_STOCK_IN, "", "", wash, dry, 0, staff["name"], notes=note,
                                              parent=self)
        if rec:
            self.fill()
            ok = self.app._open_drawer_after(rec, "token delivery")
            self.app.set_message(f"✓ Stock: {describe_items(wash, dry)} received by {staff['name']}" +
                                 ("" if ok else " (drawer did not open)"), GREEN if ok else YELLOW)

    def count(self):
        """Like Count cash: PIN first, the drawer opens (logged as a no-sale), then the count is typed in."""
        stock = token_stock(self.app.records)
        staff = self._confirm("Stock count", "Count the tokens", [
            "The drawer opens. Count every washing and dryer token in the office, then put them back.",
            "Opening the drawer is recorded in the log with your name."], "Open drawer", ORANGE, ORANGE_HOVER)
        if not staff:
            return
        opened = self.app.record_event(TYPE_NOSALE, "", "", 0, 0, 0, staff["name"],
                                       notes="Opened to count the tokens", parent=self)
        if opened is None:
            return
        self.app._open_drawer_after(opened, "drawer opening")
        sub = ("Count every washing and dryer token in the office." if stock is None else
               f"Count every token in the office. The app expects {stock['wash']} washing and "
               f"{stock['dry']} dryer tokens.")
        while True:
            res = self._ask_quantities("Stock count", "Stock count", sub, "Note (optional)", allow_zero=True)
            if not res:
                self.app.set_message("Stock count cancelled. Nothing changed", MUTED)
                return
            wash, dry, note = res
            if stock is None or (wash, dry) == (stock["wash"], stock["dry"]):
                break
            counted = {"wash": wash, "dry": dry}
            diff = {k: counted[k] - stock[k] for k in counted}
            prices = {"wash": self.app.cfg["price_washing_pence"], "dry": self.app.cfg["price_dryer_pence"]}
            period = stock_since_count(self.app.records)
            dlg = StockMismatchDialog(self, period, counted, stock,
                                      count_clues(self.app.records, period, diff, prices), note)
            choice = dlg.show()
            if choice == "record":
                note = dlg.note
                break
            if choice is None:
                self.app.set_message("Stock count cancelled. Nothing changed", MUTED)
                return
        if stock is None:
            notes = f"Opening count: {wash} washing, {dry} dryer"
            diff_w, diff_d = wash, dry
        else:
            diff_w, diff_d = wash - stock["wash"], dry - stock["dry"]
            notes = f"Counted {wash} washing, {dry} dryer; expected {stock['wash']}, {stock['dry']}"
        if note:
            notes += f". {note}"
        if self.app.record_event(TYPE_STOCK_COUNT, "", "", diff_w, diff_d, 0, staff["name"], notes=notes,
                                 parent=self):
            self.fill()
            off = stock is not None and (diff_w or diff_d)
            self.app.set_message(f"Stock count recorded by {staff['name']}" +
                                 (f": washing {diff_w:+d}, dryer {diff_d:+d} against expected" if off else ""),
                                 YELLOW if off else GREEN)


# --------------------------------------------------------------------------
# Settings window
# --------------------------------------------------------------------------

class SettingsWindow(Dialog):
    def __init__(self, app, admin):
        super().__init__(app, "Settings", resizable=True)
        self.app = app
        self.admin = admin
        self.geometry(f"{app.S(1240)}x{min(app.S(900), self.winfo_screenheight() - app.S(60))}")
        self.minsize(app.S(1180), app.S(560))
        self.heading("Settings", f"Signed in as {admin['name']} (admin)")
        foot = tk.Frame(self.body, bg=PANEL)
        foot.pack(side="bottom", fill="x", pady=(14, 0))  # first, so a short window can't hide Close
        HoverButton(foot, text="Close", command=self.cancel).pack(side="right")
        HoverButton(foot, text="Exit the app", bg="danger", command=self.app.exit_app).pack(side="left")
        nb = ttk.Notebook(self.body)
        nb.pack(fill="both", expand=True, pady=(14, 0))
        rent, keys, cleaner = app.rent_module, app.keys_module, app.cleaner_module
        for text, builder in (("Staff & PINs", self._build_staff), ("General", self._build_general),
                              ("Rent tenants", lambda p: rent.build_tenants_tab(self, p)),
                              ("Receipts", lambda p: rent.build_receipts_tab(self, p)),
                              ("Properties", lambda p: keys.build_properties_tab(self, p)),
                              ("Contractors", lambda p: keys.build_contractors_tab(self, p)),
                              ("Maple Court flats", self._build_tenants), ("Token prices", self._build_prices),
                              ("Supplies email", lambda p: cleaner.build_email_tab(self, p)),
                              ("Cash drawer", self._build_drawer), ("Logs", self._build_log)):
            frame = tk.Frame(nb, bg=PANEL)
            inner = tk.Frame(frame, bg=PANEL)
            inner.pack(fill="both", expand=True, padx=18, pady=16)
            builder(inner)
            nb.add(frame, text=text)

    # ---- small builders --------------------------------------------------
    @staticmethod
    def _label(parent, text, top=12):
        tk.Label(parent, text=text, font=(FONT, 10, "bold"), fg=MUTED, bg=PANEL,
                 anchor="w").pack(fill="x", pady=(top, 4))

    @staticmethod
    def _note(parent, text):
        tk.Label(parent, text=text, font=(FONT, 10), fg=MUTED, bg=PANEL, anchor="w", justify="left",
                 wraplength=860).pack(fill="x", pady=(10, 0))

    def _tree(self, parent, columns):
        frame = tk.Frame(parent, bg=PANEL)
        frame.pack(fill="both", expand=True)
        tree = ttk.Treeview(frame, columns=[c[0] for c in columns], show="headings",
                            style="Dark.Treeview", selectmode="browse", height=4)
        for key, text, width in columns:
            tree.heading(key, text=text, anchor="w")
            tree.column(key, width=self.app.S(width), anchor="w")
        sb = ttk.Scrollbar(frame, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        tree.pack(side="left", fill="both", expand=True)
        tree.tag_configure("odd", background=ROW_B)
        tree.tag_configure("even", background=ROW_A)
        make_sortable(tree)
        return tree

    # ---- cash drawer -----------------------------------------------------
    def _build_drawer(self, p):
        cfg = self.app.cfg
        self._label(p, "COM port", top=0)
        row = tk.Frame(p, bg=PANEL)
        row.pack(fill="x")
        self.port_var = tk.StringVar(value=cfg["com_port"])
        self.port_box = ttk.Combobox(row, textvariable=self.port_var, width=48, font=(FONT, 11))
        self.port_box.pack(side="left", ipady=3)
        HoverButton(row, text="Refresh", font=(FONT, 10, "bold"),
                    command=self._refresh_ports).pack(side="left", padx=8)
        self._refresh_ports()

        self._label(p, "Baud rate")
        self.baud_var = tk.StringVar(value=str(cfg["baud_rate"]))
        ttk.Combobox(p, textvariable=self.baud_var, values=BAUD_RATES, width=12, state="readonly",
                     font=(FONT, 11)).pack(anchor="w", ipady=3)

        self.enabled_var = tk.BooleanVar(value=cfg["drawer_enabled"])
        CheckBox(p, text="Open the cash drawer on each sale", variable=self.enabled_var,
                       font=(FONT, 11), fg=TEXT, bg=PANEL, selectcolor=PANEL_2, activebackground=PANEL,
                       activeforeground=TEXT, anchor="w", bd=0, highlightthickness=0).pack(fill="x", pady=(14, 0))

        btns = tk.Frame(p, bg=PANEL)
        btns.pack(fill="x", pady=(18, 0))
        HoverButton(btns, text="Save", bg=TEAL, hover=TEAL_HOVER, command=self._save_drawer).pack(side="left")
        HoverButton(btns, text="Test drawer",
                    command=self._test_drawer).pack(side="left", padx=8)
        self._note(p, "Plug in the USB trigger box, then press Refresh. In Windows Device Manager it appears "
                      "under 'Ports (COM & LPT)', usually as 'USB-SERIAL CH340 (COMx)'. Choose it and press "
                      "Test drawer. Tests are recorded in the log as a no-sale.\n\n"
                      "If the test reports success but the drawer doesn't move, check that the RJ12 cable "
                      "goes into the drawer's port and that the trigger box outputs 24V, which is what "
                      "the Tera drawer needs.")

    def _refresh_ports(self):
        ports = available_ports()
        self.port_box["values"] = [f"{p.device} — {p.description}" for p in ports]

    def _selected_port(self):
        return self.port_var.get().split("—")[0].strip().upper()

    def _save_drawer(self):
        port = self._selected_port()
        if not re.fullmatch(r"COM\d+", port):
            messagebox.showwarning("Cash drawer", "Please choose a COM port, e.g. COM3.", parent=self)
            return
        cfg = self.app.cfg
        cfg["com_port"] = port
        cfg["baud_rate"] = int(self.baud_var.get())
        cfg["drawer_enabled"] = bool(self.enabled_var.get())
        self.app.save_cfg()
        self.port_var.set(port)
        messagebox.showinfo("Cash drawer", "Drawer settings saved.", parent=self)

    def _test_drawer(self):
        port = self._selected_port()
        rec = self.app.record_event(TYPE_NOSALE, "", "", 0, 0, 0, self.admin["name"],
                                    notes=f"Drawer test from Settings ({port})", parent=self)
        if rec is None:
            return
        self.config(cursor="watch")
        self.update_idletasks()
        ok, msg = fire_drawer(port, self.baud_var.get(), enabled=True)
        self.config(cursor="")
        if ok:
            messagebox.showinfo("Test drawer", f"Command sent. {msg}.\n\nDid the drawer open? If yes, "
                                "press Save to keep this port.", parent=self)
        else:
            messagebox.showwarning("Test drawer", f"Could not reach the trigger box.\n\n{msg}", parent=self)

    # ---- general ---------------------------------------------------------
    def _build_general(self, p):
        cfg = self.app.cfg
        low = self.app.low_stock_levels()
        self.general_entries = {}
        for i, (key, label, value) in enumerate([
                ("idle", "Show the idle screen after this many minutes with nobody using the app (0 = never)",
                 self.app.idle_minutes()),
                ("low_wash", "Warn when washing tokens in stock fall below", low["wash"]),
                ("low_dry", "Warn when dryer tokens in stock fall below", low["dry"]),
                ("bank_rent", "Highlight when rent waiting to be banked (awaiting check + in safe) goes over £ "
                              "(0 = never)", self.app.bank_limit("rent")),
                ("bank_drawer", "Highlight when the token cash drawer goes over £ (0 = never)",
                 self.app.bank_limit("drawer")),
                ("max_float", "Most cash staff may leave in the drawer when banking £ (0 = must bank it all)",
                 self.app.max_float() // 100)]):
            if i == 0:  # two columns, so the whole tab fits without scrolling
                grid = tk.Frame(p, bg=PANEL)
                grid.pack(fill="x")
                grid.columnconfigure((0, 1), weight=1, uniform="general")
            cell = tk.Frame(grid, bg=PANEL)
            cell.grid(row=i % 3, column=i // 3, sticky="nsew", padx=(0, 24))
            tk.Label(cell, text=label, font=(FONT, 10, "bold"), fg=MUTED, bg=PANEL, anchor="w", justify="left",
                     wraplength=self.app.S(520)).pack(fill="x", pady=(0 if i % 3 == 0 else 12, 4))
            entry = number_box(tk.Entry(cell, width=8, **entry_opts()), "number")
            entry.insert(0, str(value))
            entry.pack(anchor="w", ipady=5)
            self.general_entries[key] = entry
        hours = tk.Frame(p, bg=PANEL)
        hours.pack(fill="x", pady=(14, 0))
        tk.Label(hours, text="Office hours, Monday to Friday (the idle screen's light follows the office day)",
                 font=(FONT, 10, "bold"), fg=MUTED, bg=PANEL, anchor="w").pack(fill="x", pady=(0, 4))
        row = tk.Frame(hours, bg=PANEL)
        row.pack(anchor="w")
        (opens, closes) = self.app.office_hours()
        self.hours_entries = []
        for i, t in enumerate((opens, closes)):
            if i:
                tk.Label(row, text="to", font=(FONT, 11), fg=TEXT, bg=PANEL).pack(side="left", padx=10)
            e = number_box(tk.Entry(row, width=7, **entry_opts()), "number")
            e.insert(0, f"{t[0]:02d}:{t[1]:02d}")
            e.pack(side="left", ipady=5)
            self.hours_entries.append(e)
        self.fullscreen_var = tk.BooleanVar(value=bool(cfg.get("fullscreen", True)))
        CheckBox(p, text="Full screen (hides the Windows taskbar; F11 switches it on or off for now)",
                       variable=self.fullscreen_var, font=(FONT, 11), fg=TEXT, bg=PANEL, selectcolor=PANEL_2,
                       activebackground=PANEL, activeforeground=TEXT, anchor="w", bd=0,
                       highlightthickness=0).pack(fill="x", pady=(14, 0))
        self.touch_var = tk.BooleanVar(value=bool(cfg.get("touch", False)))
        CheckBox(p, text="Touch screen (on-screen keyboard, number pad for PINs, bigger buttons, "
                               "no hover effects). The mouse and keyboard still work",
                       variable=self.touch_var, font=(FONT, 11), fg=TEXT, bg=PANEL, selectcolor=PANEL_2,
                       activebackground=PANEL, activeforeground=TEXT, anchor="w", bd=0,
                       highlightthickness=0).pack(fill="x", pady=(8, 0))
        row = tk.Frame(p, bg=PANEL)
        row.pack(fill="x", pady=(12, 0))
        tk.Label(row, text="Colours:", font=(FONT, 11), fg=TEXT, bg=PANEL).pack(side="left", padx=(0, 10))
        self.theme_var = tk.StringVar(value=cfg.get("theme", "dark"))
        for value, text in (("dark", "Dark"), ("light", "Light (easier to read in a bright office)")):
            RadioBox(row, text=text, value=value, variable=self.theme_var, font=(FONT, 11), fg=TEXT,
                           bg=PANEL, selectcolor=PANEL_2, activebackground=PANEL, activeforeground=TEXT,
                           bd=0, highlightthickness=0).pack(side="left", padx=(0, 14))
        HoverButton(p, text="Save", bg=TEAL, hover=TEAL_HOVER,
                    command=self._save_general).pack(anchor="w", pady=(18, 0))
        self._note(p, "The idle screen covers the app with the time and what's waiting (keys out, post to hand "
                      "over), and never shows money, so takings aren't on display when the PC is left on. A tap or "
                      "key press goes back to Home. It also clears anything half-entered (a token sale or a rent "
                      "payment that wasn't taken), so the next person starts fresh. Nothing that was recorded is "
                      "affected.")

    def _save_general(self):
        values = {k: parse_count(e.get()) for k, e in self.general_entries.items()}
        if None in values.values():
            messagebox.showwarning("General", "Please enter whole numbers, e.g. 3 or 50.", parent=self)
            return
        opens, closes = (parse_clock(e.get()) for e in self.hours_entries)
        if opens is None or closes is None or opens >= closes:
            messagebox.showwarning("General", "Please enter the office hours as times, e.g. 09:00 to 17:00, "
                                              "with closing after opening.", parent=self)
            return
        cfg = self.app.cfg
        cfg["office_opens"], cfg["office_closes"] = (f"{t[0]:02d}:{t[1]:02d}" for t in (opens, closes))
        cfg["idle_minutes"] = values["idle"]
        cfg["low_stock_washing"] = values["low_wash"]
        cfg["low_stock_dryer"] = values["low_dry"]
        cfg["bank_limit_rent"] = values["bank_rent"]
        cfg["bank_limit_drawer"] = values["bank_drawer"]
        cfg["max_float"] = values["max_float"]
        cfg["fullscreen"] = self.fullscreen_var.get()
        new_theme = self.theme_var.get() != cfg.get("theme", "dark")
        cfg["theme"] = self.theme_var.get()
        new_touch = self.touch_var.get() != bool(cfg.get("touch", False))
        cfg["touch"] = self.touch_var.get()
        apply_touch(cfg["touch"])  # keyboard, number pad and hover change now; button sizes on restart
        self.app.save_cfg()
        self.app.apply_fullscreen()
        self.lift()  # keep Settings in front of the main window after it changes size
        self.app.refresh_stats()
        if new_theme or new_touch:
            what = ("The new colours need the app to restart." if new_theme
                    else "The touch screen button sizes change when the app restarts.")
            if messagebox.askyesno("General", f"Saved. {what}\n\n"
                                   "Restart now? (Nothing is lost: everything is already saved.)", parent=self):
                self.app.restart_app()
            return
        messagebox.showinfo("General", "Saved.", parent=self)

    # ---- prices ----------------------------------------------------------
    def _build_prices(self, p):
        cfg = self.app.cfg
        self._label(p, "Washing token price (£)", top=0)
        self.wash_price = number_box(tk.Entry(p, width=12, **entry_opts()))
        self.wash_price.insert(0, csv_money(cfg["price_washing_pence"]))
        self.wash_price.pack(anchor="w", ipady=5)
        self._label(p, "Dryer token price (£)")
        self.dry_price = number_box(tk.Entry(p, width=12, **entry_opts()))
        self.dry_price.insert(0, csv_money(cfg["price_dryer_pence"]))
        self.dry_price.pack(anchor="w", ipady=5)
        HoverButton(p, text="Save prices", bg=TEAL, hover=TEAL_HOVER,
                    command=self._save_prices).pack(anchor="w", pady=(18, 0))
        self._note(p, "New prices apply to new sales only. Past sales keep the price that was charged.")

    def _save_prices(self):
        wash, dry = parse_pence(self.wash_price.get()), parse_pence(self.dry_price.get())
        if not wash or not dry or wash < 0 or dry < 0:
            messagebox.showwarning("Prices", "Please enter prices greater than zero, e.g. 1.00", parent=self)
            return
        self.app.cfg["price_washing_pence"] = wash
        self.app.cfg["price_dryer_pence"] = dry
        self.app.save_cfg()
        self.app.apply_prices()
        messagebox.showinfo("Prices", f"Saved: washing {fmt_money(wash)}, dryer {fmt_money(dry)}.", parent=self)

    # ---- staff -----------------------------------------------------------
    def _build_staff(self, p):
        self.staff_tree = self._tree(p, [("name", "Name", 300), ("role", "Role", 260)])
        btns = tk.Frame(p, bg=PANEL)
        btns.pack(fill="x", pady=(12, 0))
        HoverButton(btns, text="Add staff", bg=TEAL, hover=TEAL_HOVER, font=(FONT, 10, "bold"),
                    command=self._add_staff).pack(side="left")
        for text, cmd in (("Change PIN", self._change_pin), ("Admin on/off", self._toggle_admin),
                          ("Checker on/off", self._toggle_checker), ("Cleaner on/off", self._toggle_cleaner),
                          ("Remove", self._remove_staff)):
            HoverButton(btns, text=text, font=(FONT, 10, "bold"), command=cmd).pack(side="left", padx=(8, 0))
        self._note(p, "Each person needs their own PIN (4–8 digits). The PIN identifies who did each thing. "
                      "Admins can void token sales, cancel receipts and open Settings. Checkers (the office "
                      "manager) check rent payments and put them in the safe, including their own; other staff "
                      "can't check a payment they took themselves. Cleaners don't need a PIN or a staff entry: "
                      "they just type their name on the Cleaner tab. A staff entry marked Cleaner can't unlock "
                      "office tabs.")
        self._fill_staff()

    def _fill_staff(self):
        self.staff_tree.delete(*self.staff_tree.get_children())
        for i, s in enumerate(self.app.cfg["staff"]):
            role = ", ".join(r for r, on in (("Admin", s["admin"]), ("Checker", s.get("checker")),
                                             ("Cleaner", s.get("cleaner"))) if on) or "Staff"
            self.staff_tree.insert("", "end", iid=str(i), values=(s["name"], role),
                                   tags=("odd" if i % 2 else "even",))
        self.staff_tree.resort()

    def _selected_staff(self):
        sel = self.staff_tree.selection()
        if not sel:
            messagebox.showinfo("Staff", "Select a staff member first.", parent=self)
            return None
        return self.app.cfg["staff"][int(sel[0])]

    def _pin_problem(self, pin, pin2, owner=None):
        if not valid_pin_format(pin):
            return "The PIN must be 4 to 8 digits."
        if pin != pin2:
            return "The two PINs don't match."
        existing = self.app.find_staff(pin)
        if existing is not None and existing is not owner:
            return "Another staff member already uses this PIN. Please choose a different one."
        return None

    def _add_staff(self):
        names = {s["name"].lower() for s in self.app.cfg["staff"]}

        def validate(v):
            if not v["name"]:
                return "Please enter a name."
            if v["name"].lower() in names:
                return "A staff member with that name already exists."
            return self._pin_problem(v["pin"], v["pin2"])

        res = FieldsDialog(self, "Add staff", "Add staff member", [
            {"key": "name", "label": "Name"},
            {"key": "pin", "label": "PIN (4–8 digits)", "kind": "pin"},
            {"key": "pin2", "label": "Confirm PIN", "kind": "pin"},
            {"key": "admin", "label": "Admin (can void sales, cancel receipts and change settings)", "kind": "check"},
            {"key": "checker", "label": "Checker (checks rent payments and puts them in the safe)", "kind": "check"},
        ], validate=validate, confirm_text="Add").show()
        if res:
            self.app.cfg["staff"].append(make_staff(res["name"], res["pin"], res["admin"], res["checker"]))
            self.app.save_cfg()
            self._fill_staff()

    def _change_pin(self):
        staff = self._selected_staff()
        if staff is None:
            return
        res = FieldsDialog(self, "Change PIN", f"New PIN for {staff['name']}", [
            {"key": "pin", "label": "New PIN (4–8 digits)", "kind": "pin"},
            {"key": "pin2", "label": "Confirm new PIN", "kind": "pin"},
        ], validate=lambda v: self._pin_problem(v["pin"], v["pin2"], owner=staff)).show()
        if res:
            staff["salt"], staff["pin_hash"] = hash_pin(res["pin"])
            self.app.save_cfg()
            messagebox.showinfo("Staff", f"PIN changed for {staff['name']}.", parent=self)

    def _admin_count(self):
        return sum(1 for s in self.app.cfg["staff"] if s["admin"])

    def _toggle_admin(self):
        staff = self._selected_staff()
        if staff is None:
            return
        if staff["admin"] and self._admin_count() == 1:
            messagebox.showwarning("Staff", "There must always be at least one admin.", parent=self)
            return
        staff["admin"] = not staff["admin"]
        self.app.save_cfg()
        self._fill_staff()

    def _toggle_checker(self):
        staff = self._selected_staff()
        if staff is None:
            return
        staff["checker"] = not staff.get("checker")
        self.app.save_cfg()
        self._fill_staff()

    def _toggle_cleaner(self):
        staff = self._selected_staff()
        if staff is None:
            return
        staff["cleaner"] = not staff.get("cleaner")
        self.app.save_cfg()
        self._fill_staff()

    def _remove_staff(self):
        staff = self._selected_staff()
        if staff is None:
            return
        if staff["admin"] and self._admin_count() == 1:
            messagebox.showwarning("Staff", "You can't remove the only admin.", parent=self)
            return
        if not messagebox.askyesno("Remove staff", f"Remove {staff['name']}? Their past sales stay in the log.",
                                   parent=self):
            return
        self.app.cfg["staff"].remove(staff)
        self.app.save_cfg()
        self._fill_staff()

    # ---- logs ------------------------------------------------------------
    def _logs(self):
        """(title, problems, entry count, accept function) for each log."""
        app, rent, keys = self.app, self.app.rent, self.app.keys
        return [("Laundry token log (sales_log.csv)", app.log_problems, len(app.records), app.accept_log),
                ("Rent log (rent_log.csv)", rent.problems, len(rent.entries), rent.accept),
                ("Key log (key_log.csv)", keys.problems, len(keys.entries), keys.accept),
                ("Post log (post_log.csv)", app.post.problems, len(app.post.entries), app.post.accept),
                ("Visitor log (visitor_log.csv)", app.visitors.problems, len(app.visitors.entries),
                 app.visitors.accept),
                ("Cleaner log (cleaner_log.csv)", app.cleaner.problems, len(app.cleaner.entries),
                 app.cleaner.accept)]

    def _build_log(self, p):
        self.log_rows = []
        for i, (title, _, _, accept) in enumerate(self._logs()):
            tk.Label(p, text=title, font=(FONT, 11, "bold"), fg=TEXT, bg=PANEL,
                     anchor="w").pack(fill="x", pady=(0 if i == 0 else 16, 4))
            row = tk.Frame(p, bg=PANEL)
            row.pack(fill="x")
            btn = HoverButton(row, text="Accept as it is now…", bg=RED, hover=RED_HOVER, font=(FONT, 9, "bold"),
                              padx=10, pady=4, command=lambda a=accept: self._accept_log(a))
            btn.pack(side="right", anchor="n")
            status = tk.Label(row, text="", font=(FONT, 10, "bold"), bg=PANEL, anchor="w", justify="left",
                              wraplength=700)
            status.pack(side="left", fill="x", expand=True)
            self.log_rows.append((status, btn))
        HoverButton(p, text="Open backups folder", font=(FONT, 10, "bold"),
                    command=self._open_backups).pack(anchor="w", pady=(18, 0))
        self._note(p, "Every entry in each log carries a check code, worked out from the entry and the one "
                      "before it. If a file is changed outside this app (a row edited, added or deleted in "
                      "Excel, say), the codes stop matching. The app then highlights those entries in red "
                      "and shows a warning.\n\n"
                      "To fix it, compare with the daily copies in the backups folder and put a good copy back "
                      "while the app is closed. Or, if the change was a genuine correction, accept the log as it "
                      "is now. That is recorded in the log with your name and reason, and a copy of the flagged "
                      "file is kept in backups.")
        self._fill_log_status()

    def _fill_log_status(self):
        for (status, btn), (_, problems, count, _) in zip(self.log_rows, self._logs()):
            if problems:
                status.config(text="⚠  " + "\n⚠  ".join(problems), fg=RED)
            else:
                status.config(text=f"✓  Intact: all {count} entries match their check codes.", fg=GREEN)
            btn.set_enabled(bool(problems))

    def _open_backups(self):
        try:
            os.makedirs(BACKUP_DIR, exist_ok=True)
            os.startfile(BACKUP_DIR)
        except OSError as e:
            messagebox.showerror("Backups", f"Could not open the backups folder:\n\n{e}", parent=self)

    def _accept_log(self, accept):
        res = FieldsDialog(self, "Accept log", "Accept the log as it is now?", [
            {"key": "reason", "label": "Reason (e.g. restored yesterday's backup after a spill)"},
        ], validate=lambda v: None if v["reason"] else "Please enter a reason.", confirm_text="Accept",
            sub="Only do this once you're sure the log is right. Your name and reason go in the log.").show()
        if res and accept(self.admin["name"], res["reason"], parent=self):
            self._fill_log_status()
            self.app.refresh_all()
            messagebox.showinfo("Logs", "Log accepted. The warning is cleared.", parent=self)

    # ---- tenants ---------------------------------------------------------
    def _build_tenants(self, p):
        self.tenant_tree = self._tree(p, [("flat", "Flat", 120), ("name", "Tenant name", 380)])
        self.tenant_tree.bind("<Double-1>", lambda e: self._edit_tenant())
        btns = tk.Frame(p, bg=PANEL)
        btns.pack(fill="x", pady=(12, 0))
        HoverButton(btns, text="Edit", bg=TEAL, hover=TEAL_HOVER, font=(FONT, 10, "bold"),
                    command=self._edit_tenant).pack(side="left")
        HoverButton(btns, text="Add flat", font=(FONT, 10, "bold"),
                    command=self._add_tenant).pack(side="left", padx=(8, 0))
        HoverButton(btns, text="Remove flat", font=(FONT, 10, "bold"),
                    command=self._remove_tenant).pack(side="left", padx=(8, 0))
        self._note(p, "Double-click a flat to change the tenant's name, e.g. when someone moves in. "
                      "Past sales keep the name that was recorded at the time.")
        self._fill_tenants()

    def _fill_tenants(self, select_flat=None):
        self.tenant_tree.delete(*self.tenant_tree.get_children())
        for i, t in enumerate(self.app.tenants):
            iid = self.tenant_tree.insert("", "end", values=(t["flat"], t["name"] or "—"),
                                          tags=("odd" if i % 2 else "even",))
            if t["flat"] == select_flat:
                self.tenant_tree.selection_set(iid)
                self.tenant_tree.see(iid)
        self.tenant_tree.resort()

    def _selected_tenant(self):
        sel = self.tenant_tree.selection()
        if not sel:
            messagebox.showinfo("Tenants", "Select a flat first.", parent=self)
            return None
        flat = self.tenant_tree.set(sel[0], "flat")
        return next((t for t in self.app.tenants if t["flat"] == flat), None)

    def _tenant_dialog(self, heading, tenant=None):
        others = {t["flat"].lower() for t in self.app.tenants if t is not tenant}

        def validate(v):
            if not v["flat"]:
                return "Please enter a flat number."
            if v["flat"].lower() in others:
                return "That flat is already in the list."
            return None

        return FieldsDialog(self, "Tenant", heading, [
            {"key": "flat", "label": "Flat", "value": tenant["flat"] if tenant else ""},
            {"key": "name", "label": "Tenant name", "value": tenant["name"] if tenant else ""},
        ], validate=validate).show()

    def _edit_tenant(self):
        tenant = self._selected_tenant()
        if tenant is None:
            return
        res = self._tenant_dialog(f"Flat {tenant['flat']}", tenant)
        if res:
            tenant["flat"], tenant["name"] = res["flat"], res["name"]
            self._save_tenants(select_flat=res["flat"])

    def _add_tenant(self):
        res = self._tenant_dialog("Add flat")
        if res:
            self.app.tenants.append({"flat": res["flat"], "name": res["name"]})
            self._save_tenants(select_flat=res["flat"])

    def _remove_tenant(self):
        tenant = self._selected_tenant()
        if tenant is None:
            return
        if not messagebox.askyesno("Remove flat", f"Remove flat {tenant['flat']} from the list?\n"
                                   "Past sales for this flat stay in the log.", parent=self):
            return
        self.app.tenants.remove(tenant)
        self._save_tenants()

    def _save_tenants(self, select_flat=None):
        self.app.tenants.sort(key=lambda t: natural_key(t["flat"]))
        try:
            save_tenants(self.app.tenants)
        except OSError as e:
            messagebox.showerror("Tenants", f"Could not save tenants.csv:\n\n{e}", parent=self)
        self._fill_tenants(select_flat)
        self.app.on_tenants_changed()


# --------------------------------------------------------------------------
# Cash drawer screen
# --------------------------------------------------------------------------

class DrawerView(tk.Frame):
    """The laundry-token cash drawer: what should be in it now, and everything that moved cash in
    or out since it was last banked. Opening it (no sale / change), counting it, petty cash and
    banking are all done here. Rent money never goes in the drawer."""

    def __init__(self, master, app):
        super().__init__(master, bg=BG)
        self.app = app
        self.filter = "since"
        S = app.S
        self.columnconfigure(1, weight=1)
        self.rowconfigure(0, weight=1)

        side = tk.Frame(self, bg=PANEL, width=S(420))
        side.grid(row=0, column=0, sticky="ns")
        side.pack_propagate(False)
        p = tk.Frame(side, bg=PANEL)
        p.pack(fill="both", expand=True, padx=S(22), pady=S(16))
        tk.Label(p, text="In the drawer now", font=(FONT, 11, "bold"), fg=MUTED, bg=PANEL,
                 anchor="w").pack(fill="x")
        self.total = tk.Label(p, text="", font=(FONT, 40, "bold"), fg=TEXT, bg=PANEL, anchor="w")
        self.total.pack(fill="x")
        self.since = tk.Label(p, text="", font=(FONT, 10), fg=MUTED, bg=PANEL, anchor="w", justify="left",
                              wraplength=S(370))
        self.since.pack(fill="x")
        tk.Frame(p, bg=BORDER, height=1).pack(fill="x", pady=S(14))
        self.lines = {}
        for key, label in (("takings", "Token takings"), ("petty", "Petty cash taken out"),
                           ("open_petty", "Petty cash waiting for a receipt"),
                           ("counts", "Count corrections"), ("last_count", "Last counted"),
                           ("last_banked", "Last banked")):
            row = tk.Frame(p, bg=PANEL)
            row.pack(fill="x", pady=3)
            tk.Label(row, text=label, font=(FONT, 11), fg=MUTED, bg=PANEL).pack(side="left")
            value = tk.Label(row, text="", font=(FONT, 11, "bold"), fg=TEXT, bg=PANEL)
            value.pack(side="right")
            self.lines[key] = value

        actions = tk.Frame(p, bg=PANEL)
        actions.pack(fill="x", side="bottom")
        for text, sub, bg, hover, command in (
                ("Open drawer (no sale)", "e.g. change for a note: the drawer total stays the same",
                 None, None, app.no_sale),
                ("Count cash", "count it (e.g. end of day); any difference is recorded", None, None,
                 app.count_cash),
                ("Petty cash", "take cash for an expense, then hand in the receipt and any change", None, None,
                 app.petty_cash),
                ("Bank takings", "empty the drawer and take the cash to the bank", "primary", None,
                 app.bank_takings)):
            if command == app.petty_cash:  # petty cash shares its row with handing in the receipt
                row = tk.Frame(actions, bg=PANEL)
                row.pack(fill="x", pady=(S(10), 0))
                row.columnconfigure((0, 1), weight=1, uniform="petty")
                HoverButton(row, text=text, font=(FONT, 12, "bold"), pady=10,
                            command=command).grid(row=0, column=0, sticky="ew", padx=(0, S(4)))
                self.receipt_button = HoverButton(row, text="Hand in receipt", font=(FONT, 12, "bold"), pady=10,
                                                  command=app.settle_petty)
                self.receipt_button.grid(row=0, column=1, sticky="ew", padx=(S(4), 0))
            else:
                HoverButton(actions, text=text, bg=bg, hover=hover,
                            font=(FONT, 12, "bold"), pady=10, command=command).pack(fill="x", pady=(S(10), 0))

        main = tk.Frame(self, bg=BG)
        main.grid(row=0, column=1, sticky="nsew", padx=S(24), pady=S(14))
        main.columnconfigure(0, weight=1)
        main.rowconfigure(1, weight=1)
        bar = tk.Frame(main, bg=BG)
        bar.grid(row=0, column=0, sticky="ew", pady=(0, 10))
        tk.Label(bar, text="Cash in and out", font=(FONT, 14, "bold"), fg=TEXT, bg=BG).pack(side="left",
                                                                                          padx=(0, 16))
        self.filter_buttons = {}
        for key, text in (("since", "Since last banked"), ("all", "Everything")):
            btn = HoverButton(bar, text=text, font=(FONT, 9, "bold"), padx=10, pady=4,
                              command=lambda k=key: self.set_filter(k))
            btn.pack(side="left", padx=(0, 4))
            self.filter_buttons[key] = btn
        more_button(bar, [("Details", lambda: app.open_entry(self.cards)), None,
                          ("Void", lambda: app.void_selected(self.cards.selection()), "danger")]).pack(side="right")
        table = tk.Frame(main, bg=PANEL)
        table.grid(row=1, column=0, sticky="nsew")
        self.cards = CardList(table, app, on_open=lambda: app.open_entry(self.cards), tap_again_opens=True)
        self.cards.pack(fill="both", expand=True)
        self.empty = EmptyState(table, app, "drawer")
        self.set_filter("since")

    def set_filter(self, key):
        self.filter = key
        for k, btn in self.filter_buttons.items():
            if k == key:
                btn.set_colors(TEAL, TEAL_HOVER, "#ffffff")
            else:
                btn.set_colors(GREY_BTN, GREY_HOVER, TEXT)
        self.refresh()

    def refresh(self):
        records = self.app.records
        last = max((i for i, r in enumerate(records) if r["type"] == TYPE_BANKED), default=-1)
        since = records[last + 1:]
        petty_refs = self.app.petty_receipts()
        takings = sum(r["total"] for r in since if r["type"] == TYPE_SALE
                      or (r["type"] == TYPE_VOID and r["ref"] not in petty_refs))
        petty = -sum(r["total"] for r in since if r["type"] in (TYPE_PETTY, TYPE_PETTY_SETTLE)
                     or (r["type"] == TYPE_VOID and r["ref"] in petty_refs))
        waiting = open_advances(records)
        self.lines["open_petty"].config(
            text=f"{fmt_money(-sum(r['total'] for r in waiting))} ({len(waiting)})" if waiting else "none",
            fg=AMBER if waiting else TEXT)
        self.receipt_button.set_enabled(bool(waiting))
        counts = sum(r["total"] for r in since if r["type"] == TYPE_COUNT)
        expected = drawer_expected(records)
        self.total.config(text=fmt_money(expected), fg=RED if expected < 0 else TEXT)
        banked = records[last] if last >= 0 else None
        self.since.config(text="Below £0: cash went out that the log never had. Count the cash to put it right."
                          if expected < 0 else f"Since it was last banked on {day_text(banked['dt'])}."
                          if banked else "Since the app started (never banked yet).",
                          fg=RED if expected < 0 else MUTED)
        self.lines["takings"].config(text=fmt_money(takings))
        self.lines["petty"].config(text=fmt_money(-petty) if petty else "£0.00")
        self.lines["counts"].config(text=(("+" if counts > 0 else "") + fmt_money(counts)) if counts else "none",
                                    fg=AMBER if counts else TEXT)
        count = next((r for r in reversed(records) if r["type"] == TYPE_COUNT), None)
        self.lines["last_count"].config(text=f"{day_text(count['dt'])} {count['dt']:%H:%M} · {count['staff']}" if count else "never")
        self.lines["last_banked"].config(text=f"{day_text(banked['dt'])} · {fmt_money(-banked['total'])}"
                                         if banked else "never")
        self._fill(records if self.filter == "all" else since, petty_refs)

    def _fill(self, rows, petty_refs):
        # what each kind of entry is called, and its colour (looked up now, so it follows the theme)
        kinds = {TYPE_SALE: ("Token sale", GREEN), TYPE_VOID: ("Void", RED), TYPE_PETTY: ("Petty cash out", PURPLE),
                 TYPE_PETTY_SETTLE: ("Petty cash receipt handed in", PURPLE), TYPE_NOSALE: ("Drawer opened", AMBER),
                 TYPE_COUNT: ("Cash counted", AMBER), TYPE_BANKED: ("Banked", TEAL),
                 TYPE_KEPT: ("Kept in the drawer", TEAL)}
        selected = self.cards.selection()
        self.cards.clear()
        # running balance: what the drawer held after each row (banking empties it)
        balance, shown, wanted = 0, [], {id(r) for r in rows}
        waiting = {r["receipt"] for r in open_advances(self.app.records)}
        for i, r in enumerate(self.app.records):
            if r["type"] in (TYPE_ACCEPTED,) + STOCK_TYPES or is_free_token(r):
                continue  # no cash involved
            balance = 0 if r["type"] == TYPE_BANKED else balance + r["total"]
            if id(r) in wanted:
                nxt = self.app.records[i + 1] if i + 1 < len(self.app.records) else None
                kept_after = nxt["total"] if r["type"] == TYPE_BANKED and nxt and nxt["type"] == TYPE_KEPT else None
                shown.append((r, balance, kept_after))
        for r, bal, kept_after in reversed(shown):
            title, color = kinds.get(r["type"], (r["type"].title(), GREY_BTN))
            if r["type"] == TYPE_SALE:
                detail = f"Flat {r['flat']} · {r['name']} · {describe_items(r['wash'], r['dry'])}"
            elif r["receipt"] in waiting:
                detail = f"{r['notes']}  ·  waiting for the receipt"
            else:
                detail = r["notes"]
            after_text = (f"Banked · {fmt_money(kept_after)} kept in drawer" if kept_after
                          else f"{fmt_money(bal)} in the drawer after")
            when = (f"#{r['receipt']}  ·  {friendly_date(r['dt'])} {r['dt']:%H:%M}  ·  {r['staff']}"
                    f"  ·  {after_text}")
            if r["type"] == TYPE_NOSALE:
                badge = "No sale"
            else:
                badge = ("+" if r["total"] > 0 else "") + fmt_money(r["total"])
            self.cards.add(r["receipt"], title, (detail, when), badge, color,
                           quiet=r["type"] in (TYPE_NOSALE, TYPE_KEPT), flagged=r["tampered"])
        self.cards.finish()
        self.cards.selection_set([i for i in selected if self.cards.exists(i)])
        if shown:
            self.empty.place_forget()
        else:
            self.empty.config(text="Nothing since the drawer was last banked." if self.filter == "since"
                              else "Nothing yet.")
            self.empty.place(relx=0.5, rely=0.5, anchor="center")


# --------------------------------------------------------------------------
# Main application
# --------------------------------------------------------------------------

def rounded_outline(canvas, x0, y0, x1, y1, color, tags=None):
    """A pill outline drawn on a canvas (see-through, so it sits on any background)."""
    r = (y1 - y0) / 2
    pts = [x0 + r, y0, x1 - r, y0, x1, y0, x1, y0 + r, x1, y1 - r, x1, y1, x1 - r, y1, x0 + r, y1,
           x0, y1, x0, y1 - r, x0, y0 + r, x0, y0]
    return canvas.create_polygon(pts, smooth=True, fill="", outline=color, width=1.5, tags=tags)


class EndOfDayDialog(Dialog):
    """Before the office closes: what's still open (each with a button to sort it out) and what
    happened today. Nothing is recorded; Lock screen just locks the app when everything's done."""

    def __init__(self, parent, app):
        super().__init__(parent, "End of day")
        self.app = app
        S = app.S
        checks, figures = app.end_of_day()
        open_ = [c for c in checks if not c[0]]
        self.heading("End of day", f"{datetime.now():%A %d %B}  ·  "
                     + (f"{len(open_)} thing{'s' if len(open_) != 1 else ''} still open" if open_
                        else "everything is closed off"))

        self.label("BEFORE YOU GO")
        box = tk.Frame(self.body, bg=PANEL)
        box.pack(fill="x")
        for n, (done, color, text, target) in enumerate(sorted(checks, key=lambda c: c[0])):
            if n:
                tk.Frame(box, bg=BORDER, height=1).pack(fill="x")
            row = tk.Frame(box, bg=PANEL)
            row.pack(fill="x", pady=S(6))
            tk.Label(row, text="✓" if done else "●", font=(FONT, 11, "bold"), fg=color, bg=PANEL,
                     width=2).pack(side="left", anchor="n")
            if not done and target:
                HoverButton(row, text="Hand in  ›" if target == "petty" else "Open  ›", font=(FONT, 9, "bold"),
                            padx=12, pady=4, command=lambda t=target: self.go(t)).pack(side="right", anchor="n")
            tk.Label(row, text=text, font=(FONT, 11), fg=MUTED if done else TEXT, bg=PANEL, anchor="w",
                     justify="left", wraplength=S(520)).pack(side="left", fill="x", expand=True, padx=(S(6), S(12)))

        self.label("TODAY", top=20)
        grid = tk.Frame(self.body, bg=PANEL)
        grid.pack(fill="x")
        grid.columnconfigure(1, weight=1)
        for i, (label, value) in enumerate(figures):
            tk.Label(grid, text=label, font=(FONT, 10), fg=MUTED, bg=PANEL, anchor="w").grid(
                row=i, column=0, sticky="w", pady=1)
            tk.Label(grid, text=value, font=(FONT, 10, "bold"), fg=TEXT, bg=PANEL, anchor="e").grid(
                row=i, column=1, sticky="e", pady=1, padx=(S(24), 0))

        self.button_row("Lock screen", cancel_text="Close")

    def go(self, target):
        self.close()
        if target == "petty":
            self.app.settle_petty()
        else:
            self.app.show_view(target)

    def confirm(self):
        self.close()
        self.app.lock()


def splash_step(fraction, text):
    """Tells the loading screen what the bar should head for and what to say. It draws itself on its
    own thread (build_splash.py), which is why it glides while the app is busy. Only the built .exe
    has one: run from source, this does nothing."""
    try:
        import pyi_splash
        pyi_splash.update_text(f"{fraction}|{text}")
    except Exception:
        pass


def close_loader_splash():
    """Takes the loading screen away. Anything that may show a message box must call this first:
    it stays on top of everything and would hide the box."""
    try:
        import pyi_splash
        pyi_splash.close()
    except Exception:
        pass


class App(tk.Tk):
    FLAT_COLUMNS = 6

    def __init__(self):
        super().__init__()
        self.withdraw()  # stays hidden until the lock screen is drawn, so Home never flashes up first
        self.report_callback_exception = self._on_error
        self.protocol("WM_DELETE_WINDOW", self.exit_app)  # the window's X closes it the same way as Exit
        prepare_data_dir()
        self.cfg, config_warning = load_config()
        apply_theme(self.cfg.get("theme", "dark"))  # before any widget (or rent/keys/post) uses a colour
        apply_touch(self.cfg.get("touch", False))
        self.scale = self.winfo_fpixels("1i") / 96
        self.title(APP_TITLE)
        self.configure(bg=BG)
        self.geometry(f"{self.S(1360)}x{self.S(820)}")
        self.minsize(self.S(1120), self.S(700))
        self._icons = {}
        self.bind_all("<F11>", lambda e: self.attributes("-fullscreen", not self.attributes("-fullscreen")))
        for seq in ("<Control-k>", "<Control-K>", "<Control-f>", "<Control-F>"):
            self.bind_all(seq, lambda e: self.open_search() or "break")
        splash_step(0.58, "Reading the logs…")
        self.tenants = load_tenants()
        ensure_sales_log()
        backup_log(SALES_PATH, "sales_log")
        upgraded = upgrade_sales_log()
        self.records, skipped, self.last_check = load_records()
        self.log_problems = self._check_log(upgraded)
        import rent  # here, not at the top: rent.py imports from this module
        self.rent_module = rent
        self.rent = rent.RentStore(self)
        import keys
        self.keys_module = keys
        self.keys = keys.KeyStore(self)
        import post
        self.post_module = post
        self.post = post.PostStore(self)
        import visitors
        self.visitors_module = visitors
        self.visitors = visitors.VisitorStore(self)
        import cleaner
        self.cleaner_module = cleaner
        self.cleaner = cleaner.CleanerStore(self)
        import noticeboard
        self.noticeboard_module = noticeboard
        self.notices = noticeboard.NoticeStore(self)
        self.selected_flat = None
        self.flat_buttons = {}
        self.view = None
        self.cleaner_locked = False

        splash_step(0.72, "Building the screens…")
        self.logo_image = self._load_logo()
        self._init_styles()
        self.keyboard = TouchKeyboard(self)
        enable_drag_scroll(self)
        self._build_ui()
        splash_step(0.8, "Almost ready…")
        self.apply_prices()
        self.clear_sale()
        self.refresh_all()
        self.show_view("home")
        self.sleep()
        self.last_activity = datetime.now()
        for event in ("<KeyPress>", "<ButtonPress>", "<Motion>", "<MouseWheel>"):
            self.bind_all(event, self._note_activity, add="+")
        self._reveal()
        self.after(300, lambda: self._startup_checks(skipped, config_warning))
        self.after(500, self._poll)
        self.after(4000, self._make_monthly_summary)

    def _reveal(self):
        """Opens the finished window see-through, as the lock screen can only draw at the real window
        size, then lets the bar finish and swaps the one for the other, so they're never seen together."""
        splash_step(0.97, "Almost ready…")
        self.attributes("-alpha", 0)
        try:
            self.state("zoomed")
        except tk.TclError:
            self.deiconify()
        self.apply_fullscreen()
        style_title_bar(self)  # needs the window to be open
        self.update()  # the longest step: the lock screen's background is drawn here
        splash_step(1, "Ready")
        if getattr(sys, "frozen", False):
            time.sleep(0.3)  # long enough to see the bar reach the end
        close_loader_splash()
        self.attributes("-alpha", 1)
        self.lift()
        self.idle_view.focus_force()

    def _make_monthly_summary(self):
        """Last month's summary, made quietly the first time the app opens in a new month."""
        import monthly
        monthly.make_last_month_if_missing(self)

    def S(self, px):
        return int(round(px * self.scale))

    ICON_FONT = r"C:\Windows\Fonts\segmdl2.ttf"  # Segoe MDL2 Assets: Windows' own icon font
    ICONS = {"home": "\ue80f", "tokens": "\ue719", "rent": "\uec07", "drawer": "\uec59", "keys": "\ue8d7",
             "post": "\ue715", "visitors": "\ue716", "cleaner": "\ue762", "lock": "\ue72e", "settings": "\ue713",
             "exit": "\ue7e8", "search": "\ue721"}

    def icon(self, name, color, size=18):
        """A small icon drawn from Windows' icon font in the given colour, or None if it can't be
        (no Pillow, or no such font): buttons then just show their text."""
        key = (name, color, size)
        if key not in self._icons:
            try:
                from PIL import ImageDraw, ImageFont
                px = self.S(size)
                font = ImageFont.truetype(self.ICON_FONT, px)
                img = Image.new("RGBA", (px + 2, px + 2), (0, 0, 0, 0))
                ImageDraw.Draw(img).text((1, 1), self.ICONS[name], font=font, fill=color)
                self._icons[key] = ImageTk.PhotoImage(img)
            except Exception:
                self._icons[key] = None
        return self._icons[key]

    def _check_log(self, upgraded):
        """Returns a list of problems found in sales_log.csv (empty if it is intact).
        config.json remembers the last row the app wrote, which catches rows deleted
        from the end: the hash chain alone can't see those."""
        problems = []
        altered = [r["receipt"] for r in self.records if r["tampered"]]
        if altered:
            shown = ", ".join(f"#{n}" for n in altered[:12]) + (" …" if len(altered) > 12 else "")
            problems.append(f"{len(altered)} entr{'y was' if len(altered) == 1 else 'ies were'} changed, "
                            f"added or removed outside the app: {shown}")
        tip = self.cfg.get("log_tip")
        if tip and not any(r["receipt"] == tip["receipt"] and r["check"] == tip["check"] for r in self.records):
            problems.append(f"Entry #{tip['receipt']}, the last one the app wrote, is missing or changed. "
                            "Entries may have been deleted from the end of the log.")
        if not tip or upgraded:
            self._set_log_tip()
        return problems

    def accept_log(self, admin_name, reason, parent):
        """Accepts the log as it is now: recalculates every Check, then records who did it and why."""
        try:
            backup = reseal_sales_log("before_accept")
        except OSError as e:
            messagebox.showerror("Sales log", f"Could not update sales_log.csv (is it open in Excel?):\n\n{e}",
                                 parent=parent)
            return False
        self.records, _, self.last_check = load_records()
        self.log_problems = []
        self._set_log_tip()
        self.record_event(TYPE_ACCEPTED, "", "", 0, 0, 0, admin_name, parent=parent,
                          notes=f"{reason}. Flagged log kept as backups\\{os.path.basename(backup)}")
        return True

    def _set_log_tip(self):
        last = self.records[-1] if self.records else None
        self.cfg["log_tip"] = {"receipt": last["receipt"], "check": last["check"]} if last else None
        try:
            save_config(self.cfg)
        except OSError:
            pass  # the sale is already safely in the log; this is only a cross-check

    def _load_logo(self, height=36):
        """Sets the window icon and returns the sidebar logo image, or None. Never raises."""
        path = find_logo()
        if path is None:
            return None
        try:
            if Image is not None:
                img = Image.open(path).convert("RGBA")
                text_rgb = tuple(int(TEXT[i:i + 2], 16) for i in (1, 3, 5))
                if sum(text_rgb) < 384:  # light theme: the white name beside the mark would vanish
                    words = img.crop((LOGO_MARK_WIDTH, 0, img.width, img.height))
                    ink = Image.new("RGBA", words.size, text_rgb + (255,))
                    ink.putalpha(words.getchannel("A"))
                    img.paste(ink, (LOGO_MARK_WIDTH, 0))
                h = self.S(height)
                logo = ImageTk.PhotoImage(img.resize((round(img.width * h / img.height), h), Image.LANCZOS))
                mark = img.crop((0, 0, LOGO_MARK_WIDTH, img.height))
                self._icon = ImageTk.PhotoImage(mark.resize((64, round(64 * mark.height / mark.width)),
                                                            Image.LANCZOS))
                self.iconphoto(True, self._icon)
                return logo
            logo = tk.PhotoImage(file=path)
            return logo.subsample(max(1, round(logo.height() / self.S(height))))
        except Exception:
            return None  # a missing or broken logo must never stop the shop opening

    # ---- setup -----------------------------------------------------------
    def _init_styles(self):
        st = ttk.Style(self)
        st.theme_use("clam")
        st.configure("Dark.Treeview", background=ROW_A, fieldbackground=ROW_A, foreground=TEXT,
                     rowheight=self.S(38), borderwidth=0, font=(FONT, 10))  # 38: big enough for a fingertip
        st.layout("Dark.Treeview", [("Treeview.treearea", {"sticky": "nswe"})])
        st.map("Dark.Treeview", background=[("selected", TEAL)], foreground=[("selected", "#ffffff")])
        st.configure("Dark.Treeview.Heading", background=PANEL_2, foreground=MUTED, relief="flat",
                     borderwidth=0, font=(FONT, 10, "bold"), padding=(8, 8))
        st.map("Dark.Treeview.Heading", background=[("active", BORDER)])
        # no arrows: lists scroll by dragging or the wheel; wide enough to grab with a finger on a touch screen
        st.layout("Vertical.TScrollbar", [("Vertical.Scrollbar.trough", {"sticky": "ns", "children": [
            ("Vertical.Scrollbar.thumb", {"expand": "1", "sticky": "nswe"})]})])
        st.configure("Vertical.TScrollbar", background=GREY_BTN, troughcolor=PANEL, bordercolor=PANEL,
                     lightcolor=GREY_BTN, darkcolor=GREY_BTN, gripcount=0, relief="flat",
                     arrowsize=self.S(16 if TOUCH else 10))
        st.map("Vertical.TScrollbar", background=[("active", GREY_HOVER)])
        st.configure("TNotebook", background=PANEL, borderwidth=0, tabmargins=0,
                     bordercolor=BORDER, lightcolor=PANEL, darkcolor=PANEL)
        st.configure("TNotebook.Tab", background=PANEL_2, foreground=MUTED, padding=(18, 8),
                     font=(FONT, 10, "bold"), bordercolor=PANEL, lightcolor=PANEL_2, borderwidth=0)
        st.map("TNotebook.Tab", background=[("selected", TEAL)], foreground=[("selected", "#ffffff")],
               lightcolor=[("selected", TEAL)], padding=[("selected", (18, 8))], expand=[("selected", (0, 0))])
        st.configure("TCombobox", fieldbackground=PANEL_2, background=PANEL_2, foreground=TEXT,
                     arrowcolor=MUTED, bordercolor=INPUT_BORDER, lightcolor=PANEL_2, darkcolor=PANEL_2,
                     selectbackground=PANEL_2, selectforeground=TEXT, insertcolor=TEXT,
                     arrowsize=self.S(14), padding=(self.S(8), self.S(6)))
        st.map("TCombobox", fieldbackground=[("readonly", PANEL_2)], foreground=[("readonly", TEXT)],
               background=[("active", PANEL_2)], bordercolor=[("focus", TEAL), ("hover", MUTED)],
               lightcolor=[("focus", PANEL_2)], darkcolor=[("focus", PANEL_2)])
        # a slim chevron inside the box, in place of clam's big arrow button; a tap anywhere
        # outside the text still opens the list
        try:
            import uikit
            chevron = uikit.chevron_image(self.S(14), MUTED, self.S(30))
            if chevron is not None:
                self._chevron = chevron
                st.element_create("Chevron.downarrow", "image", chevron, sticky="")
                st.layout("TCombobox", [("Combobox.field", {"sticky": "nswe", "children": [
                    ("Chevron.downarrow", {"side": "right", "sticky": ""}),
                    ("Combobox.padding", {"expand": "1", "sticky": "nswe", "children": [
                        ("Combobox.textarea", {"sticky": "nswe"})]})]})])
        except (ImportError, tk.TclError):
            pass  # keeps clam's own arrow
        self.option_add("*TCombobox*Listbox.background", PANEL_2)
        self.option_add("*TCombobox*Listbox.foreground", TEXT)
        self.option_add("*TCombobox*Listbox.selectBackground", TEAL)
        self.option_add("*TCombobox*Listbox.font", (FONT, 13))  # taller rows to tap in the drop-down
        self.option_add("*TCombobox*Listbox.selectForeground", "#ffffff")
        self.option_add("*TCombobox*Listbox.borderWidth", 0)
        self.option_add("*TCombobox*Listbox.highlightThickness", 1)
        self.option_add("*TCombobox*Listbox.highlightColor", INPUT_BORDER)

    def _build_ui(self):
        self.columnconfigure(0, weight=1)
        self.rowconfigure(1, weight=1)
        self._build_topbar()
        self._build_statusbar()
        self.token_view = tk.Frame(self, bg=BG)
        self.token_view.grid(row=1, column=0, sticky="nsew")
        self.token_view.columnconfigure(1, weight=1)
        self.token_view.rowconfigure(0, weight=1)
        self._build_sidebar()
        self._build_main()
        self.rent_view = self.rent_module.RentView(self, self)
        self.rent_view.grid(row=1, column=0, sticky="nsew")
        self.drawer_view = DrawerView(self, self)
        self.drawer_view.grid(row=1, column=0, sticky="nsew")
        self.key_view = self.keys_module.KeyView(self, self)
        self.key_view.grid(row=1, column=0, sticky="nsew")
        self.post_view = self.post_module.PostView(self, self)
        self.post_view.grid(row=1, column=0, sticky="nsew")
        self.visitor_view = self.visitors_module.VisitorView(self, self)
        self.visitor_view.grid(row=1, column=0, sticky="nsew")
        self.cleaner_view = self.cleaner_module.CleanerView(self, self)
        self.cleaner_view.grid(row=1, column=0, sticky="nsew")
        self.home_view = tk.Frame(self, bg=BG)
        self.home_view.grid(row=1, column=0, sticky="nsew")
        self._build_home()
        self._build_idle()

    def _build_topbar(self):
        bar = tk.Frame(self, bg=STATUS_BG)
        bar.grid(row=0, column=0, sticky="ew")
        if self.logo_image is not None:
            logo = tk.Label(bar, image=self.logo_image, bg=STATUS_BG, cursor="hand2")
            logo.pack(side="left", padx=(self.S(22), self.S(28)), pady=self.S(10))
            logo.bind("<Button-1>", lambda e: self.show_view("home"))
        self.view_buttons, self.view_tabs = {}, {}
        for key, text, color, _ in self.sections():
            # a tab: icon in the section's colour, and a line under the open one
            tab = tk.Frame(bar, bg=STATUS_BG)
            btn = HoverButton(tab, text=f" {text}", font=(FONT, 12, "bold"), padx=12, pady=8,
                              bg=STATUS_BG, hover=PANEL, fg=MUTED,
                              image=self.icon(key, MUTED), compound="left",
                              command=lambda k=key: self.show_view(k))
            btn.pack(fill="x")
            tab.line = tk.Frame(tab, bg=STATUS_BG, height=self.S(3))
            tab.line.pack(fill="x")
            tab.bar = tk.Frame(tab.line, bg=color)
            tab.pack(side="left", padx=(0, 2))
            self.view_buttons[key] = btn
            self.view_tabs[key] = tab
        self.right_buttons = right = {}
        for key, text, bg, hover, command, left in (
                ("settings", "Settings", None, None, self.open_settings, 6),
                ("lock", "Lock", None, None, self.lock, 6),
                ("search", "Search", None, None, self.open_search, 6)):
            right[key] = HoverButton(bar, text=f" {text}", bg=STATUS_BG, hover=PANEL, fg=MUTED,
                                     font=(FONT, 10, "bold"), compound="left", command=command,
                                     image=self.icon(key, MUTED, 15))
            right[key].pack(side="right", padx=(0, self.S(22) if key == "settings" else 6))
        self.staff_unlock_btn = HoverButton(
            bar, text=" Office Staff", bg="primary", font=(FONT, 10, "bold"),
            image=self.icon("home", "#ffffff", 15), compound="left",
            command=lambda: self.show_view("home"),
        )
        # A narrow screen (or Windows display scaling) would push Exit off the edge: tighten the tabs,
        # then show Lock and Settings as icons only, until the bar fits.
        screen = self.winfo_screenwidth()
        bar.update_idletasks()
        if bar.winfo_reqwidth() > screen:
            for btn in self.view_buttons.values():
                btn.config(font=(FONT, 11, "bold"), padx=8)
            bar.update_idletasks()
        if bar.winfo_reqwidth() > screen:
            for key in ("settings", "lock", "search"):
                if right[key].cget("image"):
                    right[key].config(compound="none")  # with an image set, "none" shows only the image

    def _apply_topbar_mode(self):
        """Cleaner-only mode shows just the Cleaner tab, Office Staff and Lock (no Settings);
        otherwise the full bar, packed in the same order as when it was built."""
        right = self.right_buttons
        for btn in list(self.view_tabs.values()) + list(right.values()) + [self.staff_unlock_btn]:
            btn.pack_forget()
        for k, _, _, _ in self.sections():
            if not self.cleaner_locked or k == "cleaner":
                self.view_tabs[k].pack(side="left", padx=(0, 2))
        if self.cleaner_locked:
            right["lock"].pack(side="right", padx=(0, self.S(22)))
            self.staff_unlock_btn.pack(side="right", padx=(0, 6))
        else:
            right["settings"].pack(side="right", padx=(0, self.S(22)))
            right["lock"].pack(side="right", padx=(0, 6))
            right["search"].pack(side="right", padx=(0, 6))

    def sections(self):
        """(view, tab name, colour, hover) for the tabs and Home tiles."""
        # one accent for every section: colour is kept for status (red overdue, amber waiting, green done)
        return [(key, name, TEAL, TEAL_HOVER) for key, name in (
            ("home", "Home"), ("tokens", "Laundry"), ("rent", "Rent"), ("drawer", "Drawer"), ("keys", "Keys"),
            ("post", "Post"), ("visitors", "Visitors"), ("cleaner", "Cleaner"))]

    def _grow_underline(self, bar, step=0):
        if not getattr(bar, "active", False):
            return
        steps = 8
        t = 1 - (1 - step / steps) ** 3
        bar.place(relx=0.5, rely=0, relheight=1, relwidth=max(0.05, t), anchor="n")
        if step < steps:
            self.after(16, self._grow_underline, bar, step + 1)

    def celebrate(self, amount, caption):
        """A big tick in the middle of the screen for a moment after money is taken. Tap to close.
        Drawn in its own borderless window whose background colour Windows makes see-through, so
        only the rounded card shows over whatever is underneath."""
        import uikit
        if self.view == "idle" or uikit.Image is None:
            return
        old = getattr(self, "_celebration", None)
        if old is not None and old.winfo_exists():
            old.destroy()
        S = self.S
        w, h = S(360), S(270)
        key = mix(PANEL, "#000000", 0.25)  # close to the page colour, so the card's soft edge blends in
        top = self._celebration = tk.Toplevel(self)
        top.overrideredirect(True)
        top.configure(bg=key)
        try:
            top.attributes("-transparentcolor", key)
            top.attributes("-topmost", True)
        except tk.TclError:
            pass
        x = self.winfo_rootx() + (self.winfo_width() - w) // 2
        y = self.winfo_rooty() + int(self.winfo_height() * 0.46) - h // 2
        top.geometry(f"{w}x{h}+{x}+{y}")
        c = tk.Canvas(top, width=w, height=h, bg=key, highlightthickness=0, bd=0)
        c.pack()
        card = uikit.card_image(w, h, PANEL_2, key, S(22), 0, outline=mix(PANEL_2, "#ffffff", 0.08))
        c.create_image(0, 0, image=card, anchor="nw")
        c._card = card
        badge = c.create_image(w / 2, S(96), anchor="center")
        c.create_text(w / 2, S(178), text=amount, fill=TEXT, font=uikit.display_font(self, 26, "semibold"))
        c.create_text(w / 2, S(216), text=caption, fill=MUTED, font=(FONT, 12))
        c.bind("<Button-1>", lambda e: top.destroy())
        sizes = [0.55, 0.75, 0.92, 1.04, 1.0]

        def pop(i=0):
            if not top.winfo_exists():
                return
            img = uikit.success_badge(int(S(92) * sizes[i]), GREEN, PANEL_2)
            c.itemconfigure(badge, image=img)
            c._badge = img
            if i < len(sizes) - 1:
                self.after(28, pop, i + 1)

        pop()
        self.after(1300, lambda: top.winfo_exists() and top.destroy())

    def show_view(self, key):
        views = {"home": self.home_view, "tokens": self.token_view, "rent": self.rent_view,
                 "drawer": self.drawer_view, "keys": self.key_view, "post": self.post_view,
                 "visitors": self.visitor_view, "cleaner": self.cleaner_view}
        if key not in views:
            key = "home"
        if self.cleaner_locked and key != "cleaner":
            dlg = PinDialog(
                self, self, "Office Staff", "Enter Staff PIN",
                ["Enter your office staff PIN to open Gatehouse."],
                confirm_text="Unlock",
                confirm_bg=BLUE, confirm_hover=BLUE_HOVER,
            )
            if not dlg.show():
                self._pin_locked_out(dlg)
                return
            self.cleaner_locked = False
            self._apply_topbar_mode()
        self.view = key
        for k, _, color, hover in self.sections():
            btn, tab = self.view_buttons[k], self.view_tabs[k]
            if k == key:
                btn.set_colors(PANEL, PANEL, TEXT)
                tab.bar.active = True
                self._grow_underline(tab.bar)
            else:
                btn.set_colors(STATUS_BG, PANEL, MUTED)
                tab.bar.active = False  # stops an underline that is still growing
                tab.bar.place_forget()
        views[key].tkraise()
        if key == "rent":
            self.rent_view.refresh()
        elif key == "drawer":
            self.drawer_view.refresh()
        elif key == "keys":
            self.key_view.refresh()
        elif key == "post":
            self.post_view.refresh()
        elif key == "visitors":
            self.visitor_view.refresh()
        elif key == "cleaner":
            self.cleaner_view.refresh()
        elif key == "home":
            self._animate_home = True  # figures count up when the page is opened, not on every refresh
            self.refresh_home()

    # ---- home ------------------------------------------------------------
    def _build_home(self):
        """Home: a greeting, a card per section with its headline figure and a 14-day trend, then
        what needs attention (each with a button to go there) beside a timeline of today."""
        import uikit
        S = self.S
        page = tk.Frame(self.home_view, bg=BG)
        page.place(relx=0.5, rely=0.5, relwidth=0.93, relheight=0.95, anchor="center")

        head = tk.Frame(page, bg=BG)
        head.pack(fill="x", padx=S(12))
        left = tk.Frame(head, bg=BG)
        left.pack(side="left")
        self.home_greeting = tk.Label(left, text="", font=uikit.display_font(self, 30, "semibold"), fg=TEXT, bg=BG,
                                      anchor="w")
        self.home_greeting.pack(anchor="w")
        self.home_date = tk.Label(left, text="", font=(FONT, 13), fg=MUTED, bg=BG, anchor="w")
        self.home_date.pack(anchor="w")
        HoverButton(head, text="End of day  ›", font=(FONT, 10, "bold"), padx=14, pady=6,
                    command=self.open_end_of_day).pack(side="right", anchor="s", pady=(0, S(4)), padx=(S(8), 0))
        HoverButton(head, text="Monthly summary  ›", font=(FONT, 10, "bold"), padx=14, pady=6,
                    command=self.open_monthly_summary).pack(side="right", anchor="s", pady=(0, S(4)), padx=(S(10), 0))
        HoverButton(head, text="Notice board  ›", font=(FONT, 10, "bold"), padx=14, pady=6,
                    command=self.open_notice_board).pack(side="right", anchor="s", pady=(0, S(4)), padx=(S(10), 0))
        self.home_summary = tk.Label(head, text="", font=(FONT, 11, "bold"), padx=S(16), pady=S(7), bg=BG)
        self.home_summary.pack(side="right", anchor="s", pady=(0, S(4)))

        tiles = tk.Frame(page, bg=BG)
        tiles.pack(fill="x", pady=(S(14), 0))
        colors = {key: color for key, _, color, _ in self.sections()}
        self.home_stats, self.home_hero = {}, {}
        self.home_details = []
        for i, (key, title, rows) in enumerate([
                ("tokens", "Laundry",
                 ("Takings today", "Sales today", "Petty cash today", "Washing tokens", "Dryer tokens")),
                ("rent", "Rent",
                 ("Taken today", "Awaiting check", "In safe · not banked", "Banked this month", "Last banked")),
                ("drawer", "Drawer", ("In the drawer now", "Petty cash out", "Last counted", "Last banked")),
                ("keys", "Keys", ("Keys out now", "Overdue", "Issued today", "Returned today")),
                ("post", "Post", ("Waiting to hand over", "Received today", "Sent today", "Postage this month")),
                ("visitors", "Visitors", ("In the building now", "Visitors today", "Signed out today",
                                          "This month"))]):
            accent = colors[key]
            tiles.columnconfigure(i, weight=1, uniform="tile")
            card = uikit.Card(tiles, self, fill=PANEL, pad=16, on_click=lambda k=key: self.show_view(k))
            card.grid(row=0, column=i, sticky="nsew")
            body = card.inner
            top = tk.Frame(body, bg=PANEL)
            top.pack(fill="x")
            icon = self.icon(key, accent, 20)
            if icon is not None:
                tk.Label(top, image=icon, bg=uikit.core.mix(PANEL, accent, 0.18), padx=S(8), pady=S(8)).pack(side="left")
            tk.Label(top, text=title, font=(FONT, 13, "bold"), fg=TEXT, bg=PANEL).pack(side="left", padx=(S(10), 0))
            tk.Label(top, text="›", font=(FONT, 20), fg=DIM, bg=PANEL).pack(side="right")
            hero = tk.Label(body, text="", font=uikit.display_font(self, 26, "semibold"), fg=TEXT, bg=PANEL, anchor="w")
            hero.pack(fill="x", pady=(S(14), 0))
            caption = tk.Label(body, text="", font=(FONT, 10), fg=MUTED, bg=PANEL, anchor="w", justify="left")
            caption.pack(fill="x")
            caption.bind("<Configure>", lambda e, c=caption: c.config(wraplength=max(60, e.width - 2)))
            spark = tk.Label(body, bg=PANEL, anchor="w", bd=0)
            spark.pack(fill="x", pady=(S(10), 0))
            # the figures under the line: hidden when the card is too narrow for them (a small screen)
            details = tk.Frame(body, bg=PANEL)
            details.pack(fill="x")
            self.home_details.append(details)
            tk.Frame(details, bg=BORDER, height=1).pack(fill="x", pady=(S(10), S(8)))
            values = []
            for j, label in enumerate(rows):
                row = tk.Frame(details, bg=PANEL)
                if j:  # the first figure is the big one above
                    row.pack(fill="x", pady=1)
                tk.Label(row, text=label, font=(FONT, 10), fg=MUTED, bg=PANEL).pack(side="left")
                value = tk.Label(row, text="", font=(FONT, 11, "bold"), fg=TEXT, bg=PANEL)
                value.pack(side="right")
                values.append(value)
            self.home_stats[key] = values
            self.home_hero[key] = (hero, caption, spark, accent)
            card.finish()
        tiles.bind("<Configure>", lambda e: self.after_idle(self._fit_home_details), add="+")

        bottom = tk.Frame(page, bg=BG)
        bottom.pack(fill="both", expand=True, pady=(S(6), 0))
        bottom.columnconfigure(0, weight=3, uniform="bottom")
        bottom.columnconfigure(1, weight=2, uniform="bottom")
        bottom.rowconfigure(0, weight=1)
        for col, attr, title in ((0, "home_attention", "Needs attention"), (1, "home_today", "Today")):
            card = uikit.Card(bottom, self, fill=PANEL, fixed_height=S(200))
            card.grid(row=0, column=col, sticky="nsew")
            tk.Label(card.inner, text=title, font=(FONT, 13, "bold"), fg=TEXT, bg=PANEL, anchor="w").pack(fill="x")
            box = tk.Frame(card.inner, bg=PANEL)
            box.pack(fill="both", expand=True, pady=(S(8), 0))
            setattr(self, attr, box)

    def _fit_home_details(self):
        """Shows the figures under each Home card only if every card has room for them all."""
        fits = True
        for details in self.home_details:
            width = details.master.winfo_width()
            for row in details.winfo_children()[1:]:
                need = sum(w.winfo_reqwidth() for w in row.winfo_children()) + self.S(12)
                if row.winfo_manager() and need > width:
                    fits = False
        for details in self.home_details:
            if fits and not details.winfo_manager():
                details.pack(fill="x")
            elif not fits and details.winfo_manager():
                details.pack_forget()

    def _quick_actions(self, parent):
        """Big buttons to the usual jobs, for when nothing has happened yet today."""
        S = self.S
        colors = {key: color for key, _, color, _ in self.sections()}
        grid = tk.Frame(parent, bg=PANEL)
        grid.pack(fill="x", pady=(S(10), 0))
        for i, (text, key) in enumerate((("Sell laundry tokens", "tokens"), ("Take a rent payment", "rent"),
                                         ("Sign a visitor in", "visitors"), ("Log post", "post"),
                                         ("Issue keys", "keys"), ("Count the drawer", "drawer"))):
            grid.columnconfigure(i % 2, weight=1, uniform="quick")
            color = colors[key]
            HoverButton(grid, text=text, font=(FONT, 10, "bold"), bg=mix(PANEL, color, 0.16),
                        hover=mix(PANEL, color, 0.28), fg=TEXT, padx=10, pady=7,
                        command=lambda k=key: self.show_view(k)).grid(row=i // 2, column=i % 2, sticky="ew",
                                                                     padx=S(3), pady=S(3))

    def _bind_click(self, widget, handler):
        """Makes a whole tile clickable (buttons keep their own command)."""
        if not isinstance(widget, tk.Button):
            widget.bind("<Button-1>", handler)
            widget.config(cursor="hand2")
        for child in widget.winfo_children():
            self._bind_click(child, handler)

    def refresh_home(self):
        now = datetime.now()
        today = now.date()
        part = "morning" if now.hour < 12 else "afternoon" if now.hour < 17 else "evening"
        self.home_greeting.config(text=f"Good {part}")
        self.home_date.config(text=now.strftime("%A %d %B %Y"))

        s = summarise([r for r in self.records if r["dt"].date() == today], self.petty_receipts())
        takings, sales, petty, wash_left, dry_left = self.home_stats["tokens"]
        takings.config(text=fmt_money(s["total"]))
        sales.config(text=str(s["sales"] - s["voids"]))
        petty.config(text=fmt_money(s["petty"]))
        in_drawer = drawer_expected(self.records)
        drawer_limit = self.bank_limit("drawer") * 100
        drawer_over = drawer_limit and in_drawer > drawer_limit
        stock, low = token_stock(self.records), self.low_stock_levels()
        running_low = [name for key, name in (("wash", "washing"), ("dry", "dryer"))
                       if stock is not None and stock[key] < low[key]]
        for label, key in ((wash_left, "wash"), (dry_left, "dry")):
            label.config(text="not tracked" if stock is None else f"{stock[key]} in stock",
                         fg=MUTED if stock is None else AMBER if stock[key] < low[key] else TEXT)

        _, petty_out, counted_at, banked_at = self.home_stats["drawer"]
        open_petty = open_advances(self.records)
        petty_out.config(text=f"{fmt_money(-sum(r['total'] for r in open_petty))}  ({len(open_petty)})"
                         if open_petty else "none", fg=AMBER if open_petty else TEXT)
        counted = max((r["dt"] for r in self.records if r["type"] == TYPE_COUNT), default=None)
        counted_at.config(text=friendly_date(counted.date(), today) if counted else "never")
        banked = max((r["dt"] for r in self.records if r["type"] == TYPE_BANKED), default=None)
        banked_at.config(text=friendly_date(banked.date(), today) if banked else "never")

        visits = [v for v in self.visitors.visits().values() if not v["voided_at"]]
        _, v_today, v_out, v_month = self.home_stats["visitors"]
        v_today.config(text=str(sum(1 for v in visits if v["dt"].date() == today)))
        v_out.config(text=str(sum(1 for v in visits if v["out_at"] and v["out_at"].date() == today)))
        v_month.config(text=str(sum(1 for v in visits if v["dt"].date() >= today.replace(day=1))))

        rent, store = self.rent_module, self.rent
        pays = list(store.payments().values())
        taken = [p for p in pays if p["dt"].date() == today and not p["cancelled_at"]]
        awaiting = [p for p in pays if store.status(p) == rent.S_AWAITING]
        in_safe = [p for p in pays if store.status(p) == rent.S_IN_SAFE]

        def money_count(ps):
            return f"{fmt_money(sum(p['total'] for p in ps))}  ({len(ps)})"

        unbanked = sum(p["total"] for p in awaiting + in_safe)
        rent_limit = self.bank_limit("rent") * 100
        rent_over = rent_limit and unbanked > rent_limit
        for i, (label, ps) in enumerate(zip(self.home_stats["rent"], (taken, awaiting, in_safe))):
            label.config(text=money_count(ps), fg=AMBER if rent_over and i and ps else TEXT)
        month = [d for d in store.deposits().values() if d["bank_date"] and d["bank_date"] >= today.replace(day=1)]
        self.home_stats["rent"][3].config(text=f"{fmt_money(sum(d['total'] for d in month))}  ({len(month)})")
        last = max((d["bank_date"] for d in store.deposits().values() if d["bank_date"]), default=None)
        self.home_stats["rent"][4].config(text=day_text(last) if last else "never")

        keys = self.keys_module
        out = self.keys.out_now()
        late = sorted((l for l in out if self.keys.status(l) == keys.S_OVERDUE), key=lambda l: l["return_by"])
        n_out = sum(keys.key_count(l["out"]) for l in out)
        loans = [l for l in self.keys.loans().values() if not l["voided_at"]]
        issued = [l for l in loans if l["dt"].date() == today]
        back = [e for l in loans for e in l["events"] if e["Type"] == keys.K_RETURNED and e["dt"].date() == today]
        out_now, overdue, issued_today, back_today = self.home_stats["keys"]
        out_now.config(text=f"{n_out}  ({keys.plural(len(out), 'slip')})" if out else "none")
        overdue.config(text=str(len(late)) if late else "none", fg=RED if late else TEXT)
        issued_today.config(text=str(sum(keys.key_count(l["keys"]) for l in issued)))
        back_today.config(text=str(sum(keys.key_count(keys.text_to_keys(e["Keys"])) for e in back)))

        waiting = sorted(self.post.waiting(), key=lambda it: it["dt"])
        items_ = [it for it in self.post.items().values() if not it["voided_at"]]
        w, received, sent, postage = self.home_stats["post"]
        w.config(text=str(len(waiting)) if waiting else "none", fg=YELLOW if waiting else TEXT)
        received.config(text=str(sum(1 for it in items_ if it["incoming"] and it["dt"].date() == today)))
        sent.config(text=str(sum(1 for it in items_ if not it["incoming"] and it["dt"].date() == today)))
        postage.config(text=fmt_money(sum(it["cost"] for it in items_ if not it["incoming"]
                                          and it["dt"].date() >= today.replace(day=1))))

        items = []
        if self.log_problems:
            items.append((RED, "The token sales log was changed outside the app"))
        if self.rent.problems:
            items.append((RED, "The rent log was changed outside the app"))
        if self.keys.problems:
            items.append((RED, "The key log was changed outside the app"))
        if self.post.problems:
            items.append((RED, "The post log was changed outside the app"))
        if self.visitors.problems:
            items.append((RED, "The visitor log was changed outside the app"))
        if self.cleaner.problems:
            items.append((RED, "The cleaner log was changed outside the app"))
        forgotten_cleaner = self.cleaner.forgotten()
        if forgotten_cleaner:
            items.append((AMBER, f"{keys.plural(len(forgotten_cleaner), 'cleaner shift')} from an earlier day never "
                                 "checked out"))
        pending_supplies = self.cleaner.pending_requests()
        if pending_supplies:
            to_order = [r for r in pending_supplies if r["status"] == self.cleaner_module.R_PENDING]
            on_order = len(pending_supplies) - len(to_order)
            if to_order:
                items.append((ORANGE, f"{keys.plural(len(to_order), 'cleaning supply request')} waiting to be ordered: "
                                      f"{', '.join(r['items'] for r in to_order[:3])}"))
            if on_order:
                items.append((BLUE, f"{keys.plural(on_order, 'cleaning supply order')} waiting for delivery"))
        forgotten = self.visitors.forgotten()
        if forgotten:
            items.append((AMBER, f"{keys.plural(len(forgotten), 'visitor')} from an earlier day never signed out"))
        if waiting:
            who = ", ".join(sorted({it["to"] for it in waiting}))
            items.append((YELLOW, f"{keys.plural(len(waiting), 'post item')} for {who} waiting to be handed over "
                                  f"(oldest arrived {day_text(waiting[0]['dt'])})"))
        if late:
            first = late[0]
            items.append((RED, f"{keys.plural(len(late), 'key slip')} overdue: "
                               f"{first['property']} with {first['contractor']}, due back {day_text(first['return_by'])}"))
        if awaiting:
            n = len(awaiting)
            items.append((YELLOW, f"{n} rent payment{'s' if n != 1 else ''} ({fmt_money(sum(p['total'] for p in awaiting))}) "
                                  f"waiting to be checked"))
        if rent_over:
            items.append((AMBER, f"{fmt_money(unbanked)} of rent is waiting to be banked, over the "
                                 f"£{rent_limit // 100} limit"))
        if in_drawer < 0:
            items.append((RED, f"The cash drawer figure is below £0 ({fmt_money(in_drawer)}): count the cash "
                               "to put it right"))
        if drawer_over:
            items.append((AMBER, f"{fmt_money(in_drawer)} of token takings in the cash drawer, over the "
                                 f"£{drawer_limit // 100} limit, due for banking"))
        if in_safe:
            oldest = min(p["dt"] for p in in_safe)
            days = (today - oldest.date()).days
            if days > store.unbanked_days():
                items.append((AMBER, f"Rent in the safe since {day_text(oldest)} ({days} days), due for banking"))
        if running_low:
            items.append((AMBER, f"Running low on {' and '.join(running_low)} tokens "
                                 f"({stock['wash']} washing, {stock['dry']} dryer left)"))
        if self.cfg["drawer_enabled"] and self.cfg["com_port"] not in {p.device for p in available_ports()}:
            items.append((YELLOW, "Cash drawer not connected"))
        if any(pin_matches(DEFAULT_PIN, st) for st in self.cfg["staff"]):
            items.append((YELLOW, f"Default PIN {DEFAULT_PIN} still in use"))
        late_petty = [r for r in open_advances(self.records) if days_waiting(r, today) >= 1]
        if len(late_petty) == 1:
            r = late_petty[0]
            items.append((AMBER, f"Petty cash #{r['receipt']} ({fmt_money(-r['total'])} for {r['notes']}) taken by "
                                 f"{r['staff']} on {day_text(r['dt'])} is waiting for its receipt"))
        elif late_petty:
            r = late_petty[0]
            items.append((AMBER, f"{len(late_petty)} petty cash entries are waiting for receipts "
                                 f"({fmt_money(-sum(p['total'] for p in late_petty))}). Oldest: #{r['receipt']} "
                                 f"taken by {r['staff']} on {day_text(r['dt'])}"))
        if not items:
            items.append((GREEN, "Nothing needs attention"))

        self._fill_home(items)

    def end_of_day(self):
        """What's still open before the office closes, and what happened today.
        Returns (checks, figures): checks are (done, colour, text, target view or None),
        figures are (label, value). No drawer count: it isn't done every day, so it's shown
        as information only."""
        today = date.today()
        keys = self.keys_module

        def names(seq, limit=3):
            seq = list(seq)
            return ", ".join(seq[:limit]) + (f" and {len(seq) - limit} more" if len(seq) > limit else "")

        checks = []

        def check(problem, color, open_text, clear_text, target):
            checks.append((not problem, color if problem else GREEN, open_text if problem else clear_text, target))

        visitors_in = sorted(self.visitors.in_now(), key=lambda v: v["dt"])
        check(visitors_in, PINK, f"{keys.plural(len(visitors_in), 'visitor')} still signed in: "
                                 f"{names(v['name'] for v in visitors_in)}",
              "Every visitor has signed out", "visitors")
        cleaner_in = self.cleaner.in_now()
        check(cleaner_in, LIME, f"Cleaner still checked in: {names(s['cleaner'] for s in cleaner_in)}",
              "The cleaner has checked out", "cleaner")
        out = self.keys.out_now()
        late = [l for l in out if self.keys.status(l) == keys.S_OVERDUE]
        n_keys = sum(keys.key_count(l["out"]) for l in out)
        check(out, RED if late else ORANGE,
              f"{keys.plural(n_keys, 'key')} still out on {keys.plural(len(out), 'slip')}"
              + (f", {len(late)} overdue" if late else "") + f": {names(l['property'] for l in out)}",
              "Every key is back", "keys")
        waiting = sorted(self.post.waiting(), key=lambda it: it["dt"])
        check(waiting, YELLOW, f"{keys.plural(len(waiting), 'post item')} not handed over yet, for "
                               f"{names(sorted({it['to'] for it in waiting}))}",
              "All post has been handed over", "post")
        rent, store = self.rent_module, self.rent
        pays = list(store.payments().values())
        awaiting = [p for p in pays if store.status(p) == rent.S_AWAITING]
        check(awaiting, YELLOW, f"{keys.plural(len(awaiting), 'rent payment')} "
                                f"({fmt_money(sum(p['total'] for p in awaiting))}) waiting to be checked",
              "Every rent payment has been checked", "rent")
        petty = open_advances(self.records)
        check(petty, AMBER, f"{keys.plural(len(petty), 'petty cash advance')} "
                            f"({fmt_money(-sum(r['total'] for r in petty))}) still waiting for receipts",
              "No petty cash waiting for receipts", "petty")
        to_order = [r for r in self.cleaner.pending_requests() if r["status"] == self.cleaner_module.R_PENDING]
        if to_order:  # only worth a line when there's something to do
            check(to_order, ORANGE, f"{keys.plural(len(to_order), 'cleaning supply request')} to order: "
                                    f"{names(r['items'] for r in to_order)}", "", "cleaner")

        # what happened today
        s = summarise([r for r in self.records if r["dt"].date() == today], self.petty_receipts())
        taken = [p for p in pays if p["dt"].date() == today and not p["cancelled_at"]]
        loans = [l for l in self.keys.loans().values() if not l["voided_at"]]
        issued = sum(1 for l in loans if l["dt"].date() == today)
        back = sum(1 for l in loans for e in l["events"] if e["Type"] == keys.K_RETURNED and e["dt"].date() == today)
        items_ = [it for it in self.post.items().values() if not it["voided_at"] and it["dt"].date() == today]
        visits = [v for v in self.visitors.visits().values() if not v["voided_at"] and v["dt"].date() == today]
        in_safe = [p for p in pays if store.status(p) == rent.S_IN_SAFE]
        counted = max((r["dt"] for r in self.records if r["type"] == TYPE_COUNT), default=None)
        days = None if counted is None else (today - counted.date()).days
        counted_text = ("never" if days is None else "today" if days == 0 else "yesterday" if days == 1
                        else f"{day_text(counted)} ({days} days ago)")
        figures = [
            ("Laundry takings", f"{fmt_money(s['total'])}  ({keys.plural(s['sales'] - s['voids'], 'sale')})"),
            ("Petty cash out", fmt_money(s["petty"])),
            ("Rent taken", f"{fmt_money(sum(p['total'] for p in taken))}  ({keys.plural(len(taken), 'receipt')})"),
            ("Rent in the safe, not banked", f"{fmt_money(sum(p['total'] for p in in_safe))}  ({len(in_safe)})"),
            ("Key slips issued / returned", f"{issued} / {back}"),
            ("Post in / sent", f"{sum(1 for it in items_ if it['incoming'])} / "
                               f"{sum(1 for it in items_ if not it['incoming'])}"),
            ("Visitors", str(len(visits))),
            ("Cash in the drawer", fmt_money(drawer_expected(self.records))),
            ("Drawer last counted", counted_text),
        ]
        return checks, figures

    def open_end_of_day(self):
        EndOfDayDialog(self, self).show()

    def open_notice_board(self):
        self.noticeboard_module.open_editor(self)

    def notice_changed(self):
        """After the notice board is edited: redrawn if the idle screen is showing it."""
        if self.view == "idle":
            self._layout_idle()

    def open_monthly_summary(self):
        import monthly
        monthly.MonthlySummaryDialog(self).show()

    def _attention_target(self, text):
        """Which screen sorts out a 'needs attention' line."""
        low = text.lower()
        if "waiting for its receipt" in low or "waiting for receipts" in low:
            return "petty"
        for words, key in (((" pin ", "log was changed", "drawer not connected"), "settings"),
                           (("cleaner", "cleaning supply"), "cleaner"),
                           (("visitor",), "visitors"), (("post item",), "post"), (("key slip",), "keys"),
                           (("rent",), "rent"), (("cash drawer", "token takings"), "drawer"), (("tokens",), "tokens")):
            if any(w in f" {low} " for w in words):
                return key
        return None

    def _attention_action(self, text):
        """(button text, what it does) for a Needs attention line, or None."""
        target = self._attention_target(text)
        if not target:
            return None
        go = (self.open_settings if target == "settings" else self.settle_petty if target == "petty"
              else (lambda k=target: self.show_view(k)))
        return ("Hand in  ›" if target == "petty" else "Open  ›"), go

    def show_attention(self, items):
        """Every Needs attention line, each with its button, when Home has no room for them all."""
        dlg = Dialog(self, "Needs attention", resizable=True)
        dlg.heading("Needs attention", f"{len(items)} things")
        box = tk.Frame(dlg.body, bg=PANEL)
        box.pack(fill="both", expand=True, pady=(12, 0))

        def go_and_close(fn):
            dlg.close()
            fn()

        for n, (color, text) in enumerate(items):
            if n:
                tk.Frame(box, bg=BORDER, height=1).pack(fill="x")
            row = tk.Frame(box, bg=PANEL)
            row.pack(fill="x", pady=self.S(5))
            tk.Label(row, text="✓" if color == GREEN else "●", font=(FONT, 11, "bold"), fg=color,
                     bg=PANEL).pack(side="left", anchor="n")
            action = self._attention_action(text)
            if action:
                HoverButton(row, text=action[0], font=(FONT, 9, "bold"), padx=12, pady=4,
                            command=lambda fn=action[1]: go_and_close(fn)).pack(side="right", anchor="n")
            tk.Label(row, text=text, font=(FONT, 11), fg=TEXT, bg=PANEL, anchor="w", justify="left",
                     wraplength=self.S(640)).pack(side="left", fill="x", expand=True, padx=(self.S(10), self.S(12)))
        dlg.button_row("Close", cancel_text=None)
        dlg.show()

    def _fill_home(self, items):
        import uikit
        S = self.S
        today = date.today()
        problems = [i for i in items if i[0] != GREEN]
        if problems:  # the Needs attention list below says it: no second count up here
            self.home_summary.config(text="", bg=BG, padx=0, pady=0)
        else:
            self.home_summary.config(text="✓  All clear", fg=GREEN, bg=mix(BG, GREEN, 0.14), padx=self.S(16),
                                     pady=self.S(7))

        # attention: one line each, with a button to the screen that deals with it
        for w in self.home_attention.winfo_children():
            w.destroy()
        self.update_idletasks()
        room = self.home_attention.winfo_height()
        for n, (color, text) in enumerate(items):
            if n:
                rule = tk.Frame(self.home_attention, bg=BORDER, height=1)
                rule.pack(fill="x")
            row = tk.Frame(self.home_attention, bg=PANEL)
            row.pack(fill="x", pady=S(5))
            tk.Label(row, text="✓" if color == GREEN else "●", font=(FONT, 11, "bold"), fg=color,
                     bg=PANEL).pack(side="left", anchor="n", pady=(S(2), 0))
            action = self._attention_action(text)
            if action:
                HoverButton(row, text=action[0], font=(FONT, 9, "bold"), padx=12, pady=4,
                            command=action[1]).pack(side="right", anchor="n")
            tk.Label(row, text=text, font=(FONT, 11), fg=TEXT, bg=PANEL, anchor="w", justify="left",
                     wraplength=S(820)).pack(side="left", fill="x", expand=True, padx=(S(10), S(12)))
            # when the card is full, a button shows them all
            if room > 50 and n < len(items) - 1:
                self.home_attention.update_idletasks()
                if self.home_attention.winfo_reqheight() + S(48) > room:
                    left = len(items) - n - 1
                    tk.Frame(self.home_attention, bg=BORDER, height=1).pack(fill="x")
                    HoverButton(self.home_attention, text=f"Show all {len(items)}  ›", font=(FONT, 10, "bold"),
                                padx=12, pady=4, command=lambda: self.show_attention(items)).pack(
                        anchor="w", pady=(S(8), 0))
                    break

        # today: the latest few things that happened, across every section
        for w in self.home_today.winfo_children():
            w.destroy()
        events = self._today_events(today)
        if not events:
            tk.Label(self.home_today, text="Nothing recorded yet today. Start with:", font=(FONT, 11), fg=MUTED,
                     bg=PANEL, anchor="w").pack(fill="x", pady=(S(2), 0))
            self._quick_actions(self.home_today)
        for when, color, text in events[:9]:
            row = tk.Frame(self.home_today, bg=PANEL)
            row.pack(fill="x", pady=S(4))
            tk.Label(row, text=f"{when:%H:%M}", font=(FONT, 10), fg=MUTED, bg=PANEL, width=5,
                     anchor="w").pack(side="left")
            tk.Label(row, text="●", font=(FONT, 9), fg=color, bg=PANEL).pack(side="left", padx=(S(4), S(8)))
            tk.Label(row, text=text, font=(FONT, 10), fg=TEXT, bg=PANEL, anchor="w").pack(side="left", fill="x")
        if len(events) > 9:
            tk.Label(self.home_today, text=f"and {len(events) - 9} more earlier", font=(FONT, 9), fg=DIM,
                     bg=PANEL, anchor="w").pack(fill="x", pady=(S(4), 0))

        # the headline figure on each card, counting up, with its last 14 days as a line
        days = [today - timedelta(days=13 - i) for i in range(14)]
        petty = self.petty_receipts()
        by_day = summarise([r for r in self.records if r["dt"].date() >= days[0]], petty)["by_day"]
        pays = [p for p in self.rent.payments().values() if not p["cancelled_at"]]
        loans = [l for l in self.keys.loans().values() if not l["voided_at"]]
        post_items = [it for it in self.post.items().values() if not it["voided_at"] and it["incoming"]]
        keys = self.keys_module
        out = self.keys.out_now()
        late = sum(1 for l in out if self.keys.status(l) == keys.S_OVERDUE)
        taken_today = [p for p in pays if p["dt"].date() == today]
        waiting = self.post.waiting()
        in_drawer = drawer_expected(self.records)
        drawer_limit = self.bank_limit("drawer") * 100
        drawer_over = drawer_limit and in_drawer > drawer_limit
        in_building = self.visitors.in_now()
        visits = [v for v in self.visitors.visits().values() if not v["voided_at"]]
        figures = {
            "tokens": (by_day.get(today, [0, 0, 0])[2], fmt_money, "laundry takings today",
                       [by_day.get(d, [0, 0, 0])[2] for d in days]),
            "rent": (sum(p["total"] for p in taken_today), fmt_money,
                     f"rent taken today · {keys.plural(len(taken_today), 'receipt')}",
                     [sum(p["total"] for p in pays if p["dt"].date() == d) for d in days]),
            "keys": (sum(keys.key_count(l["out"]) for l in out), str,
                     "keys out now" + (f" · {late} slip{'s' if late != 1 else ''} overdue" if late else ""),
                     [sum(1 for l in loans if l["dt"].date() == d) for d in days]),
            "post": (len(waiting), str, "post waiting to be handed over",
                     [sum(1 for it in post_items if it["dt"].date() == d) for d in days]),
            "drawer": (in_drawer, fmt_money,
                       "below £0: count the cash" if in_drawer < 0 else
                       f"in the drawer · over the £{drawer_limit // 100} limit" if drawer_over else "in the drawer now",
                       [drawer_expected([r for r in self.records if r["dt"].date() <= d]) for d in days]),
            "visitors": (len(in_building), str, "in the building now",
                         [sum(1 for v in visits if v["dt"].date() == d) for d in days]),
        }
        self.update_idletasks()
        for key, (value, fmt, caption, trend) in figures.items():
            hero, cap, spark, accent = self.home_hero[key]
            if getattr(self, "_animate_home", False):
                uikit.count_up(hero, value, fmt)
            elif getattr(hero, "_count_job", None) is None:  # leave a count that's still running alone
                hero.config(text=fmt(value))
            alert = (key == "keys" and late) or (key == "drawer" and in_drawer < 0)
            cap.config(text=caption, fg=RED if alert else AMBER if key == "drawer" and drawer_over else MUTED)
            if not any(trend):
                spark.config(image="", text="", font=(FONT, 9), fg=DIM,
                             height=0, pady=S(18))
                spark.image = None
                continue
            width = spark.master.winfo_width()
            img = uikit.sparkline(trend, width if width > 60 else S(320), S(54), accent, PANEL)
            spark.config(image=img or "", text="", pady=0)
            spark.image = img

        self._fit_home_details()
        self._animate_home = False
        self._home_poll_sig = self._home_sig()

    def _home_sig(self):
        now = datetime.now()
        return (len(self.records), len(self.rent.entries), len(self.keys.entries),
                len(self.post.entries), len(self.visitors.entries), len(self.cleaner.entries),
                now.date(), now.minute // 5, self.drawer_status.cget("text"),
                self.warning_label.cget("text"))

    def _today_events(self, today):
        """(time, colour, text) for everything recorded today, newest first."""
        colors = {key: color for key, _, color, _ in self.sections()}
        voided = self.voided_receipts()
        out = []
        for r in self.records:
            if r["dt"].date() != today:
                continue
            if r["type"] == TYPE_SALE and r["receipt"] not in voided:
                out.append((r["dt"], colors["tokens"], f"Laundry · Flat {r['flat']} · {fmt_money(r['total'])}"))
            elif r["type"] == TYPE_FREE_TOKEN and r["receipt"] not in voided:
                out.append((r["dt"], colors["tokens"], f"Free token · Flat {r['flat']} · {describe_items(r['wash'], r['dry'])}"))
            elif r["type"] == TYPE_PETTY:
                out.append((r["dt"], colors["drawer"], f"Petty cash out · {fmt_money(-r['total'])} · {r['notes']}"))
            elif r["type"] == TYPE_BANKED:
                out.append((r["dt"], colors["drawer"], f"Token takings banked · {fmt_money(-r['total'])}"))
        for p in self.rent.payments().values():
            if p["dt"].date() == today and not p["cancelled_at"]:
                out.append((p["dt"], colors["rent"], f"Rent receipt {p['receipt']} · {p['name']} · {fmt_money(p['total'])}"))
        keys = self.keys_module
        for l in self.keys.loans().values():
            if l["voided_at"]:
                continue
            if l["dt"].date() == today:
                out.append((l["dt"], colors["keys"], f"Keys out · {l['property']} · {l['contractor']}"))
            for e in l["events"]:
                if e["Type"] == keys.K_RETURNED and e["dt"].date() == today:
                    out.append((e["dt"], colors["keys"], f"Keys back · {l['property']}"))
        for v in self.visitors.visits().values():
            if v["voided_at"]:
                continue
            if v["dt"].date() == today:
                out.append((v["dt"], colors["visitors"], f"Visitor in · {v['name']}"))
            if v["out_at"] and v["out_at"].date() == today:
                out.append((v["out_at"], colors["visitors"], f"Visitor out · {v['name']}"))
        for it in self.post.items().values():
            if it["dt"].date() == today and not it["voided_at"]:
                text = f"Post in for {it['to']}" if it["incoming"] else f"Post sent to {it['to'] or it['address']}"
                out.append((it["dt"], colors["post"], text))
        for sh in self.cleaner.shifts().values():
            if sh["dt"].date() == today and not sh["voided_at"]:
                out.append((sh["dt"], colors["cleaner"], f"Cleaner in · {sh['cleaner']}"))
        out.sort(key=lambda e: e[0], reverse=True)
        return out

    def _section(self, parent, number, title, top=18):
        row = tk.Frame(parent, bg=PANEL)
        row.pack(fill="x", pady=(top, 8))
        tk.Label(row, text=number, font=(FONT, 9, "bold"), fg=BG, bg=MUTED, width=2).pack(side="left")
        tk.Label(row, text=title, font=(FONT, 11, "bold"), fg=MUTED, bg=PANEL).pack(side="left", padx=8)
        return row

    def _build_sidebar(self):
        side = tk.Frame(self.token_view, bg=PANEL, width=self.S(420))
        side.grid(row=0, column=0, sticky="ns")
        side.pack_propagate(False)
        p = tk.Frame(side, bg=PANEL)
        p.pack(fill="both", expand=True, padx=self.S(22), pady=self.S(14))

        # Pack bottom controls first so Take payment · Open drawer is never clipped on 768p/900p or Touch screens
        bottom = tk.Frame(p, bg=PANEL)
        bottom.pack(side="bottom", fill="x", pady=(8, 0))
        total_row = tk.Frame(bottom, bg=PANEL)
        total_row.pack(fill="x", pady=(8, 10))
        tk.Label(total_row, text="Total", font=(FONT, 13), fg=MUTED, bg=PANEL).pack(side="left", anchor="s")
        self.total_label = tk.Label(total_row, text="£0.00", font=(FONT, 28, "bold"), fg=TEXT, bg=PANEL)
        self.total_label.pack(side="right")

        self.sell_btn = HoverButton(bottom, text="Take payment and open drawer", bg="primary",
                                    font=(FONT, 13, "bold"), pady=12, command=self.sell)
        self.sell_btn.pack(fill="x")

        self._section(p, "1", "Choose flat", top=0)
        self.flat_search = PlaceholderEntry(p, "Search flat number or name…")
        self.flat_search.pack(fill="x", ipady=5)
        self.flat_search.bind("<KeyRelease>", lambda e: self._paint_flat_buttons())
        self.flat_search.bind("<Return>", lambda e: self._select_single_match())
        self.flat_search.bind("<Escape>", lambda e: (self.flat_search.clear(), self._paint_flat_buttons()))
        self.flat_grid = tk.Frame(p, bg=PANEL)
        self.flat_grid.pack(fill="x", pady=(8, 0))
        tenant_row = tk.Frame(p, bg=PANEL)
        tenant_row.pack(fill="x", pady=(8, 0))
        self.history_link = tk.Label(tenant_row, text="History", font=(FONT, 10, "underline"), fg=TEAL,
                                     bg=PANEL, cursor="hand2")
        self.history_link.bind("<Button-1>", lambda e: self.open_history())
        self.tenant_label = tk.Label(tenant_row, text="", font=(FONT, 12, "bold"), fg=TEXT, bg=PANEL, anchor="w")
        self.tenant_label.pack(side="left", fill="x", expand=True)
        self._build_flat_grid()

        tokens = self._section(p, "2", "Add tokens")
        clear = tk.Label(tokens, text="Clear", font=(FONT, 10, "underline"), fg=MUTED, bg=PANEL, cursor="hand2")
        clear.pack(side="right")
        clear.bind("<Button-1>", lambda e: self.clear_sale())
        # up here, not in a row of its own: on a small screen that would push Take payment off the bottom
        HoverButton(tokens, text="Washing token stuck?", font=(FONT, 10), padx=10, pady=3,
                    command=self.give_free_token).pack(side="right", padx=(0, 12))
        if TOUCH:  # a touch-sized button makes this row tall: take it back from the gaps around it
            tokens.pack_configure(pady=(4, 2))
        self.wash_stepper = TokenStepper(p, "Washing tokens", TEAL, TEAL_HOVER, self.update_total)
        self.wash_stepper.pack(fill="x")
        self.dry_stepper = TokenStepper(p, "Dryer tokens", ORANGE, ORANGE_HOVER, self.update_total)
        self.dry_stepper.pack(fill="x", pady=(8, 0))

    def _build_flat_grid(self):
        for w in self.flat_grid.winfo_children():
            w.destroy()
        self.flat_buttons = {}
        for c in range(self.FLAT_COLUMNS):
            self.flat_grid.columnconfigure(c, weight=1, uniform="flat")
        for i, t in enumerate(self.tenants):
            btn = HoverButton(self.flat_grid, text=t["flat"], font=(FONT, 11, "bold"), padx=0, pady=7,
                              command=lambda f=t["flat"]: self.select_flat(f))
            btn.grid(row=i // self.FLAT_COLUMNS, column=i % self.FLAT_COLUMNS, sticky="nsew", padx=2, pady=2)
            btn.bind("<Enter>", lambda e, f=t["flat"]: self._show_tenant(f, hover=True), add="+")
            btn.bind("<Leave>", lambda e: self._show_tenant(self.selected_flat), add="+")
            self.flat_buttons[t["flat"]] = btn
        self._paint_flat_buttons()
        self._show_tenant(self.selected_flat)

    def _build_main(self):
        main = tk.Frame(self.token_view, bg=BG)
        main.grid(row=0, column=1, sticky="nsew", padx=self.S(24), pady=self.S(14))
        main.columnconfigure(0, weight=1)
        main.rowconfigure(3, weight=1)

        head = tk.Frame(main, bg=BG)
        head.grid(row=0, column=0, sticky="ew")
        tk.Label(head, text="Today", font=(FONT, 20, "bold"), fg=TEXT, bg=BG).pack(side="left")
        self.date_label = tk.Label(head, text="", font=(FONT, 12), fg=MUTED, bg=BG)
        self.date_label.pack(side="left", padx=12, pady=(8, 0))

        cards = tk.Frame(main, bg=BG)
        cards.grid(row=1, column=0, sticky="ew", pady=(10, 14))
        self.stat = {}
        for i, (key, title, accent) in enumerate([("wash", "Washing tokens", TEAL), ("dry", "Dryer tokens", ORANGE),
                                                   ("total", "Takings", GREEN), ("petty", "Petty cash", PURPLE),
                                                   ("sales", "Sales", MUTED)]):
            cards.columnconfigure(i, weight=1, uniform="card")
            import uikit
            click_fn = (lambda: self.show_view("drawer")) if key in ("total", "petty") else (
                       self.open_stock if key in ("wash", "dry") else None)
            holder = uikit.Card(cards, self, fill=PANEL, pad=2, radius=14, shadow=False, on_click=click_fn)
            holder.grid(row=0, column=i, sticky="nsew", padx=(0 if i == 0 else self.S(12), 0))
            card = holder.inner
            tk.Label(card, text=title, font=(FONT, 10, "bold"), fg=MUTED, bg=PANEL,
                     anchor="w").pack(fill="x", padx=16, pady=(8, 0))
            value = uikit.StatValue(card, text="0", font=(FONT, 20, "bold"), fg=TEXT, bg=PANEL, anchor="w")
            value.pack(fill="x", padx=16)
            sub = tk.Label(card, text="", font=(FONT, 10), fg=MUTED, bg=PANEL, anchor="w")
            sub.pack(fill="x", padx=16, pady=(0, 8))
            if click_fn is not None:
                holder.finish()
            self.stat[key] = (value, sub)

        bar = tk.Frame(main, bg=BG)
        bar.grid(row=2, column=0, sticky="ew", pady=(0, 10))
        tk.Label(bar, text="Transaction log", font=(FONT, 14, "bold"), fg=TEXT, bg=BG).pack(side="left")
        # the drawer's own actions (no sale, count, petty cash, banking) are on the Drawer screen
        more_button(bar, [("Details", lambda: self.open_entry(self.log)), ("Token stock", self.open_stock), None,
                          ("Void", self.void_selected, "danger")]).pack(side="right", padx=(8, 0))
        HoverButton(bar, text="Reports", font=(FONT, 10, "bold"),
                    command=self.open_reports).pack(side="right", padx=(8, 0))
        self.log_search = PlaceholderEntry(bar, "Search log…", width=18)
        self.log_search.pack(side="right", padx=(0, 4), ipady=4)
        self.log_search.bind("<KeyRelease>", lambda e: self.refresh_tree())

        table = tk.Frame(main, bg=PANEL)
        table.grid(row=3, column=0, sticky="nsew")
        # laundry only: sales, their voids and token stock. Everything else that moves cash
        # (no sale, petty cash, counts, banking) is on the Drawer screen.
        self.log = CardList(table, self, on_open=lambda: self.open_entry(self.log), tap_again_opens=True)
        self.log.pack(fill="both", expand=True)
        self.empty_label = EmptyState(table, self, "tokens")

    def _build_statusbar(self):
        bar = tk.Frame(self, bg=STATUS_BG)
        bar.grid(row=2, column=0, sticky="ew")
        self.drawer_dot = tk.Label(bar, text="●", font=(FONT, 11), fg=DIM, bg=STATUS_BG)
        self.drawer_dot.pack(side="left", padx=(14, 4), pady=6)
        self.drawer_status = tk.Label(bar, text="", font=(FONT, 10), fg=MUTED, bg=STATUS_BG)
        self.drawer_status.pack(side="left")
        self.message_label = tk.Label(bar, text="", font=(FONT, 10), fg=MUTED, bg=STATUS_BG)
        self.message_label.pack(side="left", padx=24)
        tk.Label(bar, text=f"Version {APP_VERSION}", font=(FONT, 9), fg=DIM, bg=STATUS_BG).pack(side="right", padx=(0, 14))
        self.warning_label = tk.Label(bar, text="", font=(FONT, 10, "bold"), fg=YELLOW, bg=STATUS_BG)
        self.warning_label.pack(side="right", padx=14)

    # ---- state helpers ---------------------------------------------------
    def save_cfg(self):
        try:
            save_config(self.cfg)
        except OSError as e:
            messagebox.showerror("Settings", f"Could not save config.json:\n\n{e}", parent=self)
        self.refresh_warning()
        self.update_drawer_status()

    def apply_fullscreen(self):
        """Full screen hides the taskbar and the window's title bar; F11 switches it for now."""
        self.attributes("-fullscreen", bool(self.cfg.get("fullscreen", True)))

    def idle_minutes(self):
        return parse_int(self.cfg.get("idle_minutes", DEFAULT_IDLE_MINUTES), DEFAULT_IDLE_MINUTES)

    def office_hours(self):
        """((hour, minute) the office opens, (hour, minute) it closes), Monday to Friday."""
        opens = parse_clock(self.cfg.get("office_opens", "")) or DEFAULT_OFFICE_HOURS[0]
        closes = parse_clock(self.cfg.get("office_closes", "")) or DEFAULT_OFFICE_HOURS[1]
        return (opens, closes) if opens < closes else DEFAULT_OFFICE_HOURS

    def office_day(self, now):
        """How far through the office day it is, 0..1 (0 before opening, 1 after closing), and
        whether the office opens at all today (weekdays only)."""
        (oh, om), (ch, cm) = self.office_hours()
        opens = now.replace(hour=oh, minute=om, second=0, microsecond=0)
        closes = now.replace(hour=ch, minute=cm, second=0, microsecond=0)
        progress = (now - opens).total_seconds() / (closes - opens).total_seconds()
        return min(1.0, max(0.0, progress)), now.weekday() < 5

    def bank_limit(self, which):
        """Whole pounds above which Home highlights money waiting to be banked (0 = never)."""
        default = DEFAULT_BANK_LIMITS[which]
        return parse_int(self.cfg.get(f"bank_limit_{which}", default), default)

    def max_float(self):
        """Pence staff may leave in the drawer when banking (Settings → General, whole £)."""
        return parse_int(self.cfg.get("max_float", DEFAULT_MAX_FLOAT), DEFAULT_MAX_FLOAT) * 100

    def low_stock_levels(self):
        return {"wash": parse_int(self.cfg.get("low_stock_washing", DEFAULT_LOW_STOCK), DEFAULT_LOW_STOCK),
                "dry": parse_int(self.cfg.get("low_stock_dryer", DEFAULT_LOW_STOCK), DEFAULT_LOW_STOCK)}

    def _note_activity(self, _event=None):
        self.last_activity = datetime.now()

    def _check_idle(self):
        """The idle screen, with half-entered forms cleared, once nobody has used the app for a while.
        Never while a dialog is open: someone may be in the middle of entering a PIN."""
        minutes = self.idle_minutes()
        if not minutes or self.view == "idle":
            return
        if datetime.now() - self.last_activity < timedelta(minutes=minutes):
            return
        if any(isinstance(w, tk.Toplevel) for w in self.winfo_children()):
            return
        self.lock()

    def lock(self):
        """Clears anything half-entered and shows the idle screen (the Lock button, or when idle)."""
        self.clear_sale()
        self.log_search.clear()
        self.refresh_tree()
        self.rent_view.reset()
        self.key_view.reset()
        self.post_view.reset()
        self.visitor_view.reset()
        self.cleaner_view.reset()
        self.set_message("")
        self.sleep()

    # ---- idle screen -----------------------------------------------------
    def _build_idle(self):
        """Covers the whole window while nobody is using the app: the time and what's waiting,
        but no money, since anyone passing can see the screen. Drawn on a canvas so the text
        sits straight on the soft background glow."""
        S = self.S
        self.idle_view = tk.Canvas(self, bg=BG, highlightthickness=0, bd=0)
        self.idle_logo = self._load_logo(height=84)
        self._idle_lines = None
        # quieter than the rest of the app's buttons: this is a resting screen, but still easy to tap.
        # Straight on the canvas, not in a frame: a frame's solid colour would show in the gap between them.
        self.idle_staff_btn = HoverButton(self.idle_view, text="Office Staff  →", bg="primary",
                                          font=(FONT, 13, "bold"), padx=30, pady=11, command=self.wake_staff)
        self.idle_cleaner_btn = HoverButton(self.idle_view, text="Cleaner  →", font=(FONT, 13), padx=30, pady=11,
                                            command=self.wake_cleaner)
        self.idle_notice_btn = HoverButton(self.idle_view, text="Edit notice board", font=(FONT, 13), padx=30,
                                           pady=11, command=self._idle_edit_notices)
        self.idle_view.bind("<Configure>", lambda e: self._layout_idle())
        # one screen: the clock, with the notice board (void properties) under it
        self._idle_part_at = datetime.now()
        self._idle_notice_part = self._idle_notice_parts = 0

    def _idle_edit_notices(self):
        """Any office staff PIN edits the notice board without unlocking the rest of the app."""
        if self.view == "idle":
            self.noticeboard_module.open_editor(self)

    def _idle_next_part(self, now):
        """A notice board too long for the screen shows each part in turn. Held while a dialog is open."""
        if (self._idle_notice_parts < 2
                or (now - self._idle_part_at).total_seconds() < NOTICE_PART_SECONDS
                or any(isinstance(w, tk.Toplevel) for w in self.winfo_children())):
            return
        self._idle_notice_part = (self._idle_notice_part + 1) % self._idle_notice_parts
        self._idle_part_at = now
        self._layout_idle()

    def _idle_wallpaper(self, w, h, progress):
        import uikit
        return uikit.glow_background(w, h, progress)

    def _layout_idle(self):
        import uikit
        c, S = self.idle_view, self.S
        w, h = c.winfo_width(), c.winfo_height()
        if w < 100 or h < 100:
            return
        c.delete("all")
        now = datetime.now()
        progress, _ = self.office_day(now)
        bg = self._idle_wallpaper(w, h, progress)  # the light moves through the office day
        self._idle_bg = c.create_image(0, 0, image=bg, anchor="nw") if bg is not None else None
        smooth = uikit.text_image("0", 20, TEXT) is not None  # drawn smoothly as an image
        voids = self.notices.voids()
        self._idle_notice_parts = 0
        # with void properties on the board, everything moves up and the clock gets smaller to make room
        logo_y = h * (0.075 if voids else 0.11)
        if self.idle_logo is not None:
            c.create_image(w / 2, logo_y, image=self.idle_logo)
        # the clock is the focus but leaves room to breathe: about a fifth of the height (negative size = pixels)
        px = int(min(h * 0.13, w * 0.09)) if voids else int(min(h * 0.2, w * 0.12))
        clock_y = h * 0.235 if voids else h * 0.39
        family = uikit.display_font(self, 10, "light")[0]
        self._idle_clock_px = px
        if smooth:
            self._idle_clock = c.create_image(w / 2, clock_y, anchor="center")
        else:
            self._idle_clock = c.create_text(w / 2, clock_y, text="", fill=TEXT, font=(family, -px))
        # the date is softer and smaller than the time, so the time is the one thing the eye lands on
        date_y = clock_y + px * 0.72
        self._idle_date = c.create_text(w / 2, date_y, text="", fill=mix(TEXT, MUTED, 0.45),
                                        font=uikit.display_font(self, 18 if voids else 20, "light"))
        info_gap = S(34) if voids else S(40)
        self._idle_info = c.create_text(w / 2, date_y + info_gap, text=self._idle_info_now(now.date()),
                                        fill=MUTED, font=(FONT, 13))
        self._idle_msg_i, self._idle_msg_at, self._idle_fading = 0, now, False
        self._idle_status_y = date_y + info_gap + (S(34) if voids else S(48))
        buttons = [self.idle_staff_btn, self.idle_cleaner_btn, self.idle_notice_btn]
        gap = S(12)
        x = (w - sum(b.winfo_reqwidth() for b in buttons) - gap * (len(buttons) - 1)) / 2
        for b in buttons:
            c.create_window(x, h * 0.92, window=b, anchor="w")
            x += b.winfo_reqwidth() + gap
        if voids:
            self._layout_notice(voids, w, self._idle_status_y + S(36), h * 0.92 - S(46), now.date())
        c.create_text(w - S(20), h - S(14), text=f"Version {APP_VERSION}", anchor="se", fill=MUTED,
                      font=(FONT, 9))
        self._idle_lines = None
        self._tick_idle(reschedule=False)

    def _layout_notice(self, voids, w, top, bottom, today):
        """The notice board under the clock: a panel with a coloured strip along the top, the void
        properties in big text, readable from across the office. Only the property and dates, so
        it's fine for anyone passing to see."""
        import uikit
        c, S = self.idle_view, self.S
        width = int(min(w * 0.86, S(1500)))
        x0, x1 = (w - width) / 2, (w + width) / 2
        pad = S(34)
        ix0, ix1 = x0 + pad, x1 - pad
        head_h, cols_h, row_h = S(70), S(40), S(66)
        per = max(1, int((bottom - top - head_h - cols_h - S(16)) // row_h))
        n = len(voids)
        parts = -(-n // per)
        self._idle_notice_parts = parts
        part = min(self._idle_notice_part, parts - 1)
        shown = voids[part * per:(part + 1) * per]
        height = int(head_h + cols_h + len(shown) * row_h + S(16))
        panel_fill = mix(BG, TEXT, 0.07)
        self._idle_panel = [uikit.pill_image(width, height, panel_fill, S(18), ring=mix(BG, TEXT, 0.16)),
                            uikit.pill_image(width - S(36), S(6), ORANGE, S(3))]
        if self._idle_panel[0] is not None:
            c.create_image(x0, top, image=self._idle_panel[0], anchor="nw")
            c.create_image(w / 2, top, image=self._idle_panel[1], anchor="center")
        else:
            c.create_rectangle(x0, top, x1, top + height, fill=panel_fill, outline="")
            c.create_rectangle(x0, top, x1, top + S(5), fill=ORANGE, outline="")
        # heading: what the board is, and how many
        hy = top + head_h / 2 + S(4)
        c.create_text(ix0, hy, text="Void properties", anchor="w", fill=TEXT,
                      font=uikit.display_font(self, 26, "semibold"))
        count = f"{n} {'property' if n == 1 else 'properties'}"
        if parts > 1:
            count += f"   ·   page {part + 1} of {parts}"
        c.create_text(ix1, hy, text=count, anchor="e", fill=MUTED, font=(FONT, 15))
        line = mix(panel_fill, TEXT, 0.14)
        c.create_line(ix0, top + head_h, ix1, top + head_h, fill=line)
        span = ix1 - ix0
        cols = (ix0, ix0 + span * 0.46, ix0 + span * 0.67, ix1)  # property, void since, target relet, days void
        cy = top + head_h + cols_h / 2 + S(2)
        for x, text, anchor in zip(cols, ("PROPERTY", "VOID SINCE", "TARGET RELET", "DAYS VOID"),
                                   ("w", "w", "w", "e")):
            c.create_text(x, cy, text=text, anchor=anchor, fill=MUTED, font=(FONT, 12, "bold"))
        prop_font, date_font = (FONT, 24, "bold"), (FONT, 22)
        ink = mix(TEXT, MUTED, 0.15)
        y0 = top + head_h + cols_h
        for r, v in enumerate(shown):
            y = y0 + r * row_h + row_h / 2
            c.create_line(ix0, y - row_h / 2, ix1, y - row_h / 2, fill=line)
            c.create_text(ix0, y, text=fit_text(v["property"], prop_font, cols[1] - cols[0] - S(24)), anchor="w",
                          fill=TEXT, font=prop_font)
            vd, td = v["void_date"], v["target_date"]
            c.create_text(cols[1], y, text=f"{vd.day} {vd:%b %Y}" if vd else v["void"], anchor="w", fill=ink,
                          font=date_font)
            if td is None:
                target, color = "Not set", MUTED
            elif td < today:
                target, color = f"{td.day} {td:%b %Y}  overdue", RED
            elif (td - today).days <= 7:
                target, color = f"{td.day} {td:%b %Y}", YELLOW
            else:
                target, color = f"{td.day} {td:%b %Y}", ink
            c.create_text(cols[2], y, text=fit_text(target, date_font, cols[3] - cols[2] - S(90)), anchor="w",
                          fill=color, font=date_font)
            days = (today - vd).days if vd else None
            c.create_text(ix1, y, text="" if days is None else str(max(0, days)), anchor="e", fill=TEXT,
                          font=(FONT, 24, "bold"))

    def _idle_lines_now(self):
        """What's waiting, as counts only, worded short so they fit on one line."""
        keys = self.keys_module
        out = self.keys.out_now()
        late = sum(1 for l in out if self.keys.status(l) == keys.S_OVERDUE)
        waiting = self.post.waiting()
        awaiting = sum(1 for p in self.rent.payments().values() if self.rent.status(p) == self.rent_module.S_AWAITING)
        visitors_in = len(self.visitors.in_now())
        cleaner_in = len(self.cleaner.in_now())
        supplies_pending = sum(1 for r in self.cleaner.pending_requests() if r["status"] == self.cleaner_module.R_PENDING)
        lines = []
        if cleaner_in:
            lines.append((TEAL, "Cleaner in"))
        if supplies_pending:
            lines.append((ORANGE, f"{supplies_pending} {'supply' if supplies_pending == 1 else 'supplies'} to order"))
        if visitors_in:
            lines.append((PINK, f"{keys.plural(visitors_in, 'visitor')} in"))
        if late:
            lines.append((RED, f"{keys.plural(late, 'key slip')} overdue"))
        if out:
            lines.append((ORANGE, f"{keys.plural(sum(keys.key_count(l['out']) for l in out), 'key')} out"))
        if waiting:
            lines.append((YELLOW, f"{len(waiting)} post waiting"))
        if awaiting:
            lines.append((YELLOW, f"{awaiting} rent to check"))
        return lines

    def _idle_info_now(self, today):
        """General information under the date: the week number and the next bank holiday.
        Nothing about money: anyone at the desk can see the idle screen."""
        parts = [f"Week {today.isocalendar()[1]}"]
        nxt = next_bank_holiday(today)
        if nxt:
            day, name = nxt
            days = (day - today).days
            when = "today" if days == 0 else "tomorrow" if days == 1 else f"in {days} days"
            parts.append(f"{name} {when}, {day:%a %d %b}")
        return "   ·   ".join(parts)

    def _idle_month_lines(self, today):
        """Proud, harmless totals for the month so far: counts only, never money or names."""
        def this_month(dt):
            return dt.date() >= today.replace(day=1)

        s = summarise([r for r in self.records if this_month(r["dt"])], self.petty_receipts())
        counts = [
            (sum(1 for v in self.visitors.visits().values() if not v["voided_at"] and this_month(v["dt"])),
             "visitor welcomed", "visitors welcomed"),
            (sum(1 for it in self.post.items().values() if not it["voided_at"] and this_month(it["dt"])),
             "post item handled", "post items handled"),
            (s["wash"] + s["dry"], "laundry token sold", "laundry tokens sold"),
            (sum(1 for l in self.keys.loans().values() if not l["voided_at"] and this_month(l["dt"])),
             "contractor key slip issued", "contractor key slips issued"),
            (sum(1 for sh in self.cleaner.shifts().values() if not sh["voided_at"] and this_month(sh["dt"])),
             "cleaning visit", "cleaning visits"),
        ]
        return [f"This month   ·   {n} {one if n == 1 else many}" for n, one, many in counts if n > 0]

    def _rotate_idle_info(self, now):
        """Every 10 seconds the line under the date fades to the next: the week and the next bank
        holiday, then each of this month's totals in turn."""
        if self._idle_fading or (now - self._idle_msg_at).total_seconds() < 10:
            return
        msgs = [self._idle_info_now(now.date())] + self._idle_month_lines(now.date())
        self._idle_msg_at = now
        if len(msgs) < 2:
            self.idle_view.itemconfig(self._idle_info, text=msgs[0])
            return
        self._idle_msg_i = (self._idle_msg_i + 1) % len(msgs)
        self._idle_fading = True
        item, text, steps = self._idle_info, msgs[self._idle_msg_i], 12

        def fade(step=0):
            if self.view != "idle" or item != self._idle_info:  # locked away or redrawn meanwhile
                self._idle_fading = False
                return
            if step < steps:  # out
                self.idle_view.itemconfig(item, fill=mix(MUTED, BG, (step + 1) / steps))
            elif step == steps:
                self.idle_view.itemconfig(item, text=text)
            elif step <= 2 * steps:  # and back in
                self.idle_view.itemconfig(item, fill=mix(BG, MUTED, (step - steps) / steps))
            else:
                self._idle_fading = False
                return
            self.after(30, lambda: fade(step + 1))

        fade()

    def _update_idle_glow(self, now):
        """The background glow follows the office day; redrawn only when it would look different."""
        if self._idle_bg is None:
            return
        c = self.idle_view
        bg = self._idle_wallpaper(c.winfo_width(), c.winfo_height(), self.office_day(now)[0])
        if bg is not None and c.itemcget(self._idle_bg, "image") != str(bg):
            c.itemconfig(self._idle_bg, image=bg)

    def _draw_idle_status(self, lines):
        """What's waiting, as one quiet centred line: a coloured dot and short soft text per item,
        no pills, so it reads as a notice rather than a dashboard. Wraps only on a narrow window."""
        c, S = self.idle_view, self.S
        w = c.winfo_width()
        font, gap, dot = (FONT, 12), S(30), S(16)  # dot: the dot plus the space after it
        ink = mix(TEXT, MUTED, 0.35)
        sizes = []
        for color, text in lines:
            t = c.create_text(0, 0, text=text, font=font, tags="measure")
            x0, _, x1, _ = c.bbox(t)
            sizes.append(x1 - x0 + dot)
        c.delete("measure")
        rows, row, width = [], [], 0
        for item, size in zip(lines, sizes):
            if row and width + gap + size > w * 0.9:
                rows.append((row, width))
                row, width = [], 0
            row.append((item, size))
            width += size + (gap if len(row) > 1 else 0)
        if row:
            rows.append((row, width))
        for r, (row, width) in enumerate(rows):
            x = (w - width) / 2
            y = self._idle_status_y + r * S(28)
            for (color, text), size in row:
                c.create_oval(x, y - S(3.5), x + S(7), y + S(3.5), fill=color, outline="", tags="status")
                c.create_text(x + dot, y, text=text, fill=ink, font=font, anchor="w", tags="status")
                x += size + gap

    def _tick_idle(self, reschedule=True):
        if self.view != "idle":
            return
        c = self.idle_view
        now = datetime.now()
        if getattr(self, "_idle_date", None) is not None:
            import uikit
            if c.type(self._idle_clock) == "image":
                img = uikit.text_image(now.strftime("%H:%M"), self._idle_clock_px, TEXT)
                if c.itemcget(self._idle_clock, "image") != str(img):
                    c.itemconfig(self._idle_clock, image=img)
            else:
                c.itemconfig(self._idle_clock, text=now.strftime("%H:%M"))
            c.itemconfig(self._idle_date, text=now.strftime("%A %d %B %Y"))
            self._rotate_idle_info(now)
            self._update_idle_glow(now)
            lines = self._idle_lines_now()
            if lines != self._idle_lines:  # redrawn only when something changed, so it doesn't flicker
                self._idle_lines = lines
                c.delete("status")
                self._draw_idle_status(lines)
            if reschedule:
                self._idle_next_part(now)
        if reschedule:
            # on the real second, so the minute changes on time rather than drifting
            if getattr(self, "_idle_tick_after", None):
                self.after_cancel(self._idle_tick_after)
            self._idle_tick_after = self.after(1000 - datetime.now().microsecond // 1000, self._tick_idle)

    def sleep(self):
        self.view = "idle"
        self._idle_lines = None
        self._idle_notice_part, self._idle_part_at = 0, datetime.now()
        self.idle_view.place(x=0, y=0, relwidth=1, relheight=1)
        self._layout_idle()  # the notice board may have changed while the app was in use
        tk.Misc.tkraise(self.idle_view)  # a canvas's own lift() raises drawn items, not the widget
        self.idle_view.focus_set()  # so the key that wakes it isn't typed into a box underneath
        self._tick_idle()

    def wake_staff(self):
        """Prompts for an Office Staff PIN and opens the full app."""
        if self.view != "idle":
            return
        dlg = PinDialog(
            self, self, "Office Staff", "Enter Staff PIN",
            ["Enter your office staff PIN to open Gatehouse."],
            confirm_text="Unlock",
            confirm_bg=BLUE, confirm_hover=BLUE_HOVER,
        )
        if not dlg.show():
            self._pin_locked_out(dlg)
            return
        self.cleaner_locked = False
        self._apply_topbar_mode()
        self.idle_view.place_forget()
        self.last_activity = datetime.now()
        self.show_view("home")

    def wake_cleaner(self):
        """Wakes directly into the Cleaner tab with all other tabs hidden."""
        if self.view != "idle":
            return
        self.cleaner_locked = True
        self._apply_topbar_mode()
        self.idle_view.place_forget()
        self.last_activity = datetime.now()
        self.show_view("cleaner")

    def find_staff(self, pin):
        if not pin:
            return None
        for s in self.cfg["staff"]:
            if pin_matches(pin, s):
                return s
        return None

    def tenant_name(self, flat):
        for t in self.tenants:
            if t["flat"] == flat:
                return t["name"]
        return ""

    def voided_receipts(self):
        return {r["ref"] for r in self.records if r["type"] == TYPE_VOID and r["ref"] is not None}

    def petty_receipts(self):
        return {r["receipt"] for r in self.records if r["type"] in (TYPE_PETTY, TYPE_PETTY_SETTLE)}

    def next_receipt(self):
        return (self.records[-1]["receipt"] + 1) if self.records else 1

    def set_message(self, text, color=None, action=None):
        """Shows a message in the status bar and, briefly, as a pop-up in the corner, which is much
        harder to miss. action: optional (button text, function), e.g. ("Give change", ...)."""
        color = color or MUTED
        self.message_label.config(text=text, fg=color)
        self._show_toast(text, color, action)

    def _show_toast(self, text, color, action=None):
        if getattr(self, "_toast", None) is not None:
            self._toast.destroy()
            self.after_cancel(self._toast_timer)
            self._toast = None
        if not text or self.view == "idle":  # never over the idle screen: it could show a payment
            return
        S = self.S
        toast = self._toast = tk.Frame(self, bg=PANEL_2, highlightthickness=1, highlightbackground=BORDER)
        icon = "✓" if color == GREEN else "!" if color in (RED, AMBER, YELLOW, ORANGE) else "i"
        tk.Label(toast, text=icon, font=(FONT, 13, "bold"), fg=color, bg=mix(PANEL_2, color, 0.2),
                 width=2).pack(side="left", padx=(S(14), 0), pady=S(12))
        tk.Label(toast, text=text, font=(FONT, 12), fg=TEXT, bg=PANEL_2, wraplength=S(520), justify="left",
                 anchor="w").pack(side="left", padx=S(14), pady=S(14))
        if action:
            label, command = action

            def run():
                self._show_toast("", color)
                command()

            HoverButton(toast, text=label, bg=color, hover=color, fg="#ffffff", font=(FONT, 11, "bold"),
                        command=run).pack(side="left", padx=(0, S(14)))
        import uikit
        uikit.slide_in(toast, dict(relx=1.0, rely=1.0, x=-S(24), y=-S(52), anchor="se"), dy=S(30))
        toast.lift()
        toast.bind("<Button-1>", lambda e: self._show_toast("", color))
        self._toast_timer = self.after(9000 if action else 5000, lambda: self._show_toast("", color))

    def apply_prices(self):
        self.wash_stepper.set_price(self.cfg["price_washing_pence"])
        self.dry_stepper.set_price(self.cfg["price_dryer_pence"])
        self.update_total()

    def on_tenants_changed(self):
        if self.selected_flat and self.selected_flat not in {t["flat"] for t in self.tenants}:
            self.selected_flat = None
        self._build_flat_grid()
        self.update_total()

    # ---- flat selection --------------------------------------------------
    def _flat_matches(self, tenant, query):
        if not query:
            return True
        q = query.lower()
        return tenant["flat"].lower().startswith(q) or q in tenant["name"].lower()

    def _paint_flat_buttons(self):
        query = self.flat_search.value()
        for t in self.tenants:
            btn = self.flat_buttons.get(t["flat"])
            if btn is None:
                continue
            if t["flat"] == self.selected_flat:
                btn.set_colors(TEAL, TEAL_HOVER, "#ffffff")
            elif self._flat_matches(t, query):
                btn.set_colors(GREY_BTN, GREY_HOVER, TEXT)
            else:
                btn.set_colors(PANEL, PANEL_2, DIM)

    def _select_single_match(self):
        query = self.flat_search.value()
        matches = [t for t in self.tenants if self._flat_matches(t, query)]
        exact = [t for t in matches if t["flat"].lower() == query.lower()]
        pick = exact or matches
        if query and len(pick) == 1:
            self.select_flat(pick[0]["flat"])

    def select_flat(self, flat):
        self.selected_flat = None if flat == self.selected_flat else flat
        self._paint_flat_buttons()
        self._show_tenant(self.selected_flat)
        self.update_total()

    def _show_tenant(self, flat, hover=False):
        if hover and TOUCH:  # a tap "hovers" too and never leaves: show only the flat actually picked
            return
        if not hover:  # the link belongs to the selected flat, not the one under the mouse
            if flat:
                self.history_link.pack(side="right", before=self.tenant_label)
            else:
                self.history_link.pack_forget()
        if not flat:
            self.tenant_label.config(text="No flat selected", fg=DIM)
            return
        name = self.tenant_name(flat) or "(no name on file)"
        self.tenant_label.config(text=f"Flat {flat}  ·  {name}", fg=MUTED if hover else TEXT)

    # ---- sale form -------------------------------------------------------
    def current_total(self):
        return (self.wash_stepper.qty * self.cfg["price_washing_pence"]
                + self.dry_stepper.qty * self.cfg["price_dryer_pence"])

    def update_total(self):
        if not hasattr(self, "sell_btn"):
            return
        total = self.current_total()
        self.total_label.config(text=fmt_money(total), fg=TEXT if total else DIM)
        self.sell_btn.set_enabled(bool(self.selected_flat) and total > 0)

    def clear_sale(self):
        self.selected_flat = None
        self.flat_search.clear()
        self.wash_stepper.set(0)
        self.dry_stepper.set(0)
        self._paint_flat_buttons()
        self._show_tenant(None)

    # ---- transactions ----------------------------------------------------
    def record_event(self, rtype, flat, name, wash, dry, total, staff_name, ref=None, notes="", parent=None):
        """Append to the CSV first. Returns the record, or None if it could not be saved."""
        rec = {"receipt": self.next_receipt(), "dt": datetime.now().replace(microsecond=0), "type": rtype,
               "flat": flat, "name": name, "wash": wash, "dry": dry, "total": total,
               "staff": staff_name, "ref": ref, "notes": notes, "tampered": False}
        rec["check"] = row_check(self.last_check, rec)
        try:
            append_record(rec)
        except PermissionError:
            messagebox.showerror(
                "Could not save", "sales_log.csv is open in another program (probably Excel).\n\n"
                "Close it and try again. Nothing was recorded and the drawer was not opened.",
                parent=parent or self)
            return None
        except OSError as e:
            messagebox.showerror("Could not save", f"Could not write to sales_log.csv:\n\n{e}\n\n"
                                 "Nothing was recorded and the drawer was not opened.", parent=parent or self)
            return None
        self.last_check = rec["check"]
        self.records.append(rec)
        self._set_log_tip()
        self.refresh_all()
        return rec

    def _open_drawer_after(self, rec, what):
        self.config(cursor="watch")
        self.update_idletasks()
        ok, msg = fire_drawer(self.cfg["com_port"], self.cfg["baud_rate"], self.cfg["drawer_enabled"])
        self.config(cursor="")
        self.update_drawer_status()
        if not ok:
            messagebox.showwarning(
                "Cash drawer did not open",
                f"The {what} WAS recorded (receipt #{rec['receipt']}), but the drawer could not be opened:\n\n"
                f"{msg}\n\nOpen the drawer with its key. Check the USB cable and the COM port in Settings.",
                parent=self)
        return ok

    def open_drawer_pulse(self, rec=None, what="refund"):
        if rec is not None:
            return self._open_drawer_after(rec, what)
        self.config(cursor="watch")
        self.update_idletasks()
        ok, _ = fire_drawer(self.cfg["com_port"], self.cfg["baud_rate"], self.cfg["drawer_enabled"])
        self.config(cursor="")
        self.update_drawer_status()
        return ok

    def _pin_locked_out(self, dlg):
        if dlg.locked_out:
            messagebox.showwarning("Cancelled", "Too many incorrect PIN attempts. Nothing was recorded.", parent=self)
            self.set_message("Cancelled: too many incorrect PIN attempts", RED)

    def sell(self):
        wash, dry = self.wash_stepper.qty, self.dry_stepper.qty
        if not self.selected_flat or wash + dry == 0:
            return
        short = self.stock_shortfall(wash, dry)
        if short:
            messagebox.showwarning("Not enough tokens", short, parent=self)
            self.refresh_all()
            return
        flat, name = self.selected_flat, self.tenant_name(self.selected_flat)
        total = self.current_total()
        dlg = PinDialog(self, self, "Confirm sale", f"Take {fmt_money(total)}",
                        [f"Flat {flat}  ·  {name or '(no name on file)'}", describe_items(wash, dry)],
                        confirm_text="Confirm & open drawer", cash_due=total)
        result = dlg.show()
        if not result:
            self._pin_locked_out(dlg)
            if not dlg.locked_out:
                self.set_message("Sale cancelled")
            return
        staff, _ = result
        short = self.stock_shortfall(wash, dry)  # checked again: stock may have changed while the PIN was typed
        if short:
            messagebox.showwarning("Not enough tokens", short + "\n\nNothing was recorded and the drawer was not opened.",
                                   parent=self)
            self.refresh_all()
            return
        change = dlg.change_pence
        notes = f"Cash given {fmt_money(dlg.given_pence)}, change {fmt_money(change)}" if change is not None else ""
        rec = self.record_event(TYPE_SALE, flat, name, wash, dry, total, staff["name"], notes=notes)
        if rec is None:
            return
        ok = self._open_drawer_after(rec, "sale")
        self.clear_sale()
        self.celebrate(fmt_money(total), f"Flat {flat} · {describe_items(wash, dry)}")
        self.set_message(f"✓ Sale #{rec['receipt']}: flat {flat}, {describe_items(wash, dry)}, {fmt_money(total)}"
                         + (f"  ·  GIVE {fmt_money(change)} CHANGE" if change else "")
                         + ("" if ok else "  (drawer did not open)"), GREEN if ok else YELLOW)

    def give_free_token(self):
        """A washing token given free because the tenant's got stuck in the machine: no money, but it
        leaves the stock and is logged against the flat and the staff member. The drawer opens
        because the tokens are kept in it."""
        flat = self.selected_flat
        if not flat:
            self.set_message("Choose the flat first, then press Washing token stuck? again.", AMBER)
            return

        def none_left():
            stock = token_stock(self.records)
            if stock is not None and stock["wash"] < 1:
                messagebox.showwarning("No washing tokens", "The app shows no washing tokens in stock, so nothing was "
                                       "recorded.\n\nIf there are more in the office, record them under Token stock "
                                       "(Tokens received, or Stock count) first.", parent=self)
                self.refresh_all()
                return True
            return False

        if none_left():
            return
        name = self.tenant_name(flat)
        dlg = PinDialog(self, self, "Free washing token", "Give 1 free washing token",
                        [f"Flat {flat}  ·  {name or '(no name on file)'}",
                         "To replace a token stuck in the machine. No money is taken. The drawer opens so you can "
                         "take the token out. It comes off the token stock and is logged under your name."],
                        confirm_text="Give token & open drawer", confirm_bg=ORANGE, confirm_hover=ORANGE_HOVER)
        result = dlg.show()
        if not result:
            self._pin_locked_out(dlg)
            return
        if none_left():  # checked again: stock may have changed while the PIN was typed
            return
        rec = self.record_event(TYPE_FREE_TOKEN, flat, name, 1, 0, 0, result[0]["name"],
                                notes="Replaced a token stuck in the washing machine")
        if rec is None:
            return
        ok = self._open_drawer_after(rec, "free token")
        if not self.wash_stepper.qty + self.dry_stepper.qty:  # keep a sale that's part-way through
            self.clear_sale()
        self.set_message(f"✓ Free token #{rec['receipt']}: give 1 washing token to flat {flat}"
                         + ("" if ok else "  (drawer did not open)"), GREEN if ok else YELLOW)

    def stock_shortfall(self, wash, dry):
        """Why this sale is for more tokens than the office has, or "" when there are enough."""
        stock = token_stock(self.records)
        if stock is None:
            return ""
        lines = [f"{label}: selling {want}, only {max(0, have)} in stock."
                 for label, want, have in (("Washing tokens", wash, stock["wash"]), ("Dryer tokens", dry, stock["dry"]))
                 if want > have]
        if not lines:
            return ""
        return ("\n".join(lines) + "\n\nIf there are more tokens in the office than the app thinks, record them "
                "under Token stock (Tokens received, or Stock count) first.")

    def void_selected(self, sel=None):
        """Voids the sale selected in the laundry log, or (from the Drawer screen) the sale or
        petty cash selected there."""
        if sel is None:
            sel = self.log.selection()
            if not sel:
                self.set_message("Select the sale you want to void in the log first. Petty cash is voided on the Drawer screen.", AMBER)
                return
        if not sel:
            self.set_message("Select the sale or petty cash entry you want to void first.", AMBER)
            return
        receipt = int(sel[0].split("-")[0])
        rec = next((r for r in self.records if r["receipt"] == receipt), None)
        if rec is None or rec["type"] not in (TYPE_SALE, TYPE_FREE_TOKEN, TYPE_PETTY, TYPE_PETTY_SETTLE):
            self.set_message("Only sales, free tokens and petty cash can be voided.", AMBER)
            return
        if receipt in self.voided_receipts():
            self.set_message(f"#{receipt} has already been voided.", AMBER)
            return
        settled = petty_advances(self.records).get(receipt, {}).get("settled")
        if settled:
            self.set_message(f"The receipt for petty cash #{receipt} has been handed in (#{settled['receipt']}). Void #{settled['receipt']} first, then this.", AMBER)
            return
        is_petty = rec["type"] in (TYPE_PETTY, TYPE_PETTY_SETTLE)
        if rec["total"] > 0:  # a sale, or petty cash change that was put back: the drawer goes down
            short = self.cash_short(rec["total"], "taken off the drawer by voiding this")
            if short:
                messagebox.showwarning("Void", short, parent=self)
                return
        if rec["type"] == TYPE_PETTY_SETTLE:
            back = rec["total"]
            heading, lines = f"Void petty cash receipt #{receipt}", [
                rec["notes"],
                f"Handed in by {rec['staff']} on {day_text(rec['dt'])} {rec['dt']:%H:%M}",
                (f"Take {fmt_money(back)} back out of the drawer." if back > 0 else
                 f"Put {fmt_money(-back)} back in the drawer." if back < 0 else "No cash moves.")
                + f" Petty cash #{rec['ref']} will be waiting for its receipt again."]
            confirm_text, notes = "Void & open drawer", f"Voids petty cash receipt #{receipt}: "
        elif is_petty:
            amount = fmt_money(-rec["total"])
            heading, lines = f"Void petty cash #{receipt}", [
                f"Petty cash {amount}  ·  {rec['notes']}",
                f"Taken by {rec['staff']} on {day_text(rec['dt'])} {rec['dt']:%H:%M}",
                f"Put {amount} back in the drawer. The drawer will open."]
            confirm_text, notes = "Void & open drawer", f"Voids petty cash #{receipt}: "
        elif rec["type"] == TYPE_FREE_TOKEN:
            heading, lines = f"Void free token #{receipt}", [
                f"Flat {rec['flat']}  ·  {rec['name'] or '(no name)'}",
                f"{describe_items(rec['wash'], rec['dry'])} on {day_text(rec['dt'])} {rec['dt']:%H:%M}",
                "It goes back into the token stock and no money is involved. The drawer will not open: "
                "to put the token back, use Open drawer · no sale."]
            confirm_text, notes = "Void free token", f"Voids free token #{receipt}: "
        else:
            heading, lines = f"Void sale #{receipt}", [
                f"Flat {rec['flat']}  ·  {rec['name'] or '(no name)'}",
                f"{describe_items(rec['wash'], rec['dry'])} on {day_text(rec['dt'])} {rec['dt']:%H:%M}",
                f"The drawer total goes down by {fmt_money(rec['total'])}. Tick the box below to open the "
                "cash drawer now to refund the tenant."]
            confirm_text, notes = "Void sale", f"Voids #{receipt}: "
        dlg = PinDialog(self, self, "Void", heading, lines, admin_only=True, reason_label="Reason",
                        confirm_text=confirm_text, confirm_bg=RED, confirm_hover=RED_HOVER,
                        check_label="Open cash drawer now to refund tenant" if rec["type"] == TYPE_SALE else None,
                        check_default=True)
        result = dlg.show()
        if not result:
            self._pin_locked_out(dlg)
            return
        staff, reason = result
        refund_drawer = rec["type"] == TYPE_SALE and dlg.checked
        full_notes = notes + reason + (" (drawer opened for refund)" if refund_drawer else "")
        void = self.record_event(TYPE_VOID, rec["flat"], rec["name"], -rec["wash"], -rec["dry"], -rec["total"],
                                 staff["name"], ref=receipt, notes=full_notes)
        if void is None:
            return
        if rec["type"] == TYPE_FREE_TOKEN:
            self.set_message(f"Free token #{receipt} voided: back in stock", YELLOW)
            return
        if not is_petty:
            if refund_drawer:
                ok = self.open_drawer_pulse(void, "refund")
                self.set_message(f"Sale #{receipt} voided ({fmt_money(rec['total'])}) · drawer opened for refund"
                                 + ("" if ok else "  (drawer did not open)"), YELLOW)
            else:
                self.set_message(f"Sale #{receipt} voided ({fmt_money(rec['total'])})", YELLOW)
            return
        ok = self._open_drawer_after(void, "void")
        if rec["type"] == TYPE_PETTY_SETTLE:
            msg = f"Petty cash receipt #{receipt} voided. " + (
                f"Take {fmt_money(rec['total'])} out of the drawer" if rec["total"] > 0 else
                f"Put {fmt_money(-rec['total'])} back in the drawer" if rec["total"] < 0 else "No cash moves")
        else:
            msg = f"Petty cash #{receipt} voided. Put {fmt_money(-rec['total'])} back in the drawer"
        self.set_message(msg + ("" if ok else "  (drawer did not open)"), YELLOW)

    def cash_short(self, pence, doing):
        """Cash can't leave the drawer if the drawer doesn't hold it: returns why not (doing says
        what was being done, e.g. "paid out"), or None if there's enough."""
        have = drawer_expected(self.records)
        if pence <= have:
            return None
        if have <= 0:
            return (f"By the app's figures the drawer is empty ({fmt_money(have)}), so {fmt_money(pence)} can't be "
                    f"{doing}.\n\nIf there really is cash in it, press Count cash on the Drawer screen first "
                    "so the app knows how much.")
        return (f"There's only {fmt_money(have)} in the drawer, so {fmt_money(pence)} can't be {doing}.\n\n"
                "If there's more cash in it than that, press Count cash on the Drawer screen first so the "
                "app knows how much.")

    def petty_cash(self):
        have = drawer_expected(self.records)
        if have <= 0:
            messagebox.showinfo("Petty cash", f"By the app's figures the drawer is empty ({fmt_money(have)}), so no "
                                "petty cash can be taken out.\n\nIf there really is cash in it, press Count cash on "
                                "the Drawer screen first so the app knows how much.", parent=self)
            return
        dlg = PinDialog(self, self, "Petty cash", "Take petty cash",
                        [f"Takes cash out of the drawer for an expense. In the drawer now: {fmt_money(have)}.",
                         "Recorded in the log with the amount, what it was for and your name. "
                         "When you're back, press Hand in receipt and put any change back."],
                        amount_label="Amount (£)", reason_label="What is it for? (e.g. cleaning supplies)",
                        confirm_text="Take cash & open drawer", confirm_bg=PURPLE, confirm_hover=PURPLE_HOVER,
                        amount_max=have, amount_max_text=f"There's only {fmt_money(have)} in the drawer. "
                                                         "Petty cash can't be more than that.")
        result = dlg.show()
        if not result:
            self._pin_locked_out(dlg)
            return
        staff, reason = result
        amount = dlg.amount_pence
        rec = self.record_event(TYPE_PETTY, "", "", 0, 0, -amount, staff["name"], notes=reason)
        if rec is None:
            return
        ok = self._open_drawer_after(rec, "petty cash")
        self.set_message(f"Petty cash #{rec['receipt']}: {fmt_money(amount)} taken by {staff['name']} for {reason}"
                         + ("" if ok else "  (drawer did not open)"), PURPLE_HOVER if ok else YELLOW)

    def settle_petty(self, picked=None):
        """Hand in the receipt for petty cash taken earlier: what was spent is recorded, and any
        change goes back in the drawer (or, if more was spent, the difference is paid out).
        picked: the petty cash to start on (e.g. from its Details)."""
        waiting = open_advances(self.records)
        if not waiting:
            self.set_message("No petty cash is waiting for a receipt.", AMBER)
            return
        result = HandInDialog(self, self, waiting, picked).show()
        if not result:
            return
        rec, receipts = result
        taken = -rec["total"]
        spent = sum(r["pence"] for r in receipts)
        back = taken - spent
        listing = ", ".join(f"{r['shop']} {fmt_money(r['pence'])}" for r in receipts)
        short = self.cash_short(-back, f"paid to {rec['staff']}") if back < 0 else None
        if short:
            messagebox.showwarning("Hand in receipt", f"{rec['staff']} spent {fmt_money(-back)} more than they took.\n\n"
                                   + short, parent=self)
            return
        todo = (f"Put {fmt_money(back)} change back" if back > 0 else
                f"Pay {fmt_money(-back)} to {rec['staff']}" if back < 0 else "No change")
        dlg = PinDialog(self, self, "Hand in receipt", todo,
                        [f"Petty cash #{rec['receipt']} · spent {fmt_money(spent)} of {fmt_money(taken)} "
                         f"on {len(receipts)} receipt{'s' if len(receipts) != 1 else ''}"
                         + (". The drawer will open." if back else ".")],
                        confirm_text="Hand in & open drawer" if back else "Hand in",
                        confirm_bg=PURPLE, confirm_hover=PURPLE_HOVER)
        result = dlg.show()
        if not result:
            self._pin_locked_out(dlg)
            return
        staff = result[0]
        photos = [r["photo"] for r in receipts if r["photo"] is not None]
        outcome = (f"change {fmt_money(back)} back in the drawer" if back > 0 else
                   f"{fmt_money(-back)} paid out to {rec['staff']}" if back < 0 else "no change")
        settle = self.record_event(TYPE_PETTY_SETTLE, "", "", 0, 0, back, staff["name"], ref=rec["receipt"],
                                   notes=f"Receipts for petty cash #{rec['receipt']} ({rec['notes']}): {listing}; "
                                         f"spent {fmt_money(spent)}, {outcome}"
                                         + (f" · {len(photos)} photo{'s' if len(photos) != 1 else ''}"
                                            if photos else ""))
        if settle is None:
            return
        try:
            for n, photo in enumerate(photos, 1):
                path = petty_photo_path(settle, n)
                os.makedirs(os.path.dirname(path), exist_ok=True)
                photo.save(path, "JPEG", quality=85)
        except OSError as e:
            messagebox.showwarning("Receipt photos", f"The receipts WERE handed in, but the photos could not be "
                                   f"saved:\n\n{e}\n\nKeep the paper receipts.", parent=self)
        if back == 0:
            self.set_message(f"✓ Petty cash #{rec['receipt']}: receipt for {fmt_money(spent)} handed in, no change",
                             GREEN)
            return
        ok = self._open_drawer_after(settle, "receipt")
        todo = f"PUT {fmt_money(back)} BACK IN THE DRAWER" if back > 0 else f"PAY {fmt_money(-back)} TO {rec['staff']}"
        self.set_message(f"✓ Petty cash #{rec['receipt']}: spent {fmt_money(spent)}  ·  {todo}"
                         + ("" if ok else "  (drawer did not open)"), GREEN if ok else YELLOW)

    def no_sale(self, reason=""):
        """Opens the drawer without a sale, e.g. to give change for a rent payment: a note goes in
        and the same amount in coins comes out, so the drawer total doesn't change. On the Drawer
        screen, and offered after a cash rent payment (reason filled in)."""
        dlg = PinDialog(self, self, "No sale", "Open drawer (no sale)",
                        ["Opens the cash drawer without a sale, e.g. to give change: put the note in and take "
                         "the same amount out in coins.", "This is recorded in the log with your name."],
                        reason_label="Reason (e.g. change for a £10 note, rent receipt 6201)", reason_value=reason,
                        confirm_text="Open drawer", confirm_bg=AMBER, confirm_hover=AMBER_HOVER)
        result = dlg.show()
        if not result:
            self._pin_locked_out(dlg)
            return
        staff, reason = result
        rec = self.record_event(TYPE_NOSALE, "", "", 0, 0, 0, staff["name"], notes=reason)
        if rec is None:
            return
        ok = self._open_drawer_after(rec, "no-sale")
        self.set_message(f"Drawer opened (no sale) by {staff['name']}" if ok else "No-sale recorded; drawer did not open",
                         MUTED if ok else YELLOW)

    def count_cash(self):
        """Count the drawer (e.g. at the end of the day). Any difference from what the app expects
        is recorded, so the drawer figure matches the real cash from then on."""
        expected = drawer_expected(self.records)
        dlg = PinDialog(self, self, "Count cash", "Count the cash in the drawer",
                        [f"Should be in the drawer: {fmt_money(expected)}",
                         "The drawer opens. Count all the cash, then put it back."],
                        confirm_text="Open drawer", confirm_bg=TEAL, confirm_hover=TEAL_HOVER)
        result = dlg.show()
        if not result:
            self._pin_locked_out(dlg)
            return
        staff = result[0]
        opened = self.record_event(TYPE_NOSALE, "", "", 0, 0, 0, staff["name"], notes="Opened to count the cash")
        if opened is None:
            return
        self._open_drawer_after(opened, "drawer opening")
        def build_count_preview(_dlg, body, vars_map):
            import uikit
            box = uikit.Card(body, self, fill=PANEL_2, radius=14, pad=14, shadow=False)
            box.pack(fill="x", pady=(self.S(14), 0))
            inner = box.inner
            rows_ui = {}
            for key, label in (("expected", "Expected in drawer"), ("diff", "Difference (Over / Short)")):
                r = tk.Frame(inner, bg=PANEL_2)
                r.pack(fill="x", pady=2)
                tk.Label(r, text=label, font=(FONT, 10), fg=MUTED, bg=PANEL_2).pack(side="left")
                val = tk.Label(r, text="", font=(FONT, 11, "bold"), fg=TEXT, bg=PANEL_2)
                val.pack(side="right")
                rows_ui[key] = val
            rows_ui["expected"].config(text=fmt_money(expected))

            def update_preview(*_):
                raw = vars_map["counted"].get().strip()
                c = parse_pence(raw)
                if not raw or c is None or c < 0:
                    rows_ui["diff"].config(text="—", fg=MUTED)
                    return
                d = c - expected
                if d == 0:
                    rows_ui["diff"].config(text="Exact", fg=GREEN)
                elif d > 0:
                    rows_ui["diff"].config(text=f"+{fmt_money(d)} over", fg=AMBER)
                else:
                    rows_ui["diff"].config(text=f"-{fmt_money(abs(d))} short", fg=AMBER)

            vars_map["counted"].trace_add("write", update_preview)
            update_preview()

        res = FieldsDialog(self, "Count cash", "How much cash is in the drawer?", [
            {"key": "counted", "label": "Cash counted (£)", "kind": "money", "denom": True},
            {"key": "note", "label": "Note (needed if it doesn't match), e.g. end of day"},
        ], validate=lambda v: "Enter the cash counted, e.g. 45.50." if not v["counted"] or
            parse_pence(v["counted"]) is None or parse_pence(v["counted"]) < 0 else
            f"{fmt_money(parse_pence(v['counted']))} is more than the drawer can hold. Check the amount." if
            parse_pence(v["counted"]) > MAX_DRAWER_PENCE else
            "Please add a note saying why it doesn't match (or count again)." if
            parse_pence(v["counted"]) != expected and not v["note"] else None,
            confirm_text="Record count", sub=f"The app expects {fmt_money(expected)}.",
            build_extra=build_count_preview).show()
        if not res:
            self.set_message("Count cancelled. Nothing changed", MUTED)
            return
        counted = parse_pence(res["counted"])
        diff = counted - expected
        if (counted > CHECK_DRAWER_PENCE or abs(diff) > CHECK_DRAWER_PENCE // 10) and not messagebox.askyesno(
                "Count cash", f"You counted {fmt_money(counted)}. The app expected {fmt_money(expected)}.\n\n"
                              "Is that right? Press No to cancel and count again.", parent=self):
            self.set_message("Count cancelled. Nothing changed", MUTED)
            return
        note = f"Counted {fmt_money(counted)}, expected {fmt_money(expected)}"
        note += f" ({'over' if diff > 0 else 'short'} {fmt_money(abs(diff))})" if diff else " (correct)"
        if self.record_event(TYPE_COUNT, "", "", 0, 0, diff, staff["name"],
                             notes=note + (f" · {res['note']}" if res["note"] else "")) is None:
            return
        self.set_message(f"✓ Drawer counted by {staff['name']}: {fmt_money(counted)}"
                         + (f"  ({'over' if diff > 0 else 'short'} {fmt_money(abs(diff))})" if diff else ", correct"),
                         YELLOW if diff else GREEN)

    def bank_takings(self):
        """Count the drawer and take cash to the bank (token takings account). Staff may bank only
        part of it and leave the rest in the drawer as a float (KEPT IN DRAWER row)."""
        expected = drawer_expected(self.records)
        waiting = open_advances(self.records)
        max_float = self.max_float()
        dlg = PinDialog(self, self, "Bank takings", "Bank takings",
                        [f"Should be in the drawer: {fmt_money(expected)}",
                         "The drawer will open. Count all the cash."]
                        + ([f"{len(waiting)} petty cash still waiting for a receipt."] if waiting else []),
                        confirm_text="Open drawer", confirm_bg=TEAL, confirm_hover=TEAL_HOVER)
        result = dlg.show()
        if not result:
            self._pin_locked_out(dlg)
            return
        staff = result[0]
        opened = self.record_event(TYPE_NOSALE, "", "", 0, 0, 0, staff["name"], notes="Opened for banking")
        if opened is None:
            return
        self._open_drawer_after(opened, "drawer opening")

        def validate(v):
            counted = parse_pence(v["counted"])
            if counted is not None and counted > MAX_DRAWER_PENCE:
                return f"{fmt_money(counted)} is more than the drawer can hold. Check the amount."
            if counted is None or counted < 0 or not v["counted"]:
                return "Enter the cash in the drawer, e.g. 200.00"
            paid = counted if not v["paid"] else parse_pence(v["paid"])
            if paid is None or paid < 0 or paid > counted:
                return "Enter the amount to bank, e.g. 150.00"
            if counted - paid > max_float:
                return (f"Bank at least {fmt_money(counted - max_float)}." if max_float else
                        "Bank all the cash. Leave the amount to bank empty.")
            return None

        def build_banking_preview(_dlg, body, vars_map):
            import uikit
            box = uikit.Card(body, self, fill=PANEL_2, radius=14, pad=14, shadow=False)
            box.pack(fill="x", pady=(self.S(14), 0))
            inner = box.inner
            rows_ui = {}
            for key, label in (("expected", "Expected in drawer"),
                               ("diff", "Difference (Over / Short)"),
                               ("float", "Float kept in drawer")):
                r = tk.Frame(inner, bg=PANEL_2)
                r.pack(fill="x", pady=2)
                tk.Label(r, text=label, font=(FONT, 10), fg=MUTED, bg=PANEL_2).pack(side="left")
                val = tk.Label(r, text="", font=(FONT, 11, "bold"), fg=TEXT, bg=PANEL_2)
                val.pack(side="right")
                rows_ui[key] = val
            rows_ui["expected"].config(text=fmt_money(expected))

            def update_preview(*_):
                raw_c = vars_map["counted"].get().strip()
                raw_p = vars_map["paid"].get().strip()
                c = parse_pence(raw_c)
                if not raw_c or c is None or c < 0:
                    rows_ui["diff"].config(text="—", fg=MUTED)
                    rows_ui["float"].config(text="—", fg=MUTED)
                    return
                d = c - expected
                if d == 0:
                    rows_ui["diff"].config(text="Exact", fg=GREEN)
                elif d > 0:
                    rows_ui["diff"].config(text=f"+{fmt_money(d)} over", fg=AMBER)
                else:
                    rows_ui["diff"].config(text=f"-{fmt_money(abs(d))} short", fg=AMBER)
                p = c if not raw_p else parse_pence(raw_p)
                if p is None or p < 0 or p > c:
                    rows_ui["float"].config(text="—", fg=RED)
                else:
                    kept_val = c - p
                    over_float = kept_val > max_float
                    rows_ui["float"].config(
                        text=fmt_money(kept_val) + (f" (max {fmt_money(max_float)})" if over_float else ""),
                        fg=RED if over_float else (TEAL if kept_val > 0 else TEXT),
                    )

            vars_map["counted"].trace_add("write", update_preview)
            vars_map["paid"].trace_add("write", update_preview)
            update_preview()

        res = FieldsDialog(self, "Bank takings", "Bank takings", [
            {"key": "counted", "label": "Cash in the drawer (£)", "kind": "money", "denom": True},
            {"key": "paid", "label": "Amount to bank (£), empty = all", "kind": "money"},
            {"key": "slip", "label": "Paying-in slip ref (optional)"},
        ], validate=validate, confirm_text="Record banking",
            sub=f"You can leave up to {fmt_money(max_float)} in the drawer." if max_float else None,
            build_extra=build_banking_preview).show()
        if not res:
            self.set_message("Banking cancelled. Put the cash back in the drawer", YELLOW)
            return
        counted = parse_pence(res["counted"])
        paid = counted if not res["paid"] else parse_pence(res["paid"])
        kept = counted - paid
        diff = counted - expected
        if diff and not messagebox.askyesno(
                "Bank takings", f"You counted {fmt_money(counted)}, it should be {fmt_money(expected)} "
                f"({'over' if diff > 0 else 'short'} {fmt_money(abs(diff))}).\n\n"
                "Count again if you're not sure. Record it under your name?", parent=self):
            self.set_message("Banking not recorded. Count again, then press Bank takings", YELLOW)
            return
        rec = self.record_banking(paid, kept, staff["name"], banking_note(res["slip"], expected, counted, paid))
        if rec is None:
            return
        self.set_message(f"✓ {fmt_money(paid)} banked" + (f", {fmt_money(kept)} left in the drawer" if kept else "")
                         + (f"  ({'over' if diff > 0 else 'short'} {fmt_money(abs(diff))})" if diff else ""),
                         YELLOW if diff else GREEN)
        self.print_token_banking(rec["receipt"])

    def record_banking(self, paid, kept, staff_name, notes):
        """The BANKED row and, if cash was left in the drawer, its KEPT IN DRAWER row, written in
        one go so the drawer figure is never left at £0 by a half-saved banking.
        Returns the BANKED record, or None if nothing could be saved."""
        now = datetime.now().replace(microsecond=0)
        n = self.next_receipt()
        recs = [{"receipt": n, "dt": now, "type": TYPE_BANKED, "flat": "", "name": "", "wash": 0, "dry": 0,
                 "total": -paid, "staff": staff_name, "ref": None, "notes": notes, "tampered": False}]
        if kept:
            recs.append({"receipt": n + 1, "dt": now, "type": TYPE_KEPT, "flat": "", "name": "", "wash": 0,
                         "dry": 0, "total": kept, "staff": staff_name, "ref": n,
                         "notes": f"Left in the drawer at banking T{n}", "tampered": False})
        check = self.last_check
        for r in recs:
            r["check"] = check = row_check(check, r)
        try:
            append_csv_rows(SALES_PATH, SALES_HEADERS, [record_to_row(r) for r in recs])
        except PermissionError:
            messagebox.showerror(
                "Could not save", "sales_log.csv is open in another program (probably Excel).\n\n"
                "Close it and try again. The banking was NOT recorded.", parent=self)
            return None
        except OSError as e:
            messagebox.showerror("Could not save", f"Could not write to sales_log.csv:\n\n{e}\n\n"
                                 "The banking was NOT recorded.", parent=self)
            return None
        self.last_check = check
        self.records.extend(recs)
        self._set_log_tip()
        self.refresh_all()
        return recs[0]

    def print_token_banking(self, receipt, keep=True, parent=None):
        """Opens the banking sheet for the banking in log row `receipt`. keep: save it in banking/."""
        rent = self.rent_module
        b = next(b for b in bankings(self.records) if b["rec"]["receipt"] == receipt)
        path = (rent.token_banking_path(b) if keep else
                os.path.join(tempfile.gettempdir(), f"Tokens_T{receipt}_copy.pdf"))
        try:
            os.makedirs(os.path.dirname(path), exist_ok=True)
            rent.make_token_banking_sheet_pdf(path, b, self.petty_receipts(), self.rent.org())
            rent.open_file(path)
        except Exception as e:
            messagebox.showwarning("Banking sheet", f"Could not create the banking sheet:\n\n{e}\n\n"
                                   "The banking IS recorded. Print it later from Reports → Banking.",
                                   parent=parent or self)

    def open_settings(self):
        dlg = PinDialog(self, self, "Settings", "Settings", ["Admin PIN needed to change settings."],
                        admin_only=True, confirm_text="Open settings", confirm_bg=TEAL, confirm_hover=TEAL_HOVER)
        result = dlg.show()
        if not result:
            self._pin_locked_out(dlg)
            return
        SettingsWindow(self, result[0]).show()
        self.refresh_all()
        self.rent_view.refresh()
        self.key_view.refresh()
        self.post_view.refresh()
        self.visitor_view.refresh()
        self.cleaner_view.refresh()

    def restart_app(self):
        """Starts a fresh copy and closes this one (a theme change needs one)."""
        global _instance_mutex
        if _instance_mutex:  # let the new copy start: only one may run at a time
            ctypes.windll.kernel32.CloseHandle(ctypes.c_void_p(_instance_mutex))
            _instance_mutex = None
        env = dict(os.environ, PYINSTALLER_RESET_ENVIRONMENT="1")  # a new .exe, not a child of this one
        args = [sys.executable] if getattr(sys, "frozen", False) else [sys.executable, os.path.abspath(sys.argv[0])]
        subprocess.Popen(args, env=env, close_fds=True)
        self.destroy()
        os._exit(0)

    def exit_app(self):
        """Closes the app completely. Everything is already saved: each entry is written as it's made."""
        if not messagebox.askyesno("Exit", f"Close {APP_TITLE}?", parent=self):
            return
        self.destroy()
        # Ends this process outright (the .exe's launcher then exits too), so nothing is left running.
        os._exit(0)

    def open_reports(self):
        ReportsWindow(self).show()

    def open_search(self):
        """Search every log at once (Ctrl+K). Office staff only: not on the lock screen, in
        Cleaner mode, or over another window that's open."""
        if self.view == "idle" or self.cleaner_locked or self.grab_current() is not None:
            return
        import search
        search.SearchDialog(self).show()

    def open_stock(self):
        StockWindow(self).show()

    def open_entry(self, cards):
        """The details window for the entry selected in a list of log cards."""
        sel = cards.selection()
        if not sel:
            self.set_message("Tap an entry first, then tap it again (or press Details).", AMBER)
            return
        import insights
        insights.EntryDetails(self, self, int(sel[0].split("-")[0])).show()

    def open_history(self):
        if self.selected_flat:
            TenantHistoryWindow(self, self, self.selected_flat).show()

    # ---- refresh ---------------------------------------------------------
    def refresh_all(self):
        self.refresh_tree()
        self.refresh_stats()
        self.refresh_warning()
        if hasattr(self, "drawer_view"):
            self.drawer_view.refresh()

    def refresh_tree(self):
        """The laundry log: token sales, free tokens, their voids and token stock, newest first."""
        query = self.log_search.value().lower()
        voided = self.voided_receipts()
        petty = self.petty_receipts()
        selected = self.log.selection()
        self.log.clear()
        seen = set()
        for rec in reversed(self.records):
            kind = rec["type"]
            if kind not in (TYPE_SALE, TYPE_VOID, TYPE_FREE_TOKEN, TYPE_ACCEPTED) + STOCK_TYPES or (
                    kind == TYPE_VOID and rec["ref"] in petty):
                continue
            when = f"#{rec['receipt']}  ·  {friendly_date(rec['dt'])} {rec['dt']:%H:%M}  ·  {rec['staff']}"
            faded = quiet = False
            if kind == TYPE_SALE:
                title = f"Flat {rec['flat']}  ·  {rec['name']}" if rec["flat"] else "Sale"
                detail = describe_items(rec["wash"], rec["dry"])
                if rec["receipt"] in voided:
                    badge, color, faded, quiet = "Voided", DIM, True, True
                else:
                    badge, color = fmt_money(rec["total"]), GREEN
            elif kind == TYPE_FREE_TOKEN:
                title = f"Flat {rec['flat']}  ·  {rec['name']}"
                detail = describe_items(rec["wash"], rec["dry"])
                if rec["receipt"] in voided:
                    badge, color, faded, quiet = "Voided", DIM, True, True
                else:
                    badge, color = "Free", ORANGE
            elif kind == TYPE_VOID:
                what = "free token" if is_free_token(rec) else "sale"
                title = f"Void of {what} #{rec['ref']}" if rec["ref"] is not None else "Void"
                detail = ""
                badge, color = ("Void" if is_free_token(rec) else fmt_money(rec["total"])), RED
            elif kind == TYPE_STOCK_IN:
                title, detail = "Tokens delivered", describe_items(rec["wash"], rec["dry"])
                badge, color, quiet = "Stock in", TEAL, True
            elif kind == TYPE_STOCK_COUNT:
                diffs = [f"{n} {'+' if q > 0 else ''}{q}" for n, q in (("washing", rec["wash"]), ("dryer", rec["dry"]))
                         if q]
                title = "Tokens counted"
                detail = ("Difference: " + ", ".join(diffs)) if diffs else "Matched what was expected"
                badge, color, quiet = "Stock count", AMBER, True
            else:
                title, detail, badge, color = "Log accepted by an admin", "", "Accepted", TAMPERED_FG
            lines = [" · ".join(x for x in (detail, rec["notes"]) if x), when]
            if query and not any(query in str(v).lower() for v in (title, *lines, badge, kind)):
                continue
            iid = str(rec["receipt"])
            if iid in seen:  # duplicate receipt number in a hand-edited file
                iid = f"{rec['receipt']}-{len(seen)}"
            seen.add(iid)
            self.log.add(iid, title, lines, badge, color, quiet=quiet, faded=faded, flagged=rec["tampered"])
        self.log.finish()
        self.log.selection_set([i for i in selected if self.log.exists(i)])
        if not seen:
            self.empty_label.config(text="No matching sales." if query else
                                    "No sales yet. Token sales will appear here.")
            self.empty_label.place(relx=0.5, rely=0.5, anchor="center")
        else:
            self.empty_label.place_forget()

    def refresh_stats(self):
        today = date.today()
        self.date_label.config(text=today.strftime("%A %d %B %Y"))
        s = summarise([r for r in self.records if r["dt"].date() == today], self.petty_receipts())
        self.stat["wash"][0].config(text=str(s["wash"]))
        self.stat["wash"][1].config(text=f"{fmt_money(s['wash'] * self.cfg['price_washing_pence'])} at current price")
        self.stat["dry"][0].config(text=str(s["dry"]))
        self.stat["dry"][1].config(text=f"{fmt_money(s['dry'] * self.cfg['price_dryer_pence'])} at current price")
        self.stat["total"][0].config(text=fmt_money(s["total"]))
        self.stat["total"][1].config(text=f"In the drawer now: {fmt_money(drawer_expected(self.records))}")
        self.stat["petty"][0].config(text=fmt_money(s["petty"]))
        self.stat["petty"][1].config(text=f"Net cash today {fmt_money(s['total'] - s['petty'])}")
        self.stat["sales"][0].config(text=str(s["sales"] - s["voids"]))
        self.stat["sales"][1].config(text=f"{s['voids']} voided · {s['nosales']} no-sale opens")
        stock, low = token_stock(self.records), self.low_stock_levels()
        self.wash_stepper.set_stock(stock and stock["wash"], low["wash"])
        self.dry_stepper.set_stock(stock and stock["dry"], low["dry"])

    def refresh_warning(self):
        broken = [name for name, problems in (("token", self.log_problems), ("rent", self.rent.problems),
                                              ("key", self.keys.problems), ("post", self.post.problems),
                                              ("visitor", self.visitors.problems),
                                              ("cleaner", self.cleaner.problems))
                  if problems]
        if broken:
            self.warning_label.config(text=f"⚠  {' and '.join(broken).capitalize()} log changed outside the app",
                                      fg=RED)
        elif any(pin_matches(DEFAULT_PIN, s) for s in self.cfg["staff"]):
            self.warning_label.config(text=f"⚠  Default PIN {DEFAULT_PIN} still in use", fg=YELLOW)
        else:
            self.warning_label.config(text="")

    def update_drawer_status(self):
        port = self.cfg["com_port"]
        if not self.cfg["drawer_enabled"]:
            self.drawer_dot.config(fg=DIM)
            self.drawer_status.config(text="Cash drawer off")
        elif port in {p.device for p in available_ports()}:
            self.drawer_dot.config(fg=GREEN)
            self.drawer_status.config(text=f"Cash drawer ready on {port}")
        else:
            self.drawer_dot.config(fg=RED)
            self.drawer_status.config(text=f"Cash drawer not connected ({port})")

    def _poll(self):
        self.update_drawer_status()
        if self.date_label.cget("text") != date.today().strftime("%A %d %B %Y"):
            self._new_day()
            self.refresh_all()  # new day
            self.rent_view.refresh()
            self.key_view.refresh()  # keys due yesterday are now overdue
            self.post_view.refresh()
            self.visitor_view.refresh()  # yesterday's visitors still signed in are now flagged
            self.cleaner_view.refresh()
        self._check_idle()
        if self.view == "home" and getattr(self, "_home_poll_sig", None) != self._home_sig():
            self.refresh_home()  # greeting, date and drawer notice stay current
        self.after(4000, self._poll)

    def _new_day(self):
        """The front-desk PC stays on for weeks, so what start-up does is also done every day:
        a dated backup of each log, and each log read back and checked against its codes, so a
        change made outside the app is flagged the same day."""
        backup_log(SALES_PATH, "sales_log")
        try:
            self.records, _, self.last_check = load_records()
        except OSError:
            pass  # e.g. open in Excel right now: checked again tomorrow
        else:
            self.log_problems = self._check_log(False)
        for store in (self.rent, self.keys, self.post, self.visitors, self.cleaner):
            store.reverify()
        self.after(2000, self._make_monthly_summary)

    def _startup_checks(self, skipped, config_warning):
        if config_warning:
            messagebox.showwarning("Settings reset", config_warning, parent=self)
        if skipped:
            messagebox.showwarning(
                "Sales log", f"{skipped} row(s) in sales_log.csv could not be read and are not shown.\n\n"
                "They are still in the file. This usually happens if it was edited in Excel.", parent=self)
        for title, name, store in (("Rent log", "rent_log.csv", self.rent), ("Key log", "key_log.csv", self.keys),
                                   ("Post log", "post_log.csv", self.post),
                                   ("Visitor log", "visitor_log.csv", self.visitors),
                                   ("Cleaner log", "cleaner_log.csv", self.cleaner)):
            if store.skipped:
                messagebox.showwarning(
                    title, f"{store.skipped} row(s) in {name} could not be read and are not shown.\n\n"
                    "They are still in the file. This usually happens if it was edited in Excel.", parent=self)
        for name, problems in (("sales_log.csv", self.log_problems), ("rent_log.csv", self.rent.problems),
                               ("key_log.csv", self.keys.problems), ("post_log.csv", self.post.problems),
                               ("visitor_log.csv", self.visitors.problems),
                               ("cleaner_log.csv", self.cleaner.problems)):
            if problems:
                messagebox.showwarning(
                    "Log changed outside the app",
                    f"{name} has been changed by something other than this app:\n\n• " + "\n• ".join(problems)
                    + "\n\nThe affected entries are highlighted in red. Totals include them as they are now, so "
                    "they may be wrong.\n\nA copy of each log is saved every day in the backups folder. An admin "
                    "can compare, restore a good copy, or accept the log as it is in Settings → Logs.",
                    parent=self)
        # If the configured port is missing but exactly one USB serial device is plugged in, use it.
        # (Built-in ports such as COM1 are ignored; they are never the trigger box.)
        ports = [p for p in available_ports() if "USB" in (p.hwid or "").upper()]
        if self.cfg["com_port"] not in {p.device for p in available_ports()} and len(ports) == 1:
            self.cfg["com_port"] = ports[0].device
            self.save_cfg()
            self.set_message(f"Cash drawer found on {ports[0].device} ({ports[0].description})", TEAL)
        self.update_drawer_status()
        # Open on the idle screen (once any start-up warnings are dealt with): nothing on show until
        # someone taps to start.
        self.sleep()

    def _on_error(self, exc_type, exc, tb):
        text = "".join(traceback.format_exception(exc_type, exc, tb))
        try:
            with open(ERROR_LOG_PATH, "a", encoding="utf-8") as f:
                f.write(f"\n--- {datetime.now():%Y-%m-%d %H:%M:%S} ---\n{text}")
        except OSError:
            pass
        messagebox.showerror("Unexpected error", f"Something went wrong:\n\n{exc}\n\nDetails were saved to error.log.",
                             parent=self)


_instance_mutex = None


def already_running():
    """Two copies on the same data would clash (receipt numbers, the logs' check chain), so only
    one may run per folder. A named Windows mutex: Windows removes it when the process ends, even
    after a crash, so it can never be left 'stuck' the way a lock file can."""
    global _instance_mutex
    name = "Local\\Gatehouse-" + hashlib.sha256(os.path.normcase(BASE_DIR).encode()).hexdigest()[:16]
    try:
        kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
        kernel32.CreateMutexW.restype = ctypes.c_void_p
        _instance_mutex = kernel32.CreateMutexW(None, False, name)
        return ctypes.get_last_error() == 183  # ERROR_ALREADY_EXISTS
    except (AttributeError, OSError):
        return False


def main():
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(1)  # crisp text on high-DPI screens
    except (AttributeError, OSError):
        pass
    if already_running():
        close_loader_splash()
        root = tk.Tk()
        root.withdraw()
        messagebox.showinfo(APP_TITLE, f"{APP_TITLE} is already open.\n\nOnly one copy can run at a time. "
                                       "If you can't see it, it may be behind another window.")
        root.destroy()
        return
    try:
        app = App()
    except Exception as e:  # e.g. data folder not writable, sales_log.csv locked
        close_loader_splash()
        if tk._default_root is not None:  # the half-built window, and the splash on top with it
            tk._default_root.destroy()
        root = tk.Tk()
        root.withdraw()
        messagebox.showerror(APP_TITLE, f"The app could not start:\n\n{e}\n\nData folder:\n{BASE_DIR}")
        root.destroy()
        raise
    app.mainloop()


if __name__ == "__main__":
    # rent.py does "from gatehouse import ...": make that find this running module
    # rather than loading a second copy of it.
    sys.modules.setdefault("gatehouse", sys.modules["__main__"])
    main()
