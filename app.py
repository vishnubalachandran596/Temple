#!/usr/bin/env python3
"""Temple Accounts — local server, JSON source of truth, live Excel."""

from __future__ import annotations

import base64
import hashlib
import hmac
import io
import json
import os
import re
import shutil
import sqlite3
import subprocess
import sys
import threading
import time
import uuid
import webbrowser
import zipfile
from calendar import monthrange
from copy import deepcopy
from datetime import datetime, timedelta, timezone
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from io import BytesIO
from pathlib import Path
from socketserver import TCPServer
from urllib.parse import unquote, urlparse

from openpyxl import load_workbook

HOST = "127.0.0.1"
PORT = int(os.environ.get("TEMPLE_PORT") or 8765)  # TEMPLE_PORT: tests only
URL = f"http://{HOST}:{PORT}"


try:  # written at build time from the release branch/tag name (scripts/version.py); not in git
    from app_version import VERSION as APP_VERSION
except ImportError:
    APP_VERSION = "dev"

MAROON = "7B1E1E"
GOLD = "F4E1B5"
CREAM = "FFF8EE"
GREEN = "E7F3E7"
RED = "F8E6E6"

SEED_POOJAS = []
SEED_EXPENSES = []

NAKSHATHRAS = [
    "Aswathi", "Bharani", "Karthika", "Rohini", "Makayiram", "Thiruvathira",
    "Punartham", "Pooyam", "Aayilyam", "Makam", "Pooram", "Uthram", "Atham",
    "Chithira", "Chothi", "Vishakham", "Anizham", "Thriketta", "Moolam",
    "Pooradam", "Uthradam", "Thiruvonam", "Avittam", "Chatayam",
    "Pooruruttathi", "Uthrattathi", "Revathi",
]
PAYMENT_MODES = ["Cash", "Bank", "UPI", "Cheque"]
FREQUENCIES = ["one", "day", "month", "year", "duration"]

# --- Dynamic pages / accounts model ------------------------------------------
# These sit on top of the fixed poojas/orders/expenseItems/expenses/donationTypes/
# donations tables. Builtin pages wrap those arrays; custom pages keep their rows
# in state["rows"][pageId] (persisted as a JSON blob in the settings table).
ACC_CASH = "cash"
ACC_BANK = "bank"
PAGE_POOJAS = "poojas"
PAGE_EXPENSE_ITEMS = "expenseItems"
PAGE_DONATION_TYPES = "donationTypes"
PAGE_ORDERS = "orders"
PAGE_DONATIONS = "donations"
PAGE_EXPENSES = "expenses"
KIND_INCOME_ITEMS = "incomeItems"
KIND_EXPENSE_ITEMS = "expenseItems"
KIND_INCOME_ENTRIES = "incomeEntries"
KIND_EXPENSE_ENTRIES = "expenseEntries"
PAGE_KINDS = (KIND_INCOME_ITEMS, KIND_EXPENSE_ITEMS, KIND_INCOME_ENTRIES, KIND_EXPENSE_ENTRIES)
BUILTIN_PAGE_IDS = (PAGE_POOJAS, PAGE_EXPENSE_ITEMS, PAGE_DONATION_TYPES,
                    PAGE_ORDERS, PAGE_DONATIONS, PAGE_EXPENSES)
# The two examples a new book starts with: pooja (items + entries) and expenses (items + entries).
# Any other page, including donation types and donations, can be added or removed.
EXAMPLE_PAGE_IDS = (PAGE_POOJAS, PAGE_EXPENSE_ITEMS, PAGE_ORDERS, PAGE_EXPENSES)
# Builtin pages that keep their rows in the fixed SQLite tables (not in state["rows"]).
_PAGE_STATE_KEY = {
    PAGE_POOJAS: "poojas", PAGE_EXPENSE_ITEMS: "expenseItems",
    PAGE_DONATION_TYPES: "donationTypes", PAGE_ORDERS: "orders",
    PAGE_DONATIONS: "donations", PAGE_EXPENSES: "expenses",
}

MONTH_ABBR = ["Jan", "Feb", "Mar", "Apr", "May", "Jun",
              "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
MONTH_ML = ["ജനുവരി", "ഫെബ്രുവരി", "മാർച്ച്", "ഏപ്രിൽ", "മേയ്", "ജൂൺ",
            "ജൂലൈ", "ഓഗസ്റ്റ്", "സെപ്റ്റംബർ", "ഒക്ടോബർ", "നവംബർ", "ഡിസംബർ"]

NAME_ML = {
    "Ganapathi Homam": "ഗണപതിഹോമം",
    "Archana": "അർച്ചന",
    "Other Archanas": "മറ്റ് അർച്ചനകൾ",
    "Rakthapushpanjali": "രക്തപുഷ്പാഞ്ജലി",
    "Neyvilakku": "നെയ്‌വിളക്ക്",
    "Payasam": "പായസം",
    "Kumkumarchana": "കുങ്കുമാർച്ചന",
    "Muzhukappu": "മുഴുക്കാപ്പ്",
    "Viseshal Pooja": "വിശേഷാൽപൂജ",
    "Milk": "പാൽ",
    "Poojari": "പൂജാരി",
    "Coconut": "തേങ്ങ",
    "Misc": "ഇതരം",
    "New pooja": "പുതിയ പൂജ",
    "New expense": "പുതിയ ചെലവ്",
    "Pooja": "പൂജ",
    "Expense": "ചെലവ്",
}
FREQ_ML = {
    "one": "ഒറ്റത്തവണ",
    "day": "ദിവസം",
    "month": "മാസം",
    "year": "വർഷം",
    "duration": "കാലയളവ്",
}
PAY_ML = {"Cash": "പണം", "Bank": "ബാങ്ക്", "UPI": "യു.പി.ഐ.", "Cheque": "ചെക്ക്"}
NAKSH_ML = {
    "Aswathi": "അശ്വതി", "Bharani": "ഭരണി", "Karthika": "കാർത്തിക", "Rohini": "രോഹിണി",
    "Makayiram": "മകയിരം", "Thiruvathira": "തിരുവാതിര", "Punartham": "പുണർതം",
    "Pooyam": "പൂയം", "Aayilyam": "ആയില്യം", "Makam": "മകം", "Pooram": "പൂരം",
    "Uthram": "ഉത്രം", "Atham": "അത്തം", "Chithira": "ചിത്തിര", "Chothi": "ചോതി",
    "Vishakham": "വിശാഖം", "Anizham": "അനിഴം", "Thriketta": "തൃക്കേട്ട",
    "Moolam": "മൂലം", "Pooradam": "പൂരാടം", "Uthradam": "ഉത്രാടം",
    "Thiruvonam": "തിരുവോണം", "Avittam": "അവിട്ടം", "Chatayam": "ചതയം",
    "Pooruruttathi": "പൂരുരുട്ടാതി", "Uthrattathi": "ഉത്രട്ടാതി", "Revathi": "രേവതി",
}
XL_ML = {
    "AUTO-GENERATED. Do not edit this sheet. Edit Settings, Poojas, ExpenseItems, DonationTypes, Orders, Donations, Expenses only.":
        "തനിയെ തയ്യാറാക്കിയ ഷീറ്റ്. ഇത് തിരുത്തരുത്. തിരുത്തേണ്ടത്: Settings, Poojas, ExpenseItems, DonationTypes, Orders, Donations, Expenses.",
    "Pooja": "പൂജ", "Expense": "ചെലവ്", "Total": "ആകെ", "Count": "എണ്ണം",
    "Date": "തീയതി", "Particulars": "വിവരം", "Cash In": "പണം വരവ്", "Cash Out": "പണം ചെലവ്",
    "Bank In": "ബാങ്ക് വരവ്", "Bank Out": "ബാങ്ക് ചെലവ്", "Cash Bal": "പണം ശേഷം",
    "Bank Bal": "ബാങ്ക് ശേഷം", "Opening Balance": "തുടക്ക ശേഖരം",
    "INCOME": "വരവ്", "EXPENSES": "ചെലവ്", "CLOSING BALANCE": "അവസാന ശേഖരം",
    "Cash": "പണം", "Bank": "ബാങ്ക്", "Amount": "തുക", "Income": "വരവ്", "Expenses": "ചെലവ്",
}
NAME_EN = {v: k for k, v in NAME_ML.items()}
NAME_EN.update({
    "ഗണപതി ഹോമം": "Ganapathi Homam",
    "വിശേഷാൽ പൂജ": "Viseshal Pooja",
    "മറ്റുള്ളവ": "Misc",
})
FREQ_EN = {v: k for k, v in FREQ_ML.items()}
PAY_EN = {v: k for k, v in PAY_ML.items()}
PAY_EN["യുപിഐ"] = "UPI"
NAKSH_EN = {v: k for k, v in NAKSH_ML.items()}


def is_ml_text(s: str) -> bool:
    return any("\u0d00" <= ch <= "\u0d7f" for ch in (s or ""))


_PERSON_ML = (
    ("unnikrishnan", "ഉണ്ണികൃഷ്ണൻ"),
    ("gopalakrishnan", "ഗോപാലകൃഷ്ണൻ"),
    ("balakrishnan", "ബാലകൃഷ്ണൻ"),
    ("ramachandran", "രാമചന്ദ്രൻ"),
    ("padmanabhan", "പത്മനാഭൻ"),
    ("narayanan", "നാരായണൻ"),
    ("krishnan", "കൃഷ്ണൻ"),
    ("krishna", "കൃഷ്ണ"),
    ("lakshmi", "ലക്ഷ്മി"),
    ("saraswathi", "സരസ്വതി"),
    ("saraswati", "സരസ്വതി"),
    ("ganeshan", "ഗണേശൻ"),
    ("ganesan", "ഗണേശൻ"),
    ("ganesh", "ഗണേശ്"),
    ("suresh", "സുരേഷ്"),
    ("ramesh", "രമേഷ്"),
    ("rajesh", "രാജേഷ്"),
    ("mahesh", "മഹേഷ്"),
    ("vineeth", "വിനീത്"),
    ("anitha", "അനിത"),
    ("geetha", "ഗീത"),
    ("radha", "രാധ"),
    ("vishnu", "വിഷ്ണു"),
    ("shiva", "ശിവ"),
    ("siva", "ശിവ"),
    ("devi", "ദേവി"),
    ("kumar", "കുമാർ"),
    ("nair", "നായർ"),
    ("menon", "മേനോൻ"),
    ("pillai", "പിള്ള"),
    ("kutty", "കുട്ടി"),
    ("amma", "അമ്മ"),
    ("unni", "ഉണ്ണി"),
    ("sree", "ശ്രീ"),
    ("shri", "ശ്രീ"),
    ("sri", "ശ്രീ"),
)
_CONS = (
    "nch", "nth", "ndh", "ntr", "ksh",
    "zh", "ng", "nj", "th", "dh", "kh", "gh", "ch", "sh", "bh", "ph", "jh",
    "tt", "ll", "rr",
    "k", "g", "c", "j", "t", "d", "n", "p", "b", "m", "y", "r", "l", "v", "w", "s", "h", "x", "z", "q", "f",
)
_CONS_ML = {
    "nch": "ഞ്ച്", "nth": "ന്ത്", "ndh": "ന്ധ്", "ntr": "ന്ത്ര്", "ksh": "ക്ഷ്",
    "zh": "ഴ്", "ng": "ങ്", "nj": "ഞ്", "th": "ത്", "dh": "ധ്", "kh": "ഖ്",
    "gh": "ഘ്", "ch": "ച്", "sh": "ഷ്", "bh": "ഭ്", "ph": "ഫ്", "jh": "ഝ്",
    "tt": "ട്ട്", "ll": "ള്", "rr": "റ്",
    "k": "ക്", "g": "ഗ്", "c": "ക്", "j": "ജ്", "t": "ട്", "d": "ദ്", "n": "ന്",
    "p": "പ്", "b": "ബ്", "m": "മ്", "y": "യ്", "r": "ര്", "l": "ല്", "v": "വ്",
    "w": "വ്", "s": "സ്", "h": "ഹ്", "x": "ക്സ്", "z": "സ്", "q": "ക്", "f": "ഫ്",
}
_VOW = (
    ("aa", "ാ", "ആ"), ("ee", "ീ", "ഈ"), ("oo", "ൂ", "ഊ"),
    ("ai", "ൈ", "ഐ"), ("au", "ൗ", "ഔ"), ("ii", "ീ", "ഈ"), ("uu", "ൂ", "ഊ"),
    ("a", "", "അ"), ("e", "േ", "ഏ"), ("i", "ി", "ഇ"), ("o", "ോ", "ഓ"), ("u", "ു", "ഉ"),
)
_CHILLU = {"ന്": "ൻ", "ര്": "ർ", "ല്": "ൽ", "ള്": "ൾ", "ണ്": "ൺ"}
_CHILLU_EN = {"ൻ": "n", "ർ": "r", "ൽ": "l", "ൾ": "l", "ൺ": "n"}
_PERSON_EN = {ml: en for en, ml in _PERSON_ML}


def _build_cons_body_en() -> tuple[dict[str, str], tuple[str, ...]]:
    skip = {"c", "w", "z", "q"}
    body_en: dict[str, str] = {}
    for en in _CONS:
        if en in skip:
            continue
        ml = _CONS_ML[en]
        body = ml[:-1] if ml.endswith("്") else ml
        if body not in body_en:
            body_en[body] = en
    # Malayalam letters with no Latin typing key above (reverse direction only).
    for body, en in {"ശ": "sh", "ണ": "n", "ഥ": "th", "ഠ": "t", "ഡ": "d", "ഢ": "dh", "ഛ": "ch", "ഩ": "n"}.items():
        body_en.setdefault(body, en)
    keys = tuple(sorted(body_en, key=len, reverse=True))
    return body_en, keys


_CONS_BODY_EN, _CONS_BODIES = _build_cons_body_en()
_MATRA_EN = {"െ": "e", "ൊ": "o", "ൌ": "au", "ൃ": "ri"}
_IND_EN = {"എ": "e", "ഒ": "o"}
for _latin, _matra, _ind in _VOW:
    if _matra and _matra not in _MATRA_EN:
        _MATRA_EN[_matra] = _latin
    if _ind and _ind not in _IND_EN:
        _IND_EN[_ind] = _latin
_MATRAS = tuple(sorted(_MATRA_EN, key=len, reverse=True))
_INDS = tuple(sorted(_IND_EN, key=len, reverse=True))


def _match_prefix(s: str, i: int, keys: tuple[str, ...]) -> str:
    for k in keys:
        if s.startswith(k, i):
            return k
    return ""


def _phonetic_ml(word: str) -> str:
    s = word.lower()
    i = 0
    out: list[str] = []
    while i < len(s):
        cons = _match_prefix(s, i, _CONS)
        if cons:
            i += len(cons)
            cluster = _CONS_ML[cons]
            vow = _match_prefix(s, i, tuple(v[0] for v in _VOW))
            if vow:
                i += len(vow)
                matra = next(m for k, m, _ind in _VOW if k == vow)
                if cluster.endswith("്"):
                    cluster = cluster[:-1]
                out.append(cluster + matra)
            else:
                out.append(cluster)
            continue
        vow = _match_prefix(s, i, tuple(v[0] for v in _VOW))
        if vow:
            i += len(vow)
            ind = next(ind for k, _m, ind in _VOW if k == vow)
            out.append(ind)
            continue
        out.append(s[i])
        i += 1
    text = "".join(out)
    if len(word) == 1 and text.endswith("്"):
        text = text[:-1]
    if len(text) >= 2 and text[-2:] in _CHILLU:
        text = text[:-2] + _CHILLU[text[-2:]]
    if len(word) > 2 and text.endswith("മ്"):
        text = text[:-2] + "ം"
    return text


def transliterate_ml(s: str) -> str:
    s = s or ""
    parts = re.split(r"([^A-Za-z]+)", s)
    out = []
    for part in parts:
        if not part:
            continue
        if not part.isalpha():
            out.append(part)
            continue
        low = part.lower()
        hit = next((ml for en, ml in _PERSON_ML if en == low), None)
        out.append(hit if hit else _phonetic_ml(part))
    return "".join(out)


def _pretty_en(s: str) -> str:
    def cap(m: re.Match) -> str:
        w = m.group(0)
        return w[:1].upper() + w[1:].lower()
    return re.sub(r"[A-Za-z]+", cap, s)


def _phonetic_en(word: str) -> str:
    s = (word or "").replace("\u200c", "").replace("\u200d", "")
    i = 0
    out: list[str] = []
    while i < len(s):
        ch = s[i]
        if ch in _CHILLU_EN:
            out.append(_CHILLU_EN[ch])
            i += 1
            continue
        if ch == "ം":
            out.append("m")
            i += 1
            continue
        ind = _match_prefix(s, i, _INDS)
        if ind:
            out.append(_IND_EN[ind])
            i += len(ind)
            continue
        cons = _match_prefix(s, i, _CONS_BODIES)
        if cons:
            i += len(cons)
            out.append(_CONS_BODY_EN[cons])
            if i < len(s) and s[i] == "്":
                i += 1
                continue
            mat = _match_prefix(s, i, _MATRAS)
            if mat:
                out.append(_MATRA_EN[mat])
                i += len(mat)
            else:
                out.append("a")
            continue
        out.append(s[i])
        i += 1
    return "".join(out)


def transliterate_en(s: str) -> str:
    s = s or ""
    if not is_ml_text(s):
        return s
    parts = re.split(r"([^\u0d00-\u0d7fA-Za-z]+)", s)
    out = []
    for part in parts:
        if not part:
            continue
        if not is_ml_text(part):
            out.append(part)
            continue
        hit = _PERSON_EN.get(part) or NAME_EN.get(part)
        out.append(hit if hit else _phonetic_en(part))
    return _pretty_en("".join(out))


def person_stored(s) -> str:
    s = as_str(s)
    if not s:
        return ""
    if is_ml_text(s):
        return transliterate_en(s)
    return s


def person_label(s, lang: str) -> str:
    s = as_str(s)
    if not s:
        return ""
    if lang == "ml":
        if is_ml_text(s):
            return s
        return transliterate_ml(s)
    if is_ml_text(s):
        return transliterate_en(s)
    return s


def lang_of(state: dict) -> str:
    lang = ((state.get("settings") or {}).get("language") or "en").strip().lower()
    return lang if lang in ("en", "ml") else "en"


def xl(en: str, lang: str) -> str:
    return en


def vocab_label(value: str, table: dict, lang: str) -> str:
    if lang == "ml":
        return table.get(value, value)
    return value


def parse_vocab(value: str, reverse: dict, allowed: list[str] | None = None, fallback: str = "") -> str:
    s = as_str(value)
    if s in reverse:
        s = reverse[s]
    if allowed is None or s in allowed:
        return s
    return fallback


def default_ml_name(en: str) -> str:
    en = (en or "").strip()
    return NAME_ML.get(en) or transliterate_ml(en)


def sheet_ml(stored, latin) -> str:
    """Malayalam for a sheet cell: the stored spelling, or the standard spelling of the Latin name."""
    ml = as_str(stored).strip()
    if ml:
        return ml
    return default_ml_name(as_str(latin))


def item_label(item: dict, lang: str) -> str:
    if lang == "ml":
        return (item.get("nameMl") or default_ml_name(item.get("name") or "") or "").strip()
    en = (item.get("name") or "").strip()
    if is_ml_text(en):
        return transliterate_en(en)
    return en


def split_master_names(displayed: str, en: str, ml: str) -> tuple[str, str]:
    displayed, en, ml = displayed.strip(), en.strip(), ml.strip()
    if not en:
        if is_ml_text(displayed):
            en = NAME_EN.get(displayed) or transliterate_en(displayed)
        else:
            en = displayed
    if is_ml_text(en):
        en = NAME_EN.get(en) or transliterate_en(en)
    if not ml:
        if is_ml_text(displayed):
            ml = displayed
        else:
            ml = default_ml_name(en)
    if is_ml_text(en) and not is_ml_text(ml):
        ml = en
        en = NAME_EN.get(ml) or en
    if not ml or ml == en:
        ml = default_ml_name(en)
    return en, ml


def is_stock_ml(en: str, ml: str) -> bool:
    en = (en or "").strip()
    ml = (ml or "").strip()
    if not ml or ml == en:
        return True
    if NAME_ML.get(en) == ml:
        return True
    if transliterate_ml(en) == ml:
        return True
    return NAME_EN.get(ml) == en


def fill_item_ml(item: dict) -> None:
    en, ml = split_master_names(
        as_str(item.get("name")),
        as_str(item.get("nameEn") or ""),
        as_str(item.get("nameMl") or ""),
    )
    if is_stock_ml(en, ml):
        ml = default_ml_name(en)
    item["name"] = en
    item["nameMl"] = ml
    item.pop("nameEn", None)

EDITABLE_SHEETS = {"Settings", "Poojas", "ExpenseItems", "DonationTypes", "Orders", "Donations", "Expenses"}

_state_lock = threading.RLock()
_excel_timer = None
_excel_write_lock = threading.Lock()  # one workbook build at a time (a second would just double the CPU load)
_excel_armed = False                  # a background Excel write is waiting on its timer
_excel_busy = False                   # True from "timer armed" until the file is written
_last_excel_write = 0.0
_excel_error = ""
_httpd = None
STATE = None
_data_root = None


def app_dir() -> Path:
    if getattr(sys, "frozen", False):
        exe = Path(sys.executable).resolve()
        # Inside TempleAccounts.app/Contents/MacOS/TempleAccounts
        if exe.parent.name == "MacOS" and exe.parent.parent.name == "Contents":
            return exe.parent.parent.parent.parent
        return exe.parent
    return Path(__file__).resolve().parent


def web_dir() -> Path:
    if getattr(sys, "frozen", False):
        return Path(getattr(sys, "_MEIPASS")) / "web"
    return Path(__file__).resolve().parent / "web"


def _writable_dir(d: Path) -> bool:
    try:
        d.mkdir(parents=True, exist_ok=True)
        probe = d / ".write-test"
        probe.write_text("ok", encoding="utf-8")
        probe.unlink()
        return True
    except OSError:
        return False


def data_dir() -> Path:
    global _data_root
    if _data_root is not None:
        return _data_root
    candidates = [
        app_dir() / "data",
        # Microsoft Store / Program Files installs are read-only: use a visible folder the user can open in Excel.
        Path.home() / "Documents" / "Temple Accounts",
        Path.home() / "Library" / "Application Support" / "TempleAccounts",
    ]
    forced = os.environ.get("TEMPLE_DATA_DIR")  # tests only
    if forced:
        candidates = [Path(forced)]
    for d in candidates:
        if _writable_dir(d):
            (d / "backups").mkdir(exist_ok=True)
            (d / "exports").mkdir(exist_ok=True)
            _data_root = d
            return d
    raise PermissionError("Cannot create a writable data folder")


def state_path() -> Path:
    return data_dir() / "state.json"


def operating_path() -> Path:
    return data_dir() / "operating.xlsx"


def license_path() -> Path:
    return data_dir() / "license.json"


# --- Licence -----------------------------------------------------------------
# The website signs licence keys with an Ed25519 private key that only the server holds. This app
# carries the matching PUBLIC key (config/licence_keys.json) and verifies keys fully offline.
# Key format:  "VBL1-" + base64url(payload JSON) + "." + base64url(signature), no padding.
# Signature:   Ed25519 over  b"vb-licence/v1\n" + payload bytes.

LICENCE_PRODUCT = "temple-accounts"
LICENCE_PREFIX = "VBL1-"
LICENCE_DOMAIN = b"vb-licence/v1\n"
LICENCE_CLOCK_SKEW = timedelta(minutes=5)
BUY_URL = "https://www.vishnubalachandran.com/software/temple-accounts-billing"

_raw_id_cache: str | None = None
_licence_keys_cache: dict | None = None
_licence_ok_cache: dict = {}


class LicenceError(Exception):
    """A licence key was rejected. `code` is stable; the message is shown to the user as is."""

    def __init__(self, code: str, message: str):
        super().__init__(message)
        self.code = code
        self.message = message


def config_dir() -> Path:
    if getattr(sys, "frozen", False):
        return Path(getattr(sys, "_MEIPASS")) / "config"
    return Path(__file__).resolve().parent / "config"


def raw_machine_id() -> str:
    """The operating system's own machine id: MachineGuid (Windows), IOPlatformUUID (macOS),
    /etc/machine-id (Linux, for development and tests). Cached for the life of the process."""
    global _raw_id_cache
    if _raw_id_cache is not None:
        return _raw_id_cache
    raw = ""
    try:
        if sys.platform == "win32":
            import winreg  # type: ignore
            flags = winreg.KEY_READ | getattr(winreg, "KEY_WOW64_64KEY", 0)
            with winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Microsoft\Cryptography", 0, flags) as k:
                raw = str(winreg.QueryValueEx(k, "MachineGuid")[0])
        elif sys.platform == "darwin":
            out = subprocess.run(["/usr/sbin/ioreg", "-rd1", "-c", "IOPlatformExpertDevice"],
                                 capture_output=True, text=True, timeout=10).stdout
            m = re.search(r'"IOPlatformUUID"\s*=\s*"([^"]+)"', out)
            raw = m.group(1) if m else ""
        else:
            for name in ("/etc/machine-id", "/var/lib/dbus/machine-id"):
                try:
                    raw = Path(name).read_text(encoding="utf-8").strip()
                except OSError:
                    continue
                if raw:
                    break
    except Exception:
        raw = ""
    if not raw:
        raw = "node-%012x" % uuid.getnode()  # last resort so the app still starts
    _raw_id_cache = raw
    return raw


def device_hash() -> str:
    """SHA-256 of "temple-accounts|<machine id>", lower-case hex (64 characters)."""
    return hashlib.sha256(("temple-accounts|" + raw_machine_id()).encode("utf-8")).hexdigest()


def device_id() -> str:
    return device_hash()


def _b64u_decode(text: str) -> bytes:
    return base64.urlsafe_b64decode(text + "=" * ((4 - len(text) % 4) % 4))


def licence_keys() -> dict:
    """kid -> base64 public key, from config/licence_keys.json. Placeholder entries are dropped."""
    global _licence_keys_cache
    if _licence_keys_cache is not None:
        return _licence_keys_cache
    path = Path(os.environ.get("TEMPLE_LICENCE_KEYS") or (config_dir() / "licence_keys.json"))  # env: tests only
    keys: dict = {}
    try:
        raw = json.loads(path.read_text(encoding="utf-8")).get("keys") or {}
        for kid, value in raw.items():
            kid, value = as_str(kid).strip(), as_str(value).strip()
            if kid and value and not kid.startswith("REPLACE") and not value.startswith("REPLACE"):
                keys[kid] = value
    except Exception:
        keys = {}
    _licence_keys_cache = keys
    return keys


def reset_licence_caches() -> None:
    global _licence_keys_cache, _raw_id_cache
    _licence_keys_cache = None
    _raw_id_cache = None
    _licence_ok_cache.clear()


def verify_licence(text: str, now: datetime | None = None) -> dict:
    """Return the payload of a valid licence key, or raise LicenceError. Works with no network.
    Checks, in order: format, key id, signature, product, device, issue time. The app version is deliberately NOT
    checked: one key covers every release. An optional `ver` field in old keys is ignored."""
    damaged = LicenceError("format", "This licence key is damaged or incomplete.")
    compact = "".join((text or "").split())
    if not compact.startswith(LICENCE_PREFIX) or compact.count(".") != 1:
        raise damaged
    body, sig_text = compact[len(LICENCE_PREFIX):].split(".")
    try:
        payload_bytes = _b64u_decode(body)
        signature = _b64u_decode(sig_text)
        payload = json.loads(payload_bytes.decode("utf-8"))
    except Exception:
        raise damaged
    if not isinstance(payload, dict) or len(signature) != 64 or payload.get("v") != 1:
        raise damaged

    keys = licence_keys()
    if not keys:
        raise LicenceError("not_configured", "Licence keys are not configured in this build.")
    pub_text = keys.get(as_str(payload.get("kid")))
    if not pub_text:
        raise LicenceError("kid", "This licence key was issued with an unknown key id.")
    try:
        from cryptography.exceptions import InvalidSignature
        from cryptography.hazmat.primitives.asymmetric.ed25519 import Ed25519PublicKey
        pub = Ed25519PublicKey.from_public_bytes(base64.b64decode(pub_text))
        pub.verify(signature, LICENCE_DOMAIN + payload_bytes)
    except ImportError:
        raise LicenceError("component", "The licence component is missing from this build.")
    except (InvalidSignature, ValueError):
        raise LicenceError("signature", "This licence key is damaged or has been changed.")

    if payload.get("prod") != LICENCE_PRODUCT:
        raise LicenceError("product", "This licence key is for a different product.")
    if not hmac.compare_digest(as_str(payload.get("dev")).strip().lower().encode("utf-8"),
                               device_hash().encode("utf-8")):
        raise LicenceError("device", "This licence key was issued for a different computer.")
    try:
        issued = datetime.fromisoformat(as_str(payload.get("iat")).strip().replace("Z", "+00:00"))
    except ValueError:
        raise damaged
    if issued.tzinfo is None:
        issued = issued.replace(tzinfo=timezone.utc)
    if issued > (now or datetime.now(timezone.utc)) + LICENCE_CLOCK_SKEW:
        raise LicenceError("future", "This licence key is dated in the future. Check this computer's clock.")
    return payload


def licence_info() -> dict:
    """What the Licence screen shows. Never contains the key itself."""
    info = {"deviceId": device_hash(), "buyUrl": BUY_URL, "configured": bool(licence_keys()),
            "activated": False, "licenceId": "", "issuedAt": ""}
    payload = stored_licence()
    if payload:
        info.update(activated=True, licenceId=as_str(payload.get("lic")), issuedAt=as_str(payload.get("iat")))
    return info


def stored_licence() -> dict | None:
    """Payload of the saved key if it still verifies on this computer, else None."""
    path = license_path()
    try:
        key = as_str(json.loads(path.read_text(encoding="utf-8")).get("key"))
    except Exception:
        return None
    hit = _licence_ok_cache.get(key)
    if hit is not None:
        return hit
    try:
        payload = verify_licence(key)
    except LicenceError:
        return None
    _licence_ok_cache.clear()
    _licence_ok_cache[key] = payload
    return payload


def license_is_valid() -> bool:
    return stored_licence() is not None


def save_license(key: str) -> None:
    data_dir()
    payload = {"key": "".join((key or "").split()), "activatedAt": now_iso()}
    tmp = license_path().with_suffix(".tmp")
    tmp.write_text(json.dumps(payload, indent=2), encoding="utf-8")
    tmp.replace(license_path())
    _licence_ok_cache.clear()


def new_id() -> str:
    return uuid.uuid4().hex[:12]


def now_iso() -> str:
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def default_date_from() -> str:
    today = datetime.now()
    year = today.year if today.month >= 4 else today.year - 1
    return f"{year}-04-01"


def default_date_to() -> str:
    start = datetime.strptime(default_date_from(), "%Y-%m-%d")
    return (start.replace(year=start.year + 1) - timedelta(days=1)).strftime("%Y-%m-%d")


def period_dates(settings: dict | None) -> tuple[str, str]:
    st = settings or {}
    df = (st.get("dateFrom") or "").strip()[:10]
    dt = (st.get("dateTo") or "").strip()[:10]
    fy = (st.get("fyStart") or "").strip()[:10]
    if len(df) < 10:
        df = fy if len(fy) >= 10 else default_date_from()
    if len(dt) < 10:
        try:
            start = datetime.strptime(df, "%Y-%m-%d")
            dt = (start.replace(year=start.year + 1) - timedelta(days=1)).strftime("%Y-%m-%d")
        except ValueError:
            dt = default_date_to()
    if dt < df:
        dt = df
    return df, dt


def format_period_label(settings: dict | None) -> str:
    df, dt = period_dates(settings)
    def fmt(iso: str) -> str:
        d = datetime.strptime(iso, "%Y-%m-%d")
        return f"{d.day} {MONTH_ABBR[d.month - 1]} {d.year}"
    return f"{fmt(df)} – {fmt(dt)}"


def in_period(date_str: str, settings: dict | None) -> bool:
    d = (date_str or "")[:10]
    if len(d) < 10:
        return False
    df, dt = period_dates(settings)
    return df <= d <= dt


def period_openings(settings: dict | None) -> dict:
    raw = (settings or {}).get("periodOpenings") or {}
    if isinstance(raw, str):
        try:
            raw = json.loads(raw)
        except Exception:
            raw = {}
    if not isinstance(raw, dict):
        return {}
    out = {}
    for k, v in raw.items():
        d = str(k).strip()[:10]
        if len(d) < 10 or not isinstance(v, dict):
            continue
        slot = {}
        for key, amt in v.items():
            aid = as_str(key)
            if not aid:
                continue
            try:
                slot[aid] = float(amt or 0)
            except (TypeError, ValueError):
                continue
        if slot:
            out[d] = slot
    return out


def opening_is_set(n) -> bool:
    return float(n or 0) != 0.0


def seed_state() -> dict:
    return {
        "settings": {
            "templeName": "",
            "fyStart": default_date_from(),
            "dateFrom": default_date_from(),
            "dateTo": default_date_to(),
            "openingCash": 0,
            "openingBank": 0,
            "periodOpenings": {},
            "nextReceipt": 1,
            "language": "en",
        },
        "poojas": [],
        "expenseItems": [],
        "orders": [],
        "donationTypes": [],
        "donations": [],
        "expenses": [],
        "accounts": seed_accounts(),
        "paymentMethods": seed_payment_methods(),
        "pages": seed_pages(),
        "rows": {},
        "updatedAt": now_iso(),
    }


def master_sort_key(item: dict):
    return (as_str(item.get("name")).lower(),)


def normalize_state(raw: dict) -> dict:
    s = seed_state()
    if not isinstance(raw, dict):
        return s
    st = raw.get("settings") or {}
    s["settings"].update({k: st[k] for k in s["settings"] if k in st})
    s["settings"]["openingCash"] = float(s["settings"].get("openingCash") or 0)
    s["settings"]["openingBank"] = float(s["settings"].get("openingBank") or 0)
    s["settings"]["nextReceipt"] = int(s["settings"].get("nextReceipt") or 1)
    lang = (s["settings"].get("language") or "en").strip().lower()
    s["settings"]["language"] = lang if lang in ("en", "ml") else "en"
    df, dt = period_dates(st)
    s["settings"]["dateFrom"] = df
    s["settings"]["dateTo"] = dt
    incoming_fy = (st.get("fyStart") or "").strip()[:10]
    s["settings"]["fyStart"] = incoming_fy if len(incoming_fy) >= 10 else df
    s["settings"]["periodOpenings"] = period_openings(st)
    s["settings"]["templeName"] = person_stored(s["settings"].get("templeName") or "")
    if raw.get("poojas") is not None:
        s["poojas"] = raw["poojas"]
    if raw.get("expenseItems") is not None:
        s["expenseItems"] = raw["expenseItems"]
    s["orders"] = raw.get("orders") if raw.get("orders") is not None else []
    s["expenses"] = raw.get("expenses") if raw.get("expenses") is not None else []
    s["donations"] = raw.get("donations") if raw.get("donations") is not None else []
    s["donationTypes"] = raw.get("donationTypes") if raw.get("donationTypes") is not None else []
    s["donationTypes"] = [t for t in s["donationTypes"] if isinstance(t, dict)]
    for t in s["donationTypes"]:
        t["id"] = as_str(t.get("id")) or new_id()
        fill_item_ml(t)
    s["donationTypes"].sort(key=master_sort_key)
    s["poojas"] = [p for p in s["poojas"] if isinstance(p, dict)]
    s["expenseItems"] = [e for e in s["expenseItems"] if isinstance(e, dict)]
    s["orders"] = [o for o in s["orders"] if isinstance(o, dict)]
    s["expenses"] = [e for e in s["expenses"] if isinstance(e, dict)]
    s["donations"] = [d for d in s["donations"] if isinstance(d, dict)]
    for p in s["poojas"]:
        p["id"] = as_str(p.get("id")) or new_id()
        fill_item_ml(p)
        p["frequency"] = p.get("frequency") if p.get("frequency") in FREQUENCIES else "day"
        p["price"] = as_float(p.get("price"))
        p["variable"] = bool(p.get("variable"))
        p["duplicatesAllowed"] = bool(p.get("duplicatesAllowed", True))
        if p["frequency"] == "one":
            p["duplicatesAllowed"] = True
    for e in s["expenseItems"]:
        e["id"] = as_str(e.get("id")) or new_id()
        fill_item_ml(e)
        e["price"] = as_float(e.get("price"))
        e["variable"] = bool(e.get("variable", True))
    # Lists are always alphabetical by the English name (not by the order they were added).
    s["poojas"].sort(key=master_sort_key)
    s["expenseItems"].sort(key=master_sort_key)
    for o in s["orders"]:
        o["id"] = as_str(o.get("id")) or new_id()
        o["amount"] = as_float(o.get("amount"))
        o["date"] = as_str(o.get("date"))
        o["poojaId"] = as_str(o.get("poojaId"))
        o["refNumber"] = as_str(o.get("refNumber"))
        o["periodStart"] = as_str(o.get("periodStart")) or o["date"]
        o["periodEnd"] = as_str(o.get("periodEnd")) or o["periodStart"]
        try:
            o["receiptNo"] = int(as_float(o.get("receiptNo")))
        except (TypeError, ValueError, OverflowError):
            o["receiptNo"] = 0
        o["paymentMode"] = as_str(o.get("paymentMode")) or "Cash"
        o["nakshathra"] = as_str(o.get("nakshathra"))
        o["name"] = person_stored(o.get("name"))
        o["nameMl"] = as_str(o.get("nameMl"))
        o["poojaName"] = as_str(o.get("poojaName"))
        o["poojaNameMl"] = as_str(o.get("poojaNameMl"))
        o["frequency"] = o.get("frequency") if o.get("frequency") in FREQUENCIES else ""
        o["amountOverridden"] = as_bool(o.get("amountOverridden"))
    for d in s["donations"]:
        d["id"] = as_str(d.get("id")) or new_id()
        d["amount"] = as_float(d.get("amount"))
        d["date"] = as_str(d.get("date"))
        d["refNumber"] = as_str(d.get("refNumber"))
        try:
            d["receiptNo"] = int(as_float(d.get("receiptNo")))
        except (TypeError, ValueError, OverflowError):
            d["receiptNo"] = 0
        d["paymentMode"] = as_str(d.get("paymentMode")) or "Cash"
        d["nakshathra"] = as_str(d.get("nakshathra"))
        d["name"] = person_stored(d.get("name"))
        d["nameMl"] = as_str(d.get("nameMl"))
        d["remarks"] = as_str(d.get("remarks"))
        d["typeId"] = as_str(d.get("typeId"))
        d["typeName"] = as_str(d.get("typeName"))
        d["typeNameMl"] = as_str(d.get("typeNameMl"))
    for e in s["expenses"]:
        e["id"] = as_str(e.get("id")) or new_id()
        e["amount"] = as_float(e.get("amount"))
        e["date"] = as_str(e.get("date"))
        e["itemId"] = as_str(e.get("itemId"))
        e["paymentMode"] = as_str(e.get("paymentMode")) or "Cash"
        e["person"] = person_stored(e.get("person"))
        e["personMl"] = as_str(e.get("personMl"))
        e["remarks"] = as_str(e.get("remarks"))
        e["itemName"] = as_str(e.get("itemName"))
        e["itemNameMl"] = as_str(e.get("itemNameMl"))
        e["amountOverridden"] = as_bool(e.get("amountOverridden"))
    attach_pages_layer(s, raw)
    return s


# --- Dynamic pages: columns, accounts, payment methods, quantity -------------

def col_def(key: str, label: str, locked: bool = True, role: str = "",
            combo: str = "", readonly: bool = False) -> dict:
    return {"id": key, "key": key, "label": label, "locked": bool(locked),
            "role": role or "", "combo": combo or "", "readonly": bool(readonly)}


def builtin_page_columns(page_id: str) -> list:
    if page_id == PAGE_POOJAS:
        return [col_def("name", "Name", True, "name"),
                col_def("frequency", "Frequency", True, "frequency", combo="frequency"),
                col_def("price", "Price", True, "price"),
                col_def("variable", "Variable", True, "variable"),
                col_def("duplicatesAllowed", "Duplicates allowed", True, "duplicates")]
    if page_id == PAGE_EXPENSE_ITEMS:
        return [col_def("name", "Name", True, "name"),
                col_def("price", "Price", True, "price"),
                col_def("variable", "Variable", True, "variable")]
    if page_id == PAGE_DONATION_TYPES:
        return [col_def("name", "Name", True, "name")]
    if page_id == PAGE_ORDERS:
        return [col_def("date", "Date", True, "date"),
                col_def("poojaId", "Pooja", True, "item", combo="items"),
                col_def("periodStart", "Period", True, "period"),
                col_def("quantity", "Qty", True, "quantity"),
                col_def("amount", "Amount", True, "amount"),
                col_def("name", "Name", True, "person"),
                col_def("nakshathra", "Nakshathra", True, "nakshathra", combo="nakshathra"),
                col_def("paymentMode", "Payment", True, "payment", combo="payment"),
                col_def("refNumber", "Ref (optional)", True, "ref"),
                col_def("receiptNo", "Receipt", True, "receipt", readonly=True)]
    if page_id == PAGE_DONATIONS:
        return [col_def("date", "Date", True, "date"),
                col_def("typeId", "Donation type", True, "item", combo="items"),
                col_def("amount", "Amount", True, "amount"),
                col_def("name", "Name", True, "person"),
                col_def("nakshathra", "Nakshathra", True, "nakshathra", combo="nakshathra"),
                col_def("paymentMode", "Payment", True, "payment", combo="payment"),
                col_def("refNumber", "Ref (optional)", True, "ref"),
                col_def("remarks", "Remarks", True, "remarks"),
                col_def("receiptNo", "Receipt", True, "receipt", readonly=True)]
    if page_id == PAGE_EXPENSES:
        return [col_def("date", "Date", True, "date"),
                col_def("itemId", "Expense", True, "item", combo="items"),
                col_def("quantity", "Qty", True, "quantity"),
                col_def("amount", "Amount", True, "amount"),
                col_def("person", "Person", True, "person"),
                col_def("remarks", "Remarks", True, "remarks"),
                col_def("paymentMode", "Payment", True, "payment", combo="payment")]
    return []


def default_item_columns(kind: str) -> list:
    cols = [col_def("name", "Name", True, "name"),
            col_def("price", "Price", True, "price"),
            col_def("variable", "Variable", True, "variable")]
    if kind == KIND_INCOME_ITEMS:
        cols.append(col_def("frequency", "Frequency", True, "frequency", combo="frequency"))
        cols.append(col_def("duplicatesAllowed", "Duplicates allowed", True, "duplicates"))
    return cols


def default_entry_columns(kind: str) -> list:
    if kind == KIND_EXPENSE_ENTRIES:
        return [col_def("date", "Date", True, "date"),
                col_def("itemId", "Item", True, "item", combo="items"),
                col_def("quantity", "Qty", True, "quantity"),
                col_def("amount", "Amount", True, "amount"),
                col_def("person", "Person", True, "person"),
                col_def("nakshathra", "Nakshathra", True, "nakshathra", combo="nakshathra"),
                col_def("paymentMode", "Payment", True, "payment", combo="payment"),
                col_def("remarks", "Remarks", True, "remarks")]
    return [col_def("date", "Date", True, "date"),
            col_def("itemId", "Item", True, "item", combo="items"),
            col_def("quantity", "Qty", True, "quantity"),
            col_def("amount", "Amount", True, "amount"),
            col_def("name", "Name", True, "person"),
            col_def("nakshathra", "Nakshathra", True, "nakshathra", combo="nakshathra"),
            col_def("paymentMode", "Payment", True, "payment", combo="payment")]


def seed_accounts() -> list:
    return [{"id": ACC_CASH, "name": "Cash", "locked": True},
            {"id": ACC_BANK, "name": "Bank", "locked": True}]


def seed_payment_methods() -> list:
    return [{"id": "Cash", "name": "Cash", "accountId": ACC_CASH, "locked": True},
            {"id": "Bank", "name": "Bank", "accountId": ACC_BANK, "locked": True},
            {"id": "UPI", "name": "UPI", "accountId": ACC_BANK, "locked": True},
            {"id": "Cheque", "name": "Cheque", "accountId": ACC_BANK, "locked": True}]


def _seed_page(pid, name, kind, sheet, source="") -> dict:
    return {"id": pid, "name": name, "kind": kind, "sheet": sheet, "builtin": True,
            "sourcePageId": source, "columns": builtin_page_columns(pid)}


def seed_pages() -> list:
    """Pooja and expenses are the examples. Donation pages are not created until someone adds them."""
    return [
        _seed_page(PAGE_POOJAS, "Poojas", KIND_INCOME_ITEMS, "Poojas"),
        _seed_page(PAGE_EXPENSE_ITEMS, "Expense items", KIND_EXPENSE_ITEMS, "ExpenseItems"),
        _seed_page(PAGE_ORDERS, "Orders", KIND_INCOME_ENTRIES, "Orders", PAGE_POOJAS),
        _seed_page(PAGE_EXPENSES, "Expenses", KIND_EXPENSE_ENTRIES, "Expenses", PAGE_EXPENSE_ITEMS),
    ]


def normalize_column(raw: dict, locked_fallback: bool = False) -> dict:
    if not isinstance(raw, dict):
        return col_def("extra", "Extra", False)
    key = as_str(raw.get("key") or raw.get("id") or "extra")
    role = as_str(raw.get("role") or "")
    readonly = bool(raw.get("readonly"))
    if role == "quantity" or key == "quantity":
        readonly = False
    return {"id": as_str(raw.get("id") or key) or key, "key": key,
            "label": as_str(raw.get("label") or key),
            "locked": bool(raw["locked"]) if "locked" in raw else locked_fallback,
            "role": role, "combo": as_str(raw.get("combo") or ""), "readonly": readonly}


def _dedupe_exclusive_roles(cols: list) -> list:
    exclusive = {"item", "person", "date", "amount", "payment", "quantity"}
    prefer_item = ("typeId", "poojaId")
    by_role: dict = {}
    for i, c in enumerate(cols):
        role = c.get("role") or ""
        if role in exclusive:
            by_role.setdefault(role, []).append(i)
    drop = set()
    for role, idxs in by_role.items():
        if len(idxs) <= 1:
            continue
        keep = idxs[0]
        if role == "item":
            for i in idxs:
                if cols[i].get("key") in prefer_item:
                    keep = i
                    break
        for i in idxs:
            if i != keep:
                drop.add(i)
    return [c for i, c in enumerate(cols) if i not in drop]


def merge_columns(base: list, incoming: list | None) -> list:
    by_key, order = {}, []
    for c in base:
        by_key[c["key"]] = dict(c)
        order.append(c["key"])
    for raw in incoming or []:
        c = normalize_column(raw, locked_fallback=False)
        if c["key"] in by_key:
            keep = by_key[c["key"]]
            if not keep.get("locked"):
                keep["label"] = c.get("label") or keep["label"]
            continue
        by_key[c["key"]] = c
        order.append(c["key"])
    return _dedupe_exclusive_roles([by_key[k] for k in order])


def normalize_accounts(raw) -> list:
    accounts, seen = [], set()
    for a in (raw or []):
        if not isinstance(a, dict):
            continue
        aid = as_str(a.get("id") or "")
        name = as_str(a.get("name") or "")
        if not aid:
            aid = re.sub(r"[^a-z0-9]+", "-", name.lower()).strip("-") or new_id()
        if aid in seen:
            continue
        seen.add(aid)
        locked = bool(a.get("locked")) or aid in (ACC_CASH, ACC_BANK)
        accounts.append({"id": aid, "name": name or aid, "locked": locked})
    for seed in seed_accounts():
        if seed["id"] not in seen:
            accounts.append(dict(seed))
            seen.add(seed["id"])
    cash = next((a for a in accounts if a["id"] == ACC_CASH), None)
    bank = next((a for a in accounts if a["id"] == ACC_BANK), None)
    rest = [a for a in accounts if a["id"] not in (ACC_CASH, ACC_BANK)]
    out = []
    if cash:
        out.append(cash)
    if bank:
        out.append(bank)
    out.extend(rest)
    return out


def resolve_account_id(account_id: str, accounts: list) -> str:
    """Match an account by id or by name. Empty when nothing matches, so a custom
    account is never silently folded into Bank."""
    account_id = as_str(account_id)
    if not account_id:
        return ""
    for a in accounts:
        if a.get("id") == account_id:
            return account_id
    low = account_id.lower()
    for a in accounts:
        if as_str(a.get("id")).lower() == low or as_str(a.get("name")).lower() == low:
            return a["id"]
    return ""


def normalize_payment_methods(raw, accounts: list) -> list:
    methods, seen = [], set()
    for m in (raw or []):
        if not isinstance(m, dict):
            continue
        mid = as_str(m.get("id") or m.get("name") or "")
        name = as_str(m.get("name") or mid)
        if not mid or mid in seen:
            continue
        seen.add(mid)
        account_id = resolve_account_id(m.get("accountId"), accounts)
        if not account_id:
            account_id = ACC_CASH if mid == "Cash" or name == "Cash" else ACC_BANK
        locked = bool(m.get("locked")) or mid in PAYMENT_MODES
        methods.append({"id": mid, "name": name or mid, "accountId": account_id, "locked": locked})
    for seed in seed_payment_methods():
        if seed["id"] not in seen:
            methods.append(dict(seed))
            seen.add(seed["id"])
    order = {k: i for i, k in enumerate(PAYMENT_MODES)}
    methods.sort(key=lambda m: order.get(m["id"], 100))
    return methods


def normalize_pages(raw) -> list:
    pages, seen = [], set()
    for p in (raw or []):
        if not isinstance(p, dict):
            continue
        pid = as_str(p.get("id") or "")
        if not pid or pid in seen:
            continue
        seen.add(pid)
        kind = as_str(p.get("kind") or "")
        if kind not in PAGE_KINDS:
            continue
        builtin = pid in EXAMPLE_PAGE_IDS
        if pid in BUILTIN_PAGE_IDS:
            base_cols = builtin_page_columns(pid)
        elif kind in (KIND_INCOME_ITEMS, KIND_EXPENSE_ITEMS):
            base_cols = default_item_columns(kind)
        else:
            base_cols = default_entry_columns(kind)
        sheet = as_str(p.get("sheet") or p.get("name") or pid)
        source = as_str(p.get("sourcePageId") or "")
        pages.append({"id": pid, "name": as_str(p.get("name") or pid), "kind": kind,
                      "sheet": sheet, "builtin": builtin, "sourcePageId": source,
                      "columns": merge_columns(base_cols, p.get("columns"))})
    by_id = {p["id"]: p for p in pages}
    ordered = []
    for seed in seed_pages():
        if seed["id"] in by_id:
            cur = by_id[seed["id"]]
            cur["builtin"] = True
            cur["kind"] = seed["kind"]
            cur["sourcePageId"] = seed["sourcePageId"]
            cur["sheet"] = seed["sheet"]
            cur["columns"] = merge_columns(seed["columns"], cur.get("columns"))
            if not cur.get("name"):
                cur["name"] = seed["name"]
            ordered.append(cur)
        else:
            ordered.append(dict(seed))
    have = {p["id"] for p in ordered}
    for p in pages:
        if p["id"] not in have:
            ordered.append(p)
    return ordered


def page_by_id(state: dict, page_id: str) -> dict | None:
    for p in state.get("pages") or []:
        if p.get("id") == page_id:
            return p
    return None


def item_pages(state: dict) -> list:
    return [p for p in state.get("pages") or [] if p.get("kind") in (KIND_INCOME_ITEMS, KIND_EXPENSE_ITEMS)]


def entry_pages(state: dict) -> list:
    return [p for p in state.get("pages") or [] if p.get("kind") in (KIND_INCOME_ENTRIES, KIND_EXPENSE_ENTRIES)]


def page_rows(state: dict, page: dict | str) -> list:
    pid = page if isinstance(page, str) else (page or {}).get("id")
    key = _PAGE_STATE_KEY.get(pid)
    if key:
        return state.get(key) or []
    rows = state.get("rows")
    if not isinstance(rows, dict):
        return []
    return rows.get(pid) or []


def set_page_rows(state: dict, page_id: str, rows: list) -> None:
    key = _PAGE_STATE_KEY.get(page_id)
    if key:
        state[key] = rows
    else:
        state.setdefault("rows", {})
        state["rows"][page_id] = rows


def item_key_for_page(page: dict) -> str:
    for c in (page or {}).get("columns") or []:
        if c.get("role") == "item":
            return c.get("key") or "itemId"
    pid = (page or {}).get("id")
    if pid == PAGE_ORDERS:
        return "poojaId"
    if pid == PAGE_DONATIONS:
        return "typeId"
    return "itemId"


def person_key_for_page(page: dict) -> str:
    for c in (page or {}).get("columns") or []:
        if c.get("role") == "person":
            return c.get("key") or "name"
    if (page or {}).get("id") == PAGE_EXPENSES:
        return "person"
    return "name"


def _serial_id(value) -> str:
    """'1', '2', '3'… An alphanumeric id (i1Items, a hex uid) is not a serial."""
    s = as_str(value).strip()
    if not s.isdigit():
        return ""
    n = int(s)
    if n < 1 or str(n) != s:
        return ""
    return s


def _take_serial(used: set) -> str:
    n = 1
    while str(n) in used:
        n += 1
    used.add(str(n))
    return str(n)


def page_key(name: str, used: set) -> str:
    """A page id in the same shape as poojas / expenseItems / orders. `used` is checked case-insensitively."""
    base = re.sub(r"[^A-Za-z0-9]+", "", as_str(name))
    if not base or base[:1].isdigit():
        base = "p" + base
    base = (base[:1].lower() + base[1:]) or "page"
    folded = {as_str(u).lower() for u in used}
    key = base
    n = 2
    while key.lower() in folded:
        key = base + str(n)
        n += 1
    return key


def assign_page_keys(state: dict) -> None:
    """Custom page ids match the built-in ones (a name key, not 1, 2, 3). A numeric id is rebuilt from the name."""
    pages = state.get("pages") or []
    used = set(BUILTIN_PAGE_IDS)
    for p in pages:
        pid = as_str(p.get("id"))
        if pid and not _serial_id(pid):
            used.add(pid)
        sheet = as_str(p.get("sheet"))
        if sheet and not _serial_id(pid):
            used.add(sheet)
    page_map = {}
    for p in pages:
        pid = as_str(p.get("id"))
        if not pid or pid in BUILTIN_PAGE_IDS or not _serial_id(pid):
            continue
        nid = page_key(p.get("name") or p.get("sheet") or "page", used)
        used.add(nid)
        page_map[pid] = nid
        p["id"] = nid
    if not page_map:
        return
    rows = state.get("rows") if isinstance(state.get("rows"), dict) else {}
    state["rows"] = {page_map.get(pid, pid): bucket for pid, bucket in rows.items()}
    for p in pages:
        src = as_str(p.get("sourcePageId"))
        if src in page_map:
            p["sourcePageId"] = page_map[src]


def assign_serial_ids(state: dict) -> None:
    """Row ids on a custom page are 1, 2, 3…. Page ids stay name keys (poojas, i1Items, …)."""
    assign_page_keys(state)
    pages = state.get("pages") or []
    rows = state.get("rows") if isinstance(state.get("rows"), dict) else {}
    row_maps = {}
    for p in pages:
        if p.get("id") in BUILTIN_PAGE_IDS:
            continue
        bucket = [r for r in (rows.get(p["id"]) or []) if isinstance(r, dict)]
        used = {sid for sid in (_serial_id(r.get("id")) for r in bucket) if sid}
        seen = set()
        mapping = {}
        for r in bucket:
            cur = _serial_id(r.get("id"))
            if cur and cur not in seen:
                seen.add(cur)
                continue
            old = as_str(r.get("id"))
            nid = _take_serial(used)
            seen.add(nid)
            if old and old != nid and old not in seen:
                mapping[old] = nid
            r["id"] = nid
        if mapping:
            row_maps[p["id"]] = mapping
    for p in pages:
        if p.get("id") in BUILTIN_PAGE_IDS:
            continue
        if p.get("kind") not in (KIND_INCOME_ENTRIES, KIND_EXPENSE_ENTRIES):
            continue
        mapping = row_maps.get(as_str(p.get("sourcePageId"))) or {}
        if not mapping:
            continue
        ikey = item_key_for_page(p)
        for r in rows.get(p["id"]) or []:
            if isinstance(r, dict) and as_str(r.get(ikey)) in mapping:
                r[ikey] = mapping[as_str(r.get(ikey))]


def find_item_on_page(state: dict, page_id: str, item_id: str):
    for it in page_rows(state, page_id):
        if it.get("id") == item_id:
            return it
    return None


def entry_quantity(amount, price):
    try:
        p = float(price or 0)
        a = float(amount or 0)
    except (TypeError, ValueError):
        return ""
    if p == 0:
        return ""
    q = a / p
    if abs(q - round(q)) < 1e-9:
        return float(round(q))
    return round(q, 6)


def recompute_row_quantity(state: dict, page: dict, row: dict) -> None:
    """Fill quantity from amount÷price only when it is missing (import / legacy)."""
    if page.get("kind") not in (KIND_INCOME_ENTRIES, KIND_EXPENSE_ENTRIES):
        return
    q = row.get("quantity")
    if q not in (None, ""):
        return
    ikey = item_key_for_page(page)
    item = find_item_on_page(state, page.get("sourcePageId") or "", row.get(ikey) or "")
    price = (item or {}).get("price")
    filled = entry_quantity(row.get("amount"), price)
    if filled != "":
        row["quantity"] = filled


def recompute_all_quantities(state: dict) -> None:
    for page in entry_pages(state):
        for row in page_rows(state, page):
            recompute_row_quantity(state, page, row)


def payment_method_by_ref(state: dict, ref: str) -> dict | None:
    ref = as_str(ref)
    if not ref:
        return None
    methods = state.get("paymentMethods") or seed_payment_methods()
    for m in methods:
        if m.get("id") == ref:
            return m
    for m in methods:
        if m.get("name") == ref:
            return m
    mapped = parse_vocab(ref, PAY_EN, None, "")
    if mapped:
        for m in methods:
            if m.get("id") == mapped or m.get("name") == mapped:
                return m
    return None


def account_id_for_payment(state: dict, payment_ref: str) -> str:
    m = payment_method_by_ref(state, payment_ref)
    if m and m.get("accountId"):
        return m["accountId"]
    if (payment_ref or "") == "Cash" or (m and m.get("name") == "Cash"):
        return ACC_CASH
    return ACC_BANK


def account_name(state: dict, account_id: str) -> str:
    for a in state.get("accounts") or []:
        if a.get("id") == account_id:
            return a.get("name") or account_id
    return {ACC_CASH: "Cash", ACC_BANK: "Bank"}.get(account_id, account_id or "")


def zero_account_map(state: dict) -> dict:
    return {a["id"]: 0.0 for a in state.get("accounts") or seed_accounts()}


def copy_account_map(src: dict) -> dict:
    return {k: float(v or 0) for k, v in (src or {}).items()}


def _coerce_quantity(v):
    if v in (None, ""):
        return ""
    try:
        f = float(v)
    except (TypeError, ValueError):
        return ""
    return float(round(f)) if abs(f - round(f)) < 1e-9 else f


def attach_pages_layer(s: dict, raw: dict) -> None:
    """Add accounts / paymentMethods / pages / custom rows / quantity to a normalized state."""
    s["accounts"] = normalize_accounts(raw.get("accounts"))
    s["paymentMethods"] = normalize_payment_methods(raw.get("paymentMethods"), s["accounts"])
    s["pages"] = normalize_pages(raw.get("pages"))
    incoming_rows = raw.get("rows") if isinstance(raw.get("rows"), dict) else {}
    rows_out = {}
    for page in s["pages"]:
        pid = page["id"]
        if pid in BUILTIN_PAGE_IDS:
            continue
        src = incoming_rows.get(pid) or []
        clean = [r for r in src if isinstance(r, dict)]
        if page["kind"] in (KIND_INCOME_ITEMS, KIND_EXPENSE_ITEMS):
            for it in clean:
                it["id"] = as_str(it.get("id")) or new_id()
                fill_item_ml(it)
                it["price"] = as_float(it.get("price"))
                it["variable"] = bool(it.get("variable", True))
                if page["kind"] == KIND_INCOME_ITEMS:
                    it["frequency"] = it.get("frequency") if it.get("frequency") in FREQUENCIES else "day"
                    it["duplicatesAllowed"] = bool(it.get("duplicatesAllowed", True))
        else:
            ikey = item_key_for_page(page)
            pkey = person_key_for_page(page)
            for r in clean:
                r["id"] = as_str(r.get("id")) or new_id()
                r["amount"] = as_float(r.get("amount"))
                r["date"] = as_str(r.get("date"))
                r[ikey] = as_str(r.get(ikey))
                r[pkey] = person_stored(r.get(pkey))
                r["nakshathra"] = as_str(r.get("nakshathra"))
                r["paymentMode"] = as_str(r.get("paymentMode")) or "Cash"
        rows_out[pid] = clean
    s["rows"] = rows_out
    assign_serial_ids(s)
    # Quantity on builtin entry rows (orders / donations / expenses).
    for o in s.get("orders") or []:
        o["quantity"] = _coerce_quantity(o.get("quantity"))
    for e in s.get("expenses") or []:
        e["quantity"] = _coerce_quantity(e.get("quantity"))
    recompute_all_quantities(s)


# --- Account-aware period maths (dynamic pivots) -----------------------------

def _in_date_range(d: str, d_from: str, d_to: str, inc_start=True, inc_end=True) -> bool:
    d = (d or "")[:10]
    if len(d) < 10:
        return False
    if d_from and (d < d_from if inc_start else d <= d_from):
        return False
    if d_to:
        if inc_end and d > d_to:
            return False
        if not inc_end and d >= d_to:
            return False
    return True


def compute_quantity_flows(state: dict, d_from: str, d_to: str,
                           include_start: bool = True, include_end: bool = True) -> dict:
    d_from, d_to = (d_from or "")[:10], (d_to or "")[:10]
    flows = {a["id"]: {"in": 0.0, "out": 0.0} for a in state.get("accounts") or seed_accounts()}
    income_pages, expense_pages = [], []
    income_total = expense_total = 0.0
    lang = lang_of(state)
    for page in entry_pages(state):
        ikey = item_key_for_page(page)
        source_items = {it.get("id"): it for it in page_rows(state, page.get("sourcePageId") or "")}
        by_item, page_amt, page_cnt = {}, 0.0, 0
        is_income = page.get("kind") == KIND_INCOME_ENTRIES
        for row in page_rows(state, page):
            if row.get("draft"):
                continue
            if not _in_date_range(row.get("date"), d_from, d_to, include_start, include_end):
                continue
            amt = float(row.get("amount") or 0)
            iid = as_str(row.get(ikey) or "")
            item = source_items.get(iid) or {}
            label = item_label(item, lang) if item else (iid or "—")
            slot = by_item.setdefault(iid or "_", {"itemId": iid, "name": label, "count": 0, "amount": 0.0})
            slot["count"] += 1
            slot["amount"] += amt
            page_amt += amt
            page_cnt += 1
            acc = account_id_for_payment(state, row.get("paymentMode") or "Cash")
            flows.setdefault(acc, {"in": 0.0, "out": 0.0})
            flows[acc]["in" if is_income else "out"] += amt
        group = {"pageId": page.get("id"), "name": page.get("name") or page.get("id"),
                 "count": page_cnt, "amount": page_amt,
                 "items": sorted(by_item.values(), key=lambda x: (x["name"] or "").lower())}
        if is_income:
            income_pages.append(group)
            income_total += page_amt
        else:
            expense_pages.append(group)
            expense_total += page_amt
    return {"flows": flows, "incomePages": income_pages, "expensePages": expense_pages,
            "income": income_total, "expense": expense_total}


def apply_account_flow(state: dict, balances: dict, d_from: str, d_to: str) -> dict:
    bal = copy_account_map(balances)
    if not d_from or not d_to or d_from >= d_to:
        return bal
    walked = compute_quantity_flows(state, d_from, d_to, include_start=True, include_end=False)
    for aid, f in walked["flows"].items():
        bal[aid] = float(bal.get(aid) or 0) + float(f["in"] or 0) - float(f["out"] or 0)
    return bal


def opening_accounts_at(state: dict, as_of: str) -> dict:
    settings = state.get("settings") or {}
    bal = zero_account_map(state)
    bal[ACC_CASH] = float(settings.get("openingCash") or 0)
    bal[ACC_BANK] = float(settings.get("openingBank") or 0)
    start = books_start(settings)
    as_of = (as_of or "")[:10]
    if len(as_of) < 10:
        return bal
    po = settings.get("periodOpenings") or {}
    if not isinstance(po, dict):
        po = {}
    keys = sorted(d for d in po if isinstance(d, str) and len(d) >= 10 and start <= d[:10] <= as_of)
    cursor = start
    for k in keys:
        k = k[:10]
        bal = apply_account_flow(state, bal, cursor, k)
        ov = po.get(k) or {}
        if isinstance(ov, dict):
            for aid in list(bal.keys()):
                if aid in ov and opening_is_set(ov.get(aid)):
                    bal[aid] = float(ov[aid])
            if opening_is_set(ov.get("cash")):
                bal[ACC_CASH] = float(ov["cash"])
            if opening_is_set(ov.get("bank")):
                bal[ACC_BANK] = float(ov["bank"])
        cursor = k
    return apply_account_flow(state, bal, cursor, as_of)


def pivot_block(state: dict, d_from: str, d_to: str) -> dict:
    d_from, d_to = (d_from or "")[:10], (d_to or "")[:10]
    opening = opening_accounts_at(state, d_from)
    walked = compute_quantity_flows(state, d_from, d_to, include_start=True, include_end=True)
    closing = copy_account_map(opening)
    for aid, f in walked["flows"].items():
        closing[aid] = float(closing.get(aid) or 0) + float(f["in"] or 0) - float(f["out"] or 0)
    accounts = state.get("accounts") or seed_accounts()
    opening_list = [{"id": a["id"], "name": a["name"], "amount": float(opening.get(a["id"]) or 0)} for a in accounts]
    closing_list = [{"id": a["id"], "name": a["name"], "amount": float(closing.get(a["id"]) or 0)} for a in accounts]
    flow_list = []
    for a in accounts:
        f = walked["flows"].get(a["id"]) or {"in": 0.0, "out": 0.0}
        flow_list.append({"id": a["id"], "name": a["name"], "in": float(f["in"]), "out": float(f["out"])})
    return {"from": d_from, "to": d_to, "opening": opening, "closing": closing,
            "openingList": opening_list, "closingList": closing_list, "flowList": flow_list,
            "openingTotal": sum(opening.values()), "closingTotal": sum(closing.values()),
            "incomePages": walked["incomePages"], "expensePages": walked["expensePages"],
            "income": walked["income"], "expense": walked["expense"], "flows": walked["flows"]}


def dates_with_rows(state: dict, d_from: str = "", d_to: str = "") -> list:
    keys = set()
    for page in entry_pages(state):
        for row in page_rows(state, page):
            if row.get("draft"):
                continue
            d = (row.get("date") or "")[:10]
            if len(d) < 10:
                continue
            if d_from and d < d_from:
                continue
            if d_to and d > d_to:
                continue
            keys.add(d)
    return sorted(keys)


def month_bounds(ym: str) -> tuple:
    y, m = int(ym[:4]), int(ym[5:7])
    return f"{ym}-01", f"{ym}-{monthrange(y, m)[1]:02d}"


def pivot_payload(state: dict) -> dict:
    """Account-aware pivot data for the dynamic-pages UI (Yearly / Monthly / Daily / Period)."""
    df, dt = period_dates(state["settings"])
    months = months_in_period(state)
    month_blocks, openings = {}, {}
    for ym in months:
        m_start, m_end = month_bounds(ym)
        d0, d1 = max(m_start, df), min(m_end, dt)
        if d1 < d0:
            continue
        block = pivot_block(state, d0, d1)
        days = {day: pivot_block(state, day, day) for day in dates_with_rows(state, d0, d1)}
        month_blocks[ym] = {**block, "days": days}
        openings[ym] = {
            "openingCash": float(block["opening"].get(ACC_CASH) or 0),
            "openingBank": float(block["opening"].get(ACC_BANK) or 0),
            "openingTotal": block["openingTotal"],
            "income": block["income"], "expense": block["expense"],
            "closingCash": float(block["closing"].get(ACC_CASH) or 0),
            "closingBank": float(block["closing"].get(ACC_BANK) or 0),
            "closingTotal": block["closingTotal"],
            "accounts": block["openingList"], "closingAccounts": block["closingList"],
            "incomePages": block["incomePages"], "expensePages": block["expensePages"],
            "flows": block["flowList"], "days": list(days.keys()),
        }
    label = format_period_label(state["settings"])
    year_block = pivot_block(state, df, dt)
    c0, b0 = opening_at(state, df)
    return {"months": months, "years": [label], "monthBoxes": openings,
            "monthBlocks": month_blocks, "yearBlock": year_block,
            "yearBoxes": {label: period_boxes(state)},
            "openingCash": c0, "openingBank": b0, "periodFrom": df, "periodTo": dt,
            "accounts": state.get("accounts") or [], "paymentMethods": state.get("paymentMethods") or []}


def load_state_from_disk() -> dict | None:
    """1.2.0: the state lives in data/temple.db. Kept for old callers: returns the store's state (or None)."""
    global STORE
    if STORE is None:
        STORE = Store()
        STORE.start(background=False)
    return STATE


def write_json_unlocked():
    """1.2.0: state.json is no longer written. Only stamps the in-memory state (old callers)."""
    if STATE is not None:
        STATE["updatedAt"] = now_iso()


def save_state(schedule_excel: bool = True):
    """1.2.0: every edit is already in SQLite (Store.apply_ops / replace_all). This only schedules the
    one-way Excel reference copy."""
    with _state_lock:
        write_json_unlocked()
    if schedule_excel:
        schedule_excel_write()


def schedule_excel_write():
    """Background, coalesced: the reference workbook is rewritten at most every EXCEL_INTERVAL seconds while
    edits keep coming (first edit arms a timer; edits in the wait are covered by that same write)."""
    global _excel_timer, _excel_busy, _excel_armed
    with _state_lock:
        _excel_busy = True
        if _excel_armed:
            return
        _excel_armed = True
        _excel_timer = threading.Timer(EXCEL_INTERVAL, write_operating_excel)
        _excel_timer.daemon = True
        _excel_timer.start()


def write_operating_excel():
    global _last_excel_write, _excel_error, _excel_busy, _excel_armed
    with _excel_write_lock:
        t0 = time.time()
        with _state_lock:
            _excel_armed = False   # an edit from here on arms the next write
            state = deepcopy(STATE)
            txn = STORE.txn_id if STORE is not None else 0
            _excel_busy = False  # edits made from here on re-arm the timer
        if state is None:
            return
        try:
            data_dir()
            path = operating_path()
            wb = build_workbook(state)
            tmp = path.with_suffix(".tmp.xlsx")
            tmp.write_bytes(save_xlsx_bytes(wb, lang_of(state)))
            tmp.replace(path)
            _last_excel_write = path.stat().st_mtime
            _excel_error = ""
            _daily_excel_copy(path)
            if STORE is not None:
                STORE.mark_excel(txn)
        except PermissionError:
            _excel_error = "Close operating.xlsx in Excel, then click Save."
        except Exception as exc:
            _excel_error = f"Could not write Excel: {exc}"
        slow_log("excel", time.time() - t0)
    # edits that arrived while this write was running need another pass
    if STORE is not None and STORE.txn_id != txn and not _excel_error:
        schedule_excel_write()


def master_roundtrip(item: dict, old: dict) -> bool:
    new_en = (item.get("name") or "").strip()
    new_ml = (item.get("nameMl") or "").strip()
    old_en = (old.get("name") or "").strip()
    old_ml = (old.get("nameMl") or "").strip()
    labels = {old_en, old_ml, default_ml_name(old_en)}
    if old_ml:
        labels.add(NAME_EN.get(old_ml, ""))
    labels.discard("")
    if new_en in labels or is_ml_text(new_en):
        if not new_ml or new_ml in labels:
            return True
    return False


def merge_master_names(incoming: list, previous: dict) -> None:
    for item in incoming:
        old = previous.get(item.get("id") or "")
        if not old:
            continue
        if master_roundtrip(item, old):
            item["name"] = old.get("name") or item.get("name")
            item["nameMl"] = old.get("nameMl") or item.get("nameMl")
            if old.get("frequency") in FREQUENCIES:
                item["frequency"] = old["frequency"]


def keep_live_excel_from_overwriting_ui(parsed: dict, previous: dict | None) -> dict:
    """Live operating.xlsx rewrite must not change language or combo ids.
    Explicit import / Open still replace from the file."""
    if not previous:
        return parsed
    parsed.setdefault("settings", {})
    parsed["settings"]["language"] = lang_of(previous)
    merge_master_names(parsed.get("poojas") or [], {p["id"]: p for p in previous.get("poojas") or []})
    merge_master_names(
        parsed.get("expenseItems") or [],
        {e["id"]: e for e in previous.get("expenseItems") or []},
    )
    return parsed


def find_pooja(state, pid):
    for p in state["poojas"]:
        if p["id"] == pid:
            return p
    return None


def find_item(state, iid):
    for e in state["expenseItems"]:
        if e["id"] == iid:
            return e
    return None


def last_day(ym: str) -> str:
    y, m = int(ym[:4]), int(ym[5:7])
    return f"{y:04d}-{m:02d}-{monthrange(y, m)[1]:02d}"


def add_month(ym: str) -> str:
    y, m = int(ym[:4]), int(ym[5:7])
    m += 1
    if m == 13:
        y += 1
        m = 1
    return f"{y:04d}-{m:02d}"


def month_label(ym: str, lang: str = "en") -> str:
    y, m = int(ym[:4]), int(ym[5:7])
    return f"{MONTH_ABBR[m - 1]}-{str(y)[2:]}"


def fy_of(date_str: str, fy_start: str) -> str:
    try:
        start_m = int(fy_start[5:7])
        y, m = int(date_str[:4]), int(date_str[5:7])
    except ValueError:
        return ""
    start_y = y if m >= start_m else y - 1
    return f"{start_y}-{str(start_y + 1)[2:]}"


def period_bounds(order: dict, pooja: dict | None = None) -> tuple[str, str]:
    """Period an order covers. Frequency comes from the pooja master when given, else from the
    order's own snapshot `frequency` (so it also works after the master was deleted)."""
    freq = (pooja or {}).get("frequency") or order.get("frequency") or "day"
    start = (order.get("periodStart") or order.get("date") or "")[:10]
    end = (order.get("periodEnd") or start)[:10]
    if freq in ("one", "day"):
        d = start or (order.get("date") or "")[:10]
        return d, d
    if freq == "month":
        ym = (start or "")[:7]
        if len(ym) < 7:
            return start, end
        return f"{ym}-01", last_day(ym)
    if freq == "year":
        y = (start or "")[:4]
        return f"{y}-01-01", f"{y}-12-31"
    return start, end


def dates_overlap(a1, a2, b1, b2) -> bool:
    if not all([a1, a2, b1, b2]):
        return False
    return a1 <= b2 and b1 <= a2


def clash_partners(state: dict) -> dict:
    """order id -> another order it overlaps (same pooja, overlapping period).

    Only poojas that forbid duplicates are checked. Orders are grouped per pooja and
    swept in start order, so this stays fast with thousands of orders.
    """
    poojas = {p["id"]: p for p in state["poojas"]}
    groups: dict = {}
    for o in state["orders"]:
        if not o.get("poojaId"):
            continue
        pooja = poojas.get(o.get("poojaId"))
        # Master wins when it still exists; otherwise the order's snapshot frequency, and
        # duplicatesAllowed is unknown (-> True, no clash check).
        freq = (pooja.get("frequency") if pooja else o.get("frequency")) or "day"
        dup = pooja.get("duplicatesAllowed", True) if pooja else True
        if freq == "one" or dup:
            continue
        s_, e_ = period_bounds(o, pooja)
        if s_ and e_:
            groups.setdefault(o["poojaId"], []).append((s_, e_, o))
    out: dict = {}
    for rows in groups.values():
        rows.sort(key=lambda r: r[0])
        top_end, top_order = "", None
        for s_, e_, o in rows:
            if top_order is not None and s_ <= top_end:
                out[o["id"]] = top_order
                out.setdefault(top_order["id"], o)
            if top_order is None or e_ > top_end:
                top_end, top_order = e_, o
    return out


def validate_orders(state: dict) -> str | None:
    for o in state["orders"]:
        if not row_complete("orders", o):
            return "Each order needs date, pooja and payment mode."
    partners = clash_partners(state)
    if partners:
        for o in state["orders"]:
            clash = partners.get(o["id"])
            if clash:
                pname = row_pooja_label(o, state, lang_of(state)) or "Pooja"
                return (f"{pname} is already booked for that period by "
                        f"{person_label(clash.get('name'), lang_of(state)) or 'another devotee'}.")
    for d in state["donations"]:
        if not row_complete("donations", d):
            return "Each donation needs date, type and payment mode."
    for e in state["expenses"]:
        if not row_complete("expenses", e):
            return "Each expense needs a date and an item."
    names = [as_str(p.get("name")).lower() for p in state["poojas"] if as_str(p.get("name"))]
    if len(names) != len(set(names)):
        return "Pooja names must be unique."
    ml_names = [as_str(p.get("nameMl")) for p in state["poojas"] if as_str(p.get("nameMl"))]
    if len(ml_names) != len(set(ml_names)):
        return "Pooja names must be unique."
    enames = [as_str(e.get("name")).lower() for e in state["expenseItems"] if as_str(e.get("name"))]
    if len(enames) != len(set(enames)):
        return "Expense item names must be unique."
    eml = [as_str(e.get("nameMl")) for e in state["expenseItems"] if as_str(e.get("nameMl"))]
    if len(eml) != len(set(eml)):
        return "Expense item names must be unique."
    tnames = [as_str(t.get("name")).lower() for t in state["donationTypes"] if as_str(t.get("name"))]
    tml = [as_str(t.get("nameMl")) for t in state["donationTypes"] if as_str(t.get("nameMl"))]
    if len(tnames) != len(set(tnames)) or len(tml) != len(set(tml)):
        return "Donation type names must be unique."
    return None


def donation_particular(type_name: str, lang: str) -> str:
    return "Donation" + (" · " + type_name if type_name else "")


def income_rows(state: dict) -> list:
    """Everything that brings money in: pooja orders and donations."""
    return list(state["orders"]) + list(state.get("donations") or [])


def assign_receipts(state: dict):
    n = int(state["settings"].get("nextReceipt") or 1)
    rows = income_rows(state)
    for o in rows:
        if not o.get("receiptNo"):
            o["receiptNo"] = n
            n += 1
    if rows:
        n = max(n, max(int(o.get("receiptNo") or 0) for o in rows) + 1)
    state["settings"]["nextReceipt"] = n


# ===== ROW SNAPSHOTS (1.2.0) =====
# Every order / expense / donation carries a snapshot of the pooja / item / type it was entered
# against (name, nameMl, order frequency, amount). Editing a master never touches old rows; only
# `apply_to_existing` copies a master's current values onto rows (on request).

# kind -> (state list of masters, reference key on the row, snapshot name key, snapshot ml key)
_ROW_KINDS = {
    "orders": ("poojas", "poojaId", "poojaName", "poojaNameMl"),
    "expenses": ("expenseItems", "itemId", "itemName", "itemNameMl"),
    "donations": ("donationTypes", "typeId", "typeName", "typeNameMl"),
}
# apply_to_existing kind -> row collection
_APPLY_KINDS = {"pooja": "orders", "expenseItem": "expenses", "donationType": "donations"}


def row_complete(kind: str, row: dict) -> bool:
    """A row is complete (not a draft) per contract section 2. An expense counts as soon as it has a date and an
    item: person and remarks are optional details, saved by later updates."""
    if kind == "orders":
        return bool(row.get("date") and row.get("poojaId") and row.get("paymentMode"))
    if kind == "donations":
        return bool(row.get("date") and row.get("typeId") and row.get("paymentMode"))
    if kind == "expenses":
        return bool(row.get("date") and row.get("itemId"))
    raise ValueError(f"Unknown row kind: {kind}")


def find_master(state: dict, kind: str, ref_id) -> dict | None:
    """Master (pooja / expense item / donation type) a row of `kind` points at, or None."""
    lst, _ref, _n, _m = _ROW_KINDS[kind]
    rid = as_str(ref_id)
    if not rid:
        return None
    for m in state.get(lst) or []:
        if m.get("id") == rid:
            return m
    return None


def _snapshot_names(kind: str, row: dict, state: dict) -> tuple[str, str]:
    _lst, ref, nk, mk = _ROW_KINDS[kind]
    en, ml = as_str(row.get(nk)), as_str(row.get(mk))
    if not (en or ml):
        m = find_master(state, kind, row.get(ref))
        if m:
            en, ml = as_str(m.get("name")), as_str(m.get("nameMl"))
    return en, ml


def _display_label(en: str, ml: str, lang: str) -> str:
    if not (en or ml):
        return ""
    if lang == "ml":
        return item_label({"name": en, "nameMl": ml}, "ml")
    if not en:
        return transliterate_en(ml)
    return item_label({"name": en, "nameMl": ml}, "en")


def row_pooja_label(order: dict, state: dict, lang: str | None = None) -> str:
    """Pooja name of an order: its snapshot (language aware), else the master by id, else ''."""
    en, ml = _snapshot_names("orders", order, state)
    return _display_label(en, ml, lang or lang_of(state))


def row_item_label(expense: dict, state: dict, lang: str | None = None) -> str:
    en, ml = _snapshot_names("expenses", expense, state)
    return _display_label(en, ml, lang or lang_of(state))


def row_type_label(donation: dict, state: dict, lang: str | None = None) -> str:
    en, ml = _snapshot_names("donations", donation, state)
    return _display_label(en, ml, lang or lang_of(state))


def row_frequency(order: dict, state: dict) -> str:
    """Frequency an order was entered with (snapshot), else the master's, else 'day'."""
    if order.get("frequency") in FREQUENCIES:
        return order["frequency"]
    m = find_master(state, "orders", order.get("poojaId"))
    return (m or {}).get("frequency") or "day"


def snapshot_fill(state: dict) -> dict:
    """Fill EMPTY snapshots from the current masters (migration / import / replace). Never
    overwrites a snapshot that already has content. Mutates and returns `state`."""
    for kind, (lst, ref, nk, mk) in _ROW_KINDS.items():
        masters = {m.get("id"): m for m in state.get(lst) or []}
        for r in state.get(kind) or []:
            m = masters.get(as_str(r.get(ref)))
            if not m:
                continue
            if not (as_str(r.get(nk)) or as_str(r.get(mk))):
                r[nk] = as_str(m.get("name"))
                r[mk] = as_str(m.get("nameMl"))
            if kind == "orders" and r.get("frequency") not in FREQUENCIES:
                r["frequency"] = m.get("frequency") if m.get("frequency") in FREQUENCIES else "day"
    return state


def _same_money(a, b) -> bool:
    return abs(as_float(a) - as_float(b)) < 0.005


def override_flag_for(kind: str, row: dict, master: dict | None) -> bool:
    """Server-side `amountOverridden` for an order / expense being saved (contract section 1):
    true when the saved amount differs from the master's price right now; false when it equals
    it. Donations never carry the flag. Without a master (blank / deleted item) the price is
    unknown, so the row's existing flag is kept. Variable items have no fixed price: their
    hand-typed amount differs from the master price, so they count as overridden too."""
    if kind == "donations":
        return False
    if not master:
        return as_bool(row.get("amountOverridden"))
    return not _same_money(row.get("amount"), master.get("price"))


def _apply_targets(state: dict, kind: str, master_id, date_from: str, date_to: str):
    if kind not in _APPLY_KINDS:
        raise ValueError(f"Unknown kind: {kind}")
    coll = _APPLY_KINDS[kind]
    row_kind = coll
    master = find_master(state, row_kind, master_id)
    if master is None:
        raise ValueError("That entry no longer exists.")
    ref = _ROW_KINDS[row_kind][1]
    lo, hi = (date_from or "")[:10], (date_to or "")[:10]
    rows = []
    for r in state.get(coll) or []:
        if r.get(ref) != master["id"]:
            continue
        d = (r.get("date") or "")[:10]
        if (lo and d < lo) or (hi and d > hi):
            continue
        rows.append(r)
    return coll, master, rows


def apply_to_existing(state: dict, kind: str, master_id, date_from: str, date_to: str,
                      overwrite_overridden: bool = False, commit: bool = False):
    """Copy a master's current name / nameMl (+ order frequency, + price into `amount` for
    poojas and expense items) onto its rows dated within [date_from, date_to] (inclusive; an empty
    bound is open). Rows with `amountOverridden` keep their amount unless `overwrite_overridden`
    (then the flag is cleared). Donations never get an amount. Returns (changed_rows, skipped):
    changed_rows = [(collection_name, row)], skipped = rows whose hand-edited amount was kept.
    With commit=False nothing in `state` is mutated and the returned rows are modified copies."""
    coll, master, rows = _apply_targets(state, kind, master_id, date_from, date_to)
    _lst, _ref, nk, mk = _ROW_KINDS[coll]
    changed, skipped = [], 0
    for r in rows:
        new = {nk: as_str(master.get("name")), mk: as_str(master.get("nameMl"))}
        if coll == "orders":
            new["frequency"] = master.get("frequency") if master.get("frequency") in FREQUENCIES else "day"
        if coll != "donations":
            price = as_float(master.get("price"))
            if as_bool(r.get("amountOverridden")) and not overwrite_overridden:
                if not _same_money(r.get("amount"), price):
                    skipped += 1
            else:
                new["amount"] = price
                new["amountOverridden"] = False
        if all(r.get(k) == v for k, v in new.items()):
            continue
        if commit:
            r.update(new)
            changed.append((coll, r))
        else:
            c = dict(r)
            c.update(new)
            changed.append((coll, c))
    return changed, skipped


def apply_clashes(state: dict, changed_rows: list) -> dict:
    """Booking clashes (order id -> partner order id) involving any of the changed orders.
    After a commit pass the committed rows; for a dry run the returned copies are substituted
    into a shallow copy of `state` first, so STATE is untouched either way."""
    new = {r["id"]: r for coll, r in changed_rows if coll == "orders"}
    if not new:
        return {}
    sim = dict(state)
    sim["orders"] = [new.get(o["id"], o) for o in state["orders"]]
    return {oid: p["id"] for oid, p in clash_partners(sim).items() if oid in new or p["id"] in new}


def apply_preview(state: dict, kind: str, master_id, date_from: str, date_to: str,
                  overwrite_overridden: bool = False, sample: int = 20) -> dict:
    """Dry run in the shape of the /api/apply reply: count, skipped, a short sample of changes
    (id, date, before, after) and the clashes the change would cause. Never mutates `state`."""
    changed, skipped = apply_to_existing(state, kind, master_id, date_from, date_to,
                                         overwrite_overridden, commit=False)
    by_id = {r["id"]: r for r in state[_APPLY_KINDS[kind]]}
    changes = []
    for coll, new in changed[:sample]:
        old = by_id.get(new["id"], {})
        keys = [k for k in new if new.get(k) != old.get(k)]
        changes.append({"collection": coll, "id": new["id"], "date": new.get("date"),
                        "before": {k: old.get(k) for k in keys}, "after": {k: new[k] for k in keys}})
    return {"count": len(changed), "skipped": skipped, "changes": changes,
            "clashes": apply_clashes(state, changed)}
# ===== END ROW SNAPSHOTS =====


def months_in_data(state: dict) -> list[str]:
    keys = set()
    for o in income_rows(state):
        if o.get("date"):
            keys.add(o["date"][:7])
    for e in state["expenses"]:
        if e.get("date"):
            keys.add(e["date"][:7])
    fy = (state["settings"].get("fyStart") or default_date_from())[:7]
    keys.add(fy)
    keys.add(datetime.now().strftime("%Y-%m"))
    valid = sorted(k for k in keys if len(k) == 7)
    return month_range(valid[0], valid[-1]) if valid else []


def years_in_data(state: dict) -> list[str]:
    fy_start = state["settings"].get("fyStart") or default_date_from()
    years = {fy_of(fy_start, fy_start)}
    for o in income_rows(state):
        if o.get("date") and len(o["date"]) >= 7:
            years.add(fy_of(o["date"], fy_start))
    for e in state["expenses"]:
        if e.get("date") and len(e["date"]) >= 7:
            years.add(fy_of(e["date"], fy_start))
    return sorted(years)


def money_rows(state: dict) -> list:
    """Every income row (+1) and expense row (-1), including custom pages.
    Builtin orders, donations and expenses are taken from their own lists once."""
    out = [(o, 1) for o in income_rows(state)]
    out += [(e, -1) for e in (state.get("expenses") or [])]
    for page in entry_pages(state):
        if page.get("id") in (PAGE_ORDERS, PAGE_DONATIONS, PAGE_EXPENSES):
            continue
        sign = 1 if page.get("kind") == KIND_INCOME_ENTRIES else -1
        for row in page_rows(state, page):
            if row.get("draft"):
                continue
            out.append((row, sign))
    return out


def channel_totals(state: dict, pred) -> tuple:
    """cash in/out, bank in/out, income, expense, and the net of every other account.
    A payment method linked to a third account is not added to Bank."""
    cash_in = cash_out = bank_in = bank_out = income = expense = other = 0.0
    for row, sign in money_rows(state):
        d = (row.get("date") or "")[:10]
        if len(d) < 10 or not pred(d):
            continue
        amt = float(row.get("amount") or 0)
        if sign > 0:
            income += amt
        else:
            expense += amt
        acc = account_id_for_payment(state, row.get("paymentMode") or "Cash")
        if acc == ACC_CASH:
            if sign > 0:
                cash_in += amt
            else:
                cash_out += amt
        elif acc == ACC_BANK:
            if sign > 0:
                bank_in += amt
            else:
                bank_out += amt
        else:
            other += amt * sign
    return cash_in, cash_out, bank_in, bank_out, income, expense, other


def month_flow(state: dict, ym: str) -> tuple[float, float, float, float, float, float]:
    cash_in, cash_out, bank_in, bank_out, income, expense, _other = channel_totals(
        state, lambda d: d[:7] == ym)
    return cash_in, cash_out, bank_in, bank_out, income, expense


def opening_for_month(state: dict, ym: str) -> tuple[float, float]:
    fy = (state["settings"].get("fyStart") or default_date_from())[:7]
    cash = float(state["settings"].get("openingCash") or 0)
    bank = float(state["settings"].get("openingBank") or 0)
    if ym <= fy:
        return cash, bank
    cur = fy
    while cur < ym:
        ci, co, bi, bo, _, _ = month_flow(state, cur)
        cash += ci - co
        bank += bi - bo
        cur = add_month(cur)
    return cash, bank


def books_start(settings: dict | None) -> str:
    st = settings or {}
    fy = (st.get("fyStart") or "").strip()[:10]
    if len(fy) >= 10:
        return fy
    return period_dates(st)[0]


def apply_flow(state: dict, cash: float, bank: float, d_from: str, d_to: str) -> tuple[float, float]:
    if not d_from or not d_to or d_from >= d_to:
        return cash, bank
    cash_in, cash_out, bank_in, bank_out, _income, _expense, _other = channel_totals(
        state, lambda d: d_from <= d < d_to)
    return cash + cash_in - cash_out, bank + bank_in - bank_out


def opening_at(state: dict, as_of: str) -> tuple[float, float]:
    cash = float(state["settings"].get("openingCash") or 0)
    bank = float(state["settings"].get("openingBank") or 0)
    start = books_start(state["settings"])
    as_of = (as_of or "")[:10]
    if len(as_of) < 10:
        return cash, bank
    po = period_openings(state["settings"])
    keys = sorted(d for d in po if d >= start and d <= as_of)
    cursor = start
    for k in keys:
        cash, bank = apply_flow(state, cash, bank, cursor, k)
        ov = po[k]
        if opening_is_set(ov.get("cash")):
            cash = float(ov["cash"])
        if opening_is_set(ov.get("bank")):
            bank = float(ov["bank"])
        cursor = k
    return apply_flow(state, cash, bank, cursor, as_of)


def month_flow_in_period(state: dict, ym: str) -> tuple[float, float, float, float, float, float]:
    st = state["settings"]
    cash_in, cash_out, bank_in, bank_out, income, expense, _other = channel_totals(
        state, lambda d: d[:7] == ym and in_period(d, st))
    return cash_in, cash_out, bank_in, bank_out, income, expense


def month_range(first: str, last: str) -> list[str]:
    out = []
    cur = first
    while cur <= last:
        out.append(cur)
        cur = add_month(cur)
    return out


def months_in_period(state: dict) -> list[str]:
    """Every month from From through the last order/expense in the period (no gaps)."""
    df, dt = period_dates(state["settings"])
    last = df[:7]
    lists = [income_rows(state), state["expenses"]]
    for page in entry_pages(state):
        if page.get("id") not in BUILTIN_PAGE_IDS:
            lists.append(page_rows(state, page))
    for rows in lists:
        for r in rows:
            d = (r.get("date") or "")[:10]
            if len(d) >= 10 and in_period(d, state["settings"]) and d[:7] > last:
                last = d[:7]
    return month_range(df[:7], min(last, dt[:7]) if dt else last)


def period_boxes(state: dict) -> dict:
    df, _dt = period_dates(state["settings"])
    c, b = opening_at(state, df)
    st = state["settings"]
    cash_in, cash_out, bank_in, bank_out, income, expense, other = channel_totals(
        state, lambda d: in_period(d, st))
    closing_cash = c + cash_in - cash_out
    closing_bank = b + bank_in - bank_out
    return {
        "openingCash": c, "openingBank": b, "openingTotal": c + b,
        "income": income, "expense": expense,
        "closingCash": closing_cash,
        "closingBank": closing_bank,
        "closingTotal": closing_cash + closing_bank + other,
    }


def opening_for_fy(state: dict, fy_label: str) -> tuple[float, float]:
    fy_start = state["settings"].get("fyStart") or "2026-04-01"
    start_m = int(fy_start[5:7])
    start_y = int(fy_label.split("-")[0])
    ym = f"{start_y:04d}-{start_m:02d}"
    return opening_for_month(state, ym)


def fy_months(fy_label: str, fy_start: str) -> list[str]:
    start_m = int(fy_start[5:7])
    start_y = int(fy_label.split("-")[0])
    ym = f"{start_y:04d}-{start_m:02d}"
    out = []
    for _ in range(12):
        out.append(ym)
        ym = add_month(ym)
    return out


# --- Excel -----------------------------------------------------------------

_ml_font_name = ""

# OpenType fonts Excel can actually join (Kartika / Sangam MN show virama gaps).
_ML_FONTS_MAC = ("Nirmala UI", "Baloo Chettan 2", "Arial Unicode MS", "Malayalam Sangam MN")
_ML_FONTS_WIN = ("Nirmala UI", "Noto Sans Malayalam", "Arial Unicode MS")


def _font_dirs() -> list:
    home = Path.home()
    if sys.platform == "darwin":
        return [
            home / "Library" / "Fonts",
            Path("/Library/Fonts"),
            Path("/System/Library/Fonts/Supplemental"),
            Path("/Applications/Microsoft Excel.app/Contents/Resources/DFonts"),
            Path("/Applications/Microsoft Word.app/Contents/Resources/DFonts"),
            Path("/Library/Application Support/Microsoft"),
        ]
    windir = Path(os.environ.get("WINDIR") or r"C:\Windows")
    return [
        windir / "Fonts",
        home / "AppData" / "Local" / "Microsoft" / "Windows" / "Fonts",
    ]


def _installed_font_families() -> set:
    found = set()
    try:
        out = subprocess.check_output(["fc-list", ":family"], stderr=subprocess.DEVNULL, timeout=8)
        for line in out.decode("utf-8", "ignore").splitlines():
            for part in line.split(","):
                name = part.strip().lower()
                if name:
                    found.add(name)
    except Exception:
        pass
    for folder in _font_dirs():
        if not folder.exists():
            continue
        try:
            for path in folder.rglob("*"):
                if path.suffix.lower() in (".ttf", ".otf", ".ttc", ".otc"):
                    found.add(path.stem.lower())
                    found.add(path.name.lower())
        except Exception:
            continue
    return found


def _font_known(name: str, installed: set) -> bool:
    needle = name.lower()
    compact = needle.replace(" ", "")
    for item in installed:
        if needle == item or compact == item.replace(" ", "") or needle in item:
            return True
    return False


def _prepare_ml_excel_font() -> str:
    """Copy Baloo Chettan 2 into ~/Library/Fonts so Excel Mac can load it."""
    if sys.platform != "darwin":
        return ""
    dest_dir = Path.home() / "Library" / "Fonts"
    dest = dest_dir / "BalooChettan2-Malayalam.ttc"
    if dest.exists():
        return "Baloo Chettan 2"
    root = Path("/System/Library/AssetsV2/com_apple_MobileAsset_Font8")
    src = None
    if root.exists():
        hits = list(root.glob("**/BalooChettanMalayalam.ttc"))
        src = hits[0] if hits else None
    if src is None or not src.exists():
        return ""
    try:
        dest_dir.mkdir(parents=True, exist_ok=True)
        shutil.copy2(src, dest)
        return "Baloo Chettan 2"
    except Exception:
        return ""


def excel_font_name(lang: str) -> str:
    global _ml_font_name
    if lang != "ml":
        return "Calibri"
    if _ml_font_name:
        return _ml_font_name
    copied = _prepare_ml_excel_font()
    candidates = _ML_FONTS_MAC if sys.platform == "darwin" else _ML_FONTS_WIN
    installed = _installed_font_families()
    for name in candidates:
        if name == "Baloo Chettan 2" and copied:
            _ml_font_name = name
            return _ml_font_name
        if _font_known(name, installed):
            _ml_font_name = name
            return _ml_font_name
    _ml_font_name = copied or candidates[0]
    return _ml_font_name



# --- Excel: raw-XML writer (fast) ---------------------------------------------
#
# openpyxl is only used to READ workbooks. Writing goes through the small XBook /
# XSheet classes below: they build the sheet XML by string joins, which is more than
# ten times faster than creating a styled openpyxl cell per value.

_ILLEGAL_XML = re.compile("[\x00-\x08\x0b\x0c\x0e-\x1f￾￿]")
_EXCEL_EPOCH = datetime(1899, 12, 30).date()


def _xesc(s: str) -> str:
    s = _ILLEGAL_XML.sub("", s)
    return s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace('"', "&quot;")


def _col_name(n: int) -> str:
    out = ""
    while n:
        n, rem = divmod(n - 1, 26)
        out = chr(65 + rem) + out
    return out


_COLN = [""] + [_col_name(i) for i in range(1, 257)]


def col_letter(n: int) -> str:
    return _COLN[n] if n < len(_COLN) else _col_name(n)


_serial_cache: dict = {}


def iso_serial(s: str):
    """'2026-04-01' -> Excel date serial (int), or None."""
    hit = _serial_cache.get(s)
    if hit is not None or s in _serial_cache:
        return hit
    val = None
    try:
        val = (datetime.strptime(s[:10], "%Y-%m-%d").date() - _EXCEL_EPOCH).days
    except ValueError:
        val = None
    if len(_serial_cache) > 50000:
        _serial_cache.clear()
    _serial_cache[s] = val
    return val


class XFormula:
    """A formula cell with its cached result (so readers that do not recalculate see it)."""
    __slots__ = ("f", "v")

    def __init__(self, f: str, v=0):
        self.f = f
        self.v = v


class XSheet:
    def __init__(self, book: "XBook", title: str):
        self.book = book
        self.title = title
        self.parts: list = []
        self.maxlen: dict = {}
        self.widths: dict = {}
        self.merges: list = []
        self.freeze = ""
        self.autofilter = ""
        self.table = None  # (name, ref, headers)
        self.pivots: list = []  # native PivotTable specs (see _pivot_table_xml)
        self.last_row = 1
        self.max_col = 1
        self.fit_width = False  # print on one page across; tall sheets still break vertically

    def row(self, r: int, cells, style: int = 0, styles=None) -> None:
        sst = self.book.sst
        ml = self.maxlen
        cn = _COLN
        out = ['<row r="%d">' % r]
        add = out.append
        i = 0
        for c in cells:
            i += 1
            if c is None and not style and styles is None:
                continue
            s = styles[i - 1] if styles is not None else style
            if c.__class__ is tuple:
                c, s = c
            ref = cn[i] + str(r) if i < 257 else col_letter(i) + str(r)
            sa = ' s="%d"' % s if s else ""
            t = c.__class__
            if c is None or (t is str and c == ""):
                if s:
                    add('<c r="%s"%s/>' % (ref, sa))
                continue
            if t is str:
                add('<c r="%s"%s t="s"><v>%d</v></c>' % (ref, sa, sst(c)))
                n = len(c)
            elif t is bool:
                add('<c r="%s"%s t="b"><v>%d</v></c>' % (ref, sa, 1 if c else 0))
                n = 1
            elif t is int:
                txt = str(c)
                add('<c r="%s"%s><v>%s</v></c>' % (ref, sa, txt))
                n = len(txt)
            elif t is float:
                if c != c or c in (float("inf"), float("-inf")):
                    continue
                txt = repr(c)
                add('<c r="%s"%s><v>%s</v></c>' % (ref, sa, txt))
                n = len(txt)
            elif t is XFormula:
                v = c.v
                if v.__class__ is str:
                    add('<c r="%s"%s t="str"><f>%s</f><v>%s</v></c>' % (ref, sa, _xesc(c.f), _xesc(v)))
                else:
                    add('<c r="%s"%s><f>%s</f><v>%s</v></c>' % (ref, sa, _xesc(c.f), repr(float(v or 0))))
                n = 8
            else:
                c = str(c)
                add('<c r="%s"%s t="s"><v>%d</v></c>' % (ref, sa, sst(c)))
                n = len(c)
            if n > ml.get(i, 0):
                ml[i] = n
        add("</row>")
        self.parts.append("".join(out))
        if i > self.max_col:
            self.max_col = i
        self.last_row = r

    def autosize(self, max_width: int = 28) -> None:
        for col, n in self.maxlen.items():
            self.widths[col] = max(10, min(max_width, n + 2))

    def merge(self, ref: str) -> None:
        self.merges.append(ref)

    def xml(self, selected: bool) -> str:
        book = self.book
        parts = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                 '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
                 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">']
        if self.fit_width:
            parts.append('<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>')
        parts.append('<dimension ref="A1:%s%d"/>' % (col_letter(self.max_col), max(self.last_row, 1)))
        view = '<sheetView workbookViewId="0"%s>' % (' tabSelected="1"' if selected else "")
        if self.freeze:
            m = re.match(r"([A-Z]+)(\d+)$", self.freeze)
            row_n = int(m.group(2)) if m else 2
            view += ('<pane ySplit="%d" topLeftCell="%s" activePane="bottomLeft" state="frozen"/>'
                     '<selection pane="bottomLeft" activeCell="%s" sqref="%s"/>'
                     % (row_n - 1, self.freeze, self.freeze, self.freeze))
        else:
            view += '<selection activeCell="A1" sqref="A1"/>'
        view += "</sheetView>"
        parts.append("<sheetViews>%s</sheetViews>" % view)
        parts.append('<sheetFormatPr defaultRowHeight="15"/>')
        if self.widths:
            scale = book.lang == "ml"
            cols = []
            for col in sorted(self.widths):
                w = self.widths[col]
                if scale:
                    w = min(44, max(w * 1.25, 14))
                cols.append('<col min="%d" max="%d" width="%s" customWidth="1"/>' % (col, col, round(w, 2)))
            parts.append("<cols>%s</cols>" % "".join(cols))
        parts.append("<sheetData>")
        parts.extend(self.parts)
        parts.append("</sheetData>")
        if self.autofilter and not self.table:
            parts.append('<autoFilter ref="%s"/>' % self.autofilter)
        if self.merges:
            parts.append('<mergeCells count="%d">%s</mergeCells>' % (
                len(self.merges), "".join('<mergeCell ref="%s"/>' % m for m in self.merges)))
        parts.append('<pageMargins left="0.75" right="0.75" top="1" bottom="1" header="0.5" footer="0.5"/>')
        if self.fit_width:
            parts.append('<pageSetup orientation="portrait" fitToWidth="1" fitToHeight="0"/>')
        if self.table:
            parts.append('<tableParts count="1"><tablePart r:id="rId1"/></tableParts>')
        parts.append("</worksheet>")
        return "".join(parts)


class XBook:
    # (name, bold, italic, colour, size)
    FONTS = (
        ("normal", False, False, None, 11),
        ("head", True, False, "FFFFFF", 11),
        ("title", True, False, MAROON, 14),
        ("box", True, False, MAROON, 11),
        ("note", False, True, "666666", 11),
    )
    FILLS = ("none", "gray", "maroon", "gold", "cream", "green", "red")
    FILL_RGB = {"maroon": MAROON, "gold": GOLD, "cream": CREAM, "green": GREEN, "red": RED}
    FMTS = {None: 0, "money": 164, "date": 165}

    def __init__(self, lang: str):
        self.lang = lang
        self.font = excel_font_name(lang)
        self.sheets: list = []
        self._sst: dict = {}
        self._sst_list: list = []
        self._xf: dict = {("normal", "none", False, None, ""): 0}
        self._xf_list: list = [("normal", "none", False, None, "")]

    def sst(self, s: str) -> int:
        ix = self._sst.get(s)
        if ix is None:
            ix = len(self._sst_list)
            self._sst[s] = ix
            self._sst_list.append(s)
        return ix

    def style(self, font="normal", fill="none", border=False, fmt=None, align="") -> int:
        key = (font, fill, border, fmt, align)
        ix = self._xf.get(key)
        if ix is None:
            ix = len(self._xf_list)
            self._xf[key] = ix
            self._xf_list.append(key)
        return ix

    def sheet(self, title: str) -> XSheet:
        sh = XSheet(self, title)
        self.sheets.append(sh)
        return sh

    def _styles_xml(self) -> str:
        fonts = []
        for _name, bold, italic, colour, size in self.FONTS:
            fonts.append("<font>%s%s<sz val=\"%d\"/>%s<name val=\"%s\"/><family val=\"2\"/></font>" % (
                "<b/>" if bold else "", "<i/>" if italic else "", size,
                '<color rgb="FF%s"/>' % colour if colour else "",
                _xesc(self.font)))
        fills = ['<fill><patternFill patternType="none"/></fill>', '<fill><patternFill patternType="gray125"/></fill>']
        fill_ix = {"none": 0, "gray": 1}
        for name in ("maroon", "gold", "cream", "green", "red"):
            fill_ix[name] = len(fills)
            fills.append('<fill><patternFill patternType="solid"><fgColor rgb="FF%s"/><bgColor indexed="64"/>'
                         '</patternFill></fill>' % self.FILL_RGB[name])
        thin = '<left style="thin"><color rgb="FFC9B99A"/></left><right style="thin"><color rgb="FFC9B99A"/></right>' \
               '<top style="thin"><color rgb="FFC9B99A"/></top><bottom style="thin"><color rgb="FFC9B99A"/></bottom>' \
               '<diagonal/>'
        borders = ["<border><left/><right/><top/><bottom/><diagonal/></border>", "<border>%s</border>" % thin]
        font_ix = {f[0]: i for i, f in enumerate(self.FONTS)}
        xfs = []
        for font, fill, border, fmt, align in self._xf_list:
            num = self.FMTS[fmt]
            attrs = 'numFmtId="%d" fontId="%d" fillId="%d" borderId="%d" xfId="0"' % (
                num, font_ix[font], fill_ix[fill], 1 if border else 0)
            if num:
                attrs += ' applyNumberFormat="1"'
            if font != "normal":
                attrs += ' applyFont="1"'
            if fill != "none":
                attrs += ' applyFill="1"'
            if border:
                attrs += ' applyBorder="1"'
            if align:
                xfs.append('<xf %s applyAlignment="1"><alignment horizontal="%s"/></xf>' % (attrs, align))
            else:
                xfs.append("<xf %s/>" % attrs)
        return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
                '<numFmts count="2"><numFmt numFmtId="164" formatCode="#,##0.00"/>'
                '<numFmt numFmtId="165" formatCode="yyyy\\-mm\\-dd"/></numFmts>'
                '<fonts count="%d">%s</fonts><fills count="%d">%s</fills><borders count="%d">%s</borders>'
                '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
                '<cellXfs count="%d">%s</cellXfs>'
                '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
                '<dxfs count="0"/><tableStyles count="0" defaultTableStyle="TableStyleMedium9" '
                'defaultPivotStyle="PivotStyleLight16"/></styleSheet>'
                % (len(fonts), "".join(fonts), len(fills), "".join(fills), len(borders), "".join(borders),
                   len(xfs), "".join(xfs)))

    def to_bytes(self) -> bytes:
        ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
        buf = BytesIO()
        with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED, compresslevel=1) as z:
            n = len(self.sheets)
            table_no = 0
            overrides = [
                '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>',
                '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>',
                '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>',
            ]
            sheet_tags = []
            names = []
            wb_rels = []
            pivot_caches = []
            pivot_rids = []
            pivot_no = 0
            for i, sh in enumerate(self.sheets, 1):
                z.writestr("xl/worksheets/sheet%d.xml" % i, sh.xml(i == 1))
                overrides.append('<Override PartName="/xl/worksheets/sheet%d.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' % i)
                sheet_tags.append('<sheet name="%s" sheetId="%d" r:id="rId%d"/>' % (_xesc(sh.title), i, i))
                wb_rels.append('<Relationship Id="rId%d" Type="%s/worksheet" Target="worksheets/sheet%d.xml"/>' % (i, ns, i))
                if sh.table:
                    table_no += 1
                    tname, ref, headers = sh.table
                    cols = "".join('<tableColumn id="%d" name="%s"/>' % (k, _xesc(h)) for k, h in enumerate(headers, 1))
                    z.writestr("xl/tables/table%d.xml" % table_no,
                               '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                               '<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="%d" '
                               'name="%s" displayName="%s" ref="%s" headerRowCount="1"><autoFilter ref="%s"/>'
                               '<tableColumns count="%d">%s</tableColumns>'
                               '<tableStyleInfo showFirstColumn="0" showLastColumn="0" showRowStripes="0" showColumnStripes="0"/></table>'
                               % (table_no, tname, tname, ref, ref, len(headers), cols))
                    z.writestr("xl/worksheets/_rels/sheet%d.xml.rels" % i,
                               '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                               '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                               '<Relationship Id="rId1" Type="%s/table" Target="../tables/table%d.xml"/></Relationships>'
                               % (ns, table_no))
                    overrides.append('<Override PartName="/xl/tables/table%d.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>' % table_no)
                if sh.pivots:
                    rels = []
                    for k, pv in enumerate(sh.pivots, 1):
                        pivot_no += 1
                        z.writestr("xl/pivotCache/pivotCacheDefinition%d.xml" % pivot_no, _pivot_cache_xml(pv))
                        z.writestr("xl/pivotTables/pivotTable%d.xml" % pivot_no, _pivot_table_xml(pv, pivot_no))
                        z.writestr("xl/pivotTables/_rels/pivotTable%d.xml.rels" % pivot_no,
                                   '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                                   '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                                   '<Relationship Id="rId1" Type="%s/pivotCacheDefinition" Target="../pivotCache/pivotCacheDefinition%d.xml"/>'
                                   '</Relationships>' % (ns, pivot_no))
                        rels.append('<Relationship Id="rId%d" Type="%s/pivotTable" Target="../pivotTables/pivotTable%d.xml"/>' % (k, ns, pivot_no))
                        overrides.append('<Override PartName="/xl/pivotTables/pivotTable%d.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml"/>' % pivot_no)
                        overrides.append('<Override PartName="/xl/pivotCache/pivotCacheDefinition%d.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml"/>' % pivot_no)
                        pivot_rids.append(pivot_no)
                        pivot_caches.append('<pivotCache cacheId="%d" r:id="rId%%d"/>' % pivot_no)
                    z.writestr("xl/worksheets/_rels/sheet%d.xml.rels" % i,
                               '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                               '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">%s</Relationships>'
                               % "".join(rels))
                if sh.autofilter:
                    a, b = sh.autofilter.split(":")
                    ma, mb = re.match(r"([A-Z]+)(\d+)", a), re.match(r"([A-Z]+)(\d+)", b)
                    absref = "'%s'!$%s$%s:$%s$%s" % (sh.title.replace("'", "''"), ma.group(1), ma.group(2), mb.group(1), mb.group(2))
                    names.append('<definedName name="_xlnm._FilterDatabase" localSheetId="%d" hidden="1">%s</definedName>' % (i - 1, _xesc(absref)))
            wb_rels.append('<Relationship Id="rId%d" Type="%s/styles" Target="styles.xml"/>' % (n + 1, ns))
            wb_rels.append('<Relationship Id="rId%d" Type="%s/sharedStrings" Target="sharedStrings.xml"/>' % (n + 2, ns))
            for k, no in enumerate(pivot_rids):
                wb_rels.append('<Relationship Id="rId%d" Type="%s/pivotCacheDefinition" Target="pivotCache/pivotCacheDefinition%d.xml"/>' % (n + 3 + k, ns, no))
                pivot_caches[k] = pivot_caches[k] % (n + 3 + k)
            z.writestr("[Content_Types].xml",
                       '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                       '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                       '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                       '<Default Extension="xml" ContentType="application/xml"/>%s</Types>' % "".join(overrides))
            z.writestr("_rels/.rels",
                       '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                       '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                       '<Relationship Id="rId1" Type="%s/officeDocument" Target="xl/workbook.xml"/></Relationships>' % ns)
            z.writestr("xl/workbook.xml",
                       '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                       '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="%s">'
                       '<bookViews><workbookView activeTab="0"/></bookViews><sheets>%s</sheets>%s'
                       '<calcPr calcId="124519" fullCalcOnLoad="1"/>%s</workbook>'
                       % (ns, "".join(sheet_tags), "<definedNames>%s</definedNames>" % "".join(names) if names else "",
                          "<pivotCaches>%s</pivotCaches>" % "".join(pivot_caches) if pivot_caches else ""))
            z.writestr("xl/_rels/workbook.xml.rels",
                       '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                       '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">%s</Relationships>'
                       % "".join(wb_rels))
            z.writestr("xl/styles.xml", self._styles_xml())
            sst = "".join('<si><t xml:space="preserve">%s</t></si>' % _xesc(s) for s in self._sst_list)
            z.writestr("xl/sharedStrings.xml",
                       '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                       '<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="%d" uniqueCount="%d">%s</sst>'
                       % (len(self._sst_list), len(self._sst_list), sst))
        return buf.getvalue()


_SS_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"


def _pivot_cache_xml(pv: dict) -> str:
    """Pivot cache that points at an Excel Table and refreshes when the file is opened.
    No cached records are stored (Excel rebuilds them), which keeps the file small."""
    fields = "".join('<cacheField name="%s" numFmtId="0"><sharedItems/></cacheField>' % _xesc(h) for h in pv["headers"])
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<pivotCacheDefinition xmlns="%s" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
            'saveData="0" refreshOnLoad="1" refreshedBy="Temple" refreshedDate="45000" createdVersion="3" '
            'refreshedVersion="3" minRefreshableVersion="3" recordCount="0">'
            '<cacheSource type="worksheet"><worksheetSource name="%s"/></cacheSource>'
            '<cacheFields count="%d">%s</cacheFields></pivotCacheDefinition>'
            % (_SS_NS, _xesc(pv["source"]), len(pv["headers"]), fields))


def _pivot_table_xml(pv: dict, no: int) -> str:
    headers = pv["headers"]
    rows, pages, datas = pv["rows"], pv["pages"], pv["datas"]
    data_ix = {d[0] for d in datas}
    pf = []
    for k in range(len(headers)):
        if k in rows:
            pf.append('<pivotField axis="axisRow" showAll="0"><items count="1"><item t="default"/></items></pivotField>')
        elif k in pages:
            pf.append('<pivotField axis="axisPage" showAll="0"><items count="1"><item t="default"/></items></pivotField>')
        elif k in data_ix:
            pf.append('<pivotField dataField="1" showAll="0"/>')
        else:
            pf.append('<pivotField showAll="0"/>')
    npg = len(pages)
    # Page filters sit above the body with one blank row between; the body starts on row npg + 2.
    top = pv.get("top", 1) + (npg + 1 if npg else 0)
    c0 = pv.get("col", 1)
    ref = "%s%d:%s%d" % (col_letter(c0), top, col_letter(c0 + len(datas)), top + 1)
    page_xml = ""
    if npg:
        page_xml = '<pageFields count="%d">%s</pageFields>' % (
            npg, "".join('<pageField fld="%d" hier="-1"/>' % k for k in pages))
    col_items = "".join('<i><x/></i>' if j == 0 else '<i i="%d"><x v="%d"/></i>' % (j, j) for j in range(len(datas)))
    data_xml = "".join('<dataField name="%s" fld="%d" baseField="0" baseItem="0" numFmtId="%d"/>' % (_xesc(nm), f, nf)
                       for f, nm, nf in datas)
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<pivotTableDefinition xmlns="%s" name="%s" cacheId="%d" applyNumberFormats="0" applyBorderFormats="0" '
            'applyFontFormats="0" applyPatternFormats="0" applyAlignmentFormats="0" applyWidthHeightFormats="1" '
            'dataCaption="%s" updatedVersion="3" minRefreshableVersion="3" useAutoFormatting="1" itemPrintTitles="1" '
            'createdVersion="3" indent="0" outline="1" outlineData="1" multipleFieldFilters="0">'
            '<location ref="%s" firstHeaderRow="0" firstDataRow="1" firstDataCol="1"%s/>'
            '<pivotFields count="%d">%s</pivotFields>'
            '<rowFields count="%d">%s</rowFields><rowItems count="1"><i t="grand"><x/></i></rowItems>'
            '<colFields count="1"><field x="-2"/></colFields><colItems count="%d">%s</colItems>'
            '%s<dataFields count="%d">%s</dataFields>'
            '<pivotTableStyleInfo name="PivotStyleMedium9" showRowHeaders="1" showColHeaders="1" '
            'showRowStripes="0" showColStripes="0" showLastColumn="1"/></pivotTableDefinition>'
            % (_SS_NS, _xesc(pv["name"]), no, _xesc(pv.get("caption", "Values")), ref,
               ' rowPageCount="%d" colPageCount="1"' % npg if npg else "",
               len(headers), "".join(pf), len(rows), "".join('<field x="%d"/>' % k for k in rows),
               len(datas), col_items, page_xml, len(datas), data_xml))


def save_xlsx_bytes(book: "XBook", lang: str = "en") -> bytes:
    return book.to_bytes()


_SHEET_BAD = re.compile(r"[:\\/?*\[\]]")
_PIVOT_HELPERS = {"Sl", "Year", "Month", "Weekday", "FinancialYear", "Account", "AccountName",
                   "ItemName", "ItemNameMl", "nakshathraMl", "Count"}


def ml_column_for(col: dict) -> str:
    """The Malayalam companion column for a name, person or nakshathra column."""
    key = as_str((col or {}).get("key"))
    role = as_str((col or {}).get("role"))
    if key == "person":
        return "personMl"
    if role in ("name", "person") or key == "name":
        return "nameMl"
    if role == "nakshathra" or key == "nakshathra":
        return "nakshathraMl"
    return ""


def excel_sheet_title(name: str, used: set) -> str:
    """A unique Excel tab name (31 characters, no \\ / ? * [ ] :)."""
    raw = _SHEET_BAD.sub(" ", as_str(name))
    raw = re.sub(r"\s+", " ", raw).strip()[:31].strip() or "Page"
    title = raw
    n = 2
    while title.lower() in used:
        suffix = " %d" % n
        title = (raw[:31 - len(suffix)].rstrip() + suffix)[:31]
        n += 1
    used.add(title.lower())
    return title


def excel_table_name(prefix: str, raw: str, used: set) -> str:
    base = re.sub(r"[^A-Za-z0-9]", "", as_str(raw)) or "Page"
    if base[0].isdigit():
        base = "T" + base
    name = (prefix + base)[:40]
    n = 2
    while name.lower() in used:
        name = (prefix + base)[:36] + str(n)
        n += 1
    used.add(name.lower())
    return name


def payment_account_name(state: dict, mode: str) -> str:
    return account_name(state, account_id_for_payment(state, mode or "Cash"))


def cash_or_bank_label(state: dict, mode: str) -> str:
    """Excel helper. Cash and Bank stay those two words; any other account uses its name."""
    acc = account_id_for_payment(state, mode or "Cash")
    if acc == ACC_CASH:
        return "Cash"
    if acc == ACC_BANK:
        return "Bank"
    return payment_account_name(state, mode) or "Bank"


# --- Workbook content ---------------------------------------------------------

def person_view(name, ml, lang: str) -> str:
    """Person/devotee name as shown in a sheet: a corrected Malayalam spelling wins."""
    if lang == "ml":
        fixed = as_str(ml)
        if fixed:
            return fixed
    return person_label(name, lang)


def order_period_text(order: dict, pooja) -> str:
    freq = order.get("frequency") or (pooja or {}).get("frequency") or "day"
    start = (order.get("periodStart") or order.get("date") or "")[:10]
    end = (order.get("periodEnd") or start)[:10]
    if freq == "month":
        return month_label(start[:7]) if len(start) >= 7 else ""
    if freq == "year":
        return start[:4]
    if freq == "duration":
        return f"{start} – {end}" if start and end else start
    return start


def build_workbook(state: dict, for_export: bool = False) -> "XBook":
    lang = lang_of(state)
    bk = XBook(lang)
    st = bk.style
    s_head = st("head", "maroon", True, None, "center")
    s_cell = st(border=True)
    s_money = st(border=True, fmt="money")
    s_date = st(border=True, fmt="date")
    s_note = st("note")
    s_title = st("title")
    s_bold_gold = st("box", "gold", True)
    s_bold_green = st("box", "green", True)
    s_bold_gold_m = st("box", "gold", True, "money")
    s_bold_green_m = st("box", "green", True, "money")
    gold_fill = st(fill="gold", border=True)
    note_gen = xl("AUTO-GENERATED. Do not edit this sheet. Edit Settings, the page sheets, Accounts and PaymentMethods only.", lang)

    poojas, items = state["poojas"], state["expenseItems"]
    orders, expenses = state["orders"], state["expenses"]
    donations = state.get("donations") or []
    dtypes = state.get("donationTypes") or []
    pooja_by_id = {p["id"]: p for p in poojas}

    def table(sh, headers, rows, note=None, filterable=False):
        r = 1
        if note:
            sh.row(1, [note], style=0, styles=[s_note])
            r = 2
        sh.row(r, headers, style=s_head)
        head_row = r
        for row in rows:
            r += 1
            sh.row(r, row, style=s_cell)
        if filterable:
            sh.autofilter = "A%d:%s%d" % (head_row, col_letter(len(headers)), max(r, head_row))
        sh.autosize(28)
        sh.freeze = "A%d" % (head_row + 1)

    # Settings
    sh = bk.sheet("Settings")
    settings_out = dict(state["settings"])
    settings_out["templeName"] = person_label(settings_out.get("templeName") or "", lang)
    sh.row(1, ["Key", "Value"], style=s_head)
    r = 1
    for k, v in settings_out.items():
        r += 1
        if isinstance(v, (dict, list)):
            v = json.dumps(v, ensure_ascii=False)
        sh.row(r, [k, v])
    sh.autosize(28)

    def pooja_freq(p):
        return p.get("frequency") or "day"

    if for_export:
        table(bk.sheet("Poojas"), ["id", "name", "nameMl", "frequency", "price", "variable", "duplicatesAllowed"],
              [[p.get("id"), item_label(p, lang), sheet_ml(p.get("nameMl"), p.get("name")), pooja_freq(p), p.get("price"),
                int(bool(p.get("variable"))), int(bool(p.get("duplicatesAllowed")))] for p in poojas])
        table(bk.sheet("ExpenseItems"), ["id", "name", "nameMl", "price", "variable"],
              [[e.get("id"), item_label(e, lang), sheet_ml(e.get("nameMl"), e.get("name")), e.get("price"),
                int(bool(e.get("variable")))] for e in items])
        table(bk.sheet("DonationTypes"), ["id", "name", "nameMl"],
              [[t.get("id"), item_label(t, lang), sheet_ml(t.get("nameMl"), t.get("name"))] for t in dtypes])
    else:
        table(bk.sheet("Poojas"),
              ["id", "name", "nameEn", "nameMl", "frequency", "price", "variable", "duplicatesAllowed"],
              [[p.get("id"), item_label(p, lang), p.get("name"), p.get("nameMl"), pooja_freq(p), p.get("price"),
                int(bool(p.get("variable"))), int(bool(p.get("duplicatesAllowed")))] for p in poojas])
        table(bk.sheet("ExpenseItems"), ["id", "name", "nameEn", "nameMl", "price", "variable"],
              [[e.get("id"), item_label(e, lang), e.get("name"), e.get("nameMl"), e.get("price"),
                int(bool(e.get("variable")))] for e in items])
        table(bk.sheet("DonationTypes"), ["id", "name", "nameEn", "nameMl"],
              [[t.get("id"), item_label(t, lang), t.get("name"), t.get("nameMl")] for t in dtypes])

    sorted_orders = sorted(orders, key=lambda x: (x.get("date") or "", x.get("receiptNo") or 0))
    sorted_expenses = sorted(expenses, key=lambda x: x.get("date") or "")
    sorted_donations = sorted(donations, key=lambda x: (x.get("date") or "", x.get("receiptNo") or 0))
    fy_start = state["settings"].get("fyStart") or "2026-04-01"
    weekdays = ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"]
    day_cache: dict = {}

    def day_parts(d):
        """(year, YYYY-MM, weekday, financial year) for a YYYY-MM-DD text; blanks if it is not a date."""
        hit = day_cache.get(d)
        if hit is None:
            try:
                y, m, dd = int(d[:4]), int(d[5:7]), int(d[8:10])
                hit = (y, d[:7], weekdays[datetime(y, m, dd).weekday()], fy_of(d, fy_start))
            except (ValueError, TypeError):
                hit = ("", "", "", "")
            day_cache[d] = hit
        return hit

    # Orders / Expenses double as the pivot sources: Excel Tables whose last columns are helper
    # fields (Year, Month, Weekday, ...). Import reads columns by header name and ignores them.
    # The entry sheets list rows in the order of the books (e.g. a duplicate placed below its original), so
    # Open / Import / migration read them back in sheet order. (Transactions below is date-sorted.)
    o_head = ["Sl", "id", "date", "receiptNo", "poojaId", "poojaName", "periodStart", "periodEnd", "amount", "name",
              "nakshathra", "paymentMode", "refNumber", "nameMl", "nakshathraMl", "Year", "Month", "Weekday",
              "FinancialYear", "CashOrBank", "Count", "poojaNameEn", "poojaNameMl", "frequency", "Account", "Payment"]
    o_rows = []
    for n, o in enumerate(orders, start=1):
        d = o.get("date") or ""
        y, ym, wd, fy = day_parts(d)
        pen, pml = _snapshot_names("orders", o, state)
        o_rows.append([n, o.get("id"), d, o.get("receiptNo"), o.get("poojaId"), row_pooja_label(o, state, lang),
                       o.get("periodStart"), o.get("periodEnd"), o.get("amount"),
                       person_view(o.get("name"), o.get("nameMl"), lang),
                       vocab_label(o.get("nakshathra") or "", NAKSH_ML, lang),
                       vocab_label(o.get("paymentMode") or "Cash", PAY_ML, lang), o.get("refNumber"),
                       sheet_ml(o.get("nameMl"), o.get("name")), NAKSH_ML.get(as_str(o.get("nakshathra")), ""),
                       y, ym, wd, fy, cash_or_bank_label(state, o.get("paymentMode")), 1,
                       pen, sheet_ml(pml, pen), row_frequency(o, state),
                       payment_account_name(state, o.get("paymentMode")),
                       vocab_label(o.get("paymentMode") or "Cash", PAY_ML, lang)])
    sh = bk.sheet("Orders")
    table(sh, o_head, o_rows)
    sh.table = ("OrdersData", "A1:%s%d" % (col_letter(len(o_head)), 1 + max(len(o_rows), 1)), o_head)
    sh.autofilter = ""

    d_head = ["Sl", "id", "date", "receiptNo", "typeId", "typeName", "amount", "name", "nakshathra", "paymentMode",
              "refNumber", "remarks", "nameMl", "nakshathraMl", "Year", "Month", "Weekday", "FinancialYear",
              "CashOrBank", "Count", "typeNameEn", "typeNameMl", "Account", "Payment"]
    d_rows = []
    for n, dn in enumerate(donations, start=1):
        d = dn.get("date") or ""
        y, ym, wd, fy = day_parts(d)
        ten, tml = _snapshot_names("donations", dn, state)
        d_rows.append([n, dn.get("id"), d, dn.get("receiptNo"), dn.get("typeId"), row_type_label(dn, state, lang),
                       dn.get("amount"), person_view(dn.get("name"), dn.get("nameMl"), lang),
                       vocab_label(dn.get("nakshathra") or "", NAKSH_ML, lang),
                       vocab_label(dn.get("paymentMode") or "Cash", PAY_ML, lang), dn.get("refNumber"),
                       dn.get("remarks"), sheet_ml(dn.get("nameMl"), dn.get("name")),
                       NAKSH_ML.get(as_str(dn.get("nakshathra")), ""), y, ym, wd, fy,
                       cash_or_bank_label(state, dn.get("paymentMode")), 1,
                       ten, sheet_ml(tml, ten),
                       payment_account_name(state, dn.get("paymentMode")),
                       vocab_label(dn.get("paymentMode") or "Cash", PAY_ML, lang)])
    sh = bk.sheet("Donations")
    table(sh, d_head, d_rows)
    sh.table = ("DonationsData", "A1:%s%d" % (col_letter(len(d_head)), 1 + max(len(d_rows), 1)), d_head)
    sh.autofilter = ""

    e_head = ["Sl", "id", "date", "itemId", "itemName", "amount", "person", "remarks", "paymentMode", "personMl",
              "Year", "Month", "Weekday", "FinancialYear", "CashOrBank", "Count", "itemNameEn", "itemNameMl",
              "Account", "Payment"]
    e_rows = []
    for n, e in enumerate(expenses, start=1):
        d = e.get("date") or ""
        y, ym, wd, fy = day_parts(d)
        ien, iml = _snapshot_names("expenses", e, state)
        e_rows.append([n, e.get("id"), d, e.get("itemId"), row_item_label(e, state, lang), e.get("amount"),
                       person_view(e.get("person"), e.get("personMl"), lang), e.get("remarks"),
                       vocab_label(e.get("paymentMode") or "Cash", PAY_ML, lang),
                       sheet_ml(e.get("personMl"), e.get("person")),
                       y, ym, wd, fy, cash_or_bank_label(state, e.get("paymentMode")), 1,
                       ien, sheet_ml(iml, ien),
                       payment_account_name(state, e.get("paymentMode")),
                       vocab_label(e.get("paymentMode") or "Cash", PAY_ML, lang)])
    sh = bk.sheet("Expenses")
    table(sh, e_head, e_rows)
    sh.table = ("ExpensesData", "A1:%s%d" % (col_letter(len(e_head)), 1 + max(len(e_rows), 1)), e_head)
    sh.autofilter = ""

    # Every page, account and payment method is a sheet. Builtin pages keep their
    # historical tab names so an older workbook still opens. Custom pages use their
    # own tab. PaymentMethods.accountId is the link to Accounts.
    used_titles = {sh.title.lower() for sh in bk.sheets}
    for reserved in ("Transactions", "Pivots", "Accounts", "PaymentMethods", "Pages", "Period summary"):
        used_titles.add(reserved.lower())
    if for_export:
        for ym in months_in_period(state):
            used_titles.add(month_label(ym, lang).lower())
    table_names = set()

    acc_rows = [[a.get("id"), a.get("name")] for a in (state.get("accounts") or [])]
    sh = bk.sheet("Accounts")
    table(sh, ["id", "name"], acc_rows, filterable=True)
    method_rows = [[m.get("id"), m.get("name"), m.get("accountId"), account_name(state, m.get("accountId") or "")]
                   for m in (state.get("paymentMethods") or [])]
    sh = bk.sheet("PaymentMethods")
    table(sh, ["id", "name", "accountId", "accountName"], method_rows, filterable=True)

    custom_entry_pivots = []
    written_tabs = {}
    for page in state.get("pages") or []:
        if page.get("id") in BUILTIN_PAGE_IDS:
            continue
        title = excel_sheet_title(page.get("sheet") or page.get("name") or page.get("id"), used_titles)
        written_tabs[page.get("id")] = title
        cols = page.get("columns") or []
        keys, headers = [], ["Sl", "id"]
        for c in cols:
            key = as_str(c.get("key"))
            if not key or key in keys or key == "id":
                continue
            keys.append(key)
            headers.append(key)
            mk = ml_column_for(c)
            if mk and mk not in headers:
                keys.append(mk)
                headers.append(mk)
        is_entry = page.get("kind") in (KIND_INCOME_ENTRIES, KIND_EXPENSE_ENTRIES)
        is_item = page.get("kind") in (KIND_INCOME_ITEMS, KIND_EXPENSE_ITEMS)
        if is_item and "nameMl" not in headers:
            headers.append("nameMl")
            keys.append("nameMl")
        if is_entry:
            for extra in ("ItemName", "ItemNameMl", "Account", "AccountName", "Year", "Month", "Weekday",
                          "FinancialYear", "Count"):
                if extra not in headers:
                    headers.append(extra)
        ikey = item_key_for_page(page)
        source = {it.get("id"): it for it in page_rows(state, page.get("sourcePageId") or "")}
        body = []
        for row in page_rows(state, page):
            if row.get("draft"):
                continue
            values = [len(body) + 1, row.get("id")]
            for key in keys:
                if key == "nakshathraMl":
                    val = NAKSH_ML.get(as_str(row.get("nakshathra")), "")
                elif key == "nameMl":
                    val = sheet_ml(row.get("nameMl"), row.get("name") or row.get("person"))
                elif key == "personMl":
                    val = sheet_ml(row.get("personMl"), row.get("person"))
                elif key.endswith("Ml"):
                    val = sheet_ml(row.get(key), row.get(key[:-2]))
                else:
                    val = row.get(key)
                if isinstance(val, bool) or key in ("variable", "duplicatesAllowed"):
                    val = int(bool(val))
                values.append("" if val is None else val)
            if is_entry:
                item = source.get(as_str(row.get(ikey))) or {}
                d = as_str(row.get("date"))[:10]
                y, ym, wd, fy = day_parts(d)
                acc_id = account_id_for_payment(state, row.get("paymentMode") or "Cash")
                values.extend([
                    item_label(item, lang) if item else as_str(row.get(ikey)),
                    sheet_ml(item.get("nameMl"), item.get("name")) if item else "",
                    acc_id,
                    account_name(state, acc_id),
                    y, ym, wd, fy, 1,
                ])
            body.append(values)
        sh = bk.sheet(title)
        table(sh, headers, body)
        tname = excel_table_name("Page", page.get("id") or title, table_names)
        sh.table = (tname, "A1:%s%d" % (col_letter(len(headers)), 1 + max(len(body), 1)), headers)
        sh.autofilter = ""
        if is_entry and "date" in headers and "amount" in headers:
            def ix(name, headers=headers):
                return headers.index(name)
            custom_entry_pivots.append({
                "name": excel_table_name("", (page.get("name") or title) + "Pivot", table_names),
                "source": tname, "headers": list(headers),
                "rows": [ix("Year"), ix("Month"), ix("date")],
                "pages": [ix("ItemName"), ix("AccountName")] + ([ix("paymentMode")] if "paymentMode" in headers else []),
                "datas": [(ix("amount"), page.get("name") or "Amount", 4), (ix("Count"), "Count", 3)],
            })

    catalog = []
    for p in state.get("pages") or []:
        sheet = written_tabs.get(p.get("id")) or p.get("sheet") or ""
        catalog.append([p.get("id"), p.get("name"), p.get("kind"), sheet,
                        p.get("sourcePageId") or "", int(bool(p.get("builtin"))),
                        json.dumps(p.get("columns") or [], ensure_ascii=False)])
    sh = bk.sheet("Pages")
    table(sh, ["id", "name", "kind", "sheet", "sourcePageId", "builtin", "columns"], catalog)

    # Transactions: one row per entry on every entry page (builtin and custom). Account is the
    # account the payment method posts to, not a cash/bank guess.
    t_head = ["Date", "Year", "Month", "Weekday", "FinancialYear", "Type", "Account", "Particular", "Income",
              "Expense", "Net", "Page", "Payment"]
    t_rows = []
    def tx_row(page_name, kind_income, date, particular, amount, mode):
        y, ym, wd, fy = day_parts(date)
        amt = float(amount or 0)
        income = amt if kind_income else 0
        expense = 0 if kind_income else amt
        t_rows.append([date, y, ym, wd, fy, "Income" if kind_income else "Expense",
                       payment_account_name(state, mode), particular, income, expense,
                       income - expense, page_name,
                       vocab_label(mode or "Cash", PAY_ML, lang)])
    orders_page = page_by_id(state, PAGE_ORDERS) or {}
    donations_page = page_by_id(state, PAGE_DONATIONS) or {}
    expenses_page = page_by_id(state, PAGE_EXPENSES) or {}
    for o in orders:
        tx_row(orders_page.get("name") or "Orders", True, o.get("date") or "",
               row_pooja_label(o, state, lang), o.get("amount"), o.get("paymentMode"))
    for dn in donations:
        tx_row(donations_page.get("name") or "Donations", True, dn.get("date") or "",
               donation_particular(row_type_label(dn, state, lang), lang), dn.get("amount"), dn.get("paymentMode"))
    for e in expenses:
        tx_row(expenses_page.get("name") or "Expenses", False, e.get("date") or "",
               row_item_label(e, state, lang), e.get("amount"), e.get("paymentMode"))
    for page in entry_pages(state):
        if page.get("id") in BUILTIN_PAGE_IDS:
            continue
        ikey = item_key_for_page(page)
        source = {it.get("id"): it for it in page_rows(state, page.get("sourcePageId") or "")}
        income = page.get("kind") == KIND_INCOME_ENTRIES
        for row in page_rows(state, page):
            if row.get("draft"):
                continue
            item = source.get(as_str(row.get(ikey))) or {}
            label = item_label(item, lang) if item else as_str(row.get(ikey))
            tx_row(page.get("name") or page.get("id"), income, row.get("date") or "",
                   label, row.get("amount"), row.get("paymentMode"))
    t_rows.sort(key=lambda r: r[0])
    sh = bk.sheet("Transactions")
    table(sh, t_head, t_rows)
    sh.table = ("TransactionsData", "A1:%s%d" % (col_letter(len(t_head)), 1 + max(len(t_rows), 1)), t_head)
    sh.autofilter = ""

    # Pivots: one table per builtin entry sheet, one per custom entry page, and a day book over
    # every entry. Filters include the payment method and the account it posts to.
    sh = bk.sheet("Pivots")
    oc, ob = opening_at(state, state["settings"].get("dateFrom") or fy_start)
    sh.row(1, [xl("Excel PivotTables. Click + beside a year or month to open its days; use the filters above each table. Data > Refresh All after editing the data sheets.", lang)],
           styles=[s_note])
    sh.row(2, [xl("Opening cash", lang), oc, xl("Opening bank", lang), ob],
           styles=[st("box"), st("box", fmt="money"), st("box"), st("box", fmt="money")])
    pb = period_boxes(state)
    sh.row(3, [xl("Closing cash", lang), pb["closingCash"], xl("Closing bank", lang), pb["closingBank"]],
           styles=[st("box"), st("box", fmt="money"), st("box"), st("box", fmt="money")])
    for c, w in ((1, 24), (2, 16), (3, 12), (4, 12), (5, 3), (6, 24), (7, 16), (8, 12), (9, 3),
                 (10, 24), (11, 16), (12, 16), (13, 16), (14, 3), (15, 24), (16, 16), (17, 12)):
        sh.widths[c] = w
    hix = lambda heads, name: heads.index(name)
    sh.pivots.append({
        "name": "OrdersPivot", "source": "OrdersData", "headers": o_head, "col": 1, "top": 5,
        "rows": [hix(o_head, "Year"), hix(o_head, "Month"), hix(o_head, "date")],
        "pages": [hix(o_head, "poojaName"), hix(o_head, "Account"), hix(o_head, "Payment"), hix(o_head, "FinancialYear")],
        "datas": [(hix(o_head, "amount"), "Income", 4), (hix(o_head, "Count"), "Orders", 3)]})
    sh.pivots.append({
        "name": "ExpensesPivot", "source": "ExpensesData", "headers": e_head, "col": 6, "top": 5,
        "rows": [hix(e_head, "Year"), hix(e_head, "Month"), hix(e_head, "date")],
        "pages": [hix(e_head, "itemName"), hix(e_head, "Account"), hix(e_head, "Payment"), hix(e_head, "FinancialYear")],
        "datas": [(hix(e_head, "amount"), "Expenses", 4), (hix(e_head, "Count"), "Entries", 3)]})
    sh.pivots.append({
        "name": "DonationsPivot", "source": "DonationsData", "headers": d_head, "col": 15, "top": 5,
        "rows": [hix(d_head, "Year"), hix(d_head, "Month"), hix(d_head, "date")],
        "pages": [hix(d_head, "typeName"), hix(d_head, "Account"), hix(d_head, "Payment"), hix(d_head, "FinancialYear")],
        "datas": [(hix(d_head, "amount"), "Donations", 4), (hix(d_head, "Count"), "Count", 3)]})
    sh.pivots.append({
        "name": "DayBookPivot", "source": "TransactionsData", "headers": t_head, "col": 10, "top": 5,
        "rows": [hix(t_head, "Year"), hix(t_head, "Month"), hix(t_head, "Date")],
        "pages": [hix(t_head, "Page"), hix(t_head, "Account"), hix(t_head, "Payment"), hix(t_head, "FinancialYear")],
        "datas": [(hix(t_head, "Income"), "Income total", 4), (hix(t_head, "Expense"), "Expense total", 4),
                  (hix(t_head, "Net"), "Net", 4)]})
    col = 20
    for pv in custom_entry_pivots:
        pv["col"] = col
        pv["top"] = 5
        sh.pivots.append(pv)
        col += 5
    if for_export:
        add_summary_sheets(bk, state, lang)
    return bk


def _summary_groups(state: dict, kind: str, rows: list, lang: str) -> list:
    """[label, count, amount] per master (zero rows included), then any other snapshot name, alphabetical by
    English name: the same grouping as the in-app pivots."""
    masters = {"orders": state["poojas"], "expenses": state["expenseItems"],
               "donations": state.get("donationTypes") or []}[kind]
    groups: dict = {}
    for m in masters:
        groups.setdefault(as_str(m.get("name")).lower(), [item_label(m, lang), 0, 0.0])
    for r in rows:
        en, ml = _snapshot_names(kind, r, state)
        if kind == "donations" and not (en or ml):
            en, ml = "General", "ജനറൽ"
        g = groups.setdefault(en.lower(), [_display_label(en, ml, lang), 0, 0.0])
        g[1] += 1
        g[2] += float(r.get("amount") or 0)
    return [groups[k] for k in sorted(groups)]


def add_summary_sheets(bk: "XBook", state: dict, lang: str) -> None:
    """Static summary sheets for the exported period: 'Period summary' (the Yearly view) and one sheet per
    month (the Monthly view). Each has opening cash/bank on top, Income (poojas), Donations as its own section,
    Expenses, then income, expenses and closing cash/bank. The opening and closing totals sit on the
    next row, inside the first four columns, so a printed sheet stays one page wide. Plain values, so
    they open the same everywhere."""
    st = bk.style
    s_head = st("head", "maroon", True, None, "center")
    s_cell = st(border=True)
    s_money = st(border=True, fmt="money")
    s_label = st("box")
    s_label_m = st("box", fmt="money")
    s_total = st("box", "gold", True)
    s_total_m = st("box", "gold", True, "money")
    s_close = st("box", "green", True)
    s_close_m = st("box", "green", True, "money")
    s_title = st("title")
    settings = state["settings"]
    temple = person_label(settings.get("templeName") or "", lang)
    df, dt = period_dates(settings)

    def build(title: str, caption: str, opening: tuple, in_scope) -> None:
        sh = bk.sheet(title)
        sh.fit_width = True
        # B and D hold cash/bank totals (100,000,000.00). C is the line amount (1,000,000.00).
        sh.widths[1], sh.widths[2], sh.widths[3] = 34, 18, 15
        sh.widths[4] = 18
        sh.row(1, [("%s · %s" % (temple, caption) if temple else caption, s_title)])
        sh.row(3, [xl("Opening cash", lang), opening[0], xl("Opening bank", lang), opening[1]],
               styles=[s_label, s_label_m, s_label, s_label_m])
        sh.row(4, [xl("Opening", lang), opening[0] + opening[1]],
               styles=[s_label, s_label_m])
        orders = [o for o in state["orders"] if in_scope(o.get("date"))]
        dons = [d for d in (state.get("donations") or []) if in_scope(d.get("date"))]
        exps = [e for e in state["expenses"] if in_scope(e.get("date"))]
        extra_income, extra_expense = [], []
        for page in entry_pages(state):
            if page.get("id") in BUILTIN_PAGE_IDS:
                continue
            got = [r for r in page_rows(state, page) if not r.get("draft") and in_scope(r.get("date"))]
            if page.get("kind") == KIND_INCOME_ENTRIES:
                extra_income.append((page, got))
            else:
                extra_expense.append((page, got))
        r = 5
        totals = {}

        def block(heading, first_head, kind, rows, key):
            nonlocal r
            sh.row(r, [(heading, s_title)])
            r += 1
            sh.row(r, [first_head, xl("Count", lang), xl("Amount", lang)], style=s_head)
            amount = 0.0
            for label, cnt, amt in _summary_groups(state, kind, rows, lang):
                r += 1
                sh.row(r, [label, cnt, amt], styles=[s_cell, s_cell, s_money])
                amount += amt
            r += 1
            sh.row(r, [xl("Total", lang), len(rows), amount], styles=[s_total, s_total, s_total_m])
            totals[key] = amount
            r += 2

        def page_block(page, rows):
            nonlocal r
            sh.row(r, [(page.get("name") or page.get("id"), s_title)])
            r += 1
            sh.row(r, [xl("Item", lang), xl("Count", lang), xl("Amount", lang)], style=s_head)
            ikey = item_key_for_page(page)
            items = {it.get("id"): it for it in page_rows(state, page.get("sourcePageId") or "")}
            groups = {}
            for it in items.values():
                groups[it.get("id")] = [item_label(it, lang), 0, 0.0]
            amount = 0.0
            for row in rows:
                iid = as_str(row.get(ikey))
                item = items.get(iid)
                label = item_label(item, lang) if item else (iid or "—")
                g = groups.setdefault(iid or "_", [label, 0, 0.0])
                amt = float(row.get("amount") or 0)
                g[1] += 1
                g[2] += amt
                amount += amt
            for label, cnt, amt in groups.values():
                r += 1
                sh.row(r, [label, cnt, amt], styles=[s_cell, s_cell, s_money])
            r += 1
            sh.row(r, [xl("Total", lang), len(rows), amount], styles=[s_total, s_total, s_total_m])
            r += 2
            return amount

        block(xl("Income", lang), xl("Pooja", lang), "orders", orders, "orders")
        block(xl("Donations", lang), xl("Donation type", lang), "donations", dons, "donations")
        extra_in = 0.0
        for page, rows in extra_income:
            extra_in += page_block(page, rows)
        income = totals["orders"] + totals["donations"] + extra_in
        sh.row(r, [xl("Total income", lang), None, income], styles=[s_total, s_total, s_total_m])
        r += 2
        block(xl("Expenses", lang), xl("Expense", lang), "expenses", exps, "expenses")
        extra_out = 0.0
        for page, rows in extra_expense:
            extra_out += page_block(page, rows)
        cash, bank = opening
        other = {}

        def post(row, sign):
            nonlocal cash, bank
            amt = float(row.get("amount") or 0) * sign
            acc = account_id_for_payment(state, row.get("paymentMode") or "Cash")
            if acc == ACC_CASH:
                cash += amt
            elif acc == ACC_BANK:
                bank += amt
            else:
                other[acc] = other.get(acc, 0.0) + amt

        for row in orders + dons:
            post(row, 1)
        for row in exps:
            post(row, -1)
        for _page, rows in extra_income:
            for row in rows:
                post(row, 1)
        for _page, rows in extra_expense:
            for row in rows:
                post(row, -1)
        sh.row(r, [xl("Income", lang), income, xl("Expenses", lang), totals["expenses"] + extra_out],
               styles=[s_label, s_label_m, s_label, s_label_m])
        r += 1
        sh.row(r, [xl("Closing cash", lang), cash, xl("Closing bank", lang), bank],
               styles=[s_close, s_close_m, s_close, s_close_m])
        r += 1
        sh.row(r, [xl("Closing", lang), cash + bank + sum(other.values())],
               styles=[s_close, s_close_m])
        for aid, amt in other.items():
            r += 1
            sh.row(r, [xl("Closing", lang) + " " + account_name(state, aid), amt],
                   styles=[s_close, s_close_m])

    build("Period summary", "%s – %s" % (df, dt), opening_at(state, df), lambda d: in_period(d, settings))
    for ym in months_in_period(state):
        d0 = max(ym + "-01", df)
        build(month_label(ym, lang), month_label(ym, lang), opening_at(state, d0),
              lambda d, ym=ym: (d or "")[:7] == ym and in_period(d, settings))



def as_str(v) -> str:
    if v is None:
        return ""
    if isinstance(v, datetime):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, bool):
        return "1" if v else "0"
    if isinstance(v, float) and v == int(v):
        return str(int(v))
    return str(v).strip()


def as_float(v) -> float:
    if v is None or v == "":
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).replace(",", "").strip()
    try:
        return float(s)
    except ValueError:
        return 0.0


def as_bool(v) -> bool:
    s = as_str(v).lower()
    return s in ("1", "true", "yes", "y")


def sheet_maps(ws) -> list[dict]:
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        return []
    # skip note row if first header cell is not a known key
    idx = 0
    headers = [as_str(h) for h in rows[0]]
    if headers and headers[0] not in ("id", "Key", "key", "Pooja", "Expense", "Date") and len(rows) > 1:
        maybe = [as_str(h) for h in rows[1]]
        if "id" in maybe or "Key" in maybe or "key" in maybe:
            idx = 1
            headers = maybe
    out = []
    for row in rows[idx + 1:]:
        if all(c is None or as_str(c) == "" for c in row):
            continue
        item = {}
        for i, h in enumerate(headers):
            if not h:
                continue
            item[h] = row[i] if i < len(row) else None
        out.append(item)
    return out


SETTING_ALIASES = {
    "templename": "templeName", "temple": "templeName", "name": "templeName",
    "openingcash": "openingCash", "cashopening": "openingCash", "openingcashbalance": "openingCash",
    "openingbank": "openingBank", "bankopening": "openingBank", "openingbankbalance": "openingBank",
    "datefrom": "dateFrom", "startdate": "dateFrom", "fromdate": "dateFrom", "from": "dateFrom",
    "dateto": "dateTo", "enddate": "dateTo", "todate": "dateTo", "to": "dateTo",
    "fystart": "fyStart", "financialyearstart": "fyStart", "booksstart": "fyStart",
    "periodopenings": "periodOpenings", "nextreceipt": "nextReceipt", "language": "language",
}


def parse_workbook(path: Path) -> dict:
    wb = load_workbook(path, data_only=True, read_only=True)
    try:
        return _parse_open_workbook(wb)
    finally:
        wb.close()


def _snapshots_from_sheets(state: dict, order_rows: list, donation_rows: list, expense_rows: list) -> None:
    """Map workbook rows to masters (by id, then by name) and set the row snapshots from the
    row's own name columns, else from the matched master. Rows whose name matches no master keep
    their snapshot; their reference id stays as written ('' when the sheet had none)."""

    def index(masters):
        by_id = {m["id"]: m for m in masters}
        by_name = {}
        for m in masters:
            for n in (m.get("name"), m.get("nameMl")):
                if as_str(n):
                    by_name.setdefault(as_str(n).lower(), m)
        return by_id, by_name

    def names_for(master, row, base, lang_cols=("En", "Ml")):
        """(en, ml) snapshot for a row, or ('', '') when the sheet carries no name."""
        shown, en, ml = as_str(row.get(base)), as_str(row.get(base + "En")), as_str(row.get(base + "Ml"))
        if not (shown or en or ml):
            return "", ""
        if master:
            known = {as_str(master.get("name")).lower(), as_str(master.get("nameMl")).lower(),
                     item_label(master, "en").lower(), item_label(master, "ml").lower()}
            if any(x and x.lower() in known for x in (shown, en, ml)) and not (en and ml):
                return as_str(master.get("name")), as_str(master.get("nameMl"))
        return split_master_names(shown, en, ml)

    def resolve(by_id, by_name, row, ref, base):
        rid = as_str(row.get(ref))
        m = by_id.get(rid)
        if m is None:
            for n in (row.get(base + "En"), row.get(base), row.get(base + "Ml")):
                hit = by_name.get(as_str(n).lower()) if as_str(n) else None
                if hit:
                    m = hit
                    break
        return m, (m["id"] if m else rid)

    pid, pname = index(state["poojas"])
    for o, row in zip(state["orders"], order_rows):
        m, o["poojaId"] = resolve(pid, pname, row, "poojaId", "poojaName")
        o["poojaName"], o["poojaNameMl"] = names_for(m, row, "poojaName")
        f = as_str(row.get("frequency"))
        f = parse_vocab(f, FREQ_EN, FREQUENCIES, "") if f else ""
        o["frequency"] = f or ((m or {}).get("frequency") or "")
        o["amountOverridden"] = override_flag_for("orders", o, m)
    iid, iname = index(state["expenseItems"])
    for e, row in zip(state["expenses"], expense_rows):
        m, e["itemId"] = resolve(iid, iname, row, "itemId", "itemName")
        e["itemName"], e["itemNameMl"] = names_for(m, row, "itemName")
        e["amountOverridden"] = override_flag_for("expenses", e, m)
    tid, tname = index(state["donationTypes"])
    for d, row in zip(state["donations"], donation_rows):
        m, d["typeId"] = resolve(tid, tname, row, "typeId", "typeName")
        d["typeName"], d["typeNameMl"] = names_for(m, row, "typeName")
    snapshot_fill(state)


def payment_from_sheet(value: str) -> str:
    """A payment method as stored: known Malayalam labels map back, any other name is kept."""
    s = parse_vocab(as_str(value), PAY_EN, None, "")
    return s or "Cash"


def _read_dynamic_workbook(state: dict, wb, names: set) -> None:
    """Accounts, payment methods, the page catalogue and each custom page sheet."""
    if "Accounts" in names:
        accounts = []
        for row in sheet_maps(wb["Accounts"]):
            aid = as_str(row.get("id"))
            if not aid:
                continue
            accounts.append({"id": aid, "name": as_str(row.get("name")) or aid,
                             "locked": aid in (ACC_CASH, ACC_BANK)})
        if accounts:
            state["accounts"] = accounts
    if "PaymentMethods" in names:
        methods = []
        for row in sheet_maps(wb["PaymentMethods"]):
            mid = as_str(row.get("id") or row.get("name"))
            if not mid:
                continue
            methods.append({"id": mid, "name": as_str(row.get("name")) or mid,
                            "accountId": as_str(row.get("accountId")),
                            "locked": mid in PAYMENT_MODES})
        if methods:
            state["paymentMethods"] = methods
    if "Pages" not in names:
        return
    pages = []
    for row in sheet_maps(wb["Pages"]):
        pid = as_str(row.get("id"))
        if not pid:
            continue
        try:
            columns = json.loads(as_str(row.get("columns")) or "[]")
        except Exception:
            columns = []
        if not isinstance(columns, list):
            columns = []
        pages.append({"id": pid, "name": as_str(row.get("name")) or pid,
                      "kind": as_str(row.get("kind")), "sheet": as_str(row.get("sheet")),
                      "sourcePageId": as_str(row.get("sourcePageId")),
                      "builtin": as_bool(row.get("builtin")) or pid in BUILTIN_PAGE_IDS,
                      "columns": columns})
    if pages:
        state["pages"] = pages
    rows_out = {}
    for page in pages:
        if page["id"] in BUILTIN_PAGE_IDS:
            continue
        tab = page.get("sheet") or ""
        if tab not in names:
            continue
        bucket = []
        for row in sheet_maps(wb[tab]):
            item = {"id": as_str(row.get("id")) or new_id()}
            for key, val in row.items():
                if not key or key in _PIVOT_HELPERS or key == "id":
                    continue
                item[key] = val
            bucket.append(item)
        rows_out[page["id"]] = bucket
    state["rows"] = rows_out


def _parse_open_workbook(wb) -> dict:
    names = set(wb.sheetnames)
    if "Poojas" not in names or "Orders" not in names:
        raise ValueError("Not a Temple Accounts workbook (need Poojas and Orders sheets).")
    state = seed_state()
    state["poojas"] = []
    state["expenseItems"] = []
    state["orders"] = []
    state["expenses"] = []
    state["donations"] = []
    state["donationTypes"] = []

    seen_settings: set[str] = set()
    if "Settings" in names:
        for row in sheet_maps(wb["Settings"]):
            k = SETTING_ALIASES.get(re.sub(r"[^a-z]", "", as_str(row.get("Key") or row.get("key")).lower()), "")
            v = row.get("Value") if "Value" in row else row.get("value")
            if k:
                seen_settings.add(k)
            if k in state["settings"]:
                if k in ("openingCash", "openingBank"):
                    state["settings"][k] = as_float(v)
                elif k == "periodOpenings":
                    if isinstance(v, dict):
                        state["settings"][k] = v
                    else:
                        try:
                            state["settings"][k] = json.loads(as_str(v) or "{}")
                        except Exception:
                            state["settings"][k] = {}
                elif k == "nextReceipt":
                    state["settings"][k] = int(as_float(v) or 1)
                elif k == "templeName":
                    state["settings"][k] = person_stored(as_str(v))
                else:
                    state["settings"][k] = as_str(v)

    for row in sheet_maps(wb["Poojas"]):
        en, ml = split_master_names(
            as_str(row.get("name")),
            as_str(row.get("nameEn")),
            as_str(row.get("nameMl")),
        )
        freq = parse_vocab(as_str(row.get("frequency")) or "day", FREQ_EN, FREQUENCIES, "day")
        state["poojas"].append({
            "id": as_str(row.get("id")) or new_id(),
            "name": en,
            "nameMl": ml,
            "frequency": freq,
            "price": as_float(row.get("price")),
            "variable": as_bool(row.get("variable")),
            "duplicatesAllowed": as_bool(row.get("duplicatesAllowed"))
            if row.get("duplicatesAllowed") is not None else True,
        })
    if "ExpenseItems" in names:
        for row in sheet_maps(wb["ExpenseItems"]):
            en, ml = split_master_names(
                as_str(row.get("name")),
                as_str(row.get("nameEn")),
                as_str(row.get("nameMl")),
            )
            state["expenseItems"].append({
                "id": as_str(row.get("id")) or new_id(),
                "name": en,
                "nameMl": ml,
                "price": as_float(row.get("price")),
                "variable": as_bool(row.get("variable")) if row.get("variable") is not None else True,
            })
    order_rows = sheet_maps(wb["Orders"])
    for row in order_rows:
        pay = payment_from_sheet(row.get("paymentMode"))
        nak = parse_vocab(as_str(row.get("nakshathra")), NAKSH_EN, NAKSHATHRAS + [""], "")
        state["orders"].append({
            "id": as_str(row.get("id")) or new_id(),
            "date": as_str(row.get("date"))[:10],
            "receiptNo": int(as_float(row.get("receiptNo") or 0)),
            "poojaId": as_str(row.get("poojaId")),
            "periodStart": as_str(row.get("periodStart"))[:10],
            "periodEnd": as_str(row.get("periodEnd"))[:10],
            "amount": as_float(row.get("amount")),
            "name": person_stored(as_str(row.get("name"))),
            "nakshathra": nak,
            "paymentMode": pay,
            "refNumber": as_str(row.get("refNumber")),
            "nameMl": as_str(row.get("nameMl")),
        })
    if "DonationTypes" in names:
        for row in sheet_maps(wb["DonationTypes"]):
            en, ml = split_master_names(as_str(row.get("name")), as_str(row.get("nameEn")), as_str(row.get("nameMl")))
            state["donationTypes"].append({"id": as_str(row.get("id")) or new_id(), "name": en, "nameMl": ml})
    type_by_name = {}
    for t in state["donationTypes"]:
        type_by_name[as_str(t.get("name"))] = t["id"]
        if t.get("nameMl"):
            type_by_name[t["nameMl"]] = t["id"]
    donation_rows = sheet_maps(wb["Donations"]) if "Donations" in names else []
    if "Donations" in names:
        for row in donation_rows:
            state["donations"].append({
                "id": as_str(row.get("id")) or new_id(),
                "date": as_str(row.get("date"))[:10],
                "receiptNo": int(as_float(row.get("receiptNo") or 0)),
                "amount": as_float(row.get("amount")),
                "name": person_stored(as_str(row.get("name"))),
                "nakshathra": parse_vocab(as_str(row.get("nakshathra")), NAKSH_EN, NAKSHATHRAS + [""], ""),
                "paymentMode": payment_from_sheet(row.get("paymentMode")),
                "refNumber": as_str(row.get("refNumber")),
                "remarks": as_str(row.get("remarks")),
                "nameMl": as_str(row.get("nameMl")),
                "typeId": as_str(row.get("typeId")) or type_by_name.get(as_str(row.get("typeName")), ""),
            })
    expense_rows = sheet_maps(wb["Expenses"]) if "Expenses" in names else []
    if "Expenses" in names:
        for row in expense_rows:
            pay = payment_from_sheet(row.get("paymentMode"))
            state["expenses"].append({
                "id": as_str(row.get("id")) or new_id(),
                "date": as_str(row.get("date"))[:10],
                "itemId": as_str(row.get("itemId")),
                "amount": as_float(row.get("amount")),
                "person": person_stored(as_str(row.get("person"))),
                "remarks": as_str(row.get("remarks")),
                "paymentMode": pay,
                "personMl": as_str(row.get("personMl")),
            })
    _snapshots_from_sheets(state, order_rows, donation_rows, expense_rows)
    _read_dynamic_workbook(state, wb, names)
    st = state["settings"]
    if "dateFrom" not in seen_settings:
        if "fyStart" in seen_settings:
            st["dateFrom"] = st["fyStart"]
        else:
            dates = sorted(
                (r.get("date") or "")[:10]
                for r in state["orders"] + state["donations"] + state["expenses"]
                if len((r.get("date") or "")[:10]) == 10
            )
            if dates:
                st["dateFrom"] = dates[0]
    elif "fyStart" not in seen_settings:
        st["fyStart"] = st["dateFrom"]
    if "fyStart" not in seen_settings:
        st["fyStart"] = st["dateFrom"]
    if "dateTo" not in seen_settings:
        st["dateTo"] = ""
    state = normalize_state(state)
    ensure_donation_types(state)
    return state


GENERAL_TYPE = "General"


def ensure_donation_types(state: dict) -> bool:
    """Every donation has a type. Donations with none (no id and no saved name) get "General", which is added to
    the donation types when missing. Drafts (placeholder rows) are left alone. True if anything changed."""
    types = state.setdefault("donationTypes", [])
    by_id = {as_str(t.get("id")): t for t in types}
    bad = [d for d in state.get("donations") or []
           if not d.get("draft") and not as_str(d.get("typeId")) and not as_str(d.get("typeName")).strip()]
    bad += [d for d in state.get("donations") or []
            if not d.get("draft") and as_str(d.get("typeId")) and as_str(d.get("typeId")) not in by_id
            and not as_str(d.get("typeName")).strip()]
    if not bad:
        return False
    gen = next((t for t in types if as_str(t.get("name")).strip().lower() == GENERAL_TYPE.lower()), None)
    if gen is None:
        gen = {"id": new_id(), "name": GENERAL_TYPE, "nameMl": default_ml_name(GENERAL_TYPE)}
        types.append(gen)
        types.sort(key=lambda t: as_str(t.get("name")).lower())
    for d in bad:
        d["typeId"] = as_str(gen.get("id"))
        d["typeName"] = as_str(gen.get("name"))
        d["typeNameMl"] = as_str(gen.get("nameMl"))
    return True


def print_workbook_bytes(spec: dict) -> bytes:
    """The Print button's Excel: what the page shows, as plain tables. spec = {title, subtitle, tables:[{caption,
    headers, rows, numCols (indexes written as numbers), totals (optional last row)}]}. Text is written as given
    (English or Malayalam)."""
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
    from openpyxl.utils import get_column_letter
    wb = Workbook()
    ws = wb.active
    ws.title = (as_str(spec.get("sheet")) or "Print")[:31] or "Print"
    thin = Side(style="thin", color="C9B8A3")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    head_fill = PatternFill("solid", fgColor="7A1F1F")
    r = 1
    for text, size in ((spec.get("title"), 16), (spec.get("subtitle"), 11)):
        if as_str(text):
            c = ws.cell(row=r, column=1, value=as_str(text))
            c.font = Font(bold=size > 11, size=size)
            r += 1
    r += 1
    widths: dict = {}
    tables = spec.get("tables")
    if not tables and (spec.get("headers") or spec.get("rows")):
        tables = [{"headers": spec.get("headers") or [], "rows": spec.get("rows") or [],
                   "numCols": spec.get("numCols") or [], "totals": spec.get("totals")}]
    for tbl in (tables or [])[:30]:
        headers = [as_str(h) for h in tbl.get("headers") or []][:40]
        if as_str(tbl.get("caption")):
            ws.cell(row=r, column=1, value=as_str(tbl.get("caption"))).font = Font(bold=True, size=12)
            r += 1
        nums = {int(i) for i in tbl.get("numCols") or [] if isinstance(i, (int, float))}
        for j, h in enumerate(headers, 1):
            c = ws.cell(row=r, column=j, value=h)
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = head_fill
            c.border = box
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            widths[j] = max(widths.get(j, 8), min(len(h) + 2, 40))
        r += 1
        rows = [list(x) for x in (tbl.get("rows") or [])[:200000] if isinstance(x, list)]
        if tbl.get("totals"):
            rows.append(list(tbl["totals"]))
        for k, row in enumerate(rows):
            is_total = bool(tbl.get("totals")) and k == len(rows) - 1
            for j, v in enumerate(row[:len(headers) or 40], 1):
                if (j - 1) in nums:
                    try:
                        v = float(v) if v not in (None, "") else None
                    except (TypeError, ValueError):
                        v = as_str(v)
                else:
                    v = as_str(v) if v is not None else ""
                c = ws.cell(row=r, column=j, value=v)
                c.border = box
                if (j - 1) in nums and isinstance(v, float):
                    c.number_format = "#,##0.00"
                    c.alignment = Alignment(horizontal="right")
                if is_total:
                    c.font = Font(bold=True)
                widths[j] = max(widths.get(j, 8), min(len(as_str(v)) + 2, 48))
            r += 1
        r += 1
    for j, w in widths.items():
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def parse_multipart(handler) -> tuple[str, bytes]:
    ctype = handler.headers.get("Content-Type", "")
    m = re.search(r"boundary=(.+)", ctype)
    if not m:
        raise ValueError("No multipart boundary")
    boundary = m.group(1).strip().strip('"').encode()
    length = int(handler.headers.get("Content-Length") or 0)
    body = handler.rfile.read(length)
    parts = body.split(b"--" + boundary)
    for part in parts:
        if b"filename=" not in part:
            continue
        head, _, data = part.partition(b"\r\n\r\n")
        if not data:
            continue
        if data.endswith(b"\r\n"):
            data = data[:-2]
        fm = re.search(br'filename="([^"]+)"', head)
        name = fm.group(1).decode("utf-8", "replace") if fm else "upload.xlsx"
        return name, data
    raise ValueError("No file in upload")


def public_meta():
    methods = [m.get("name") or m.get("id") for m in (STATE.get("paymentMethods") or [])] if STATE else []
    return {
        "excelError": _excel_error,
        "lastSaved": STATE.get("updatedAt") if STATE else "",
        "version": APP_VERSION,
        "nakshathras": NAKSHATHRAS,
        "paymentModes": methods or list(PAYMENT_MODES),
        "paymentMethods": (STATE.get("paymentMethods") if STATE else None) or seed_payment_methods(),
        "accounts": (STATE.get("accounts") if STATE else None) or seed_accounts(),
        "frequencies": FREQUENCIES,
    }


def state_for_export(state: dict) -> dict:
    out = deepcopy(state)
    df, dt = period_dates(out["settings"])
    oc, ob = opening_at(state, df)
    out["settings"]["openingCash"] = oc
    out["settings"]["openingBank"] = ob
    out["settings"]["fyStart"] = df
    out["settings"]["dateFrom"] = df
    out["settings"]["dateTo"] = dt
    out["orders"] = [o for o in state["orders"] if in_period(o.get("date"), state["settings"])]
    out["donations"] = [d for d in state["donations"] if in_period(d.get("date"), state["settings"])]
    out["expenses"] = [e for e in state["expenses"] if in_period(e.get("date"), state["settings"])]
    rows = out.get("rows") if isinstance(out.get("rows"), dict) else {}
    for page in entry_pages(out):
        if page.get("id") in BUILTIN_PAGE_IDS:
            continue
        pid = page["id"]
        rows[pid] = [r for r in (rows.get(pid) or []) if in_period(r.get("date"), state["settings"])]
    out["rows"] = rows
    return out


# --- Combine Data -------------------------------------------------------------

def take_backup(tag: str) -> list:
    """1.2.0: a timestamped SQLite backup (backup API) of the live DB into data/backups. Without a Store
    (old callers / tests) it still writes the JSON + Excel copy."""
    if STORE is not None and STORE.conn is not None:
        name = STORE.backup_now(tag)
        return [name] if name else []
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    folder = data_dir() / "backups"
    folder.mkdir(exist_ok=True)
    base = f"{tag}_{stamp}"
    names = []
    with _state_lock:
        snapshot = deepcopy(STATE)
    (folder / f"{base}.json").write_text(
        json.dumps(snapshot, ensure_ascii=False, separators=(",", ":")), encoding="utf-8")
    names.append(f"{base}.json")
    (folder / f"{base}.xlsx").write_bytes(save_xlsx_bytes(build_workbook(snapshot), lang_of(snapshot)))
    names.append(f"{base}.xlsx")
    return names


def _human_date(iso: str) -> str:
    try:
        d = datetime.strptime(iso[:10], "%Y-%m-%d")
        return f"{d.day} {MONTH_ABBR[d.month - 1]} {d.year}"
    except ValueError:
        return iso or "(not set)"


def _money_text(n: float) -> str:
    return f"{n:,.2f}"


def combine_problems(cur: dict, other: dict) -> list:
    """Every reason the two books cannot be combined (all checks run, none short-circuits)."""
    problems = []

    def add(check: str, here: str, there: str) -> None:
        problems.append({"check": check, "here": here, "other": there})

    c_from, c_to = period_dates(cur["settings"])
    o_from, o_to = period_dates(other["settings"])
    if c_from != o_from:
        add("Start date (From)", _human_date(c_from), _human_date(o_from))
    if c_to != o_to:
        add("End date (To)", _human_date(c_to), _human_date(o_to))
    c_books, o_books = books_start(cur["settings"]), books_start(other["settings"])
    if c_books != o_books:
        add("Books start date", _human_date(c_books), _human_date(o_books))
    cc, cb = opening_at(cur, c_from)
    oc, ob = opening_at(other, o_from)
    if abs(cc - oc) > 0.005:
        add("Opening cash", _money_text(cc), _money_text(oc))
    if abs(cb - ob) > 0.005:
        add("Opening bank", _money_text(cb), _money_text(ob))
    c_po, o_po = period_openings(cur["settings"]), period_openings(other["settings"])
    if c_po != o_po:
        def show(po):
            return "; ".join(f"{_human_date(k)}: cash {_money_text(v['cash'])}, bank {_money_text(v['bank'])}"
                             for k, v in sorted(po.items())) or "none"
        add("Opening balances set for other dates", show(c_po), show(o_po))

    # Poojas used by the other file's orders must mean the same thing here.
    here_by_name = {as_str(p.get("name")).lower(): p for p in cur["poojas"]}
    used = {o.get("poojaId") for o in other["orders"]}
    for p in other["poojas"]:
        if p["id"] not in used:
            continue
        mine = here_by_name.get(as_str(p.get("name")).lower())
        if not mine:
            continue
        label = item_label(mine, "en")
        if mine.get("frequency") != p.get("frequency"):
            add(f"Pooja \"{label}\": frequency", str(mine.get("frequency")), str(p.get("frequency")))
        if abs(float(mine.get("price") or 0) - float(p.get("price") or 0)) > 0.005:
            add(f"Pooja \"{label}\": price", _money_text(float(mine.get("price") or 0)),
                _money_text(float(p.get("price") or 0)))

    # Booking clashes the merge would create (only when the checks above do not already fail).
    try:
        merged, _summary = merge_states(cur, other)
    except Exception as exc:  # pragma: no cover - defensive
        add("Merge", "", str(exc))
        return problems
    mine_ids = {o["id"] for o in cur["orders"]}
    partners = clash_partners(merged)
    seen = 0
    for o in merged["orders"]:
        other_o = partners.get(o["id"])
        if not other_o or (o["id"] in mine_ids and other_o["id"] in mine_ids):
            continue
        if o["id"] in mine_ids:
            continue  # reported from the side of the incoming order
        seen += 1
        if seen <= 5:
            label = row_pooja_label(o, merged, "en") or "Pooja"
            add("Booking clash", f"{label} · {_human_date(other_o.get('date') or '')} · "
                f"{person_label(other_o.get('name'), 'en') or 'no name'}",
                f"{label} · {_human_date(o.get('date') or '')} · {person_label(o.get('name'), 'en') or 'no name'}")
    if seen > 5:
        add("Booking clash", "", f"and {seen - 5} more bookings overlap")
    return problems


def merge_states(cur: dict, other: dict):
    """Return (merged copy of cur with other's orders and expenses added, summary)."""
    merged = snapshot_fill(deepcopy(cur))
    other = snapshot_fill(deepcopy(other))  # other's rows keep (or get) their own snapshots
    summary = {"orders": 0, "donations": 0, "expenses": 0, "skippedOrders": 0, "skippedExpenses": 0,
               "newPoojas": 0, "newItems": 0, "newDonationTypes": 0, "renumbered": 0}

    def map_masters(mine: list, theirs: list, added_key: str) -> dict:
        by_name = {as_str(m.get("name")).lower(): m for m in mine}
        ids = {m["id"] for m in mine}
        id_map = {}
        for m in theirs:
            key = as_str(m.get("name")).lower()
            hit = by_name.get(key)
            if hit:
                id_map[m["id"]] = hit["id"]
                continue
            clone = deepcopy(m)
            if clone["id"] in ids:
                clone["id"] = new_id()
            mine.append(clone)
            ids.add(clone["id"])
            by_name[key] = clone
            id_map[m["id"]] = clone["id"]
            summary[added_key] += 1
        return id_map

    pmap = map_masters(merged["poojas"], other["poojas"], "newPoojas")
    imap = map_masters(merged["expenseItems"], other["expenseItems"], "newItems")
    tmap = map_masters(merged["donationTypes"], other["donationTypes"], "newDonationTypes")

    def remap(mapping: dict, ref) -> str:
        """New reference id. A reference to a master that no longer exists in other's book is kept
        as a tombstone id ("-<old id>", never a real DB id) so those rows still group for clash
        checks without pointing at an unrelated master here."""
        ref = as_str(ref)
        if ref in mapping:
            return mapping[ref]
        return ref if (not ref or ref.startswith("-")) else "-" + ref

    have = {o["id"]: o for o in merged["orders"]}
    used_receipts = {int(o.get("receiptNo") or 0) for o in merged["orders"] if o.get("receiptNo")}
    for o in other["orders"]:
        o["poojaId"] = remap(pmap, o.get("poojaId"))
        mine = have.get(o["id"])
        if mine is not None:
            o["id"] = new_id()
        rn = int(o.get("receiptNo") or 0)
        if rn and rn in used_receipts:
            o["receiptNo"] = 0
            summary["renumbered"] += 1
        elif rn:
            used_receipts.add(rn)
        merged["orders"].append(o)
        have[o["id"]] = o
        summary["orders"] += 1

    have_d = {d["id"] for d in merged["donations"]}
    used_d = {int(d.get("receiptNo") or 0) for d in merged["donations"] if d.get("receiptNo")} | used_receipts
    for d in other["donations"]:
        d["typeId"] = remap(tmap, d.get("typeId"))
        if d["id"] in have_d:
            d["id"] = new_id()
        rn = int(d.get("receiptNo") or 0)
        if rn and rn in used_d:
            d["receiptNo"] = 0
            summary["renumbered"] += 1
        elif rn:
            used_d.add(rn)
        merged["donations"].append(d)
        have_d.add(d["id"])
        summary["donations"] += 1

    have_e = {e["id"]: e for e in merged["expenses"]}
    for e in other["expenses"]:
        e["itemId"] = remap(imap, e.get("itemId"))
        mine = have_e.get(e["id"])
        if mine is not None:
            e["id"] = new_id()
        merged["expenses"].append(e)
        have_e[e["id"]] = e
        summary["expenses"] += 1

    merged["settings"]["nextReceipt"] = max(
        int(cur["settings"].get("nextReceipt") or 1), int(other["settings"].get("nextReceipt") or 1))
    merged = normalize_state(merged)
    assign_receipts(merged)
    return merged, summary


# ===== SQLITE STORE (1.2.0) =====
# data/temple.db is the only live store (contract: docs/SQLITE_1_2.md). The in-memory STATE keeps the shape the
# app always used; every change goes to SQLite (one transaction) and STATE together, under _state_lock.
# Row dicts published in STATE / DRAFTS are never mutated afterwards (replaced instead), so a reply can be
# serialised after the lock is released.

SCHEMA_VERSION = 1
EXCEL_INTERVAL = 5.0         # operating.xlsx is rewritten in the background at most this often while editing
BACKUP_INTERVAL = 600.0      # at most one rolling DB backup per 10 minutes while editing
BACKUP_KEEP = 5
DAILY_EXCEL_KEEP_DAYS = 30
SLOW_MS = 500
DRAFTS = {"orders": {}, "expenses": {}, "donations": {}}
STORE = None
_META_KEYS = ("schema", "migrated_from", "migrated_at", "last_txn_id", "last_txn_time", "last_excel_txn_id",
              "last_excel_time", "last_export_txn_id", "last_export_file")
_NO_PAGE_FIELDS = ("id", "pos", "draft", "receiptNo")   # the server decides these on /api/ops

UPGRADE = {"upgrading": False, "phase": "idle", "done": 0, "total": 0, "message": "", "error": "", "source": "none"}
_upgrade_lock = threading.Lock()


def upgrade_status() -> dict:
    with _upgrade_lock:
        return dict(UPGRADE)


def _upg(**kw) -> None:
    with _upgrade_lock:
        UPGRADE.update(kw)


def log_path() -> Path:
    forced = os.environ.get("TEMPLE_LOG_FILE")  # tests only
    if forced:
        return Path(forced)
    return app_dir() / "temple.log"


def log_line(text: str) -> None:
    for path in (log_path(), Path.home() / "Library" / "Logs" / "temple-accounts.log"):
        try:
            path.parent.mkdir(parents=True, exist_ok=True)
            with path.open("a", encoding="utf-8") as f:
                f.write(f"{now_iso()} {text}\n")
            return
        except OSError:
            continue


def slow_log(name: str, seconds: float) -> None:
    """Append `slow <name> <ms>` to temple.log when a step took over 500 ms."""
    ms = seconds * 1000.0
    if ms > SLOW_MS:
        log_line(f"slow {name} {int(ms)}")


class StoreError(Exception):
    """A rule violation: nothing of the batch is applied. `op` is the index of the offending op."""

    def __init__(self, message: str, op=None):
        super().__init__(message)
        self.op = op


# (state key, column, type, default). types: t text, i int, r real, b bool
_DATA_KINDS = ("orders", "expenses", "donations")
_MASTER_KINDS = ("poojas", "expenseItems", "donationTypes")
KINDS = {
    "orders": {"table": "orders", "ref": ("poojaId", "pooja_id"), "fields": [
        ("date", "date", "t", ""), ("receiptNo", "receipt_no", "i", 0), ("poojaId", "pooja_id", "t", ""),
        ("periodStart", "period_start", "t", ""), ("periodEnd", "period_end", "t", ""),
        ("amount", "amount", "r", 0.0), ("name", "name", "t", ""), ("nameMl", "name_ml", "t", ""),
        ("nakshathra", "nakshathra", "t", ""), ("paymentMode", "payment_mode", "t", ""),
        ("refNumber", "ref_number", "t", ""), ("poojaName", "pooja_name", "t", ""),
        ("poojaNameMl", "pooja_name_ml", "t", ""), ("frequency", "frequency", "t", ""),
        ("amountOverridden", "amount_overridden", "b", False)]},
    "expenses": {"table": "expenses", "ref": ("itemId", "item_id"), "fields": [
        ("date", "date", "t", ""), ("itemId", "item_id", "t", ""), ("amount", "amount", "r", 0.0),
        ("person", "person", "t", ""), ("personMl", "person_ml", "t", ""), ("remarks", "remarks", "t", ""),
        ("paymentMode", "payment_mode", "t", ""), ("itemName", "item_name", "t", ""),
        ("itemNameMl", "item_name_ml", "t", ""), ("amountOverridden", "amount_overridden", "b", False)]},
    "donations": {"table": "donations", "ref": ("typeId", "type_id"), "fields": [
        ("date", "date", "t", ""), ("receiptNo", "receipt_no", "i", 0), ("typeId", "type_id", "t", ""),
        ("amount", "amount", "r", 0.0), ("name", "name", "t", ""), ("nameMl", "name_ml", "t", ""),
        ("nakshathra", "nakshathra", "t", ""), ("paymentMode", "payment_mode", "t", ""),
        ("refNumber", "ref_number", "t", ""), ("remarks", "remarks", "t", ""),
        ("typeName", "type_name", "t", ""), ("typeNameMl", "type_name_ml", "t", "")]},
    "poojas": {"table": "poojas", "fields": [
        ("name", "name", "t", ""), ("nameMl", "name_ml", "t", ""), ("frequency", "frequency", "t", "day"),
        ("price", "price", "r", 0.0), ("variable", "variable", "b", False),
        ("duplicatesAllowed", "duplicates_allowed", "b", True)]},
    "expenseItems": {"table": "expense_items", "fields": [
        ("name", "name", "t", ""), ("nameMl", "name_ml", "t", ""), ("price", "price", "r", 0.0),
        ("variable", "variable", "b", True)]},
    "donationTypes": {"table": "donation_types", "fields": [
        ("name", "name", "t", ""), ("nameMl", "name_ml", "t", "")]},
}
for _k, _spec in KINDS.items():
    _spec["keys"] = [f[0] for f in _spec["fields"]]
    _spec["cols"] = [f[1] for f in _spec["fields"]]
    _spec["types"] = {f[0]: f[2] for f in _spec["fields"]}
    _spec["defaults"] = {f[0]: f[3] for f in _spec["fields"]}
    _spec["data"] = _k in _DATA_KINDS
_SQL_TYPE = {"t": "TEXT NOT NULL DEFAULT ''", "i": "INTEGER NOT NULL DEFAULT 0",
             "r": "REAL NOT NULL DEFAULT 0", "b": "INTEGER NOT NULL DEFAULT 0"}
_STORE_APPLY_KINDS = {"pooja": ("poojas", "orders", "poojaId"), "expenseItem": ("expenseItems", "expenses", "itemId"),
                "donationType": ("donationTypes", "donations", "typeId")}
_REF_MASTER = {"orders": "poojas", "expenses": "expenseItems", "donations": "donationTypes"}


def _row_complete(kind: str, row: dict) -> bool:
    fn = globals().get("row_complete") or _row_complete_fallback
    return bool(fn(kind, row))


def _row_complete_fallback(kind: str, row: dict) -> bool:
    if kind == "orders":
        return bool(row.get("date") and row.get("poojaId") and row.get("paymentMode"))
    if kind == "donations":
        return bool(row.get("date") and row.get("typeId") and row.get("paymentMode"))
    if kind == "expenses":
        return bool(row.get("date") and row.get("itemId"))
    return True


def _snapshot_fill_fallback(state: dict) -> dict:
    """Used until agent SNAP's snapshot_fill is merged: copy name/frequency/amountOverridden onto rows."""
    for kind, mkind, rkey, fields in (
            ("orders", "poojas", "poojaId", (("poojaName", "name"), ("poojaNameMl", "nameMl"), ("frequency", "frequency"))),
            ("expenses", "expenseItems", "itemId", (("itemName", "name"), ("itemNameMl", "nameMl"))),
            ("donations", "donationTypes", "typeId", (("typeName", "name"), ("typeNameMl", "nameMl")))):
        masters = {m["id"]: m for m in state.get(mkind) or []}
        for r in state.get(kind) or []:
            m = masters.get(r.get(rkey))
            if m is None:
                continue
            for rk, mk in fields:
                if not as_str(r.get(rk)):
                    r[rk] = m.get(mk) or ""
            if kind != "donations" and "amountOverridden" not in r:
                r["amountOverridden"] = abs(as_float(r.get("amount")) - as_float(m.get("price"))) > 0.005
    return state


def _snapshot_fill(state: dict) -> dict:
    fn = globals().get("snapshot_fill") or _snapshot_fill_fallback
    out = fn(state)
    return out if isinstance(out, dict) else state


def _apply_fallback(state, kind, master_id, date_from, date_to, overwrite_overridden, commit):
    """Used until agent SNAP's apply_to_existing is merged. Same contract: rows are changed in place only
    when commit is True; returns (changed_rows, skipped_count)."""
    mkind, rkind, ref = _STORE_APPLY_KINDS[kind]
    master = next((m for m in state[mkind] if m["id"] == master_id), None)
    if master is None:
        return [], 0
    changed, skipped = [], 0
    for r in state[rkind]:
        d = (r.get("date") or "")[:10]
        if r.get(ref) != master_id or not (date_from <= d <= date_to):
            continue
        if kind != "donationType" and r.get("amountOverridden") and not overwrite_overridden:
            skipped += 1
            continue
        want = {}
        if kind == "pooja":
            want = {"poojaName": master.get("name", ""), "poojaNameMl": master.get("nameMl", ""),
                    "frequency": master.get("frequency", ""), "amount": as_float(master.get("price")),
                    "amountOverridden": False}
        elif kind == "expenseItem":
            want = {"itemName": master.get("name", ""), "itemNameMl": master.get("nameMl", ""),
                    "amount": as_float(master.get("price")), "amountOverridden": False}
        else:
            want = {"typeName": master.get("name", ""), "typeNameMl": master.get("nameMl", "")}
        if any(r.get(k) != v for k, v in want.items() if k != "amountOverridden") or \
                (r.get("amountOverridden") and "amountOverridden" in want):
            changed.append(r)
            if commit:
                r.update(want)
    return changed, skipped


def _apply_to_existing(*args):
    """Call the snapshot logic; it returns [(collection, row)], the store works with plain rows."""
    changed, skipped = (globals().get("apply_to_existing") or _apply_fallback)(*args)
    return [c[1] if isinstance(c, tuple) else c for c in changed], skipped


def _coerce(kind: str, key: str, value):
    typ = KINDS[kind]["types"][key]
    if typ == "t":
        if key in ("name", "person") and KINDS[kind]["data"]:
            return person_stored(value)
        return as_str(value)
    if typ == "i":
        try:
            return int(as_float(value))
        except (TypeError, ValueError, OverflowError):
            return 0
    if typ == "r":
        return as_float(value)
    return as_bool(value) if not isinstance(value, bool) else value


def _finalize_master(kind: str, row: dict) -> None:
    fill_item_ml(row)
    if kind == "poojas":
        row["frequency"] = row.get("frequency") if row.get("frequency") in FREQUENCIES else "day"
        if row["frequency"] == "one":
            row["duplicatesAllowed"] = True


def _draft_has_content(kind: str, row: dict) -> bool:
    """Empty drafts (the page's untouched placeholder rows) are deleted at startup."""
    if kind == "orders":
        keys = ("poojaId", "name", "nameMl", "nakshathra", "refNumber", "poojaName")
    elif kind == "expenses":
        keys = ("itemId", "person", "personMl", "remarks", "itemName")
    else:
        keys = ("typeId", "name", "nameMl", "nakshathra", "refNumber", "remarks", "typeName")
    return any(as_str(row.get(k)) for k in keys) or abs(as_float(row.get("amount"))) > 0.004 and kind != "orders"


def _is_small_id(sid: str) -> bool:
    return bool(re.fullmatch(r"[1-9]\d{0,9}", sid))


def _jdump(v) -> str:
    return json.dumps(v, ensure_ascii=False, separators=(",", ":"))


class Store:
    def __init__(self, db_file=None):
        self.path = Path(db_file) if db_file else data_dir() / "temple.db"
        self.root = self.path.parent
        self.conn = None
        self.state = None
        self.drafts = {k: {} for k in _DATA_KINDS}
        self.idx = {k: {} for k in KINDS}       # kind -> {id: row dict} for every row (drafts included)
        self.is_draft = {k: set() for k in _DATA_KINDS}
        self.clashes = {}
        self.dirty = False                      # edits since the last DB backup
        self._last_backup = 0.0
        self._backup_thread = None
        self._hook = None                       # tests: called with a stage name during migration
        self.thread = None
        self.txn_id = 0                         # last committed transaction (also stored in settings)
        self.excel_txn_id = -1                  # transaction the operating.xlsx on disk reflects

    # ---- connection / schema -------------------------------------------------
    @property
    def backups(self) -> Path:
        d = self.root / "backups"
        d.mkdir(parents=True, exist_ok=True)
        return d

    def _connect(self, path=None, wal=True):
        c = sqlite3.connect(str(path or self.path), check_same_thread=False, isolation_level=None, timeout=30)
        c.row_factory = sqlite3.Row
        if wal:
            c.execute("PRAGMA journal_mode=WAL")
        c.execute("PRAGMA synchronous=FULL")
        return c

    @staticmethod
    def _create_schema(c) -> None:
        c.execute("CREATE TABLE IF NOT EXISTS settings(key TEXT PRIMARY KEY, value TEXT)")
        for kind, spec in KINDS.items():
            cols = "".join(f", {col} {_SQL_TYPE[typ]}" for _k, col, typ, _d in spec["fields"])
            draft = ", draft INTEGER NOT NULL DEFAULT 0" if spec["data"] else ""
            t = spec["table"]
            c.execute(f"CREATE TABLE IF NOT EXISTS {t}(id INTEGER PRIMARY KEY AUTOINCREMENT, "
                      f"pos REAL NOT NULL DEFAULT 0{draft}{cols}, extra TEXT NOT NULL DEFAULT '')")
            c.execute(f"CREATE INDEX IF NOT EXISTS {t}_pos ON {t}(pos)")
            if spec["data"]:
                c.execute(f"CREATE INDEX IF NOT EXISTS {t}_date ON {t}(date)")
                c.execute(f"CREATE INDEX IF NOT EXISTS {t}_draft ON {t}(draft)")
                ref = spec.get("ref")
                if ref:
                    c.execute(f"CREATE INDEX IF NOT EXISTS {t}_{ref[1]} ON {t}({ref[1]})")
                if "receipt_no" in spec["cols"]:
                    c.execute(f"CREATE INDEX IF NOT EXISTS {t}_receipt ON {t}(receipt_no)")
        c.execute(f"PRAGMA user_version = {SCHEMA_VERSION}")

    def ensure_open(self):
        """Open (creating an empty schema if needed). Used on the first create/import of a fresh install."""
        with _state_lock:
            if self.conn is None:
                self.path.parent.mkdir(parents=True, exist_ok=True)
                self.conn = self._connect()
                self._create_schema(self.conn)
                if self._meta_get(self.conn, "schema") is None:
                    self.conn.execute("INSERT OR REPLACE INTO settings(key, value) VALUES('schema', ?)",
                                      (_jdump(SCHEMA_VERSION),))
            return self.conn

    def close(self) -> None:
        with _state_lock:
            if self.conn is not None:
                try:
                    self.conn.execute("PRAGMA wal_checkpoint(TRUNCATE)")
                except sqlite3.Error:
                    pass
                self.conn.close()
                self.conn = None

    # ---- transaction tracking (key/value rows in `settings`) ----------------------
    def _bump_txn(self, c) -> None:
        """Inside the write transaction: last_txn_id + 1 and its time, so Excel / export freshness is exact."""
        cur = self._meta_get(c, "last_txn_id") or 0
        self._next_txn = int(cur) + 1
        for k, v in (("last_txn_id", self._next_txn), ("last_txn_time", now_iso())):
            c.execute("INSERT OR REPLACE INTO settings(key, value) VALUES(?, ?)", (k, _jdump(v)))

    def _after_commit_txn(self) -> None:
        self.txn_id = getattr(self, "_next_txn", self.txn_id)

    def _meta_put(self, **kv) -> None:
        with _state_lock:
            c = self.conn
            if c is None:
                return
            try:
                c.execute("BEGIN IMMEDIATE")
                for k, v in kv.items():
                    c.execute("INSERT OR REPLACE INTO settings(key, value) VALUES(?, ?)", (k, _jdump(v)))
                c.execute("COMMIT")
            except sqlite3.Error:
                try:
                    c.execute("ROLLBACK")
                except sqlite3.Error:
                    pass

    def load_txn(self) -> None:
        c = self.conn
        self.txn_id = int(self._meta_get(c, "last_txn_id") or 0)
        self.excel_txn_id = int(self._meta_get(c, "last_excel_txn_id") or -1)

    def excel_stale(self) -> bool:
        return self.excel_txn_id != self.txn_id or not operating_path().exists()

    def mark_excel(self, txn_id: int) -> None:
        self.excel_txn_id = txn_id
        self._meta_put(last_excel_txn_id=txn_id, last_excel_time=now_iso())

    @staticmethod
    def _meta_get(c, key):
        try:
            r = c.execute("SELECT value FROM settings WHERE key=?", (key,)).fetchone()
        except sqlite3.Error:
            return None
        return None if r is None else json.loads(r[0])

    # ---- row <-> dict --------------------------------------------------------
    @staticmethod
    def _row_dict(kind: str, r):
        spec = KINDS[kind]
        d = {"id": str(r["id"]), "pos": r["pos"]}
        for key, col, typ, _dflt in spec["fields"]:
            v = r[col]
            d[key] = bool(v) if typ == "b" else v
        if r["extra"]:
            try:
                for k, v in json.loads(r["extra"]).items():
                    d.setdefault(k, v)
            except ValueError:
                pass
        draft = bool(r["draft"]) if spec["data"] else False
        return d, draft

    @staticmethod
    def _row_values(kind: str, row: dict):
        spec = KINDS[kind]
        vals = []
        for key, _col, typ, dflt in spec["fields"]:
            v = row.get(key, dflt)
            if typ == "b":
                v = 1 if v else 0
            vals.append(v)
        extra = {k: v for k, v in row.items() if k not in spec["types"] and k not in ("id", "pos", "draft")}
        return vals, (_jdump(extra) if extra else "")

    def _insert_row(self, c, kind: str, row: dict, draft: bool, pos: float, rid=None) -> int:
        spec = KINDS[kind]
        vals, extra = self._row_values(kind, row)
        cols = ["pos"] + (["draft"] if spec["data"] else []) + spec["cols"] + ["extra"]
        params = [pos] + ([1 if draft else 0] if spec["data"] else []) + vals + [extra]
        if rid is not None:
            cols.insert(0, "id")
            params.insert(0, int(rid))
        cur = c.execute(f"INSERT INTO {spec['table']}({','.join(cols)}) VALUES({','.join('?' * len(cols))})", params)
        return cur.lastrowid

    def _update_row(self, c, kind: str, rid: int, row: dict, draft: bool) -> None:
        spec = KINDS[kind]
        vals, extra = self._row_values(kind, row)
        sets = spec["cols"] + ["extra"] + (["draft"] if spec["data"] else [])
        params = vals + [extra] + ([1 if draft else 0] if spec["data"] else []) + [rid]
        c.execute(f"UPDATE {spec['table']} SET {','.join(f'{col}=?' for col in sets)} WHERE id=?", params)

    def _fetch(self, c, kind: str, rid):
        r = c.execute(f"SELECT * FROM {KINDS[kind]['table']} WHERE id=?", (rid,)).fetchone()
        return None if r is None else self._row_dict(kind, r)

    # ---- loading -------------------------------------------------------------
    def _read_settings(self, c) -> dict | None:
        out = {}
        for r in c.execute("SELECT key, value FROM settings"):
            if r["key"] in _META_KEYS:
                continue
            try:
                out[r["key"]] = json.loads(r["value"])
            except ValueError:
                continue
        if "nextReceipt" not in out:
            return None  # an empty DB: the app still has to be set up (Create / Use existing)
        base = seed_state()["settings"]
        base.update(out)
        return base

    def load_state(self, purge_empty_drafts: bool = False):
        """Read everything from SQLite into STATE / DRAFTS. Startup passes purge_empty_drafts=True (untouched
        placeholder rows are deleted). Returns STATE or None."""
        with _state_lock:
            t0 = time.time()
            c = self.conn
            if c is None:
                self._publish(None)
                return None
            settings = self._read_settings(c)
            if settings is None:
                self._publish(None)
                return None
            page_blobs = {k: settings.pop(k, None) for k in ("accounts", "paymentMethods", "pages", "rows")}
            self.load_txn()
            if purge_empty_drafts:
                c.execute("BEGIN IMMEDIATE")
                try:
                    for kind in _DATA_KINDS:
                        for r in c.execute(f"SELECT * FROM {KINDS[kind]['table']} WHERE draft=1").fetchall():
                            d, _ = self._row_dict(kind, r)
                            if not _draft_has_content(kind, d):
                                c.execute(f"DELETE FROM {KINDS[kind]['table']} WHERE id=?", (r["id"],))
                            elif _row_complete(kind, d):   # rule relaxed (expense: date + item): promote old drafts
                                self._update_row(c, kind, int(r["id"]), d, False)
                    c.execute("COMMIT")
                except BaseException:
                    c.execute("ROLLBACK")
                    raise
            for kind in KINDS:
                self.idx[kind] = {}
            for kind in _DATA_KINDS:
                self.is_draft[kind] = set()
            for kind, spec in KINDS.items():
                for r in c.execute(f"SELECT * FROM {spec['table']} ORDER BY pos, id"):
                    d, draft = self._row_dict(kind, r)
                    self.idx[kind][d["id"]] = d
                    if draft:
                        self.is_draft[kind].add(d["id"])
            state = {"settings": settings, "updatedAt": now_iso()}
            for kind in KINDS:
                state[kind] = []
            self.state = state
            for kind in KINDS:
                self._rebuild(kind)
            state["accounts"] = normalize_accounts(page_blobs.get("accounts"))
            state["paymentMethods"] = normalize_payment_methods(page_blobs.get("paymentMethods"), state["accounts"])
            state["pages"] = normalize_pages(page_blobs.get("pages"))
            state["rows"] = page_blobs.get("rows") if isinstance(page_blobs.get("rows"), dict) else {}
            assign_serial_ids(state)
            recompute_all_quantities(state)
            self.clashes = self._compute_clashes()
            self._publish(state)
            slow_log("load", time.time() - t0)
            return state

    def _rebuild(self, kind: str) -> None:
        rows = self.idx[kind].values()
        if kind in _DATA_KINDS:
            bad = self.is_draft[kind]
            self.state[kind] = sorted((r for r in rows if r["id"] not in bad), key=lambda r: (r["pos"], int(r["id"])))
            self.drafts[kind] = {i: self.idx[kind][i] for i in bad if i in self.idx[kind]}
        else:
            self.state[kind] = sorted(rows, key=lambda r: (master_sort_key(r), int(r["id"])))

    def _publish(self, state) -> None:
        global STATE, DRAFTS
        STATE = state
        DRAFTS = self.drafts

    def _compute_clashes(self) -> dict:
        try:
            return {oid: partner["id"] for oid, partner in clash_partners(self.state).items()}
        except Exception:
            return {}

    def page_state(self) -> dict:
        """STATE plus the drafts (marked "draft": true), arrays in sheet order. For bootstrap and GET /api/state."""
        with _state_lock:
            out = dict(self.state)
            for kind in _DATA_KINDS:
                if self.is_draft[kind]:
                    rows = list(self.state[kind])
                    for i in self.is_draft[kind]:
                        if i in self.idx[kind]:
                            rows.append(dict(self.idx[kind][i], draft=True))
                    rows.sort(key=lambda r: (r["pos"], int(r["id"])))
                    out[kind] = rows
            return out

    # ---- helpers for ops -----------------------------------------------------
    def _master_row(self, c, kind: str, rid):
        if not _is_small_id(as_str(rid)):
            return None
        got = self._fetch(c, kind, int(rid))
        return got[0] if got else None

    def _check_unique(self, c, kind: str, row: dict, own_id=None) -> None:
        label = {"poojas": "Pooja", "expenseItems": "Expense item", "donationTypes": "Donation type"}[kind]
        name = as_str(row.get("name")).lower()
        ml = as_str(row.get("nameMl"))
        for r in c.execute(f"SELECT id, name, name_ml FROM {KINDS[kind]['table']}"):
            if own_id is not None and r["id"] == own_id:
                continue
            if name and r["name"].lower() == name:
                raise StoreError(f"{label} names must be unique.")
            if ml and r["name_ml"] == ml:
                raise StoreError(f"{label} names must be unique.")

    def _next_pos(self, c, kind: str, after) -> tuple[float, bool]:
        """Position for a new row 'below' `after` (None/unknown = at the end). Returns (pos, renumbered)."""
        t = KINDS[kind]["table"]
        renum = False
        row = c.execute(f"SELECT pos FROM {t} WHERE id=?", (int(after),)).fetchone() \
            if after is not None and _is_small_id(as_str(after)) else None
        if row is None:
            top = c.execute(f"SELECT MAX(pos) FROM {t}").fetchone()[0]
            return (top or 0.0) + 1.0, False
        p = row[0]
        nxt = c.execute(f"SELECT MIN(pos) FROM {t} WHERE pos > ?", (p,)).fetchone()[0]
        if nxt is None:
            return p + 1.0, False
        if nxt - p < 1e-6:  # gaps exhausted: renumber the whole table, then ask again
            ids = [r[0] for r in c.execute(f"SELECT id FROM {t} ORDER BY pos, id")]
            for n, rid in enumerate(ids, 1):
                c.execute(f"UPDATE {t} SET pos=? WHERE id=?", (float(n), rid))
            renum = True
            p = c.execute(f"SELECT pos FROM {t} WHERE id=?", (int(after),)).fetchone()[0]
            nxt = c.execute(f"SELECT MIN(pos) FROM {t} WHERE pos > ?", (p,)).fetchone()[0]
            if nxt is None:
                return p + 1.0, True
        return (p + nxt) / 2.0, renum

    def _assign_receipt(self, c) -> int:
        n = int(self._meta_get(c, "nextReceipt") or 1)
        top = max(c.execute("SELECT COALESCE(MAX(receipt_no),0) FROM orders").fetchone()[0],
                  c.execute("SELECT COALESCE(MAX(receipt_no),0) FROM donations").fetchone()[0])
        n = max(n, top + 1)
        c.execute("INSERT OR REPLACE INTO settings(key, value) VALUES('nextReceipt', ?)", (_jdump(n + 1),))
        return n

    def _snapshot_fields(self, c, kind: str, row: dict, explicit: dict, prev: dict | None) -> None:
        """Server-decided snapshot of the picked master (+ amountOverridden), see contract section 1."""
        ref = KINDS[kind]["ref"][0]
        names = {"orders": ("poojaName", "poojaNameMl"), "expenses": ("itemName", "itemNameMl"),
                 "donations": ("typeName", "typeNameMl")}[kind]
        master = self._master_row(c, _REF_MASTER[kind], row.get(ref))
        if master is None:
            return
        repicked = prev is None or row.get(ref) != prev.get(ref)
        if repicked and not any(k in explicit for k in names):
            row[names[0]] = master.get("name", "")
            row[names[1]] = master.get("nameMl", "")
            if kind == "orders":
                row["frequency"] = master.get("frequency", "")
        if kind == "donations":
            return
        if repicked and "amount" not in explicit:
            row["amount"] = as_float(master.get("price"))   # picking an item resets the amount to its price
            if "amountOverridden" not in explicit:
                row["amountOverridden"] = False
        elif "amount" in explicit and "amountOverridden" not in explicit:
            row["amountOverridden"] = abs(as_float(row.get("amount")) - as_float(master.get("price"))) > 0.005

    # ---- ops -----------------------------------------------------------------
    def _resolve(self, raw, tmap: dict):
        s = as_str(raw)
        return tmap.get(s, s)

    def _do_op(self, c, op, tmap, touched, renum, new_ids) -> None:
        if not isinstance(op, dict):
            raise StoreError("Each op must be an object.")
        name = op.get("op")
        if name == "settings":
            fields = op.get("fields")
            if not isinstance(fields, dict):
                raise StoreError("settings needs fields.")
            cur = self._read_settings(c) or seed_state()["settings"]
            merged = dict(cur)
            for k, v in fields.items():
                if k in cur and k != "nextReceipt":
                    merged[k] = v
            norm = normalize_state({"settings": merged})["settings"]
            norm["nextReceipt"] = cur["nextReceipt"]
            for k, v in norm.items():
                if _jdump(v) != _jdump(cur.get(k)):
                    c.execute("INSERT OR REPLACE INTO settings(key, value) VALUES(?,?)", (k, _jdump(v)))
            touched["settings"] = True
            return
        kind = op.get("kind")
        if name not in ("insert", "update", "delete"):
            raise StoreError(f"Unknown op '{name}'.")
        if kind not in KINDS:
            raise StoreError(f"Unknown kind '{kind}'.")
        spec = KINDS[kind]
        if name == "insert":
            raw = op.get("row") or {}
            if not isinstance(raw, dict):
                raise StoreError("insert needs a row object.")
            row = dict(spec["defaults"])
            explicit = {}
            for k, v in raw.items():
                if k in _NO_PAGE_FIELDS:
                    continue
                if k in spec["types"]:
                    if spec.get("ref") and k == spec["ref"][0]:
                        v = self._resolve(v, tmap)   # a master inserted earlier in this same batch
                    row[k] = explicit[k] = _coerce(kind, k, v)
                else:
                    row[k] = v
            if not spec["data"]:
                _finalize_master(kind, row)
                self._check_unique(c, kind, row)
                pos, rn = self._next_pos(c, kind, None)
                rid = self._insert_row(c, kind, row, False, pos)
                draft = False
            else:
                self._snapshot_fields(c, kind, row, explicit, None)
                draft = not _row_complete(kind, row)
                if not draft and "receipt_no" in spec["cols"]:
                    row["receiptNo"] = self._assign_receipt(c)
                after = self._resolve(op.get("after"), tmap) if op.get("after") not in (None, "") else None
                pos, rn = self._next_pos(c, kind, after)
                rid = self._insert_row(c, kind, row, draft, pos)
            if rn:
                renum.add(kind)
            tmp = as_str(op.get("tmp"))
            if tmp:
                tmap[tmp] = str(rid)
                new_ids[tmp] = str(rid)
            touched[(kind, str(rid))] = True
            return
        rid_s = self._resolve(op.get("id"), tmap)
        if not _is_small_id(rid_s):
            raise StoreError("Missing or invalid id.")
        rid = int(rid_s)
        if name == "delete":
            c.execute(f"DELETE FROM {spec['table']} WHERE id=?", (rid,))
            touched[(kind, rid_s)] = True
            return
        fields = op.get("fields")
        if not isinstance(fields, dict):
            raise StoreError("update needs fields.")
        got = self._fetch(c, kind, rid)
        if got is None:
            raise StoreError("Row not found.")
        prev, was_draft = got
        row = dict(prev)
        explicit = {}
        for k, v in fields.items():
            if k in _NO_PAGE_FIELDS:
                continue
            if k in spec["types"]:
                if spec.get("ref") and k == spec["ref"][0]:
                    v = self._resolve(v, tmap)
                row[k] = explicit[k] = _coerce(kind, k, v)
            else:
                row[k] = v
        if not spec["data"]:
            _finalize_master(kind, row)
            self._check_unique(c, kind, row, own_id=rid)
            self._update_row(c, kind, rid, row, False)
        else:
            self._snapshot_fields(c, kind, row, explicit, prev)
            draft = not _row_complete(kind, row)
            if not draft and "receipt_no" in spec["cols"] and not row.get("receiptNo"):
                row["receiptNo"] = self._assign_receipt(c)
            self._update_row(c, kind, rid, row, draft)
        touched[(kind, rid_s)] = True

    def apply_ops(self, ops) -> dict:
        """POST /api/ops: ONE SQLite transaction; STATE changes only if the whole batch succeeds."""
        if not isinstance(ops, list):
            raise StoreError("ops must be a list.")
        t0 = time.time()
        with _state_lock:
            if self.conn is None or self.state is None:
                raise StoreError("not set up")
            c = self.conn
            touched, renum, tmap, new_ids = {}, set(), {}, {}
            c.execute("BEGIN IMMEDIATE")
            try:
                for i, op in enumerate(ops):
                    try:
                        self._do_op(c, op, tmap, touched, renum, new_ids)
                    except StoreError as err:
                        raise StoreError(str(err), i)
                self._bump_txn(c)
                c.execute("COMMIT")
            except BaseException:
                try:
                    c.execute("ROLLBACK")
                except sqlite3.Error:
                    pass
                raise
            reply = self._refresh_after_commit(touched, renum)
            reply["ids"] = new_ids
            self.dirty = True
            self._after_commit_txn()
        schedule_excel_write()
        self.maybe_backup()
        slow_log("ops", time.time() - t0)
        return reply

    def _refresh_after_commit(self, touched: dict, renum: set) -> dict:
        """Bring STATE / DRAFTS in line with the committed DB rows (only the touched ones)."""
        c = self.conn
        kinds = set()
        rows_out = {k: {} for k in _DATA_KINDS}
        for key in touched:
            if key == "settings":
                continue
            kind, rid = key
            kinds.add(kind)
            if kind in renum:
                continue
            got = self._fetch(c, kind, int(rid))
            if got is None:
                self.idx[kind].pop(rid, None)
                if kind in _DATA_KINDS:
                    self.is_draft[kind].discard(rid)
            else:
                d, draft = got
                self.idx[kind][rid] = d
                if kind in _DATA_KINDS:
                    (self.is_draft[kind].add if draft else self.is_draft[kind].discard)(rid)
        for kind in renum:  # positions of every row changed: reload that table
            self.idx[kind] = {}
            if kind in _DATA_KINDS:
                self.is_draft[kind] = set()
            for r in c.execute(f"SELECT * FROM {KINDS[kind]['table']} ORDER BY pos, id"):
                d, draft = self._row_dict(kind, r)
                self.idx[kind][d["id"]] = d
                if draft:
                    self.is_draft[kind].add(d["id"])
        for kind in kinds:
            self._rebuild(kind)
        if "settings" in touched or any(k in _DATA_KINDS and k in kinds for k in kinds):
            st = self._read_settings(c)
            if st is not None:
                self.state["settings"] = st
        self.state["updatedAt"] = now_iso()
        if "orders" in kinds or "poojas" in kinds:
            self.clashes = self._compute_clashes()
        reply = {"ok": True, "rows": {}, "masters": {}, "settings": self.state["settings"],
                 "clashes": dict(self.clashes), "meta": public_meta()}
        for key in touched:
            if key == "settings":
                continue
            kind, rid = key
            if kind in _DATA_KINDS and rid in self.idx[kind]:
                row = dict(self.idx[kind][rid], draft=rid in self.is_draft[kind])
                reply["rows"].setdefault(kind, {})[rid] = row
        for kind in kinds:
            if kind in _MASTER_KINDS:
                reply["masters"][kind] = list(self.state[kind])
        return reply

    # ---- whole-state replace (PUT /api/state, create, import, combine) ---------
    def replace_all(self, state: dict, keep_drafts: bool = False) -> dict:
        """Replace everything in ONE transaction. Rows flagged "draft": true become drafts. Numeric string ids
        (1..9999999999) are kept, anything else gets a fresh integer id and references are remapped.
        Returns {kind: {old id: new id}} for ids that changed. STATE / DRAFTS are rebuilt from the DB."""
        t0 = time.time()
        with _state_lock:
            c = self.ensure_open()
            reserved = {k: {int(i) for i in self.is_draft[k]} for k in _DATA_KINDS} if keep_drafts else {}
            c.execute("BEGIN IMMEDIATE")
            try:
                idmap = self._write_state(c, state, keep_drafts, reserved)
                self._bump_txn(c)
                c.execute("COMMIT")
            except BaseException:
                try:
                    c.execute("ROLLBACK")
                except sqlite3.Error:
                    pass
                raise
            self.load_state()
            self.dirty = True
            self._after_commit_txn()
        schedule_excel_write()
        slow_log("replace_all", time.time() - t0)
        return idmap

    def _write_state(self, c, state: dict, keep_drafts: bool, reserved: dict, progress=None,
                     renumber: bool = False) -> dict:
        idmap = {}
        for kind in _MASTER_KINDS + (() if keep_drafts else _DATA_KINDS):
            c.execute(f"DELETE FROM {KINDS[kind]['table']}")
        if keep_drafts:
            for kind in _DATA_KINDS:
                c.execute(f"DELETE FROM {KINDS[kind]['table']} WHERE draft=0")
        for k in [r[0] for r in c.execute("SELECT key FROM settings")]:
            if k not in _META_KEYS:
                c.execute("DELETE FROM settings WHERE key=?", (k,))
        remap = {}
        for kind in _MASTER_KINDS:
            remap[kind] = self._insert_many(c, kind, state.get(kind) or [], set(), idmap, progress, renumber)
        refkinds = {"orders": ("poojas", "poojaId"), "expenses": ("expenseItems", "itemId"),
                    "donations": ("donationTypes", "typeId")}
        for kind in _DATA_KINDS:
            mk, rk = refkinds[kind]
            rows = []
            for r in state.get(kind) or []:
                r = dict(r)
                r[rk] = remap[mk].get(as_str(r.get(rk)), as_str(r.get(rk)))
                rows.append(r)
            self._insert_many(c, kind, rows, reserved.get(kind, set()), idmap, progress, renumber)
        settings = dict(seed_state()["settings"])
        settings.update(state.get("settings") or {})
        for k, v in settings.items():
            c.execute("INSERT OR REPLACE INTO settings(key, value) VALUES(?,?)", (k, _jdump(v)))
        # Dynamic-pages layer: stored as JSON blobs in the settings table (migration-safe).
        for key in ("accounts", "paymentMethods", "pages", "rows"):
            if key in state:
                c.execute("INSERT OR REPLACE INTO settings(key, value) VALUES(?,?)", (key, _jdump(state[key])))
        if self._meta_get(c, "schema") is None:
            c.execute("INSERT OR REPLACE INTO settings(key, value) VALUES('schema', ?)", (_jdump(SCHEMA_VERSION),))
        return idmap

    def _insert_many(self, c, kind, rows, reserved, idmap, progress, renumber=False) -> dict:
        """Insert rows in sheet order (pos = position). Returns {old id: new id string}."""
        spec = KINDS[kind]
        used = set(reserved)
        plan = []
        for n, r in enumerate(rows):
            sid = as_str(r.get("id"))
            if renumber:
                plan.append(n + 1)
            elif _is_small_id(sid) and int(sid) not in used:
                used.add(int(sid))
                plan.append(int(sid))
            else:
                plan.append(None)
        if self._hook:
            self._hook(f"before:{kind}")
        out = {}
        for fixed_pass in (True, False):  # explicit ids first, so auto ids can never collide with them
            for n, r in enumerate(rows):
                if (plan[n] is not None) != fixed_pass:
                    continue
                clean = dict(spec["defaults"])
                for k, v in r.items():
                    if k in spec["types"]:
                        clean[k] = _coerce(kind, k, v)
                    elif k not in ("id", "pos", "draft"):
                        clean[k] = v
                draft = bool(r.get("draft")) and spec["data"]
                rid = self._insert_row(c, kind, clean, draft, float(n + 1), plan[n])
                old = as_str(r.get("id"))
                out[old] = str(rid)
                if old != str(rid):
                    idmap.setdefault(kind, {})[old] = str(rid)
                if progress:
                    progress()
                if self._hook and n == len(rows) // 2:
                    self._hook(f"mid:{kind}")
        if self._hook:
            self._hook(f"after:{kind}")
        return out

    # ---- apply a master's name / price to existing entries (POST /api/apply) -----
    def apply_master(self, kind: str, master_id: str, date_from: str, date_to: str, overwrite: bool,
                     dry_run: bool) -> dict:
        """The HTTP route's work: dry run, or backup + ONE transaction around apply_to_existing (agent SNAP)."""
        mkind, rkind, _ref = _STORE_APPLY_KINDS[kind]
        t0 = time.time()
        with _state_lock:
            if self.state is None:
                raise StoreError("not set up")
            if as_str(master_id) not in self.idx[mkind]:
                raise StoreError("Item not found.")
            if dry_run:
                changed, skipped = _apply_to_existing(self.state, kind, as_str(master_id), date_from, date_to,
                                                      bool(overwrite), False)
                return self._apply_reply(changed, skipped, True, rkind)
        self.backup_now("before-apply")
        with _state_lock:
            work = dict(self.state)
            work[rkind] = [dict(r) for r in self.state[rkind]]
            changed, skipped = _apply_to_existing(work, kind, as_str(master_id), date_from, date_to,
                                                  bool(overwrite), True)
            byid = {r["id"]: r for r in work[rkind]}
            final = {}
            for r in changed:
                base = dict(byid.get(r["id"], r))
                if byid.get(r["id"]) is not r:
                    base.update(r)
                final[r["id"]] = base
            c = self.conn
            c.execute("BEGIN IMMEDIATE")
            try:
                for rid, row in final.items():
                    self._update_row(c, rkind, int(rid), row, False)
                self._bump_txn(c)
                c.execute("COMMIT")
            except BaseException:
                try:
                    c.execute("ROLLBACK")
                except sqlite3.Error:
                    pass
                raise
            reply = self._refresh_after_commit({(rkind, rid): True for rid in final}, set())
            self.clashes = self._compute_clashes()
            self.dirty = True
            self._after_commit_txn()
            out = self._apply_reply(list(final.values()), skipped, False, rkind)
            out["rows"] = reply["rows"]
            out["clashes"] = dict(self.clashes)
        schedule_excel_write()
        slow_log("apply", time.time() - t0)
        return out

    def _apply_reply(self, changed, skipped, dry, rkind) -> dict:
        sample = [{"id": r.get("id"), "date": r.get("date"),
                   "name": r.get("name") or r.get("person") or "", "amount": r.get("amount")}
                  for r in list(changed)[:10]]
        return {"ok": True, "count": len(changed), "skipped": skipped, "changes": sample,
                "clashes": dict(self.clashes), "dryRun": dry}

    # ---- startup / migration (contract section 5) ------------------------------
    def _sources(self) -> list:
        out = []
        if (self.root / "operating.xlsx").exists():
            out.append("excel")      # excel first (the user may have edited it), then the JSON copy
        if (self.root / "state.json").exists():
            out.append("json")
        return out

    def _db_status(self) -> str:
        """'missing' | 'empty' (no schema meta) | 'corrupt' | 'ready'."""
        if not self.path.exists():
            return "missing"
        try:
            c = sqlite3.connect(str(self.path))
            try:
                row = c.execute("SELECT value FROM settings WHERE key='schema'").fetchone()
            finally:
                c.close()
        except sqlite3.Error as exc:
            return "empty" if "no such table" in str(exc) else "corrupt"
        return "ready" if row else "empty"

    def _cleanup_temp(self) -> None:
        tmp = self.root / "temple.db.migrating"
        for suffix in ("", "-wal", "-shm", "-journal"):
            try:
                Path(str(tmp) + suffix).unlink()
            except OSError:
                pass

    def _quarantine_db(self) -> None:
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        for suffix in ("", "-wal", "-shm"):
            p = Path(str(self.path) + suffix)
            if p.exists():
                try:
                    p.replace(Path(str(self.path) + f".corrupt_{stamp}" + suffix))
                except OSError:
                    pass

    def needs_migration(self) -> bool:
        status = self._db_status()
        if status == "ready":
            return False
        if status == "corrupt":
            self._quarantine_db()   # kept next to the data, never deleted
        return bool(self._sources())

    def start(self, background: bool = True) -> None:
        """Called by main() before the window opens: load the DB, or migrate in a background thread."""
        self._cleanup_temp()
        if self.needs_migration():
            _upg(upgrading=True, phase="starting", done=0, total=0, error="", source=self._sources()[0],
                 message="Upgrading your data...")
            if background:
                self.thread = threading.Thread(target=self._migrate_thread, daemon=True)
                self.thread.start()
            else:
                self._migrate_thread()
        elif self._db_status() == "ready":
            self._open_existing()

    def _open_existing(self) -> None:
        with _state_lock:
            if self.conn is None:
                self.conn = self._connect()
                self._create_schema(self.conn)
            self.load_state(purge_empty_drafts=True)

    def migrate_if_needed(self) -> bool:
        """Migrate temple.db from operating.xlsx / state.json when it is missing or empty. True if it migrated.
        Raises MigrationFailed (old files untouched) when no source could be converted and verified."""
        self._cleanup_temp()
        if not self.needs_migration():
            return False
        self._migrate()
        return True

    def _migrate_thread(self) -> None:
        try:
            self.migrate_if_needed()
            self._open_existing()
            schedule_excel_write()
            _upg(upgrading=False, phase="done", message="Upgrade complete.", error="")
        except BaseException as exc:  # a fatal message for the page; the old files are untouched
            log_line(f"migration failed: {exc}")
            _upg(upgrading=False, phase="failed", error=str(exc) or "Upgrade failed.",
                 message="Your data could not be upgraded.")

    def _keep_row_order(self, state: dict) -> dict:
        """Workbooks from 1.0.x / 1.1.x list rows by date. state.json (when still
        there) remembers the order the books were built in: use it ONLY to order rows whose ids exist in both
        (no rows are added or changed); anything only in the Excel follows in its Excel order."""
        try:
            with (self.root / "state.json").open(encoding="utf-8") as f:
                old = json.load(f)
        except Exception:
            return state
        for kind in ("orders", "expenses", "donations"):
            rank = {as_str(r.get("id")): i for i, r in enumerate(old.get(kind) or []) if isinstance(r, dict)}
            if not rank:
                continue
            inf = len(rank)
            state[kind] = sorted(state.get(kind) or [], key=lambda r: rank.get(as_str(r.get("id")), inf))
        return state

    def _load_source(self, source: str) -> dict:
        if source == "excel":
            return self._keep_row_order(parse_workbook(self.root / "operating.xlsx"))
        with (self.root / "state.json").open(encoding="utf-8") as f:
            state = normalize_state(json.load(f))
        ensure_donation_types(state)
        return state

    def _migrate(self) -> str:
        t0 = time.time()
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        _upg(upgrading=True, phase="backup", message="Backing up your existing files...")
        folder = self.backups / f"pre-sqlite_{stamp}"
        try:
            folder.mkdir(parents=True, exist_ok=True)
            for name in ("operating.xlsx", "state.json"):
                if (self.root / name).exists():
                    shutil.copy2(self.root / name, folder / name)
        except OSError as exc:
            raise MigrationFailed(f"Could not back up your files before the upgrade: {exc}")
        errors = []
        for source in self._sources():
            try:
                _upg(source=source, phase="reading", done=0, total=0,
                     message="Reading your " + ("Excel workbook" if source == "excel" else "saved data") + "...")
                src = self._load_source(source)
                self._build_and_install(src, source)
                slow_log("migration", time.time() - t0)
                return source
            except Exception as exc:
                self._cleanup_temp()
                errors.append(f"{source}: {exc}")
                log_line(f"migration from {source} failed: {exc}")
        raise MigrationFailed("Your data could not be upgraded (your old files are untouched). " + "; ".join(errors))

    def _build_and_install(self, src: dict, source: str) -> None:
        state = _snapshot_fill(src)
        total = sum(len(state.get(k) or []) for k in KINDS)
        _upg(phase="converting", total=total, done=0, message="Converting your records...")
        tmp = self.root / "temple.db.migrating"
        self._cleanup_temp()
        counter = {"n": 0}

        def progress():
            counter["n"] += 1
            if counter["n"] % 100 == 0 or counter["n"] == total:
                _upg(done=counter["n"])
        c = self._connect(tmp, wal=False)
        try:
            self._create_schema(c)
            c.execute("BEGIN IMMEDIATE")
            _upg(phase="writing", message="Writing the new database...")
            self._write_state(c, state, False, {}, progress, renumber=True)
            c.execute("INSERT OR REPLACE INTO settings(key, value) VALUES('migrated_from', ?)", (_jdump(source),))
            c.execute("INSERT OR REPLACE INTO settings(key, value) VALUES('migrated_at', ?)", (_jdump(now_iso()),))
            for k, v in (("last_txn_id", 1), ("last_txn_time", now_iso())):
                c.execute("INSERT OR REPLACE INTO settings(key, value) VALUES(?, ?)", (k, _jdump(v)))
            c.execute("COMMIT")
            _upg(done=total, phase="verifying", message="Checking every record...")
            self._verify(c, state)
        finally:
            c.close()
        _upg(phase="finishing", message="Finishing up...")
        if self.path.exists():     # an empty / unusable DB from an earlier run: its side files must not outlive it
            for suffix in ("-wal", "-shm", "-journal"):
                try:
                    Path(str(self.path) + suffix).unlink()
                except OSError:
                    pass
        os.replace(tmp, self.path)
        # The verified database is the only live copy now. state.json would only mislead an old version, and
        # both old files were already copied untouched into backups/pre-sqlite_<time>/.
        try:
            (self.root / "state.json").unlink()
        except OSError:
            pass

    @staticmethod
    def _verify(c, state: dict) -> None:
        def fail(what):
            raise MigrationFailed(f"verification failed: {what}")
        for kind, spec in KINDS.items():
            rows = state.get(kind) or []
            t = spec["table"]
            n = c.execute(f"SELECT COUNT(*) FROM {t}").fetchone()[0]
            if n != len(rows):
                fail(f"{kind} count {n} != {len(rows)}")
            if "amount" in spec["types"]:
                got = c.execute(f"SELECT COALESCE(SUM(amount),0) FROM {t}").fetchone()[0]
                want = sum(as_float(r.get("amount")) for r in rows)
                if abs(got - want) > 0.005:
                    fail(f"{kind} amount sum {got} != {want}")
            if spec["data"]:
                ref = spec["ref"]
                master = {"orders": "poojas", "expenses": "expense_items", "donations": "donation_types"}[kind]
                mids = {as_str(m.get("id")) for m in state.get(_REF_MASTER[kind]) or []}
                want = sum(1 for r in rows if as_str(r.get(ref[0])) in mids)
                got = c.execute(f"SELECT COUNT(*) FROM {t} WHERE {ref[1]} IN (SELECT CAST(id AS TEXT) FROM {master})"
                                ).fetchone()[0]
                if got != want:
                    fail(f"{kind} references {got} != {want}")
        want = sorted(int(r.get("receiptNo") or 0) for k in ("orders", "donations") for r in state.get(k) or []
                      if int(r.get("receiptNo") or 0))
        got = sorted(r[0] for t in ("orders", "donations")
                     for r in c.execute(f"SELECT receipt_no FROM {t} WHERE receipt_no<>0"))
        if got != want:
            fail("receipt numbers differ")
        nxt = c.execute("SELECT value FROM settings WHERE key='nextReceipt'").fetchone()
        if nxt is None or json.loads(nxt[0]) != int((state.get("settings") or {}).get("nextReceipt") or 1):
            fail("nextReceipt differs")
        if c.execute("PRAGMA integrity_check").fetchone()[0] != "ok":
            fail("integrity_check")

    # ---- backups -----------------------------------------------------------------
    def backup_now(self, tag=None):
        """SQLite backup API copy of the live DB into data/backups. tag None = rolling temple_<ts>.db (keep 5)."""
        with _state_lock:
            if self.conn is None:
                return None
            self.dirty = False
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        base = f"{tag or 'temple'}_{stamp}"
        dest, n = self.backups / f"{base}.db", 1
        while dest.exists():
            dest = self.backups / f"{base}_{n}.db"
            n += 1
        part = dest.with_name(dest.name + ".part")
        src = sqlite3.connect(str(self.path))
        dst = sqlite3.connect(str(part))
        try:
            src.backup(dst)
        finally:
            dst.close()
            src.close()
        os.replace(part, dest)
        if tag is None:
            files = sorted(f for f in self.backups.glob("temple_*.db") if re.fullmatch(r"temple_\d{8}_\d{6}(_\d+)?\.db", f.name))
            for old in files[:-BACKUP_KEEP]:
                try:
                    old.unlink()
                except OSError:
                    pass
        return dest.name

    def maybe_backup(self) -> None:
        """Rolling backup at most every BACKUP_INTERVAL seconds while editing (runs in a thread)."""
        now = time.time()
        with _state_lock:
            if now - self._last_backup < BACKUP_INTERVAL or (self._backup_thread and self._backup_thread.is_alive()):
                return
            self._last_backup = now

            def run():
                try:
                    self.backup_now()
                except Exception as exc:
                    log_line(f"backup failed: {exc}")
            self._backup_thread = threading.Thread(target=run, daemon=True)
            self._backup_thread.start()


class MigrationFailed(Exception):
    pass


def page_state():
    """STATE for the page (drafts included), or plain STATE when no Store drives it."""
    if STORE is not None and STORE.state is not None and STORE.state is STATE:
        return STORE.page_state()
    return STATE


def _daily_excel_copy(path: Path) -> None:
    """First workbook of each day is also kept as data/backups/operating_YYYYMMDD.xlsx (30 days)."""
    try:
        folder = data_dir() / "backups"
        folder.mkdir(exist_ok=True)
        dest = folder / f"operating_{datetime.now().strftime('%Y%m%d')}.xlsx"
        if not dest.exists():
            shutil.copyfile(path, dest)
        cutoff = (datetime.now() - timedelta(days=DAILY_EXCEL_KEEP_DAYS)).strftime("%Y%m%d")
        for f in folder.glob("operating_*.xlsx"):
            m = re.fullmatch(r"operating_(\d{8})\.xlsx", f.name)
            if m and m.group(1) < cutoff:
                f.unlink()
    except OSError:
        pass


def _final_flush() -> None:
    """Window close / Quit: rebuild the Excel reference copy if it is stale, one last DB backup. Never raises."""
    global _excel_timer, _excel_armed
    try:
        if _excel_timer:
            _excel_timer.cancel()
        _excel_armed = False
        if STATE is not None and (STORE is None or STORE.excel_stale()):
            write_operating_excel()
    except Exception:
        pass
    try:
        if STORE is not None and STORE.dirty:
            STORE.backup_now()
        if STORE is not None:
            STORE.close()
    except Exception as exc:
        log_line(f"final flush: {exc}")


def _clash_error(state: dict):
    """The 'already booked' message for the first booking clash, or None (Export / Combine refuse on it)."""
    partners = clash_partners(state)
    if not partners:
        return None
    for o in state["orders"]:
        other = partners.get(o["id"])
        if other:
            pooja = find_pooja(state, o.get("poojaId"))
            pname = (as_str(o.get("poojaName")) or (item_label(pooja, lang_of(state)) if pooja else "")) or "Pooja"
            return (f"{pname} is already booked for that period by "
                    f"{person_label(other.get('name'), lang_of(state)) or 'another devotee'}.")
    return None




# ===== END SQLITE STORE (1.2.0) =====

# --- HTTP ------------------------------------------------------------------

class Handler(BaseHTTPRequestHandler):
    def log_message(self, fmt, *args):
        sys.stderr.write("%s - %s\n" % (self.address_string(), fmt % args))

    def _cors(self):
        self.send_header("Cache-Control", "no-store")
        self.send_header("Access-Control-Allow-Origin", "*")

    def _bytes(self, data: bytes, content_type: str, code=200, filename=None):
        self.send_response(code)
        self.send_header("Content-Type", content_type)
        self._cors()
        if filename:
            self.send_header("Content-Disposition", f'attachment; filename="{filename}"')
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def _json(self, obj, code=200):
        data = json.dumps(obj, ensure_ascii=False).encode("utf-8")
        self._bytes(data, "application/json; charset=utf-8", code)

    def _read_json(self):
        n = int(self.headers.get("Content-Length") or 0)
        return json.loads(self.rfile.read(n).decode("utf-8") or "{}")

    def do_OPTIONS(self):
        self.send_response(204)
        self._cors()
        self.send_header("Access-Control-Allow-Methods", "GET,POST,PUT,OPTIONS")
        self.send_header("Access-Control-Allow-Headers", "Content-Type")
        self.end_headers()

    def _upgrading(self) -> bool:
        """While the SQLite migration runs every other /api/* answers 503 {"upgrading": true}."""
        if upgrade_status()["upgrading"]:
            self._json({"upgrading": True}, 503)
            return True
        return False

    def _need_license(self) -> bool:
        if license_is_valid():
            return False
        self._json({"error": "Activation required."}, 403)
        return True

    def do_GET(self):
        parsed = urlparse(self.path)
        path = unquote(parsed.path)
        if path in ("/", "/index.html"):
            return self._serve_file(web_dir() / "index.html", "text/html; charset=utf-8")
        if path == "/styles.css":
            return self._serve_file(web_dir() / "styles.css", "text/css; charset=utf-8")
        if path == "/app.js":
            return self._serve_file(web_dir() / "app.js", "application/javascript; charset=utf-8")
        if path == "/api/bootstrap":
            up = upgrade_status()
            with _state_lock:
                ready = STATE is not None and not up["upgrading"]
                return self._json({
                    "activated": license_is_valid(),
                    "deviceId": device_id(),
                    "licence": licence_info(),
                    "version": APP_VERSION,
                    "setup": not ready and not up["upgrading"] and not up["error"],
                    "state": page_state() if ready and license_is_valid() else None,
                    "meta": public_meta(),
                    "pivots": pivot_payload(STATE) if ready and license_is_valid() else None,
                    "upgrading": up["upgrading"],
                    "upgrade": {"phase": up["phase"], "done": up["done"], "total": up["total"],
                                "message": up["message"], "error": up["error"]},
                })
        if path == "/api/upgrade-status":
            return self._json(upgrade_status())
        if self._upgrading():
            return
        if self._need_license():
            return
        if path == "/api/state":
            if STATE is None:
                return self._json({"error": "not set up"}, 400)
            with _state_lock:
                st = page_state()
                clashes = dict(STORE.clashes) if STORE is not None else {}
                pivots = pivot_payload(STATE)
            return self._json({"state": st, "meta": public_meta(), "clashes": clashes, "pivots": pivots})
        if path == "/api/export":
            return self._export()
        self.send_error(404)

    def _serve_file(self, path: Path, ctype: str):
        if not path.exists():
            return self.send_error(404)
        data = path.read_bytes()
        self._bytes(data, ctype)

    def _export(self):
        if STATE is None:
            return self._json({"error": "not set up"}, 400)
        t0 = time.time()
        with _state_lock:
            clash = _clash_error(STATE)
            if clash:
                return self._json({"error": clash}, 400)
            txn = STORE.txn_id if STORE is not None else None
            # Nothing changed since the last export (same transaction and same sheet layout):
            # hand out that file, no rebuild. A layout change must not reuse the old file.
            layout = "4"
            if STORE is not None and txn is not None:
                last = Store._meta_get(STORE.conn, "last_export_txn_id")
                fname = Store._meta_get(STORE.conn, "last_export_file")
                old_layout = Store._meta_get(STORE.conn, "last_export_layout")
                cached = data_dir() / "exports" / as_str(fname) if fname else None
                if last == txn and old_layout == layout and cached is not None and cached.is_file():
                    slow_log("export-cached", time.time() - t0)
                    return self._bytes(cached.read_bytes(),
                                       "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                       filename=cached.name)
            state = state_for_export(STATE)
        wb = build_workbook(state, for_export=True)
        raw = save_xlsx_bytes(wb, lang_of(state))
        slow_log("export", time.time() - t0)
        name = f"Temple_Export_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        dest = data_dir() / "exports" / name
        dest.write_bytes(raw)
        if STORE is not None and txn is not None:
            STORE._meta_put(last_export_txn_id=txn, last_export_file=name, last_export_layout="4")
        self._bytes(raw, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    filename=name)

    def do_PUT(self):
        parsed = urlparse(self.path)
        if parsed.path.startswith("/api/") and self._upgrading():
            return
        if self._need_license():
            return
        if parsed.path != "/api/state":
            return self.send_error(404)
        if STATE is None or STORE is None:
            return self._json({"error": "not set up"}, 400)
        try:
            body = self._read_json()
        except ValueError:
            return self._json({"error": "Bad JSON."}, 400)
        raw_state = body.get("state") or body
        fresh = {as_str(o.get("id")) for o in (raw_state.get("orders") or []) + (raw_state.get("donations") or [])
                 if isinstance(o, dict) and not o.get("receiptNo")}
        incoming = normalize_state(raw_state)
        # Rows the page still marks "draft": true are placeholders: they are stored as drafts, are not validated
        # and never get a receipt number.
        check = dict(incoming)
        for k in ("orders", "donations", "expenses"):
            check[k] = [r for r in incoming[k] if not r.get("draft")]
        err = validate_orders(check)
        if err:
            return self._json({"error": err}, 400)
        assign_receipts(check)  # sets receiptNo on the very row dicts of `incoming`, nextReceipt on its settings
        try:
            idmap = STORE.replace_all(incoming)
        except Exception as exc:
            return self._json({"error": f"Could not save: {exc}"}, 500)
        ids_all = {}
        for m in idmap.values():
            ids_all.update(m)
        back = {new: old for old, new in ids_all.items()}
        with _state_lock:
            st = STATE
            return self._json({
                "ok": True,
                "meta": public_meta(),
                "settings": st["settings"],
                "poojas": st["poojas"],
                "expenseItems": st["expenseItems"],
                "donationTypes": st["donationTypes"],
                "ids": ids_all,
                "state": page_state(),
                "pivots": pivot_payload(st),
                "receipts": {o["id"]: o["receiptNo"] for o in income_rows(st) if back.get(o["id"], o["id"]) in fresh},
            })

    def do_POST(self):
        path = urlparse(self.path).path
        if path == "/api/activate":
            body = self._read_json()
            key = as_str(body.get("key")).strip()
            try:
                verify_licence(key)
            except LicenceError as err:
                return self._json({"error": err.message, "code": err.code}, 400)
            save_license(key)
            return self._json({"ok": True, "activated": True, "deviceId": device_hash(), "licence": licence_info()})
        if path not in ("/api/quit", "/api/focus") and path.startswith("/api/") and self._upgrading():
            return
        if path not in ("/api/quit", "/api/focus") and self._need_license():
            return
        if path == "/api/ops":
            if STATE is None or STORE is None:
                return self._json({"error": "not set up"}, 400)
            try:
                body = self._read_json()
                reply = STORE.apply_ops(body.get("ops") if isinstance(body, dict) else None)
            except StoreError as err:
                return self._json({"error": str(err), "op": err.op}, 400)
            except ValueError:
                return self._json({"error": "Bad JSON."}, 400)
            except Exception as exc:
                log_line(f"ops failed: {exc}")
                return self._json({"error": f"Could not save: {exc}"}, 500)
            return self._json(reply)
        if path == "/api/apply":
            if STATE is None or STORE is None:
                return self._json({"error": "not set up"}, 400)
            try:
                body = self._read_json()
            except ValueError:
                return self._json({"error": "Bad JSON."}, 400)
            kind = as_str(body.get("kind"))
            df, dt = as_str(body.get("dateFrom"))[:10], as_str(body.get("dateTo"))[:10]
            if kind not in _STORE_APPLY_KINDS:
                return self._json({"error": "Unknown kind."}, 400)
            for d in (df, dt):
                try:
                    datetime.strptime(d, "%Y-%m-%d")
                except ValueError:
                    return self._json({"error": "Choose a valid date range."}, 400)
            if df > dt:
                return self._json({"error": "The From date is after the To date."}, 400)
            try:
                return self._json(STORE.apply_master(kind, as_str(body.get("id")), df, dt,
                                                     bool(body.get("overwriteOverridden")),
                                                     body.get("dryRun", True) not in (False, "false", 0)))
            except StoreError as err:
                return self._json({"error": str(err)}, 400)
            except Exception as exc:
                log_line(f"apply failed: {exc}")
                return self._json({"error": f"Could not apply: {exc}"}, 500)
        if path in ("/api/create", "/api/create-replace"):
            if path == "/api/create" and STATE is not None:
                return self._json({"error": "Already set up. Use Open another Excel or confirm replace."}, 400)
            try:
                if STATE is not None:
                    take_backup("before-replace")
                STORE.replace_all(seed_state())
            except Exception as exc:
                return self._json({"error": f"Could not save: {exc}"}, 500)
            return self._json({"ok": True, "state": page_state(), "meta": public_meta(), "pivots": pivot_payload(STATE)})
        if path in ("/api/import", "/api/open-another"):
            try:
                _, data = parse_multipart(self)
            except Exception as exc:
                return self._json({"error": str(exc)}, 400)
            tmp = data_dir() / "_upload.xlsx"
            tmp.write_bytes(data)
            try:
                parsed = parse_workbook(tmp)
            except Exception as exc:
                tmp.unlink(missing_ok=True)
                return self._json({"error": str(exc)}, 400)
            tmp.unlink(missing_ok=True)
            assign_receipts(parsed)
            try:
                if STATE is not None:
                    take_backup("before-open")
                STORE.replace_all(parsed)
            except Exception as exc:
                return self._json({"error": f"Could not save: {exc}"}, 500)
            return self._json({"ok": True, "state": page_state(), "meta": public_meta(), "pivots": pivot_payload(STATE)})
        if path == "/api/combine":
            try:
                _, data = parse_multipart(self)
            except Exception as exc:
                return self._json({"error": str(exc)}, 400)
            if STATE is None or STORE is None:
                return self._json({"error": "not set up"}, 400)
            tmp = data_dir() / "_combine.xlsx"
            tmp.write_bytes(data)
            t0 = time.time()
            try:
                with _state_lock:
                    try:
                        other = parse_workbook(tmp)
                    except Exception as exc:
                        return self._json({"ok": False, "incompatible": [
                            {"check": "Excel file", "here": "", "other": str(exc)}]})
                    problems = combine_problems(STATE, other)
                    here_clash = _clash_error(STATE)
                    if here_clash:
                        problems.insert(0, {"check": "Booking clash", "here": here_clash, "other": ""})
                    if problems:
                        return self._json({"ok": False, "incompatible": problems})
                    merged, summary = merge_states(STATE, other)
                    err = validate_orders(merged)
                    if err:
                        return self._json({"ok": False, "incompatible": [
                            {"check": "Validation", "here": "", "other": err}]})
                    # one transaction (rolled back on any failure); the backup copy is taken first
                    try:
                        backup = take_backup("before-combine")
                        STORE.replace_all(merged, keep_drafts=True)
                    except Exception as exc:
                        log_line(f"combine failed: {exc}")
                        return self._json({"error": f"Combine failed, nothing was changed: {exc}"}, 500)
            finally:
                tmp.unlink(missing_ok=True)
            slow_log("combine", time.time() - t0)
            return self._json({"ok": True, "state": page_state(), "meta": public_meta(),
                               "pivots": pivot_payload(STATE), "summary": summary, "backup": backup})
        if path == "/api/backup":
            if not operating_path().exists():
                return self._json({"error": "No operating Excel yet"}, 400)
            name = f"operating_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
            dest = data_dir() / "backups" / name
            dest.write_bytes(operating_path().read_bytes())
            return self._json({"ok": True, "file": name})
        if path == "/api/print-excel":
            try:
                spec = self._read_json()
                raw = print_workbook_bytes(spec if isinstance(spec, dict) else {})
            except Exception as exc:
                return self._json({"error": f"Could not build the Excel file: {exc}"}, 400)
            spec = spec if isinstance(spec, dict) else {}
            name = f"Temple_{re.sub(r'[^A-Za-z0-9]+', '_', as_str(spec.get('sheet')) or 'Print').strip('_') or 'Print'}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
            try:  # app-window mode saves a copy of this file from data/exports through a save dialog
                out = data_dir() / "exports"
                out.mkdir(parents=True, exist_ok=True)
                (out / name).write_bytes(raw)
            except OSError:
                pass
            return self._bytes(raw, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", filename=name)
        if path == "/api/save-excel":
            write_operating_excel()
            return self._json({"ok": not _excel_error, "meta": public_meta(), "error": _excel_error})
        if path == "/api/quit":
            self._json({"ok": True})
            threading.Timer(0.4, lambda: (_final_flush(), _shutdown())).start()
            return
        if path == "/api/focus":  # a second launch asks the running window to come to the front
            _focus_window()
            return self._json({"ok": True})
        self.send_error(404)


def _shutdown():
    global _httpd
    if _httpd:
        threading.Thread(target=_httpd.shutdown, daemon=True).start()
    os._exit(0)


def _chrome_app() -> str:
    for p in (
        Path("/Applications/Google Chrome.app"),
        Path.home() / "Applications" / "Google Chrome.app",
    ):
        if p.is_dir():
            return str(p)
    return ""


def open_browser():
    if os.environ.get("TEMPLE_NO_BROWSER") == "1":
        return
    try:
        if sys.platform == "darwin":
            chrome = _chrome_app()
            if chrome:
                subprocess.run(["open", "-a", chrome, URL], check=False)
            else:
                subprocess.run(["open", URL], check=False)
            return
        webbrowser.open(URL)
    except Exception:
        try:
            webbrowser.open(URL)
        except Exception:
            pass


def configure_stdio():
    """Windowed Mac apps have stdout/stderr = None; print() would crash on launch."""
    if sys.stdout is not None and sys.stderr is not None:
        return
    logf = None
    for path in (
        app_dir() / "temple.log",
        Path.home() / "Library" / "Logs" / "temple-accounts.log",
    ):
        try:
            path.parent.mkdir(parents=True, exist_ok=True)
            logf = path.open("a", encoding="utf-8", buffering=1)
            break
        except OSError:
            continue
    if logf is None:
        logf = open(os.devnull, "w")
    if sys.stdout is None:
        sys.stdout = logf
    if sys.stderr is None:
        sys.stderr = logf


_window = None  # the native pywebview window, when running in app-window mode


def _focus_window():
    w = _window
    if w is None:
        return
    try:
        w.restore()
        w.show()
        w.on_top = True
        w.on_top = False
    except Exception:
        pass


def _use_bundled_webview() -> None:
    """The Linux .deb ships its own pywebview in ./vendor: prefer it over an old distro package."""
    vendor = Path(__file__).resolve().parent / "vendor"
    if vendor.is_dir() and str(vendor) not in sys.path:
        sys.path.insert(0, str(vendor))


def native_window_wanted() -> bool:
    """App-window mode needs pywebview. TEMPLE_BROWSER=1 / TEMPLE_NO_BROWSER=1 keep the old browser behaviour."""
    if os.environ.get("TEMPLE_NO_BROWSER") == "1" or os.environ.get("TEMPLE_BROWSER") == "1":
        return False
    _use_bundled_webview()
    if getattr(sys, "frozen", False) or Path(__file__).resolve().parent == Path("/usr/lib/temple-accounts"):
        return True  # installed builds always use the window (no browser fallback)
    try:
        import webview  # noqa: F401
        return True
    except Exception:
        return False


class NativeApi:
    """Methods the page can call through window.pywebview.api (only exists in app-window mode)."""

    def save_copy(self, name):
        """Offer a Save dialog for a file that /api/export already wrote into data/exports."""
        import webview
        src = data_dir() / "exports" / Path(str(name)).name
        if not src.is_file():
            return False
        kind = getattr(getattr(webview, "FileDialog", None), "SAVE", None) or getattr(webview, "SAVE_DIALOG")
        dest = _window.create_file_dialog(kind, directory=str(Path.home() / "Documents"), save_filename=src.name)
        if not dest:
            return False
        dest = dest[0] if isinstance(dest, (list, tuple)) else dest
        shutil.copyfile(src, dest)
        return True

    def open_url(self, url):
        if str(url).startswith("https://"):
            webbrowser.open(str(url))
            return True
        return False


def show_fatal(message: str) -> None:
    """Tell the user why the app is quitting, with whatever dialog the platform has."""
    print(message, flush=True)
    try:
        if sys.platform == "win32":
            import ctypes
            ctypes.windll.user32.MessageBoxW(0, message, "Temple Accounts", 0x10)
        elif sys.platform == "darwin":
            subprocess.run(["osascript", "-e", 'display dialog %s buttons {"OK"} with title "Temple Accounts" with icon stop'
                            % json.dumps(message)], check=False)
        else:
            for tool in (["zenity", "--error", "--text", message], ["kdialog", "--error", message], ["xmessage", message]):
                if shutil.which(tool[0]):
                    subprocess.run(tool, check=False)
                    break
    except Exception:
        pass


def run_native_window() -> bool:
    """Show the app in its own window; closing it quits the app. Returns False if the window could not start
    (then the caller falls back to the browser)."""
    global _window
    try:
        import webview
        _window = webview.create_window("Temple Accounts", URL, width=1360, height=900, min_size=(1000, 650),
                                        js_api=NativeApi())
        close_state = {"started": False, "done": False}

        def _graceful_close():
            """Runs off the UI thread: the window must stay responsive while pending edits are saved."""
            threading.Timer(12.0, lambda: os._exit(0)).start()  # watchdog: never leave a zombie process
            try:
                try:
                    _window.hide()  # looks instant to the user; the process quits right after
                except Exception:
                    pass
                try:
                    _window.evaluate_js("window.__templeFlush && window.__templeFlush()")
                    time.sleep(0.8)
                except Exception:
                    pass
                _final_flush()  # Excel reference copy if stale + last DB backup (this thread, not the UI thread)
            except Exception:
                pass
            close_state["done"] = True
            try:
                _window.destroy()
            except Exception:
                pass
            _shutdown()

        def _closing(*a):
            # Called on the UI thread: it must return at once. evaluate_js or a slow save here would
            # deadlock / freeze the window ("Not responding"), so cancel this close and finish it in a thread.
            if close_state["done"]:
                return True
            if not close_state["started"]:
                close_state["started"] = True
                threading.Thread(target=_graceful_close, daemon=True).start()
            return False

        ev = getattr(_window, "events", None) or _window
        ev.closing += _closing
        ev.closed += lambda *a: _shutdown()
        kw = {}
        if sys.platform == "win32":
            kw["gui"] = "edgechromium"  # never fall back to the old Internet Explorer engine
        webview.start(**kw)  # blocks until the window is closed
        return True
    except Exception:
        import traceback
        traceback.print_exc()
        _window = None
        return False


def main():
    global STORE, _httpd
    sys.setswitchinterval(0.0005)  # background workbook builds must not starve the window's UI thread
    configure_stdio()
    try:
        os.chdir(app_dir())
    except OSError:
        pass
    data_dir()
    TCPServer.allow_reuse_address = False
    native = native_window_wanted()
    try:
        _httpd = ThreadingHTTPServer((HOST, PORT), Handler)
    except OSError:
        if native:
            try:
                import urllib.request
                urllib.request.urlopen(urllib.request.Request(URL + "/api/focus", data=b"{}", method="POST"), timeout=2).read()
            except Exception:
                pass
            print("Already running - brought its window to the front", flush=True)
            return
        open_browser()
        print(f"Already running — opened {URL}", flush=True)
        time.sleep(1.2)
        return
    print(f"Temple Accounts at {URL}", flush=True)
    # 1.2.0 (only once we own the port, so a second launch never touches the data): load data/temple.db, or
    # migrate from operating.xlsx / state.json in a background thread. The window opens at once and shows
    # "Upgrading your data..." (progress: /api/upgrade-status).
    STORE = Store()
    STORE.start(background=True)
    if native:
        threading.Thread(target=_httpd.serve_forever, daemon=True).start()
        if run_native_window():
            return
        # No window means nothing the user can close to stop the app, so do not keep a hidden server alive.
        show_fatal(
            "Temple Accounts could not open its window.\n\n"
            "Windows: install the free Microsoft Edge WebView2 Runtime (https://go.microsoft.com/fwlink/p/?LinkId=2124703).\n"
            "Linux: sudo apt install python3-gi gir1.2-webkit2-4.1\n\n"
            "Details are in temple.log.")
        _shutdown()
        return
    threading.Timer(0.3, open_browser).start()
    try:
        _httpd.serve_forever()
    except KeyboardInterrupt:
        _shutdown()


def handle_cli() -> bool:
    args = sys.argv[1:]
    if args and args[0] == "--device-id":
        configure_stdio()
        print(device_hash(), flush=True)
        return True
    return False


if __name__ == "__main__":
    configure_stdio()
    if handle_cli():
        sys.exit(0)
    try:
        main()
    except Exception:
        configure_stdio()
        import traceback
        traceback.print_exc()
        raise
