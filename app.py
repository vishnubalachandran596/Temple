#!/usr/bin/env python3
"""Temple Accounts — local server, JSON source of truth, live Excel."""

from __future__ import annotations

import base64
import hashlib
import hmac
import json
import os
import re
import shutil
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


APP_VERSION = "1.1.0"  # keep identical to the VERSION file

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
        out[d] = {
            "cash": float(v.get("cash") or 0),
            "bank": float(v.get("bank") or 0),
        }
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
    return s


def load_state_from_disk() -> dict | None:
    p = state_path()
    if p.exists():
        with p.open(encoding="utf-8") as f:
            return normalize_state(json.load(f))
    if operating_path().exists():
        return parse_workbook(operating_path())
    return None


def write_json_unlocked():
    p = state_path()
    tmp = p.with_suffix(".tmp")
    STATE["updatedAt"] = now_iso()
    with tmp.open("w", encoding="utf-8") as f:
        json.dump(STATE, f, ensure_ascii=False, separators=(",", ":"))
    tmp.replace(p)


def save_state(schedule_excel: bool = True):
    with _state_lock:
        write_json_unlocked()
    if schedule_excel:
        schedule_excel_write()


def schedule_excel_write():
    global _excel_timer, _excel_busy
    with _state_lock:
        _excel_busy = True
        if _excel_timer:
            _excel_timer.cancel()
        # Debounced: typing a row triggers many saves; build the workbook once things go quiet.
        _excel_timer = threading.Timer(1.5, write_operating_excel)
        _excel_timer.daemon = True
        _excel_timer.start()


def write_operating_excel():
    global _last_excel_write, _excel_error, _excel_busy
    with _excel_write_lock:
        with _state_lock:
            state = deepcopy(STATE)
            _excel_busy = False  # edits made from here on re-arm the timer
        try:
            data_dir()
            path = operating_path()
            wb = build_workbook(state)
            tmp = path.with_suffix(".tmp.xlsx")
            tmp.write_bytes(save_xlsx_bytes(wb, lang_of(state)))
            with _state_lock:  # a focus-time reload must never see the new file before we know its mtime
                tmp.replace(path)
                _last_excel_write = path.stat().st_mtime
            _excel_error = ""
        except PermissionError:
            _excel_error = "Close operating.xlsx in Excel, then click Save."
        except Exception as exc:
            _excel_error = f"Could not write Excel: {exc}"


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


def maybe_reload_excel() -> bool:
    """If operating.xlsx is newer than our last write, parse it into STATE."""
    global STATE, _last_excel_write
    if _excel_busy or _excel_write_lock.locked():
        return False  # our own write is pending or running; the file is not an outside edit
    path = operating_path()
    if not path.exists():
        return False
    mtime = path.stat().st_mtime
    if mtime <= _last_excel_write + 0.05:
        return False
    try:
        parsed = parse_workbook(path)
    except Exception:
        return False
    with _state_lock:
        parsed = keep_live_excel_from_overwriting_ui(parsed, STATE)
        STATE = parsed
        write_json_unlocked()
    _last_excel_write = mtime
    schedule_excel_write()
    return True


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
            return "Each donation needs date and payment mode."
    for e in state["expenses"]:
        has_any = e.get("person") or e.get("remarks")
        if has_any and not row_complete("expenses", e):
            return "Each expense needs date, item, person and remarks."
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
    """A row is complete (not a draft) per contract section 2."""
    if kind == "orders":
        return bool(row.get("date") and row.get("poojaId") and row.get("paymentMode"))
    if kind == "donations":
        return bool(row.get("date") and row.get("paymentMode"))
    if kind == "expenses":
        return bool(row.get("date") and row.get("itemId") and row.get("person") and row.get("remarks"))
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


def is_bank_mode(mode: str) -> bool:
    return (mode or "") != "Cash"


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


def month_flow(state: dict, ym: str) -> tuple[float, float, float, float, float, float]:
    cash_in = cash_out = bank_in = bank_out = 0.0
    income = expense = 0.0
    for o in income_rows(state):
        if (o.get("date") or "")[:7] != ym:
            continue
        amt = float(o.get("amount") or 0)
        income += amt
        if is_bank_mode(o.get("paymentMode")):
            bank_in += amt
        else:
            cash_in += amt
    for e in state["expenses"]:
        if (e.get("date") or "")[:7] != ym:
            continue
        amt = float(e.get("amount") or 0)
        expense += amt
        if is_bank_mode(e.get("paymentMode")):
            bank_out += amt
        else:
            cash_out += amt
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
    for o in income_rows(state):
        d = (o.get("date") or "")[:10]
        if len(d) < 10 or d < d_from or d >= d_to:
            continue
        amt = float(o.get("amount") or 0)
        if is_bank_mode(o.get("paymentMode")):
            bank += amt
        else:
            cash += amt
    for e in state["expenses"]:
        d = (e.get("date") or "")[:10]
        if len(d) < 10 or d < d_from or d >= d_to:
            continue
        amt = float(e.get("amount") or 0)
        if is_bank_mode(e.get("paymentMode")):
            bank -= amt
        else:
            cash -= amt
    return cash, bank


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
    cash_in = cash_out = bank_in = bank_out = 0.0
    income = expense = 0.0
    st = state["settings"]
    for o in income_rows(state):
        d = (o.get("date") or "")[:10]
        if len(d) < 10 or d[:7] != ym or not in_period(d, st):
            continue
        amt = float(o.get("amount") or 0)
        income += amt
        if is_bank_mode(o.get("paymentMode")):
            bank_in += amt
        else:
            cash_in += amt
    for e in state["expenses"]:
        d = (e.get("date") or "")[:10]
        if len(d) < 10 or d[:7] != ym or not in_period(d, st):
            continue
        amt = float(e.get("amount") or 0)
        expense += amt
        if is_bank_mode(e.get("paymentMode")):
            bank_out += amt
        else:
            cash_out += amt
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
    for rows in (income_rows(state), state["expenses"]):
        for r in rows:
            d = (r.get("date") or "")[:10]
            if len(d) >= 10 and in_period(d, state["settings"]) and d[:7] > last:
                last = d[:7]
    return month_range(df[:7], min(last, dt[:7]) if dt else last)


def period_boxes(state: dict) -> dict:
    df, _dt = period_dates(state["settings"])
    c, b = opening_at(state, df)
    cash_in = cash_out = bank_in = bank_out = income = expense = 0.0
    st = state["settings"]
    for o in income_rows(state):
        if not in_period(o.get("date"), st):
            continue
        amt = float(o.get("amount") or 0)
        income += amt
        if is_bank_mode(o.get("paymentMode")):
            bank_in += amt
        else:
            cash_in += amt
    for e in state["expenses"]:
        if not in_period(e.get("date"), st):
            continue
        amt = float(e.get("amount") or 0)
        expense += amt
        if is_bank_mode(e.get("paymentMode")):
            bank_out += amt
        else:
            cash_out += amt
    return {
        "openingCash": c, "openingBank": b, "openingTotal": c + b,
        "income": income, "expense": expense,
        "closingCash": c + cash_in - cash_out,
        "closingBank": b + bank_in - bank_out,
        "closingTotal": c + cash_in - cash_out + b + bank_in - bank_out,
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
    note_gen = xl("AUTO-GENERATED. Do not edit this sheet. Edit Settings, Poojas, ExpenseItems, DonationTypes, Orders, Donations, Expenses only.", lang)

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
        table(bk.sheet("Poojas"), ["id", "name", "frequency", "price", "variable", "duplicatesAllowed"],
              [[p.get("id"), item_label(p, lang), pooja_freq(p), p.get("price"),
                int(bool(p.get("variable"))), int(bool(p.get("duplicatesAllowed")))] for p in poojas])
        table(bk.sheet("ExpenseItems"), ["id", "name", "price", "variable"],
              [[e.get("id"), item_label(e, lang), e.get("price"), int(bool(e.get("variable")))] for e in items])
        table(bk.sheet("DonationTypes"), ["id", "name"], [[t.get("id"), item_label(t, lang)] for t in dtypes])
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
    o_head = ["id", "date", "receiptNo", "poojaId", "poojaName", "periodStart", "periodEnd", "amount", "name",
              "nakshathra", "paymentMode", "refNumber", "nameMl", "Year", "Month", "Weekday", "FinancialYear",
              "CashOrBank", "Count", "poojaNameEn", "poojaNameMl", "frequency"]
    o_rows = []
    for o in sorted_orders:
        d = o.get("date") or ""
        y, ym, wd, fy = day_parts(d)
        o_rows.append([o.get("id"), d, o.get("receiptNo"), o.get("poojaId"), row_pooja_label(o, state, lang),
                       o.get("periodStart"), o.get("periodEnd"), o.get("amount"),
                       person_view(o.get("name"), o.get("nameMl"), lang),
                       vocab_label(o.get("nakshathra") or "", NAKSH_ML, lang),
                       vocab_label(o.get("paymentMode") or "Cash", PAY_ML, lang), o.get("refNumber"),
                       o.get("nameMl") or "", y, ym, wd, fy, "Bank" if is_bank_mode(o.get("paymentMode")) else "Cash", 1,
                       *_snapshot_names("orders", o, state), row_frequency(o, state)])
    sh = bk.sheet("Orders")
    table(sh, o_head, o_rows)
    sh.table = ("OrdersData", "A1:%s%d" % (col_letter(len(o_head)), 1 + max(len(o_rows), 1)), o_head)
    sh.autofilter = ""

    d_head = ["id", "date", "receiptNo", "typeId", "typeName", "amount", "name", "nakshathra", "paymentMode", "refNumber", "remarks",
              "nameMl", "Year", "Month", "Weekday", "FinancialYear", "CashOrBank", "Count", "typeNameEn", "typeNameMl"]
    d_rows = []
    for dn in sorted_donations:
        d = dn.get("date") or ""
        y, ym, wd, fy = day_parts(d)
        d_rows.append([dn.get("id"), d, dn.get("receiptNo"), dn.get("typeId"), row_type_label(dn, state, lang), dn.get("amount"),
                       person_view(dn.get("name"), dn.get("nameMl"), lang),
                       vocab_label(dn.get("nakshathra") or "", NAKSH_ML, lang),
                       vocab_label(dn.get("paymentMode") or "Cash", PAY_ML, lang), dn.get("refNumber"),
                       dn.get("remarks"), dn.get("nameMl") or "", y, ym, wd, fy,
                       "Bank" if is_bank_mode(dn.get("paymentMode")) else "Cash", 1,
                       *_snapshot_names("donations", dn, state)])
    sh = bk.sheet("Donations")
    table(sh, d_head, d_rows)
    sh.table = ("DonationsData", "A1:%s%d" % (col_letter(len(d_head)), 1 + max(len(d_rows), 1)), d_head)
    sh.autofilter = ""

    e_head = ["id", "date", "itemId", "itemName", "amount", "person", "remarks", "paymentMode", "personMl",
              "Year", "Month", "Weekday", "FinancialYear", "CashOrBank", "Count", "itemNameEn", "itemNameMl"]
    e_rows = []
    for e in sorted_expenses:
        d = e.get("date") or ""
        y, ym, wd, fy = day_parts(d)
        e_rows.append([e.get("id"), d, e.get("itemId"), row_item_label(e, state, lang), e.get("amount"),
                       person_view(e.get("person"), e.get("personMl"), lang), e.get("remarks"),
                       vocab_label(e.get("paymentMode") or "Cash", PAY_ML, lang), e.get("personMl") or "",
                       y, ym, wd, fy, "Bank" if is_bank_mode(e.get("paymentMode")) else "Cash", 1,
                       *_snapshot_names("expenses", e, state)])
    sh = bk.sheet("Expenses")
    table(sh, e_head, e_rows)
    sh.table = ("ExpensesData", "A1:%s%d" % (col_letter(len(e_head)), 1 + max(len(e_rows), 1)), e_head)
    sh.autofilter = ""

    # Transactions: one row per order (income) and expense, the source of the Day book pivot.
    t_head = ["Date", "Year", "Month", "Weekday", "FinancialYear", "Type", "Account", "Particular", "Income",
              "Expense", "Net"]
    t_rows = []
    for o in sorted_orders:
        d = o.get("date") or ""
        y, ym, wd, fy = day_parts(d)
        amt = float(o.get("amount") or 0)
        t_rows.append([d, y, ym, wd, fy, "Income", "Bank" if is_bank_mode(o.get("paymentMode")) else "Cash",
                       row_pooja_label(o, state, lang), amt, 0, amt])
    for dn in sorted_donations:
        d = dn.get("date") or ""
        y, ym, wd, fy = day_parts(d)
        amt = float(dn.get("amount") or 0)
        t_rows.append([d, y, ym, wd, fy, "Income", "Bank" if is_bank_mode(dn.get("paymentMode")) else "Cash",
                       donation_particular(row_type_label(dn, state, lang), lang), amt, 0, amt])
    for e in sorted_expenses:
        d = e.get("date") or ""
        y, ym, wd, fy = day_parts(d)
        amt = float(e.get("amount") or 0)
        t_rows.append([d, y, ym, wd, fy, "Expense", "Bank" if is_bank_mode(e.get("paymentMode")) else "Cash",
                       row_item_label(e, state, lang), 0, amt, -amt])
    t_rows.sort(key=lambda r: r[0])
    sh = bk.sheet("Transactions")
    table(sh, t_head, t_rows)
    sh.table = ("TransactionsData", "A1:%s%d" % (col_letter(len(t_head)), 1 + max(len(t_rows), 1)), t_head)
    sh.autofilter = ""

    # Pivots: three real Excel PivotTables over the three tables. Year > Month > Date rows expand
    # and collapse (day, month and year level); the filters above each pivot narrow it further.
    sh = bk.sheet("Pivots")
    oc, ob = opening_at(state, state["settings"].get("dateFrom") or fy_start)
    sh.row(1, [xl("Excel PivotTables. Click + beside a year or month to open its days; use the filters above each table. Data > Refresh All after editing the data sheets.", lang)],
           styles=[s_note])
    sh.row(2, [xl("Opening cash", lang), oc, xl("Opening bank", lang), ob],
           styles=[st("box"), st("box", fmt="money"), st("box"), st("box", fmt="money")])
    for c, w in ((1, 24), (2, 16), (3, 12), (4, 12), (5, 3), (6, 24), (7, 16), (8, 12), (9, 3),
                 (10, 24), (11, 16), (12, 16), (13, 16), (14, 3), (15, 24), (16, 16), (17, 12)):
        sh.widths[c] = w
    hix = lambda heads, name: heads.index(name)
    sh.pivots.append({
        "name": "OrdersPivot", "source": "OrdersData", "headers": o_head, "col": 1, "top": 4,
        "rows": [hix(o_head, "Year"), hix(o_head, "Month"), hix(o_head, "date")],
        "pages": [hix(o_head, "poojaName"), hix(o_head, "CashOrBank"), hix(o_head, "FinancialYear")],
        "datas": [(hix(o_head, "amount"), "Income", 4), (hix(o_head, "Count"), "Orders", 3)]})
    sh.pivots.append({
        "name": "ExpensesPivot", "source": "ExpensesData", "headers": e_head, "col": 6, "top": 4,
        "rows": [hix(e_head, "Year"), hix(e_head, "Month"), hix(e_head, "date")],
        "pages": [hix(e_head, "itemName"), hix(e_head, "CashOrBank"), hix(e_head, "FinancialYear")],
        "datas": [(hix(e_head, "amount"), "Expenses", 4), (hix(e_head, "Count"), "Entries", 3)]})
    sh.pivots.append({
        "name": "DonationsPivot", "source": "DonationsData", "headers": d_head, "col": 15, "top": 4,
        "rows": [hix(d_head, "Year"), hix(d_head, "Month"), hix(d_head, "date")],
        "pages": [hix(d_head, "typeName"), hix(d_head, "CashOrBank"), hix(d_head, "FinancialYear")],
        "datas": [(hix(d_head, "amount"), "Donations", 4), (hix(d_head, "Count"), "Count", 3)]})
    sh.pivots.append({
        "name": "DayBookPivot", "source": "TransactionsData", "headers": t_head, "col": 10, "top": 4,
        "rows": [hix(t_head, "Year"), hix(t_head, "Month"), hix(t_head, "Date")],
        "pages": [hix(t_head, "Account"), hix(t_head, "Weekday"), hix(t_head, "FinancialYear")],
        "datas": [(hix(t_head, "Income"), "Income total", 4), (hix(t_head, "Expense"), "Expense total", 4),
                  (hix(t_head, "Net"), "Net", 4)]})
    return bk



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
        pay = parse_vocab(as_str(row.get("paymentMode")) or "Cash", PAY_EN, PAYMENT_MODES, "Cash")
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
                "paymentMode": parse_vocab(as_str(row.get("paymentMode")) or "Cash", PAY_EN, PAYMENT_MODES, "Cash"),
                "refNumber": as_str(row.get("refNumber")),
                "remarks": as_str(row.get("remarks")),
                "nameMl": as_str(row.get("nameMl")),
                "typeId": as_str(row.get("typeId")) or type_by_name.get(as_str(row.get("typeName")), ""),
            })
    expense_rows = sheet_maps(wb["Expenses"]) if "Expenses" in names else []
    if "Expenses" in names:
        for row in expense_rows:
            pay = parse_vocab(as_str(row.get("paymentMode")) or "Cash", PAY_EN, PAYMENT_MODES, "Cash")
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
    return normalize_state(state)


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
    return {
        "excelError": _excel_error,
        "lastSaved": STATE.get("updatedAt") if STATE else "",
        "version": APP_VERSION,
        "nakshathras": NAKSHATHRAS,
        "paymentModes": PAYMENT_MODES,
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
    return out


# --- Combine Data -------------------------------------------------------------

def take_backup(tag: str) -> list:
    """Write a timestamped copy of the current books (Excel + JSON) into data/backups."""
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
            with _state_lock:
                ready = STATE is not None
                return self._json({
                    "activated": license_is_valid(),
                    "deviceId": device_id(),
                    "licence": licence_info(),
                    "version": APP_VERSION,
                    "setup": not ready,
                    "state": STATE if ready and license_is_valid() else None,
                    "meta": public_meta(),
                })
        if self._need_license():
            return
        if path == "/api/state":
            if STATE is None:
                return self._json({"error": "not set up"}, 400)
            maybe_reload_excel()
            with _state_lock:
                return self._json({"state": STATE, "meta": public_meta()})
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
        with _state_lock:
            state = state_for_export(STATE)
        wb = build_workbook(state, for_export=True)
        raw = save_xlsx_bytes(wb, lang_of(state))
        name = f"Temple_Export_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
        dest = data_dir() / "exports" / name
        dest.write_bytes(raw)
        self._bytes(raw, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    filename=name)

    def do_PUT(self):
        global STATE
        if self._need_license():
            return
        parsed = urlparse(self.path)
        if parsed.path != "/api/state":
            return self.send_error(404)
        if STATE is None:
            return self._json({"error": "not set up"}, 400)
        body = self._read_json()
        raw_state = body.get("state") or body
        fresh = {as_str(o.get("id")) for o in (raw_state.get("orders") or []) + (raw_state.get("donations") or [])
                 if isinstance(o, dict) and not o.get("receiptNo")}
        incoming = normalize_state(raw_state)
        err = validate_orders(incoming)
        if err:
            return self._json({"error": err}, 400)
        assign_receipts(incoming)
        with _state_lock:
            STATE = incoming
            write_json_unlocked()
        schedule_excel_write()
        # Lean reply: the browser already holds every row, so send back only what the
        # server decided (new receipt numbers, the sorted pooja / item lists, settings).
        return self._json({
            "ok": True,
            "meta": public_meta(),
            "settings": incoming["settings"],
            "poojas": incoming["poojas"],
            "expenseItems": incoming["expenseItems"],
            "donationTypes": incoming["donationTypes"],
            "receipts": {o["id"]: o["receiptNo"] for o in income_rows(incoming) if o["id"] in fresh},
        })

    def do_POST(self):
        global STATE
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
        if path not in ("/api/quit", "/api/focus") and self._need_license():
            return
        if path == "/api/create":
            if STATE is not None:
                return self._json({"error": "Already set up. Use Open another Excel or confirm replace."}, 400)
            with _state_lock:
                STATE = seed_state()
                write_json_unlocked()
            write_operating_excel()
            return self._json({"ok": True, "state": STATE, "meta": public_meta()})
        if path == "/api/create-replace":
            with _state_lock:
                STATE = seed_state()
                write_json_unlocked()
            write_operating_excel()
            return self._json({"ok": True, "state": STATE, "meta": public_meta()})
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
            err = validate_orders(parsed)
            if err:
                # still accept import but keep data; uniqueness can be fixed in UI
                pass
            assign_receipts(parsed)
            with _state_lock:
                STATE = parsed
                write_json_unlocked()
            write_operating_excel()
            return self._json({"ok": True, "state": STATE, "meta": public_meta()})
        if path == "/api/combine":
            try:
                _, data = parse_multipart(self)
            except Exception as exc:
                return self._json({"error": str(exc)}, 400)
            if STATE is None:
                return self._json({"error": "not set up"}, 400)
            tmp = data_dir() / "_combine.xlsx"
            tmp.write_bytes(data)
            try:
                with _state_lock:
                    write_json_unlocked()  # save the current state first
                    try:
                        other = parse_workbook(tmp)
                    except Exception as exc:
                        return self._json({"ok": False, "incompatible": [
                            {"check": "Excel file", "here": "", "other": str(exc)}]})
                    problems = combine_problems(STATE, other)
                    if problems:
                        return self._json({"ok": False, "incompatible": problems})
                    backup = take_backup("before-combine")
                    merged, summary = merge_states(STATE, other)
                    err = validate_orders(merged)
                    if err:
                        return self._json({"ok": False, "incompatible": [
                            {"check": "Validation", "here": "", "other": err}]})
                    STATE = merged
                    write_json_unlocked()
            finally:
                tmp.unlink(missing_ok=True)
            schedule_excel_write()
            return self._json({"ok": True, "state": STATE, "meta": public_meta(),
                               "summary": summary, "backup": backup})
        if path == "/api/backup":
            if not operating_path().exists():
                return self._json({"error": "No operating Excel yet"}, 400)
            name = f"operating_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
            dest = data_dir() / "backups" / name
            dest.write_bytes(operating_path().read_bytes())
            return self._json({"ok": True, "file": name})
        if path == "/api/save-excel":
            write_operating_excel()
            return self._json({"ok": not _excel_error, "meta": public_meta(), "error": _excel_error})
        if path == "/api/reload-excel":
            changed = maybe_reload_excel()
            with _state_lock:
                if not changed:
                    return self._json({"changed": False, "meta": public_meta()})
                return self._json({"changed": True, "state": STATE, "meta": public_meta()})
        if path == "/api/quit":
            self._json({"ok": True})
            threading.Timer(0.4, _shutdown).start()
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
                if STATE is not None:
                    write_operating_excel()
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
    global STATE, _httpd, _last_excel_write
    sys.setswitchinterval(0.0005)  # background workbook builds must not starve the window's UI thread
    configure_stdio()
    try:
        os.chdir(app_dir())
    except OSError:
        pass
    data_dir()
    STATE = load_state_from_disk()
    if STATE is not None:
        save_state(schedule_excel=True)
        if operating_path().exists():
            _last_excel_write = operating_path().stat().st_mtime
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
