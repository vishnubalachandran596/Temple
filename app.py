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
from datetime import datetime, timedelta
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from io import BytesIO
from pathlib import Path
from socketserver import TCPServer
from urllib.parse import unquote, urlparse

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.writer.theme import theme_xml

HOST = "127.0.0.1"
PORT = 8765
URL = f"http://{HOST}:{PORT}"


APP_VERSION = "1.0.0"  # keep identical to the VERSION file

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
    "AUTO-GENERATED. Do not edit this sheet. Edit Settings, Poojas, ExpenseItems, Orders, Expenses only.":
        "തനിയെ തയ്യാറാക്കിയ ഷീറ്റ്. ഇത് തിരുത്തരുത്. തിരുത്തേണ്ടത്: Settings, Poojas, ExpenseItems, Orders, Expenses.",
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


def person_stored(s: str) -> str:
    s = (s or "").strip()
    if not s:
        return ""
    if is_ml_text(s):
        return transliterate_en(s)
    return s


def person_label(s: str, lang: str) -> str:
    s = (s or "").strip()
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
    return NAME_ML.get(en) or en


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

EDITABLE_SHEETS = {"Settings", "Poojas", "ExpenseItems", "Orders", "Expenses"}

_state_lock = threading.RLock()
_excel_timer = None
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
        Path.home() / "Library" / "Application Support" / "TempleAccounts",
    ]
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


def normalize_device_id(raw: str) -> str:
    hex_only = re.sub(r"[^0-9a-fA-F]", "", raw or "").lower()
    if len(hex_only) == 12:
        return ":".join(hex_only[i:i + 2] for i in range(0, 12, 2))
    return (raw or "").strip().lower()


def device_id() -> str:
    node = uuid.getnode()
    return ":".join(f"{(node >> ele) & 0xff:02x}" for ele in range(40, -1, -8))


def _unlock_pw() -> str:
    return bytes((
        86, 105, 115, 104, 110, 117, 84, 101, 109, 112, 108, 101,
        65, 112, 112, 57, 57, 54, 49, 85, 110, 108, 111, 99, 107,
    )).decode("ascii")


def _unlock_plain(dev: str, with_version: bool = False) -> bytes:
    text = normalize_device_id(dev) + _unlock_pw()
    if with_version:
        text += APP_VERSION
    return text.encode("utf-8")


def mint_activation_key(dev: str, secret: str | None = None) -> str:
    """Base64(device ID + unlock key). Same string you paste into a Base64 encoder."""
    phrase = (secret or "").strip() or _unlock_pw()
    return base64.b64encode((normalize_device_id(dev) + phrase).encode("utf-8")).decode("ascii")


def _b64_bytes(entered: str) -> bytes:
    compact = "".join((entered or "").split())
    if not compact:
        return b""
    pad = "=" * ((4 - len(compact) % 4) % 4)
    try:
        return base64.b64decode(compact + pad)
    except Exception:
        return b""


def _bytes_eq(a: bytes, b: bytes) -> bool:
    return hmac.compare_digest(hashlib.sha256(a).digest(), hashlib.sha256(b).digest())


def activation_ok(key: str) -> bool:
    live = device_id()
    got = _b64_bytes(key)
    if not got:
        return False
    plain = _unlock_plain(live, False)
    with_ver = _unlock_plain(live, True)
    material = (_unlock_pw() + APP_VERSION).encode("utf-8")
    hmac_raw = hmac.new(material, live.encode("utf-8"), hashlib.sha256).digest()
    return (
        _bytes_eq(got, plain)
        or _bytes_eq(got, with_ver)
        or _bytes_eq(got, hmac_raw)
    )


def license_is_valid() -> bool:
    path = license_path()
    if not path.exists():
        return False
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except Exception:
        return False
    if (data.get("appVersion") or APP_VERSION) != APP_VERSION:
        return False
    return activation_ok(data.get("key") or "")


def save_license(key: str) -> None:
    data_dir()
    live = device_id()
    payload = {
        "deviceId": live,
        "appVersion": APP_VERSION,
        "key": (key or "").strip(),
        "activatedAt": now_iso(),
    }
    tmp = license_path().with_suffix(".tmp")
    tmp.write_text(json.dumps(payload, indent=2), encoding="utf-8")
    tmp.replace(license_path())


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
        "expenses": [],
        "updatedAt": now_iso(),
    }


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
    for p in s["poojas"]:
        p.setdefault("id", new_id())
        fill_item_ml(p)
        p["frequency"] = p.get("frequency") if p.get("frequency") in FREQUENCIES else "day"
        p["price"] = float(p.get("price") or 0)
        p["variable"] = bool(p.get("variable"))
        p["duplicatesAllowed"] = bool(p.get("duplicatesAllowed", True))
        if p["frequency"] == "one":
            p["duplicatesAllowed"] = True
    for e in s["expenseItems"]:
        e.setdefault("id", new_id())
        fill_item_ml(e)
        e["price"] = float(e.get("price") or 0)
        e["variable"] = bool(e.get("variable", True))
    for o in s["orders"]:
        o.setdefault("id", new_id())
        o["amount"] = float(o.get("amount") or 0)
        o.setdefault("refNumber", "")
        o.setdefault("periodStart", o.get("date") or "")
        o.setdefault("periodEnd", o.get("periodStart") or o.get("date") or "")
        o.setdefault("receiptNo", 0)
        o.setdefault("paymentMode", "Cash")
        o.setdefault("nakshathra", "")
        o.setdefault("name", "")
        o["name"] = person_stored(o.get("name") or "")
    for e in s["expenses"]:
        e.setdefault("id", new_id())
        e["amount"] = float(e.get("amount") or 0)
        e.setdefault("paymentMode", "Cash")
        e.setdefault("person", "")
        e["person"] = person_stored(e.get("person") or "")
        e.setdefault("remarks", "")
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
        json.dump(STATE, f, indent=2, ensure_ascii=False)
    tmp.replace(p)


def save_state(schedule_excel: bool = True):
    with _state_lock:
        write_json_unlocked()
    if schedule_excel:
        schedule_excel_write()


def schedule_excel_write():
    global _excel_timer
    with _state_lock:
        if _excel_timer:
            _excel_timer.cancel()
        _excel_timer = threading.Timer(0.5, write_operating_excel)
        _excel_timer.daemon = True
        _excel_timer.start()


def write_operating_excel():
    global _last_excel_write, _excel_error
    with _state_lock:
        state = deepcopy(STATE)
    try:
        data_dir()
        path = operating_path()
        wb = build_workbook(state)
        tmp = path.with_suffix(".tmp.xlsx")
        tmp.write_bytes(save_xlsx_bytes(wb, lang_of(state)))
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
    start_m = int(fy_start[5:7])
    y, m = int(date_str[:4]), int(date_str[5:7])
    start_y = y if m >= start_m else y - 1
    return f"{start_y}-{str(start_y + 1)[2:]}"


def period_bounds(order: dict, pooja: dict) -> tuple[str, str]:
    freq = pooja.get("frequency") or "day"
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


def find_clash(state: dict, order: dict, exclude_id: str | None = None):
    pooja = find_pooja(state, order.get("poojaId"))
    if not pooja or pooja.get("frequency") == "one" or pooja.get("duplicatesAllowed", True):
        return None
    s, e = period_bounds(order, pooja)
    oid = exclude_id or order.get("id")
    for other in state["orders"]:
        if other.get("id") == oid:
            continue
        if other.get("poojaId") != order.get("poojaId"):
            continue
        os_, oe = period_bounds(other, pooja)
        if dates_overlap(s, e, os_, oe):
            return other
    return None


def validate_orders(state: dict) -> str | None:
    for o in state["orders"]:
        name = (o.get("name") or "").strip()
        nak = (o.get("nakshathra") or "").strip()
        if not name or not nak:
            return "Each order needs a name and nakshathra."
        complete = o.get("date") and o.get("poojaId") and name and nak and o.get("paymentMode")
        if not complete:
            return "Each order needs date, pooja, name, nakshathra and payment mode."
        clash = find_clash(state, o, o.get("id"))
        if clash:
            pooja = find_pooja(state, o.get("poojaId"))
            pname = item_label(pooja, lang_of(state)) if pooja else "Pooja"
            return f"{pname} is already booked for that period by {clash.get('name') or 'another devotee'}."
    for e in state["expenses"]:
        has_any = e.get("person") or e.get("remarks")
        complete = e.get("date") and e.get("itemId") and e.get("person") and e.get("remarks")
        if has_any and not complete:
            return "Each expense needs date, item, person and remarks."
    names = [p.get("name", "").strip().lower() for p in state["poojas"] if p.get("name", "").strip()]
    if len(names) != len(set(names)):
        return "Pooja names must be unique."
    ml_names = [p.get("nameMl", "").strip() for p in state["poojas"] if p.get("nameMl", "").strip()]
    if len(ml_names) != len(set(ml_names)):
        return "Pooja names must be unique."
    enames = [e.get("name", "").strip().lower() for e in state["expenseItems"] if e.get("name", "").strip()]
    if len(enames) != len(set(enames)):
        return "Expense item names must be unique."
    eml = [e.get("nameMl", "").strip() for e in state["expenseItems"] if e.get("nameMl", "").strip()]
    if len(eml) != len(set(eml)):
        return "Expense item names must be unique."
    return None


def assign_receipts(state: dict):
    n = int(state["settings"].get("nextReceipt") or 1)
    for o in state["orders"]:
        if not o.get("receiptNo"):
            o["receiptNo"] = n
            n += 1
    if state["orders"]:
        n = max(n, max(int(o.get("receiptNo") or 0) for o in state["orders"]) + 1)
    state["settings"]["nextReceipt"] = n


def is_bank_mode(mode: str) -> bool:
    return (mode or "") != "Cash"


def months_in_data(state: dict) -> list[str]:
    keys = set()
    for o in state["orders"]:
        if o.get("date"):
            keys.add(o["date"][:7])
    for e in state["expenses"]:
        if e.get("date"):
            keys.add(e["date"][:7])
    fy = (state["settings"].get("fyStart") or default_date_from())[:7]
    keys.add(fy)
    keys.add(datetime.now().strftime("%Y-%m"))
    return sorted(k for k in keys if len(k) == 7)


def years_in_data(state: dict) -> list[str]:
    fy_start = state["settings"].get("fyStart") or default_date_from()
    years = {fy_of(fy_start, fy_start)}
    for o in state["orders"]:
        if o.get("date") and len(o["date"]) >= 7:
            years.add(fy_of(o["date"], fy_start))
    for e in state["expenses"]:
        if e.get("date") and len(e["date"]) >= 7:
            years.add(fy_of(e["date"], fy_start))
    return sorted(years)


def month_flow(state: dict, ym: str) -> tuple[float, float, float, float, float, float]:
    cash_in = cash_out = bank_in = bank_out = 0.0
    income = expense = 0.0
    for o in state["orders"]:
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
    for o in state["orders"]:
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
    for o in state["orders"]:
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


def months_in_period(state: dict) -> list[str]:
    df, dt = period_dates(state["settings"])
    keys = set()
    for o in state["orders"]:
        d = (o.get("date") or "")[:10]
        if in_period(d, state["settings"]):
            keys.add(d[:7])
    for e in state["expenses"]:
        d = (e.get("date") or "")[:10]
        if in_period(d, state["settings"]):
            keys.add(d[:7])
    keys.add(df[:7])
    return sorted(k for k in keys if len(k) == 7 and df[:7] <= k <= dt[:7])


def period_boxes(state: dict) -> dict:
    df, _dt = period_dates(state["settings"])
    c, b = opening_at(state, df)
    cash_in = cash_out = bank_in = bank_out = income = expense = 0.0
    st = state["settings"]
    for o in state["orders"]:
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

thin = Border(
    left=Side(style="thin", color="C9B99A"),
    right=Side(style="thin", color="C9B99A"),
    top=Side(style="thin", color="C9B99A"),
    bottom=Side(style="thin", color="C9B99A"),
)
fill_gold = PatternFill("solid", fgColor=GOLD)
fill_cream = PatternFill("solid", fgColor=CREAM)
fill_green = PatternFill("solid", fgColor=GREEN)
fill_red = PatternFill("solid", fgColor=RED)
fill_head = PatternFill("solid", fgColor=MAROON)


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


def _theme_with_font(xml: str, font: str) -> str:
    def typeface(match: re.Match) -> str:
        return match.group(1) + font + '"'
    xml = re.sub(r'(<a:latin\b[^>]*\btypeface=")[^"]*"', typeface, xml)
    xml = re.sub(r'(<a:ea\b[^>]*\btypeface=")[^"]*"', typeface, xml)
    xml = re.sub(r'(<a:cs\b[^>]*\btypeface=")[^"]*"', typeface, xml)
    xml = re.sub(r'(<a:font script="Mlym"[^>]*\btypeface=")[^"]*"', typeface, xml)
    xml = xml.replace('typeface="Kartika"', f'typeface="{font}"')
    return xml


def excel_theme_xml(lang: str) -> bytes:
    xml = theme_xml
    if lang == "ml":
        xml = _theme_with_font(xml, excel_font_name(lang))
    return xml.encode("utf-8")


def _rewrite_styles_font(payload: bytes, font: str) -> bytes:
    text = payload.decode("utf-8")
    text = re.sub(r'<name val="[^"]*"\s*/>', f'<name val="{font}"/>', text)
    text = re.sub(r'<scheme val="[^"]*"\s*/>', "", text)
    return text.encode("utf-8")


def stamp_xlsx_font(raw: bytes, lang: str) -> bytes:
    if lang != "ml":
        return raw
    font = excel_font_name(lang)
    src = BytesIO(raw)
    out = BytesIO()
    with zipfile.ZipFile(src, "r") as zin, zipfile.ZipFile(out, "w") as zout:
        for info in zin.infolist():
            data = zin.read(info.filename)
            if info.filename.endswith("styles.xml"):
                data = _rewrite_styles_font(data, font)
            elif info.filename.endswith("theme1.xml"):
                data = _theme_with_font(data.decode("utf-8"), font).encode("utf-8")
            copied = zipfile.ZipInfo(filename=info.filename, date_time=info.date_time)
            copied.compress_type = info.compress_type
            copied.external_attr = info.external_attr
            zout.writestr(copied, data)
    return out.getvalue()


def save_xlsx_bytes(wb: Workbook, lang: str) -> bytes:
    buf = BytesIO()
    wb.save(buf)
    return stamp_xlsx_font(buf.getvalue(), lang)


font_title = Font(name="Calibri", bold=True, color=MAROON, size=14, scheme=None)
font_head = Font(name="Calibri", bold=True, color="FFFFFF", size=11, scheme=None)
font_box = Font(name="Calibri", bold=True, size=11, color=MAROON, scheme=None)


def apply_workbook_font(wb: Workbook, lang: str) -> None:
    name = excel_font_name(lang)
    try:
        base = wb._fonts[0]
        base.name = name
        base.scheme = None
        base.family = None
    except Exception:
        pass
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                f = cell.font
                cell.font = Font(
                    name=name,
                    size=f.size or 11,
                    bold=bool(f.bold),
                    italic=bool(f.italic),
                    color=f.color,
                    underline=f.underline,
                    scheme=None,
                )
        if lang == "ml":
            for dim in ws.column_dimensions.values():
                w = dim.width or 12
                dim.width = min(44, max(w * 1.25, 14))


def style_header(ws, row, cols):
    for c in range(1, cols + 1):
        cell = ws.cell(row, c)
        cell.fill = fill_head
        cell.font = font_head
        cell.alignment = Alignment(horizontal="center")
        cell.border = thin


def autosize(ws, max_width=28):
    for col in ws.columns:
        letter = get_column_letter(col[0].column)
        width = 10
        for cell in col:
            if cell.value is not None:
                width = max(width, min(max_width, len(str(cell.value)) + 2))
        ws.column_dimensions[letter].width = width


def write_kv_sheet(ws, mapping: dict, note: str = ""):
    if note:
        ws["A1"] = note
        ws["A1"].font = Font(italic=True, color="666666")
        start = 2
    else:
        start = 1
    ws.cell(start, 1, "Key")
    ws.cell(start, 2, "Value")
    style_header(ws, start, 2)
    r = start + 1
    for k, v in mapping.items():
        ws.cell(r, 1, k)
        if isinstance(v, (dict, list)):
            v = json.dumps(v, ensure_ascii=False)
        ws.cell(r, 2, v)
        r += 1
    autosize(ws)


def write_table(ws, headers, rows, note=None, filterable=False):
    r = 1
    if note:
        ws["A1"] = note
        ws["A1"].font = Font(italic=True, color="666666")
        r = 2
    for i, h in enumerate(headers, 1):
        ws.cell(r, i, h)
    style_header(ws, r, len(headers))
    for row in rows:
        r += 1
        for i, v in enumerate(row, 1):
            cell = ws.cell(r, i, v)
            cell.border = thin
    if filterable and rows is not None:
        last = max(r, (2 if note else 1))
        ref = f"A{2 if note else 1}:{get_column_letter(len(headers))}{last}"
        try:
            ws.auto_filter.ref = ref
        except Exception:
            pass
    autosize(ws)
    ws.freeze_panes = "A{}".format((3 if note else 2))


def write_box(ws, row, title, pairs, fill):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=3)
    c = ws.cell(row, 1, title)
    c.font = font_title
    c.fill = fill
    for i in range(1, 4):
        ws.cell(row, i).fill = fill
        ws.cell(row, i).border = thin
    r = row + 1
    for k, v in pairs:
        ws.cell(r, 1, k).font = font_box
        ws.cell(r, 1).fill = fill
        ws.cell(r, 2, v).fill = fill
        ws.cell(r, 2).number_format = '#,##0.00'
        ws.cell(r, 1).border = thin
        ws.cell(r, 2).border = thin
        r += 1
    return r


def build_workbook(state: dict, for_export: bool = False) -> Workbook:
    wb = Workbook()
    lang = lang_of(state)
    if lang == "ml":
        wb.loaded_theme = excel_theme_xml(lang)
    note_en = "AUTO-GENERATED. Do not edit this sheet. Edit Settings, Poojas, ExpenseItems, Orders, Expenses only."
    note_gen = xl(note_en, lang)

    ws = wb.active
    ws.title = "Settings"
    settings_out = dict(state["settings"])
    settings_out["templeName"] = person_label(settings_out.get("templeName") or "", lang)
    write_kv_sheet(ws, settings_out)

    def pooja_freq(p):
        return vocab_label(p.get("frequency") or "day", FREQ_ML, lang)
    if for_export:
        write_table(
            wb.create_sheet("Poojas"),
            ["id", "name", "frequency", "price", "variable", "duplicatesAllowed"],
            [[p.get("id"), item_label(p, lang), pooja_freq(p), p.get("price"),
              int(bool(p.get("variable"))), int(bool(p.get("duplicatesAllowed")))]
             for p in state["poojas"]],
        )
        write_table(
            wb.create_sheet("ExpenseItems"),
            ["id", "name", "price", "variable"],
            [[e.get("id"), item_label(e, lang), e.get("price"), int(bool(e.get("variable")))]
             for e in state["expenseItems"]],
        )
    else:
        write_table(
            wb.create_sheet("Poojas"),
            ["id", "name", "nameEn", "nameMl", "frequency", "price", "variable", "duplicatesAllowed"],
            [[p.get("id"), item_label(p, lang), p.get("name"), p.get("nameMl"),
              pooja_freq(p), p.get("price"),
              int(bool(p.get("variable"))), int(bool(p.get("duplicatesAllowed")))]
             for p in state["poojas"]],
        )
        write_table(
            wb.create_sheet("ExpenseItems"),
            ["id", "name", "nameEn", "nameMl", "price", "variable"],
            [[e.get("id"), item_label(e, lang), e.get("name"), e.get("nameMl"),
              e.get("price"), int(bool(e.get("variable")))]
             for e in state["expenseItems"]],
        )
    pooja_name = {p["id"]: item_label(p, lang) for p in state["poojas"]}
    item_name = {e["id"]: item_label(e, lang) for e in state["expenseItems"]}
    write_table(
        wb.create_sheet("Orders"),
        ["id", "date", "receiptNo", "poojaId", "poojaName", "periodStart", "periodEnd",
         "amount", "name", "nakshathra", "paymentMode", "refNumber"],
        [[o.get("id"), o.get("date"), o.get("receiptNo"), o.get("poojaId"),
          pooja_name.get(o.get("poojaId"), ""), o.get("periodStart"), o.get("periodEnd"),
          o.get("amount"), person_label(o.get("name") or "", lang),
          vocab_label(o.get("nakshathra") or "", NAKSH_ML, lang),
          vocab_label(o.get("paymentMode") or "Cash", PAY_ML, lang),
          o.get("refNumber")]
         for o in sorted(state["orders"], key=lambda x: (x.get("date") or "", x.get("receiptNo") or 0))],
    )
    write_table(
        wb.create_sheet("Expenses"),
        ["id", "date", "itemId", "itemName", "amount", "person", "remarks", "paymentMode"],
        [[e.get("id"), e.get("date"), e.get("itemId"), item_name.get(e.get("itemId"), ""),
          e.get("amount"), person_label(e.get("person") or "", lang), e.get("remarks"),
          vocab_label(e.get("paymentMode") or "Cash", PAY_ML, lang)]
         for e in sorted(state["expenses"], key=lambda x: x.get("date") or "")],
    )

    months = months_in_data(state)
    pooja_ids = [p["id"] for p in state["poojas"]]
    item_ids = [e["id"] for e in state["expenseItems"]]

    inc_headers = [xl("Pooja", lang)] + [month_label(m, lang) for m in months] + [xl("Total", lang), xl("Count", lang)]
    inc_rows = []
    for p in state["poojas"]:
        row = [item_label(p, lang)]
        total = count = 0
        for ym in months:
            amt = cnt = 0
            for o in state["orders"]:
                if o.get("poojaId") == p["id"] and (o.get("date") or "")[:7] == ym:
                    amt += float(o.get("amount") or 0)
                    cnt += 1
            row.append(amt)
            total += amt
            count += cnt
        row += [total, count]
        inc_rows.append(row)
    write_table(wb.create_sheet("Income_Pivot"), inc_headers, inc_rows, note=note_gen, filterable=True)

    exp_headers = [xl("Expense", lang)] + [month_label(m, lang) for m in months] + [xl("Total", lang), xl("Count", lang)]
    exp_rows = []
    for it in state["expenseItems"]:
        row = [item_label(it, lang)]
        total = count = 0
        for ym in months:
            amt = cnt = 0
            for e in state["expenses"]:
                if e.get("itemId") == it["id"] and (e.get("date") or "")[:7] == ym:
                    amt += float(e.get("amount") or 0)
                    cnt += 1
            row.append(amt)
            total += amt
            count += cnt
        row += [total, count]
        exp_rows.append(row)
    write_table(wb.create_sheet("Expense_Pivot"), exp_headers, exp_rows, note=note_gen, filterable=True)

    fys = years_in_data(state)
    fy_start = state["settings"].get("fyStart") or "2026-04-01"
    yinc_headers = [xl("Pooja", lang)] + fys + [xl("Total", lang), xl("Count", lang)]
    yinc_rows = []
    for p in state["poojas"]:
        row = [item_label(p, lang)]
        total = count = 0
        for fy in fys:
            amt = cnt = 0
            for o in state["orders"]:
                if o.get("poojaId") == p["id"] and o.get("date") and fy_of(o["date"], fy_start) == fy:
                    amt += float(o.get("amount") or 0)
                    cnt += 1
            row.append(amt)
            total += amt
            count += cnt
        row += [total, count]
        yinc_rows.append(row)
    write_table(wb.create_sheet("Income_Year"), yinc_headers, yinc_rows, note=note_gen, filterable=True)

    yexp_headers = [xl("Expense", lang)] + fys + [xl("Total", lang), xl("Count", lang)]
    yexp_rows = []
    for it in state["expenseItems"]:
        row = [item_label(it, lang)]
        total = count = 0
        for fy in fys:
            amt = cnt = 0
            for e in state["expenses"]:
                if e.get("itemId") == it["id"] and e.get("date") and fy_of(e["date"], fy_start) == fy:
                    amt += float(e.get("amount") or 0)
                    cnt += 1
            row.append(amt)
            total += amt
            count += cnt
        row += [total, count]
        yexp_rows.append(row)
    write_table(wb.create_sheet("Expense_Year"), yexp_headers, yexp_rows, note=note_gen, filterable=True)

    # Day book
    dws = wb.create_sheet("DayBook")
    dws["A1"] = note_gen
    dws["A1"].font = Font(italic=True, color="666666")
    headers = [xl(h, lang) for h in
               ["Date", "Particulars", "Cash In", "Cash Out", "Bank In", "Bank Out", "Cash Bal", "Bank Bal"]]
    for i, h in enumerate(headers, 1):
        dws.cell(2, i, h)
    style_header(dws, 2, len(headers))
    fy_ym = (state["settings"].get("fyStart") or "2026-04-01")[:10]
    cash = float(state["settings"].get("openingCash") or 0)
    bank = float(state["settings"].get("openingBank") or 0)
    r = 3
    dws.cell(r, 1, fy_ym)
    dws.cell(r, 2, xl("Opening Balance", lang))
    dws.cell(r, 7, cash).number_format = '#,##0.00'
    dws.cell(r, 8, bank).number_format = '#,##0.00'
    for c in range(1, 9):
        dws.cell(r, c).fill = fill_gold
        dws.cell(r, c).border = thin
    events = []
    for o in state["orders"]:
        events.append((o.get("date") or "", 0, o.get("receiptNo") or 0, "order", o))
    for e in state["expenses"]:
        events.append((e.get("date") or "", 1, 0, "expense", e))
    events.sort(key=lambda x: (x[0], x[1], x[2]))
    for _, _, _, kind, rec in events:
        r += 1
        amt = float(rec.get("amount") or 0)
        bank_mode = is_bank_mode(rec.get("paymentMode"))
        ci = co = bi = bo = 0
        if kind == "order":
            name = pooja_name.get(rec.get("poojaId"), xl("Pooja", lang))
            particular = f"Rt {rec.get('receiptNo') or ''} {name} — {person_label(rec.get('name') or '', lang)}"
            if bank_mode:
                bi = amt
                bank += amt
            else:
                ci = amt
                cash += amt
        else:
            name = item_name.get(rec.get("itemId"), xl("Expense", lang))
            particular = f"{name} — {person_label(rec.get('person') or '', lang)} ({rec.get('remarks') or ''})"
            if bank_mode:
                bo = amt
                bank -= amt
            else:
                co = amt
                cash -= amt
        vals = [rec.get("date"), particular, ci or "", co or "", bi or "", bo or "", cash, bank]
        for i, v in enumerate(vals, 1):
            cell = dws.cell(r, i, v)
            cell.border = thin
            if i >= 3:
                cell.number_format = '#,##0.00'
    autosize(dws, 42)
    dws.freeze_panes = "A3"
    dws.auto_filter.ref = f"A2:H{max(r, 2)}"

    used_months = sorted({(o.get("date") or "")[:7] for o in state["orders"] if o.get("date")} |
                         {(e.get("date") or "")[:7] for e in state["expenses"] if e.get("date")})
    for ym in used_months:
        title = month_label(ym, lang)
        # Excel sheet names cannot contain : \ / ? * [ ]
        title = re.sub(r'[:\\/\?\*\[\]]', "-", title)[:31]
        if title in wb.sheetnames:
            title = f"{title}-{ym[5:]}"
        mws = wb.create_sheet(title)
        mws["A1"] = note_gen
        oc, ob = opening_for_month(state, ym)
        ci, co, bi, bo, income, expense = month_flow(state, ym)
        r = write_box(mws, 3, f"{xl('Opening Balance', lang)}  {month_label(ym, lang)}",
                      [(xl("Cash", lang), oc), (xl("Bank", lang), ob), (xl("Total", lang), oc + ob)], fill_gold)
        r += 1
        mws.cell(r, 1, xl("INCOME", lang)).font = font_title
        r += 1
        for i, h in enumerate([xl("Pooja", lang), xl("Count", lang), xl("Amount", lang)], 1):
            mws.cell(r, i, h)
        style_header(mws, r, 3)
        for p in state["poojas"]:
            amt = cnt = 0
            for o in state["orders"]:
                if o.get("poojaId") == p["id"] and (o.get("date") or "")[:7] == ym:
                    amt += float(o.get("amount") or 0)
                    cnt += 1
            if cnt or amt:
                r += 1
                mws.cell(r, 1, item_label(p, lang)).border = thin
                mws.cell(r, 2, cnt).border = thin
                mws.cell(r, 3, amt).border = thin
                mws.cell(r, 3).number_format = '#,##0.00'
        r += 2
        mws.cell(r, 1, xl("EXPENSES", lang)).font = font_title
        r += 1
        for i, h in enumerate([xl("Expense", lang), xl("Count", lang), xl("Amount", lang)], 1):
            mws.cell(r, i, h)
        style_header(mws, r, 3)
        for it in state["expenseItems"]:
            amt = cnt = 0
            for e in state["expenses"]:
                if e.get("itemId") == it["id"] and (e.get("date") or "")[:7] == ym:
                    amt += float(e.get("amount") or 0)
                    cnt += 1
            if cnt or amt:
                r += 1
                mws.cell(r, 1, item_label(it, lang)).border = thin
                mws.cell(r, 2, cnt).border = thin
                mws.cell(r, 3, amt).border = thin
                mws.cell(r, 3).number_format = '#,##0.00'
        r += 2
        cc, cb = oc + ci - co, ob + bi - bo
        write_box(mws, r, xl("CLOSING BALANCE", lang),
                  [(xl("Cash", lang), cc), (xl("Bank", lang), cb), (xl("Total", lang), cc + cb),
                   (xl("Income", lang), income), (xl("Expenses", lang), expense)], fill_green)
        autosize(mws)

    apply_workbook_font(wb, lang)
    # unused vars silence
    _ = (pooja_ids, item_ids)
    return wb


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


def parse_workbook(path: Path) -> dict:
    wb = load_workbook(path, data_only=True)
    names = set(wb.sheetnames)
    if "Poojas" not in names or "Orders" not in names:
        raise ValueError("Not a Temple Accounts workbook (need Poojas and Orders sheets).")
    state = seed_state()
    state["poojas"] = []
    state["expenseItems"] = []
    state["orders"] = []
    state["expenses"] = []

    if "Settings" in names:
        for row in sheet_maps(wb["Settings"]):
            k = as_str(row.get("Key") or row.get("key"))
            v = row.get("Value") if "Value" in row else row.get("value")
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
    for row in sheet_maps(wb["Orders"]):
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
        })
    if "Expenses" in names:
        for row in sheet_maps(wb["Expenses"]):
            pay = parse_vocab(as_str(row.get("paymentMode")) or "Cash", PAY_EN, PAYMENT_MODES, "Cash")
            state["expenses"].append({
                "id": as_str(row.get("id")) or new_id(),
                "date": as_str(row.get("date"))[:10],
                "itemId": as_str(row.get("itemId")),
                "amount": as_float(row.get("amount")),
                "person": person_stored(as_str(row.get("person"))),
                "remarks": as_str(row.get("remarks")),
                "paymentMode": pay,
            })
    # Map names if ids missing
    pname = {}
    iname = {}
    for p in state["poojas"]:
        if p.get("name"):
            pname[p["name"]] = p["id"]
        if p.get("nameMl"):
            pname[p["nameMl"]] = p["id"]
    for e in state["expenseItems"]:
        if e.get("name"):
            iname[e["name"]] = e["id"]
        if e.get("nameMl"):
            iname[e["nameMl"]] = e["id"]
    # If import used poojaName without id
    if "Orders" in names:
        header_rows = sheet_maps(wb["Orders"])
        for i, row in enumerate(header_rows):
            if i < len(state["orders"]) and not state["orders"][i]["poojaId"]:
                nm = as_str(row.get("poojaName"))
                if nm in pname:
                    state["orders"][i]["poojaId"] = pname[nm]
    if "Expenses" in names:
        header_rows = sheet_maps(wb["Expenses"])
        for i, row in enumerate(header_rows):
            if i < len(state["expenses"]) and not state["expenses"][i]["itemId"]:
                nm = as_str(row.get("itemName"))
                if nm in iname:
                    state["expenses"][i]["itemId"] = iname[nm]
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


def pivot_payload(state: dict) -> dict:
    df, _dt = period_dates(state["settings"])
    months = months_in_period(state)
    openings = {}
    for ym in months:
        as_of = df if ym == df[:7] else f"{ym}-01"
        if as_of < df:
            as_of = df
        c, b = opening_at(state, as_of)
        ci, co, bi, bo, income, expense = month_flow_in_period(state, ym)
        openings[ym] = {
            "openingCash": c, "openingBank": b, "openingTotal": c + b,
            "income": income, "expense": expense,
            "closingCash": c + ci - co, "closingBank": b + bi - bo,
            "closingTotal": c + ci - co + b + bi - bo,
        }
    label = format_period_label(state["settings"])
    c0, b0 = opening_at(state, df)
    return {
        "months": months,
        "years": [label],
        "monthBoxes": openings,
        "yearBoxes": {label: period_boxes(state)},
        "openingCash": c0,
        "openingBank": b0,
        "periodFrom": df,
        "periodTo": _dt,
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
    out["expenses"] = [e for e in state["expenses"] if in_period(e.get("date"), state["settings"])]
    return out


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
                    "version": APP_VERSION,
                    "setup": not ready,
                    "state": STATE if ready and license_is_valid() else None,
                    "meta": public_meta() if ready and license_is_valid() else public_meta(),
                    "pivots": pivot_payload(STATE) if ready and license_is_valid() else None,
                })
        if self._need_license():
            return
        if path == "/api/state":
            if STATE is None:
                return self._json({"error": "not set up"}, 400)
            maybe_reload_excel()
            with _state_lock:
                return self._json({"state": STATE, "meta": public_meta(), "pivots": pivot_payload(STATE)})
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
        incoming = normalize_state(body.get("state") or body)
        err = validate_orders(incoming)
        if err:
            return self._json({"error": err}, 400)
        assign_receipts(incoming)
        with _state_lock:
            STATE = incoming
            write_json_unlocked()
        schedule_excel_write()
        return self._json({"ok": True, "state": STATE, "meta": public_meta(), "pivots": pivot_payload(STATE)})

    def do_POST(self):
        global STATE
        path = urlparse(self.path).path
        if path == "/api/activate":
            body = self._read_json()
            key = (body.get("key") or "").strip()
            if not activation_ok(key):
                return self._json({"error": "That key does not match this device."}, 400)
            save_license(key)
            return self._json({"ok": True, "activated": True, "deviceId": device_id()})
        if path != "/api/quit" and self._need_license():
            return
        if path == "/api/create":
            if STATE is not None:
                return self._json({"error": "Already set up. Use Open another Excel or confirm replace."}, 400)
            with _state_lock:
                STATE = seed_state()
                write_json_unlocked()
            write_operating_excel()
            return self._json({"ok": True, "state": STATE, "meta": public_meta(), "pivots": pivot_payload(STATE)})
        if path == "/api/create-replace":
            with _state_lock:
                STATE = seed_state()
                write_json_unlocked()
            write_operating_excel()
            return self._json({"ok": True, "state": STATE, "meta": public_meta(), "pivots": pivot_payload(STATE)})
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
            return self._json({"ok": True, "state": STATE, "meta": public_meta(), "pivots": pivot_payload(STATE)})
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
                return self._json({
                    "changed": changed,
                    "state": STATE,
                    "meta": public_meta(),
                    "pivots": pivot_payload(STATE) if STATE else None,
                })
        if path == "/api/quit":
            self._json({"ok": True})
            threading.Timer(0.4, _shutdown).start()
            return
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


def main():
    global STATE, _httpd, _last_excel_write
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
    try:
        _httpd = ThreadingHTTPServer((HOST, PORT), Handler)
    except OSError:
        open_browser()
        print(f"Already running — opened {URL}", flush=True)
        time.sleep(1.2)
        return
    print(f"Temple Accounts at {URL}", flush=True)
    threading.Timer(0.3, open_browser).start()
    try:
        _httpd.serve_forever()
    except KeyboardInterrupt:
        _shutdown()


def handle_cli() -> bool:
    args = sys.argv[1:]
    if not args:
        return False
    if args[0] in ("--make-key", "--license-key"):
        configure_stdio()
        raw = args[1] if len(args) > 1 else device_id()
        secret = args[2] if len(args) > 2 else None
        dev = normalize_device_id(raw)
        phrase = (secret or "").strip() or _unlock_pw()
        print("Device ID:", dev)
        print("Encode this:", dev + phrase)
        print("Activation key:", mint_activation_key(dev, phrase), flush=True)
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
