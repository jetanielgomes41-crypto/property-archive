"""Archive engine: settings, database, tax numbers, file names, filing, export, backup, verification."""
import csv
import hashlib
import io
import json
import os
import re
import shutil
import sqlite3
import stat
import sys
import threading
import time
import unicodedata
import zipfile
from datetime import date, datetime

def windows_home():
    """Where the program keeps its own data on Windows: the installed program folder. The program writes there even
    when it runs from the downloaded folder, so the downloaded folder never changes and can install another computer."""
    base = os.environ.get("LOCALAPPDATA") or os.path.join(os.path.expanduser("~"), "AppData", "Local")
    return os.path.join(base, "Programs", "PropertyArchive")


def adopt_old_data(app_dir):
    """V1.0.0 and V1.0.1 kept their data next to the program, also in a downloaded folder. Bring it home once."""
    import shutil
    here = os.path.dirname(sys.executable)
    if os.path.normcase(os.path.abspath(here)) == os.path.normcase(os.path.abspath(app_dir)):
        return
    for name in ("data", "fonts", "update"):
        a, b = os.path.join(here, name), os.path.join(app_dir, name)
        try:
            if os.path.isdir(a) and os.listdir(a) and not (os.path.isdir(b) and os.listdir(b)):
                os.makedirs(app_dir, exist_ok=True)
                shutil.copytree(a, b, dirs_exist_ok=True)
                shutil.rmtree(a, ignore_errors=True)
            elif os.path.isdir(a) and not os.listdir(a):
                os.rmdir(a)
        except OSError:
            pass
    try:
        if os.path.exists(os.path.join(here, "archive.log")):
            os.remove(os.path.join(here, "archive.log"))
    except OSError:
        pass


if getattr(sys, "frozen", False):
    APP_DIR = os.path.dirname(sys.executable)
    if sys.platform == "darwin":          # inside a Mac .app the folder is read-only
        APP_DIR = os.path.expanduser("~/Library/Application Support/PropertyArchive")
    elif os.name == "nt":
        APP_DIR = windows_home()
        adopt_old_data(APP_DIR)
    RES_DIR = getattr(sys, "_MEIPASS", os.path.dirname(sys.executable))
else:
    APP_DIR = RES_DIR = os.path.dirname(os.path.abspath(__file__))

DATA = os.path.join(APP_DIR, "data")
USER_FONTS = os.path.join(APP_DIR, "fonts")
for _d in (APP_DIR, DATA, USER_FONTS):
    os.makedirs(_d, exist_ok=True)

lock = threading.RLock()
FILE_TYPES = (".pdf", ".jpg", ".jpeg", ".png", ".tif", ".tiff", ".heic", ".heif", ".webp")

try:                                   # V3.2: iPhone photos (HEIC) open like any other picture
    from pillow_heif import register_heif_opener
    register_heif_opener()
    HEIC_OK = True
except Exception:
    HEIC_OK = False

# ---------------------------------------------------------------- settings

def documents_dir():
    """The real Documents folder. On Windows it can be moved (for example into OneDrive), so ask Windows."""
    if os.name == "nt":
        try:
            import ctypes
            from ctypes import wintypes

            class GUID(ctypes.Structure):
                _fields_ = [("d1", wintypes.DWORD), ("d2", wintypes.WORD), ("d3", wintypes.WORD), ("d4", ctypes.c_ubyte * 8)]
            g = GUID(0xFDD39AD0, 0x238F, 0x46AF, (ctypes.c_ubyte * 8)(0xAD, 0xB4, 0x6C, 0x85, 0x48, 0x03, 0x69, 0xC7))
            p = ctypes.c_wchar_p()
            if ctypes.windll.shell32.SHGetKnownFolderPath(ctypes.byref(g), 0, None, ctypes.byref(p)) == 0:
                path = p.value
                ctypes.windll.ole32.CoTaskMemFree(p)
                if path:
                    return path
        except Exception:
            pass
    return os.path.join(os.path.expanduser("~"), "Documents")


DEFAULT_LIBRARY = os.path.join(documents_dir(), "Property Archive")

DEFAULT_SETTINGS = {
    "ui_lang": "",                  # empty: the program picks the computer language on first start
    "library": DEFAULT_LIBRARY,
    "inbox": "",                     # empty: <library>/_Inbox
    "export_dir": "",                # empty: Downloads
    "backup_dir": "",
    "last_backup": "",
    "name_pattern": "{name}_{number}_{date}",
    "replace_char": "-",
    "folder_lang": "",               # language of the folder names; fixed at the first filing so folders never move
    "layout": 2,                     # 2 = Contabilidade + Fornecedores/Clientes
    "date_format": "DMY",            # DMY 31/12/2026, MDY 12/31/2026, YMD 2026-12-31: screen and file names
    "month_folder": "number_name",   # number_name: "11. Novembro" (calendar order); name: "Novembro"
    "month_folders_v": 2,            # Property Archive starts with numbered month folders, nothing to move
    "prop_name_pattern": "{type}_{ref}_{date}",
    "auto_file": True,               # V3: a document the program is sure about is filed at once
    "custom_types": [],
    "clause_library": [],            # V4.2: the agency's own clauses, offered when writing a contract (agreements.py)
    "company": {},                   # V3.1: the agency's own data, entered once, used by every contract and form
    "ref_prefix": "",                # letters of the process reference (SMI-VENDA-2026-001); empty: initials of the company name
    "biz_codes": {},                 # V3.2: the word of each kind of process in the reference ({"rent": "ARRENDAMENTO"})
    "report_header": True,           # V4.1: the agency header on the owner report (when the template has none of its own)
    "rental_code": "GESTAO",         # V4.1: the word in a managed rental reference (SMI-GESTAO-2026-001)
    "biz_custom": [],                # V3.2: kinds of process added in Settings: [{key, name, code, base}]
    "listing_portals": ["Idealista", "Imovirtual", "Casa Sapo", "Supercasa", "OLX", "Site próprio"],
    "video_warn_gb": 2,
    "templates": [],                 # contract and form templates uploaded in Settings (see contracts.py)
    "starter_done": False,
    "cmi_done": False,               # V3.3: the official mediation contract added to the templates
    "company_done": False,           # the company step was shown once              # kinds of document added by the user: [{"key": "c_...", "name": "...", "stage": ""}]
    "ui_scale": "auto",              # size of the screen: "auto" or a number (0.8 .. 1.4)
    "ia_inbox": "",                  # Invoice Archive's inbox (empty: found by itself)
    "ia_auto": False,                # copy every expense receipt to Invoice Archive when it is filed
    "ia_auto_income": False,         # V3.2: the same for commission invoices (income in Invoice Archive)
    "alert_days": 30,                # a document that expires within this many days is shown as "expires soon"
    "stage_docs": None,              # None: the default lists (STAGE_DOCS); else {stage: [document kinds]}
    "stage_tasks": None,             # None: the default starting tasks (STAGE_TASKS); else {stage: [titles]}
    "users": [],                     # the people who work in the program (same computer); empty: nobody is asked
    "current_user": "",
    "layout_v": 0,                   # 2: Processos / Arquivo folders. Set by migrate_v1 on the first start of V2
    "online_lookup": True,
    "nifpt_key": "",
    "setup_done": False,
    "backup_warn_hidden_until": "",
    "backup_reminder": True,
    "install_declined": False,       # Windows: the user said no to installing, do not ask again on start
}


def settings_path():
    return os.path.join(DATA, "settings.json")


def get_settings():
    s = dict(DEFAULT_SETTINGS)
    try:
        with open(settings_path(), encoding="utf-8") as f:
            saved = json.load(f)
        if saved.get("layout") != 2:          # settings from the first version: new naming defaults
            saved.update(name_pattern=DEFAULT_SETTINGS["name_pattern"], replace_char=DEFAULT_SETTINGS["replace_char"], layout=2)
        s.update(saved)
    except (OSError, json.JSONDecodeError):
        pass
    return s


def save_settings(s):
    tmp = settings_path() + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(s, f, ensure_ascii=False, indent=2)
    os.replace(tmp, settings_path())


def library(s=None):
    s = s or get_settings()
    return os.path.abspath(os.path.expanduser(s["library"] or DEFAULT_LIBRARY))


def inbox_dir(s=None):
    s = s or get_settings()
    return os.path.abspath(os.path.expanduser(s["inbox"])) if s["inbox"] else os.path.join(library(s), "_Inbox")


def removed_dir(s=None):
    return os.path.join(library(s), "_Removed")


def export_dir(s=None):
    s = s or get_settings()
    if s["export_dir"]:
        return os.path.abspath(os.path.expanduser(s["export_dir"]))
    d = os.path.join(os.path.expanduser("~"), "Downloads")
    return d if os.path.isdir(d) else library(s)


def library_problem(s=None):
    """'' when the archive folder can be written to, else the reason (for example Windows Controlled folder access)."""
    s = s or get_settings()
    try:
        ensure_dirs(s)
        test = os.path.join(library(s), "_archive", ".write_test")
        with open(test, "w") as f:
            f.write("ok")
        os.remove(test)
        return ""
    except OSError as e:
        return f"{e.strerror or e} ({getattr(e, 'filename', '') or library(s)})"


def ensure_dirs(s=None):
    s = s or get_settings()
    for d in (library(s), inbox_dir(s), os.path.join(library(s), "_archive")):
        os.makedirs(d, exist_ok=True)


# ---------------------------------------------------------------- database

SCHEMA = """
CREATE TABLE IF NOT EXISTS companies(
  id INTEGER PRIMARY KEY, name TEXT NOT NULL, short TEXT NOT NULL, tax_id TEXT, country TEXT,
  currency TEXT, accountant_name TEXT, accountant_email TEXT, created TEXT);
CREATE TABLE IF NOT EXISTS suppliers(
  tax_key TEXT PRIMARY KEY, legal_name TEXT, short_name TEXT, address TEXT, country TEXT,
  source TEXT, updated TEXT);
CREATE TABLE IF NOT EXISTS documents(
  id INTEGER PRIMARY KEY, company_id INTEGER NOT NULL, kind TEXT NOT NULL, doc_date TEXT NOT NULL,
  number TEXT, party_tax TEXT, party_name TEXT, total TEXT, currency TEXT, vat TEXT, category TEXT,
  paid INTEGER DEFAULT 0, note TEXT, rel_path TEXT NOT NULL, sha256 TEXT NOT NULL, original_name TEXT,
  source TEXT, atcud TEXT, filed_at TEXT, updated_at TEXT, removed INTEGER DEFAULT 0, rel_path2 TEXT);
CREATE TABLE IF NOT EXISTS audit(
  id INTEGER PRIMARY KEY, ts TEXT, doc_id INTEGER, action TEXT, detail TEXT);
CREATE INDEX IF NOT EXISTS ix_docs_company ON documents(company_id, doc_date);
CREATE TABLE IF NOT EXISTS properties(
  id INTEGER PRIMARY KEY, ref TEXT NOT NULL, address TEXT, place TEXT, business TEXT, status TEXT, typology TEXT,
  owner_name TEXT, owner_tax TEXT, artigo TEXT, descricao TEXT, price TEXT, note TEXT, na TEXT DEFAULT '[]',
  folder TEXT, created TEXT, updated TEXT, closed_at TEXT);
CREATE TABLE IF NOT EXISTS tasks(id INTEGER PRIMARY KEY, property_id INTEGER, stage TEXT, title TEXT, due TEXT, done_at TEXT,
  done_by TEXT, created TEXT, sort INTEGER);
CREATE TABLE IF NOT EXISTS notes(id INTEGER PRIMARY KEY, property_id INTEGER, ts TEXT, user TEXT, text TEXT);
CREATE TABLE IF NOT EXISTS people(id INTEGER PRIMARY KEY, name TEXT, tax TEXT, phone TEXT, email TEXT, address TEXT, note TEXT, created TEXT);
CREATE TABLE IF NOT EXISTS process_people(property_id INTEGER, person_id INTEGER, role TEXT);
CREATE TABLE IF NOT EXISTS contracts(id INTEGER PRIMARY KEY, template_id TEXT, template_name TEXT, number INTEGER, year INTEGER,
  property_id INTEGER, doc_id INTEGER, parties TEXT, created TEXT, user TEXT);
CREATE TABLE IF NOT EXISTS listings(id INTEGER PRIMARY KEY, property_id INTEGER, portal TEXT, code TEXT, url TEXT, published TEXT,
  active INTEGER DEFAULT 1, note TEXT, created TEXT, user TEXT, removed INTEGER DEFAULT 0);
CREATE TABLE IF NOT EXISTS media_batches(id INTEGER PRIMARY KEY, property_id INTEGER, author TEXT, hired INTEGER DEFAULT 0,
  expense_id INTEGER, note TEXT, created TEXT);
CREATE TABLE IF NOT EXISTS rentals(id INTEGER PRIMARY KEY, ref TEXT, property_id INTEGER, owner_id INTEGER, tenant_id INTEGER,
  address TEXT, place TEXT, rent TEXT, due_day INTEGER DEFAULT 8, start TEXT, end_date TEXT, notice_days INTEGER DEFAULT 120,
  deposit TEXT, fee_kind TEXT DEFAULT 'pct', fee_value TEXT, fee_vat TEXT DEFAULT '23', rent_to_me INTEGER DEFAULT 1,
  active INTEGER DEFAULT 1, note TEXT, folder TEXT, created TEXT, ended TEXT);
CREATE TABLE IF NOT EXISTS rental_months(rental_id INTEGER, period TEXT, due TEXT, paid TEXT, paid_date TEXT,
  receipt INTEGER DEFAULT 0, note TEXT, PRIMARY KEY(rental_id, period));
CREATE TABLE IF NOT EXISTS rental_moves(id INTEGER PRIMARY KEY, rental_id INTEGER, mdate TEXT, kind TEXT, category TEXT,
  description TEXT, amount TEXT, doc_id INTEGER, created TEXT, user TEXT, removed INTEGER DEFAULT 0);
CREATE TABLE IF NOT EXISTS rental_reports(id INTEGER PRIMARY KEY, number INTEGER, year INTEGER, owner_id INTEGER,
  date_from TEXT, date_to TEXT, rel_docx TEXT, rel_pdf TEXT, totals TEXT, created TEXT, user TEXT);
CREATE TABLE IF NOT EXISTS expenses(id INTEGER PRIMARY KEY, property_id INTEGER, exp_date TEXT, category TEXT, supplier TEXT,
  supplier_tax TEXT, amount TEXT, note TEXT, doc_id INTEGER, sent_ia TEXT DEFAULT '', created TEXT, user TEXT, removed INTEGER DEFAULT 0);
"""


def db_path(s=None):
    return os.path.join(library(s), "_archive", "archive.db")


def db(s=None):
    ensure_dirs(s)
    con = sqlite3.connect(db_path(s), timeout=10)
    con.row_factory = sqlite3.Row
    con.create_function("plain", 1, lambda v: plain(v) if v is not None else "", deterministic=True)
    con.create_function("typename", 1, type_names_all, deterministic=True)
    con.executescript(SCHEMA)
    cols = [r[1] for r in con.execute("PRAGMA table_info(documents)")]
    if "rel_path2" not in cols:                       # archive made by the first version
        con.execute("ALTER TABLE documents ADD COLUMN rel_path2 TEXT")
        con.commit()
    if "doc_type" not in cols:                        # invoice, credit note, receipt, bank transfer...
        con.execute("ALTER TABLE documents ADD COLUMN doc_type TEXT")
        con.commit()
    if "sent_at" not in cols:                         # when it went to the accountant (the accounting copy is then cleared)
        con.execute("ALTER TABLE documents ADD COLUMN sent_at TEXT")
        con.commit()
    if "family" not in cols:                          # invoice: expense or income; property: a document of a property
        con.execute("ALTER TABLE documents ADD COLUMN family TEXT DEFAULT 'invoice'")
        con.execute("ALTER TABLE documents ADD COLUMN property_id INTEGER")
        con.execute("ALTER TABLE documents ADD COLUMN expires TEXT")
        con.commit()
    if "stage" not in cols:                           # V2: the stage of the process a document belongs to
        con.execute("ALTER TABLE documents ADD COLUMN stage TEXT")
        con.commit()
    pcols = [r[1] for r in con.execute("PRAGMA table_info(properties)")]
    for c in ("stage", "state", "archived_year", "commission", "cpcv_date", "deed_date"):
        if c not in pcols:
            con.execute(f"ALTER TABLE properties ADD COLUMN {c} TEXT")
    tcols = [r[1] for r in con.execute("PRAGMA table_info(tasks)")]
    if "doc_type" not in tcols:                       # V2.1: the document a task waits for, and the key of automatic tasks
        con.execute("ALTER TABLE tasks ADD COLUMN doc_type TEXT DEFAULT ''")
        con.execute("ALTER TABLE tasks ADD COLUMN auto_key TEXT DEFAULT ''")
        for t in rows(con.execute("SELECT id, stage, title FROM tasks")):
            k = task_doc(t["stage"], t["title"])
            if k:
                con.execute("UPDATE tasks SET doc_type=? WHERE id=?", (k, t["id"]))
    pecols = [r[1] for r in con.execute("PRAGMA table_info(people)")]
    for c in PERSON_EXTRA:                            # V3.1: what a contract asks about a person
        if c not in pecols:
            con.execute(f"ALTER TABLE people ADD COLUMN {c} TEXT DEFAULT ''")
    dcols = [r[1] for r in con.execute("PRAGMA table_info(documents)")]
    if "body" not in dcols:                           # V2.2: the words of the document, for searching
        con.execute("ALTER TABLE documents ADD COLUMN body TEXT DEFAULT NULL")
    if "rental_id" not in dcols:                      # V4.1: a document or invoice of a managed rental
        con.execute("ALTER TABLE documents ADD COLUMN rental_id INTEGER")
    ccols = [r[1] for r in con.execute("PRAGMA table_info(contracts)")]
    if "rel_path" not in ccols:                       # V3.4: a contract made without a process lives in Contratos
        con.execute("ALTER TABLE contracts ADD COLUMN rel_path TEXT DEFAULT ''")
        con.execute("ALTER TABLE contracts ADD COLUMN title TEXT DEFAULT ''")
    if "data" not in ccols:                           # V4.2: contracts written from the clause library
        con.execute("ALTER TABLE contracts ADD COLUMN data TEXT DEFAULT ''")
        con.execute("ALTER TABLE contracts ADD COLUMN rental_id INTEGER")
    if "sent_ia" not in dcols:                        # V3.2: a commission invoice copied to Invoice Archive; the batch of a photo or video
        con.execute("ALTER TABLE documents ADD COLUMN sent_ia TEXT DEFAULT ''")
        con.execute("ALTER TABLE documents ADD COLUMN media_id INTEGER")
    if con.execute("PRAGMA user_version").fetchone()[0] < 2:      # V2.1.1: the "close and archive" task ticks itself
        for t in rows(con.execute("SELECT id, stage, title FROM tasks WHERE doc_type IS NULL OR doc_type=''")):
            k = task_doc(t["stage"], t["title"])
            if k:
                con.execute("UPDATE tasks SET doc_type=? WHERE id=?", (k, t["id"]))
        con.execute("PRAGMA user_version=2")
    con.commit()
    return con


def now():
    return datetime.now().isoformat(timespec="seconds")


def log(con, doc_id, action, detail):
    con.execute("INSERT INTO audit(ts, doc_id, action, detail) VALUES(?,?,?,?)",
                (now(), doc_id, action, json.dumps(detail, ensure_ascii=False) if not isinstance(detail, str) else detail))


def rows(cur):
    return [dict(r) for r in cur.fetchall()]


# ---------------------------------------------------------------- tax numbers

def pt_nif_ok(n):
    if not re.fullmatch(r"\d{9}", n or ""):
        return False
    total = sum(int(n[i]) * (9 - i) for i in range(8))
    check = 11 - total % 11
    return (0 if check >= 10 else check) == int(n[8])


def ch_uid_ok(n):
    if not re.fullmatch(r"\d{9}", n or ""):
        return False
    w = (5, 4, 3, 2, 7, 6, 5, 4)
    check = 11 - sum(int(n[i]) * w[i] for i in range(8)) % 11
    if check == 11:
        check = 0
    return check != 10 and check == int(n[8])


def normalize_tax(raw, default_country="PT"):
    """Returns {key, country, number, display, valid} or None. key is what the supplier list is indexed by."""
    t = (raw or "").upper().strip()
    if not t:
        return None
    t = re.sub(r"\b(MWST|TVA|IVA|VAT|HR|RC)\b", "", t)
    m = re.search(r"CHE[\s.\-]*(\d{3})[\s.\-]*(\d{3})[\s.\-]*(\d{3})", t)
    if m:
        n = "".join(m.groups())
        return {"key": "CH" + n, "country": "CH", "number": n,
                "display": f"CHE-{n[:3]}.{n[3:6]}.{n[6:]}", "valid": ch_uid_ok(n)}
    t = re.sub(r"[\s.\-/]", "", t)
    m = re.fullmatch(r"([A-Z]{2})([0-9A-Z]{2,14})", t)
    if m and m.group(1) != "CH":
        cc, n = m.groups()
        cc = "EL" if cc == "GR" else cc
        return {"key": cc + n, "country": cc, "number": n, "display": cc + n,
                "valid": pt_nif_ok(n) if cc == "PT" else True}
    if re.fullmatch(r"\d{9}", t):
        cc = default_country if default_country in ("PT", "CH") else "PT"
        if cc == "CH":
            return {"key": "CH" + t, "country": "CH", "number": t, "display": f"CHE-{t[:3]}.{t[3:6]}.{t[6:]}", "valid": ch_uid_ok(t)}
        return {"key": "PT" + t, "country": "PT", "number": t, "display": t, "valid": pt_nif_ok(t)}
    if re.fullmatch(r"[0-9A-Z]{4,16}", t):
        return {"key": "XX" + t, "country": "", "number": t, "display": t, "valid": True}
    return None


def same_tax(a, b):
    na, nb = normalize_tax(a), normalize_tax(b)
    return bool(na and nb and na["number"] == nb["number"] and (na["country"] == nb["country"] or not na["country"] or not nb["country"]))


# ---------------------------------------------------------------- file names

WIN_RESERVED = {"CON", "PRN", "AUX", "NUL"} | {f"COM{i}" for i in range(1, 10)} | {f"LPT{i}" for i in range(1, 10)}
BAD_CHARS = '<>:"/\\|?*'


def clean_part(text, rep=" "):
    """Makes one piece of a file or folder name safe on Windows and Mac."""
    rep = rep if rep in (" ", "-", "_", "") else " "
    t = unicodedata.normalize("NFC", str(text or ""))
    t = re.sub(r'[<>:"/\\|?*]+(?=\s)', "", t)          # "Lda: Lisboa" -> "Lda Lisboa", no stray separator
    t = "".join(rep if (c in BAD_CHARS or ord(c) < 32) else c for c in t)
    t = re.sub(r"\s+", " ", t)
    if rep and rep != " ":
        t = re.sub(re.escape(rep) + r"{2,}", rep, t)
    t = t.strip(" ." + (rep if rep else ""))
    if t.upper().split(".")[0] in WIN_RESERVED:
        t += "_"
    return t


def date_display(iso):
    return iso or ""


def format_date(iso, fmt="YMD", sep="-"):
    if not re.fullmatch(r"\d{4}-\d{2}-\d{2}", iso or ""):
        return iso or ""
    y, m, d = iso[:4], iso[5:7], iso[8:10]
    return sep.join({"DMY": (d, m, y), "MDY": (m, d, y)}.get(fmt, (y, m, d)))


def build_name(pattern, fields, rep=" ", max_len=140, date_fmt="YMD"):
    values = {
        "date": format_date(fields.get("doc_date", ""), date_fmt),
        "name": fields.get("party_short") or fields.get("party_name") or "",
        "number": fields.get("number", ""),
        "total": fields.get("total", ""),
        "currency": fields.get("currency", ""),
        "kind": fields.get("kind_label", ""),
        "category": fields.get("category", ""),
    }
    parts = re.split(r"(\{[a-z]+\})", pattern or "{date}_{name}_{number}")
    out = []
    for p in parts:
        m = re.fullmatch(r"\{([a-z]+)\}", p)
        if m:
            out.append(clean_part(values.get(m.group(1), ""), rep))
        else:
            out.append(p if re.fullmatch(r"[ _\-.]*", p) else clean_part(p, rep))
    name = "".join(out)
    name = re.sub(r"(^[_\- ]+|[_\- ]+$)", "", name)
    name = re.sub(r"([_\-])[_\- ]*\1+", r"\1", name)       # empty fields leave no double separators
    name = re.sub(r" {2,}", " ", name)
    name = clean_part(name, rep) or "invoice"
    return name[:max_len].rstrip(" .")


def unique_path(folder, base, ext, skip=None):
    p = os.path.join(folder, base + ext)
    n = 2
    while os.path.exists(p) and (skip is None or os.path.normcase(os.path.abspath(p)) != os.path.normcase(os.path.abspath(skip))):
        p = os.path.join(folder, f"{base} ({n}){ext}")
        n += 1
    return p


FOLDER_WORDS = {
    "pt": {"acc": "Contabilidade", "expense": "Despesas", "income": "Receitas", "suppliers": "Fornecedores", "clients": "Clientes",
           "months": ["Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho", "Julho", "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro"]},
    "en": {"acc": "Accounting", "expense": "Expenses", "income": "Income", "suppliers": "Suppliers", "clients": "Clients",
           "months": ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"]},
    "es": {"acc": "Contabilidad", "expense": "Gastos", "income": "Ingresos", "suppliers": "Proveedores", "clients": "Clientes",
           "months": ["Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio", "Julio", "Agosto", "Septiembre", "Octubre", "Noviembre", "Diciembre"]},
    "fr": {"acc": "Comptabilité", "expense": "Dépenses", "income": "Recettes", "suppliers": "Fournisseurs", "clients": "Clients",
           "months": ["Janvier", "Février", "Mars", "Avril", "Mai", "Juin", "Juillet", "Août", "Septembre", "Octobre", "Novembre", "Décembre"]},
}
KIND_FOLDERS = {k: {"expense": v["expense"], "income": v["income"]} for k, v in FOLDER_WORDS.items()}


def folder_words(s, lang=None):
    """Folder names stay in the language used at the first filing, so changing the screen language never moves folders."""
    lang = lang or s.get("folder_lang") or s.get("ui_lang") or "en"
    return FOLDER_WORDS.get(lang, FOLDER_WORDS["en"])


def fix_folder_lang(s):
    if not s.get("folder_lang"):
        s["folder_lang"] = s.get("ui_lang") if s.get("ui_lang") in FOLDER_WORDS else "en"
        save_settings(s)
    return s


def month_folder(w, doc_date, s=None):
    """One folder per month; every invoice dated in that month goes in it, whatever the day."""
    m = int(doc_date[5:7])
    if (s or {}).get("month_folder", "number_name") == "number_name":
        return f"{m:02d}. {w['months'][m - 1]}"          # 01. Janeiro ... 12. Dezembro: always in calendar order
    return w["months"][m - 1]


def company_root(s, company, con):
    """The first company files straight into the archive folder; any further company gets its own sub-folder."""
    first = con.execute("SELECT MIN(id) FROM companies").fetchone()[0]
    if company["id"] == first:
        return library(s)
    return os.path.join(library(s), clean_part(company["short"] or company["name"], " ") or f"Company {company['id']}")


def accounting_folder(s, company, kind, doc_date, con):
    w = folder_words(s)
    return os.path.join(company_root(s, company, con), w["acc"], doc_date[:4], month_folder(w, doc_date, s), w[kind])


def party_folder(s, company, kind, party, doc_date, con):
    w = folder_words(s)
    group = w["suppliers"] if kind == "expense" else w["clients"]
    return os.path.join(company_root(s, company, con), group, clean_part(party, " ") or "-", doc_date[:4], month_folder(w, doc_date, s))


def target_folder(s, company, kind, doc_date):        # kept for older update files
    y, m = doc_date[:4], doc_date[5:7]
    return os.path.join(library(s), clean_part(company["short"] or company["name"], " "), y, m)


def sha256_file(p):
    h = hashlib.sha256()
    with open(p, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def make_readonly(p):
    try:
        os.chmod(p, stat.S_IREAD | stat.S_IRGRP | stat.S_IROTH)
    except OSError:
        pass


def make_writable(p):
    try:
        os.chmod(p, stat.S_IREAD | stat.S_IWRITE | stat.S_IRGRP | stat.S_IROTH)
    except OSError:
        pass


def image_to_pdf(src, dst):
    from PIL import Image, ImageOps
    frames = []
    with Image.open(src) as im:
        i = 0
        while True:
            try:
                im.seek(i)
            except EOFError:
                break
            fr = ImageOps.exif_transpose(im.copy()).convert("RGB")
            frames.append(fr)
            i += 1
    if not frames:
        raise ValueError("The image could not be read.")
    frames[0].save(dst, "PDF", resolution=300.0, save_all=True, append_images=frames[1:])


# ---------------------------------------------------------------- companies and suppliers

def companies(con):
    return rows(con.execute("SELECT * FROM companies ORDER BY name COLLATE NOCASE"))


def save_company(con, c):
    name = str(c.get("name", "")).strip()
    if not name:
        raise ValueError("err_company_name")
    short = clean_part(c.get("short") or name, " ")
    vals = (name, short, str(c.get("tax_id", "")).strip(), str(c.get("country", "PT")).upper(),
            str(c.get("currency", "EUR")).upper(), str(c.get("accountant_name", "")).strip(),
            str(c.get("accountant_email", "")).strip())
    if c.get("id"):
        old = con.execute("SELECT * FROM companies WHERE id=?", (c["id"],)).fetchone()
        if not old:
            raise ValueError("err_not_found")
        con.execute("UPDATE companies SET name=?, short=?, tax_id=?, country=?, currency=?, accountant_name=?, accountant_email=? WHERE id=?",
                    vals + (c["id"],))
        return int(c["id"])
    cur = con.execute("INSERT INTO companies(name, short, tax_id, country, currency, accountant_name, accountant_email, created) VALUES(?,?,?,?,?,?,?,?)",
                      vals + (now(),))
    return cur.lastrowid


DEFAULT_COMPANY = {"pt": "A minha empresa", "en": "My business", "es": "Mi empresa", "fr": "Mon entreprise"}


def ensure_default_company(con, lang="en"):
    """The program works from the first start: one profile exists, the user can rename it and add the tax number later."""
    if con.execute("SELECT COUNT(*) FROM companies").fetchone()[0]:
        return
    name = DEFAULT_COMPANY.get(lang, DEFAULT_COMPANY["en"])
    con.execute("INSERT INTO companies(name, short, tax_id, country, currency, accountant_name, accountant_email, created) VALUES(?,?,?,?,?,?,?,?)",
                (name, name, "", "PT" if lang in ("pt", "") else ("CH" if lang == "fr" else "PT"), "EUR" if lang != "fr" else "CHF", "", "", now()))
    con.commit()


def sync_company(con, s=None):
    """V4.1.1: one company. The agency's details (Settings > Your company) are the only place to type the name, the tax
    number and the accountant; the company that files the invoices follows them. Its folder never moves: the first
    company files straight into the archive folder."""
    s = s or get_settings()
    c = s.get("company") or {}
    row = con.execute("SELECT * FROM companies ORDER BY id LIMIT 1").fetchone()
    if not row:
        return
    row = dict(row)
    want = {}
    if str(c.get("name") or "").strip():
        want["name"] = c["name"].strip()
        if row["short"] == row["name"] or row["short"] in DEFAULT_COMPANY.values():
            want["short"] = c["name"].strip()
    if str(c.get("nipc") or "").strip():
        want["tax_id"] = c["nipc"].strip()
    for k_set, k_row in (("acc_name", "accountant_name"), ("acc_email", "accountant_email")):
        if k_set in c:
            want[k_row] = str(c.get(k_set) or "").strip()
    changed = {k: v for k, v in want.items() if (row.get(k) or "") != v}
    if changed:
        con.execute("UPDATE companies SET " + ", ".join(f"{k}=?" for k in changed) + " WHERE id=?", list(changed.values()) + [row["id"]])
        log(con, None, "company_synced", changed)
        con.commit()


def rename_company_folder(con, old, new_short):
    s = get_settings()
    a = os.path.join(library(s), old["short"])
    b = os.path.join(library(s), new_short)
    if os.path.isdir(a) and not os.path.exists(b):
        os.rename(a, b)
        prefix = old["short"] + "/"
        for d in rows(con.execute("SELECT id, rel_path FROM documents WHERE company_id=?", (old["id"],))):
            rp = d["rel_path"].replace("\\", "/")
            if rp.startswith(prefix):
                con.execute("UPDATE documents SET rel_path=? WHERE id=?", (new_short + "/" + rp[len(prefix):], d["id"]))
        log(con, None, "company_folder_renamed", {"from": old["short"], "to": new_short})


def supplier(con, tax_key):
    r = con.execute("SELECT * FROM suppliers WHERE tax_key=?", (tax_key,)).fetchone()
    return dict(r) if r else None


def save_supplier(con, tax_key, legal_name=None, short_name=None, address=None, country=None, source=None):
    old = supplier(con, tax_key) or {}
    con.execute("INSERT OR REPLACE INTO suppliers(tax_key, legal_name, short_name, address, country, source, updated) VALUES(?,?,?,?,?,?,?)",
                (tax_key,
                 legal_name if legal_name is not None else old.get("legal_name", ""),
                 short_name if short_name is not None else old.get("short_name", ""),
                 address if address is not None else old.get("address", ""),
                 country if country is not None else old.get("country", ""),
                 source if source is not None else old.get("source", ""),
                 now()))


def suggest_short(legal):
    """EDP COMERCIAL - COMERCIALIZACAO DE ENERGIA, S.A. -> EDP Comercial SA (only a first proposal, the user can change it)."""
    t = re.split(r"\s+[-–]\s+|,", legal or "")[0].strip()
    t = re.sub(r"\b(SOCIEDADE|UNIPESSOAL)\b.*$", "", t, flags=re.I).strip() or t
    tail = ""
    m = re.search(r"\b(S\.?\s?A\.?|LDA\.?|SÀRL|SARL|S\.?A\.?R\.?L\.?|AG|GMBH|SA)\s*$", legal or "", re.I)
    if m:
        tail = " " + m.group(1).replace(".", "").replace(" ", "").upper().replace("LDA", "Lda").replace("SÀRL", "Sàrl").replace("SARL", "Sàrl").replace("GMBH", "GmbH")
        t = re.sub(r"\b(S\.?\s?A\.?|LDA\.?|SÀRL|SARL|AG|GMBH)\s*$", "", t, flags=re.I).strip()
    words = []
    for w in t.split():
        words.append(w if (len(w) <= 4 and w.isupper()) else w.capitalize())
    out = " ".join(words) + tail
    return out.strip()[:60]


# ---------------------------------------------------------------- filing

KIND_LABELS = {"en": {"expense": "Expense", "income": "Income"},
               "pt": {"expense": "Despesa", "income": "Receita"},
               "es": {"expense": "Gasto", "income": "Ingreso"},
               "fr": {"expense": "Dépense", "income": "Recette"}}


def kind_label(s, kind):
    return KIND_LABELS.get(s.get("ui_lang"), KIND_LABELS["en"]).get(kind, kind)


# Kinds of document. Invoice-like ones have an invoice number; the others a document number or reference.
DOC_TYPES = ["invoice", "invoice_receipt", "simplified", "receipt", "credit_note", "debit_note", "sale_slip",
             "state_payment", "bank_transfer", "direct_debit", "bank_statement", "proforma", "contract", "other"]
AT_DOC_CODES = {"FT": "invoice", "FR": "invoice_receipt", "FS": "simplified", "NC": "credit_note", "ND": "debit_note",
                "RC": "receipt", "RG": "receipt", "VD": "sale_slip", "TV": "sale_slip", "TD": "sale_slip"}


def doc_type_of(code_or_type):
    c = (code_or_type or "").strip()
    if c in DOC_TYPES:
        return c
    return AT_DOC_CODES.get(c.upper()[:2], "invoice")


def plain(v):
    """Lower case, without accents: Café -> cafe, São -> sao (for searching and comparing)."""
    import unicodedata
    return "".join(c for c in unicodedata.normalize("NFKD", str(v)) if not unicodedata.combining(c)).casefold()


def name_key(n):
    """The same supplier written differently: 'STUDIO LIGHTS, LDA.' = 'Studio Lights Lda' = 'studio lights lda'."""
    t = plain(n)
    t = re.sub(r"[^\w\s]", " ", t)
    t = re.sub(r"\b(s a r l|s a|s l|l d a)\b", lambda m: m.group(0).replace(" ", ""), t)
    return re.sub(r"\s+", " ", t).strip()


def best_spelling(names, prefer=""):
    """The spelling to keep: the name you set yourself (prefer) if it is one of them; otherwise normal capitals
    (Studio Lights Lda) before ALL CAPS before all small letters, then the one used most, then without stray dots."""
    from collections import Counter
    c = Counter(n.strip() for n in names if n and n.strip())
    if not c:
        return ""
    def style(n):
        has_up, has_low = any(ch.isupper() for ch in n), any(ch.islower() for ch in n)
        return 0 if has_up and has_low else (1 if has_up else 2)
    if prefer and prefer.strip() in c and style(prefer.strip()) == 0:
        return prefer.strip()
    return sorted(c.items(), key=lambda kv: (style(kv[0]), -kv[1], kv[0].endswith((".", ",")), len(kv[0])))[0][0]


def canonical_party(con, name, tax):
    """Before filing: if this supplier/client is already in the archive (same tax number, or the same name in other
    capitals or accents), use the spelling and tax number already there. Returns (name, tax)."""
    name, tax = (name or "").strip(), (tax or "").strip()
    docs = rows(con.execute("SELECT party_name, party_tax FROM documents WHERE removed=0 AND family='invoice' AND party_name<>''"))
    same = []
    if tax:
        same = [d for d in docs if d["party_tax"] and same_tax(d["party_tax"], tax)]
    if not same and name:
        k = name_key(name)
        same = [d for d in docs if name_key(d["party_name"]) == k]
        taxes = {d["party_tax"] for d in same if d["party_tax"]}
        if tax and taxes and not any(same_tax(t, tax) for t in taxes):
            return name, tax                                # same name but a different tax number: a different party
        if not tax and len(taxes) == 1:
            tax = taxes.pop()
    if same:
        pref = ""
        t2 = normalize_tax(tax, "PT") if tax else None
        if t2:
            pref = (supplier(con, t2["key"]) or {}).get("short_name") or ""
        name = best_spelling([d["party_name"] for d in same], pref) or name
    return name, tax


def numbered_month_folders():
    """Once: move every filed invoice into numbered month folders (11. Novembro), so months sort in calendar order.
    The files stay the same; only their folder changes, and each move is in the history."""
    s = get_settings()
    if s.get("month_folders_v") == 2:
        return 0
    s["month_folder"] = "number_name"
    save_settings(s)
    con = db(s)
    try:
        ids = [r[0] for r in con.execute("SELECT id FROM documents WHERE removed=0")]
    finally:
        con.close()
    moved = 0
    for i in ids:
        try:
            r = update_document(i, {})
            moved += 1 if r else 0
        except Exception as e:
            print("month folders: could not move", i, repr(e), flush=True)
    s = get_settings()
    s["month_folders_v"] = 2
    save_settings(s)
    return moved


def unify_parties():
    """Merges suppliers/clients written in different ways (capitals, accents, dots) or found once with and once without
    their tax number: one name, one tax number, one folder. Every change goes through update_document, so files are
    renamed and moved properly and each change is in the history. Returns what was merged."""
    s = get_settings()
    con = db(s)
    try:
        docs = rows(con.execute("SELECT id, party_name, party_tax FROM documents WHERE removed=0 AND family='invoice' AND party_name<>''"))
    finally:
        con.close()
    groups, by_tax, by_name = [], {}, {}
    for d in docs:                                          # 1. by tax number
        k = normalize_tax(d["party_tax"], "PT")["key"] if d["party_tax"] and normalize_tax(d["party_tax"], "PT") else ""
        if k:
            by_tax.setdefault(k, []).append(d)
    name_to_tax = {}
    for k, ds in by_tax.items():
        for d in ds:
            name_to_tax.setdefault(name_key(d["party_name"]), set()).add(k)
    for d in docs:                                          # 2. no tax number: join the one tax group with that name
        if d["party_tax"] and normalize_tax(d["party_tax"], "PT"):
            continue
        nk = name_key(d["party_name"])
        ks = name_to_tax.get(nk, set())
        if len(ks) == 1:
            by_tax[next(iter(ks))].append(d)
        else:
            by_name.setdefault(nk, []).append(d)
    groups = list(by_tax.values()) + list(by_name.values())
    merged = []
    for g in groups:
        names = {d["party_name"] for d in g}
        taxes = [d["party_tax"] for d in g if d["party_tax"]]
        if len(names) < 2 and not (taxes and len(taxes) < len(g)):
            continue
        tax = max(set(taxes), key=taxes.count) if taxes else ""
        pref = ""
        if tax:
            t2 = normalize_tax(tax, "PT")
            con = db(s)
            try:
                sup = supplier(con, t2["key"]) if t2 else None
            finally:
                con.close()
            pref = (sup or {}).get("short_name") or ""
        name = best_spelling([d["party_name"] for d in g], pref)
        changed = 0
        for d in g:
            want = {}
            if d["party_name"] != name:
                want["party_name"] = name
            if tax and not d["party_tax"]:
                want["party_tax"] = tax
            if want:
                try:
                    update_document(d["id"], want)
                    changed += 1
                except Exception as e:
                    print("unify: could not change", d["id"], repr(e), flush=True)
        if changed:
            merged.append({"name": name, "tax": tax, "variants": sorted(names - {name}), "changed": changed})
            t2 = normalize_tax(tax, "PT") if tax else None
            if t2:
                con = db(s)
                try:
                    save_supplier(con, t2["key"], short_name=name)
                    con.commit()
                finally:
                    con.close()
    # categories written in other capitals or accents: one spelling (no files move, only the label)
    with lock:
        con = db(s)
        try:
            cats = {}
            for r in con.execute("SELECT category, COUNT(*) FROM documents WHERE removed=0 AND family='invoice' AND category<>'' GROUP BY category"):
                cats.setdefault(plain(r[0]).strip(), []).extend([r[0]] * r[1])
            for k, spellings in cats.items():
                if len(set(spellings)) > 1:
                    keep = best_spelling(spellings)
                    con.execute("UPDATE documents SET category=? WHERE removed=0 AND category<>? AND category IN (%s)"
                                % ",".join("?" * len(set(spellings))), (keep, keep, *set(spellings)))
            con.commit()
        finally:
            con.close()
    return merged


def parse_amount(v):
    """1.250,00 / 1 250,00 / 1'250.00 / 1250.5 / € 12,30 / -12,30 -> '1250.00' style text; None when it is not an amount."""
    t = re.sub(r"[^\d,.\-]", "", str(v).replace("\u2212", "-"))
    if not re.search(r"\d", t):
        return None
    neg = t.startswith("-")
    t = t.lstrip("-")
    if "," in t and "." in t:
        dec = "," if t.rfind(",") > t.rfind(".") else "."
        t = t.replace("." if dec == "," else ",", "").replace(dec, ".")
    elif "," in t:
        t = t.replace(",", ".") if re.search(r",\d{1,2}$", t) or t.count(",") == 1 and not re.search(r",\d{3}$", t) else t.replace(",", "")
    elif t.count(".") > 1:
        t = t.replace(".", "")
    if not re.fullmatch(r"\d+(\.\d{1,4})?", t):
        return None
    return ("-" if neg else "") + t


def validate_fields(f):
    if not f.get("company_id"):
        raise ValueError("err_company")
    if f.get("kind") not in ("expense", "income"):
        raise ValueError("err_kind")
    try:
        date.fromisoformat(f.get("doc_date", ""))
    except ValueError:
        raise ValueError("err_date")
    if not str(f.get("party_name", "")).strip():
        raise ValueError("err_party")
    for k in ("total", "vat"):
        if f.get(k):
            t = parse_amount(f[k])
            if t is None:
                if k == "vat":
                    continue                                  # VAT may be a free note such as "isento"
                raise ValueError("err_total")
            f[k] = t


def find_duplicates(con, company_id, party_tax, number, digest):
    out = rows(con.execute("SELECT id, rel_path FROM documents WHERE removed=0 AND sha256=?", (digest,)))
    if number:
        for r in rows(con.execute("SELECT id, rel_path, party_tax, number FROM documents WHERE removed=0 AND family='invoice' AND company_id=? AND number=?",
                                  (company_id, number))):
            if (not party_tax or not r["party_tax"] or same_tax(party_tax, r["party_tax"])) and r["id"] not in [o["id"] for o in out]:
                out.append({"id": r["id"], "rel_path": r["rel_path"]})
    return out


def _place_copy(source_file, folder, base, digest, skip=None, ext=".pdf"):
    """Copies (or keeps) one archived copy, checks it against the fingerprint and locks it. Returns the path."""
    os.makedirs(folder, exist_ok=True)
    dest = unique_path(folder, base, ext, skip=skip)
    if skip and os.path.normcase(os.path.abspath(dest)) == os.path.normcase(os.path.abspath(skip)):
        return dest
    shutil.copy2(source_file, dest)
    if sha256_file(dest) != digest:
        os.remove(dest)
        raise ValueError("err_copy_check")
    make_readonly(dest)
    return dest


def _rel(s, p):
    return os.path.relpath(p, library(s)).replace("\\", "/")


def invoice_property(f):
    """The property an invoice belongs to (commission, certificate fee...): its id, or None. Never required."""
    try:
        pid = int(f.get("property_id") or 0)
    except (TypeError, ValueError):
        return None
    if not pid:
        return None
    con = db()
    try:
        if not con.execute("SELECT 1 FROM properties WHERE id=?", (pid,)).fetchone():
            raise ValueError("err_prop_missing")
    finally:
        con.close()
    return pid


INVOICE_PROP_TYPES = ("despesa", "fatura_comissao")    # V4: chosen in To identify, they are filed as invoices


def as_invoice(f):
    """V4: an expense or an invoice issued by the agency, chosen in To identify, becomes an invoice: in the accountant's
    tree and the supplier or client tree, linked to its process when it has one (a general cost has none)."""
    g = dict(f)
    g["family"] = "invoice"
    g["kind"] = "income" if f.get("doc_type") == "fatura_comissao" else "expense"
    g["doc_type"] = f.get("inv_doc_type") or "invoice"
    if not g.get("company_id"):
        con = db()
        try:
            g["company_id"] = first_company_id(con)
        finally:
            con.close()
    g["party_name"] = g["party_short"] = str(f.get("party_short") or f.get("party_name") or "").strip()
    if g["kind"] == "expense" and f.get("exp_cat") and not f.get("category"):
        names = EXP_CAT_NAMES.get(get_settings().get("ui_lang") or "pt", EXP_CAT_NAMES["pt"])
        g["category"] = names.get(f["exp_cat"], f["exp_cat"])
    if not re.fullmatch(r"\d{4}-\d{2}-\d{2}", g.get("doc_date") or ""):
        g["doc_date"] = date.today().isoformat()
    return g


def file_document(src_path, f, force=False):
    """Files one inbox file twice: in the accounting tree (by month) and in the supplier or client tree (by name).
    Both copies are checked against the original, locked and recorded; then the inbox file is removed.
    A document of a property (family "property") goes to that property's folder instead (file_property_doc)."""
    rid = _int(f.get("rental_id"))
    if rid and f.get("family") == "property" and f.get("doc_type") != "fatura_comissao":
        return file_rental_doc(src_path, f, force)          # V4.1: a document of a managed rental (owner's money, not the agency's)
    if f.get("family") == "property" and f.get("doc_type") in INVOICE_PROP_TYPES:
        f = as_invoice(f)
    if f.get("family") == "property":
        return file_property_doc(src_path, f, force)
    s = fix_folder_lang(get_settings())
    validate_fields(f)
    pid = invoice_property(f)
    with lock:
        con = db(s)
        made = []
        tmp_pdf = None
        try:
            company = con.execute("SELECT * FROM companies WHERE id=?", (f["company_id"],)).fetchone()
            if not company:
                raise ValueError("err_company")
            company = dict(company)
            ext = os.path.splitext(src_path)[1].lower()
            if ext != ".pdf":
                tmp_pdf = src_path + ".converting.pdf"
                image_to_pdf(src_path, tmp_pdf)
                source_file = tmp_pdf
            else:
                source_file = src_path
            digest = sha256_file(source_file)
            cname, ctax = canonical_party(con, f.get("party_short") or f.get("party_name"), f.get("party_tax", ""))
            if cname:
                f["party_short"] = f["party_name"] = cname
            f["party_tax"] = ctax
            if f.get("category"):
                f["category"] = canonical_category(con, f["category"])
            tax = normalize_tax(f.get("party_tax", ""), company["country"])
            party_tax = tax["display"] if tax else str(f.get("party_tax", "")).strip()
            dups = find_duplicates(con, company["id"], party_tax, str(f.get("number", "")).strip(), digest)
            if dups and not force:
                return {"duplicate": dups}
            party = str(f.get("party_short") or f.get("party_name")).strip()
            if tax and party:
                save_supplier(con, tax["key"], legal_name=f.get("party_legal") or f.get("party_name"),
                              short_name=f.get("party_short") or None, country=tax["country"],
                              source=f.get("lookup_source") or None)
            base = build_name(s["name_pattern"], dict(f, party_short=party, kind_label=kind_label(s, f["kind"])), s["replace_char"],
                              date_fmt=s.get("date_format", "DMY"))
            p1 = _place_copy(source_file, accounting_folder(s, company, f["kind"], f["doc_date"], con), base, digest)
            made.append(p1)
            p2 = _place_copy(source_file, party_folder(s, company, f["kind"], party, f["doc_date"], con), base, digest)
            made.append(p2)
            rel, rel2 = _rel(s, p1), _rel(s, p2)
            cur = con.execute(
                "INSERT INTO documents(company_id, kind, doc_date, number, party_tax, party_name, total, currency, vat, category, paid, note, "
                "rel_path, sha256, original_name, source, atcud, filed_at, updated_at, rel_path2, doc_type, family, property_id) "
                "VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
                (company["id"], f["kind"], f["doc_date"], str(f.get("number", "")).strip(), party_tax,
                 party, str(f.get("total", "")), str(f.get("currency", "")).upper(),
                 str(f.get("vat", "")).replace(",", "."), str(f.get("category", "")).strip(), 1 if f.get("paid") else 0,
                 str(f.get("note", "")).strip(), rel, digest, os.path.basename(src_path), f.get("source", "manual"),
                 f.get("atcud", ""), now(), now(), rel2, doc_type_of(f.get("doc_type")), "invoice", pid))
            doc_id = cur.lastrowid
            if rid:                                        # the management fee invoice of a rental
                con.execute("UPDATE documents SET rental_id=? WHERE id=?", (rid, doc_id))
            log(con, doc_id, "filed", {"file": rel, "file2": rel2, "sha256": digest, "from": os.path.basename(src_path), "forced_duplicate": bool(dups)})
            if pid and f["kind"] == "income":                # the commission invoice of a process
                tick_tasks(con, pid, "fatura_comissao")
            con.commit()
        except Exception:
            for m in made:                                 # never leave half a filing behind
                try:
                    make_writable(m)
                    os.remove(m)
                except OSError:
                    pass
            raise
        finally:
            con.close()
            if tmp_pdf and os.path.exists(tmp_pdf):
                os.remove(tmp_pdf)
        try:
            os.remove(src_path)
        except OSError:
            pass
        return {"id": doc_id, "rel_path": rel, "rel_path2": rel2}


def doc_abs(s, d, which=1):
    """which=1: the file to open (the accounting copy, or the supplier/client copy once the accounting copy was
    cleared after sending). which=2: the supplier/client copy. which=0: only the accounting copy, '' when cleared."""
    if which == 2:
        rp = d.get("rel_path2") or ""
    elif which == 0:
        rp = d.get("rel_path") or ""
    else:
        rp = d.get("rel_path") or d.get("rel_path2") or ""
    return os.path.join(library(s), rp.replace("/", os.sep)) if rp else ""


def _move_locked(src, folder, base, stop):
    os.makedirs(folder, exist_ok=True)
    dest = unique_path(folder, base, os.path.splitext(src)[1] or ".pdf", skip=src)
    if os.path.normcase(os.path.abspath(dest)) != os.path.normcase(os.path.abspath(src)):
        make_writable(src)
        shutil.move(src, dest)
        make_readonly(dest)
        cleanup_empty(os.path.dirname(src), stop)
    return dest


def update_document(doc_id, f):
    """Changes the details of a filed document. File content never changes; both copies are renamed or moved if needed."""
    s = fix_folder_lang(get_settings())
    with lock:
        con = db(s)
        try:
            old = con.execute("SELECT * FROM documents WHERE id=? AND removed=0", (doc_id,)).fetchone()
            if not old:
                raise ValueError("err_not_found")
            old = dict(old)
            if old.get("family") == "property":
                con.close()
                return update_property_doc(doc_id, f)
            merged = dict(old)
            merged.update({k: v for k, v in f.items() if k in ("company_id", "kind", "doc_date", "number", "party_tax", "party_name",
                                                                 "total", "currency", "vat", "category", "paid", "note", "doc_type", "property_id")})
            merged["doc_type"] = doc_type_of(merged.get("doc_type"))
            merged["property_id"] = invoice_property(merged)
            merged["party_short"] = merged["party_name"]
            validate_fields(merged)
            company = dict(con.execute("SELECT * FROM companies WHERE id=?", (merged["company_id"],)).fetchone())
            tax = normalize_tax(merged.get("party_tax", ""), company["country"])
            if tax:
                merged["party_tax"] = tax["display"]
                save_supplier(con, tax["key"], short_name=merged["party_name"], country=tax["country"])
            base = build_name(s["name_pattern"], dict(merged, kind_label=kind_label(s, merged["kind"])), s["replace_char"],
                              date_fmt=s.get("date_format", "DMY"))
            lib = library(s)
            folder2 = party_folder(s, company, merged["kind"], merged["party_name"], merged["doc_date"], con)
            src2 = doc_abs(s, old, 2)
            if not old.get("rel_path"):                     # already sent: the accounting copy was cleared on purpose
                if not (src2 and os.path.exists(src2)):
                    raise ValueError("err_file_missing")
                dest2 = _move_locked(src2, folder2, base, lib)
                rel, rel2 = "", _rel(s, dest2)
            else:
                src = doc_abs(s, old, 0)
                if not os.path.exists(src):
                    raise ValueError("err_file_missing")
                dest = _move_locked(src, accounting_folder(s, company, merged["kind"], merged["doc_date"], con), base, lib)
                if src2 and os.path.exists(src2):
                    dest2 = _move_locked(src2, folder2, base, lib)
                else:                                       # filed by the first version: make the second copy now
                    dest2 = _place_copy(dest, folder2, base, old["sha256"])
                rel, rel2 = _rel(s, dest), _rel(s, dest2)
            changes = {k: [old.get(k), merged.get(k)] for k in ("company_id", "kind", "doc_date", "number", "party_tax", "party_name", "total",
                                                                 "currency", "vat", "category", "paid", "note", "doc_type", "property_id") if str(old.get(k) or "") != str(merged.get(k) or "")}
            if rel != (old["rel_path"] or ""):
                changes["file"] = [old["rel_path"], rel]
            if rel2 != (old.get("rel_path2") or ""):
                changes["file2"] = [old.get("rel_path2") or "", rel2]
            con.execute("UPDATE documents SET company_id=?, kind=?, doc_date=?, number=?, party_tax=?, party_name=?, total=?, currency=?, vat=?, "
                        "category=?, paid=?, note=?, rel_path=?, rel_path2=?, updated_at=?, doc_type=?, property_id=? WHERE id=?",
                        (merged["company_id"], merged["kind"], merged["doc_date"], merged.get("number", ""), merged.get("party_tax", ""),
                         merged["party_name"], str(merged.get("total", "")), str(merged.get("currency", "")).upper(), str(merged.get("vat", "")),
                         merged.get("category", ""), 1 if merged.get("paid") else 0, merged.get("note", ""), rel, rel2, now(),
                         merged["doc_type"], merged["property_id"], doc_id))
            if changes:
                log(con, doc_id, "edited", changes)
            con.commit()
            return {"id": doc_id, "rel_path": rel, "rel_path2": rel2}
        finally:
            con.close()


def cleanup_empty(folder, stop):
    folder, stop = os.path.abspath(folder), os.path.abspath(stop)
    while folder.startswith(stop) and folder != stop:
        try:
            if os.listdir(folder):
                return
            os.rmdir(folder)
        except OSError:
            return
        folder = os.path.dirname(folder)


def remove_document(doc_id, reason=""):
    """Nothing is deleted: both copies move to _Removed and the record stays, marked as removed."""
    s = get_settings()
    with lock:
        con = db(s)
        try:
            d = con.execute("SELECT * FROM documents WHERE id=? AND removed=0", (doc_id,)).fetchone()
            if not d:
                raise ValueError("err_not_found")
            d = dict(d)
            out = []
            for which, key in ((0, "rel_path"), (2, "rel_path2")):
                src = doc_abs(s, d, which)
                rel = d.get(key) or ""
                if src and os.path.exists(src):
                    dest_dir = os.path.join(removed_dir(s), os.path.dirname(rel))
                    os.makedirs(dest_dir, exist_ok=True)
                    base, ext = os.path.splitext(os.path.basename(src))
                    dest = unique_path(dest_dir, base, ext)
                    make_writable(src)
                    shutil.move(src, dest)
                    make_readonly(dest)
                    cleanup_empty(os.path.dirname(src), library(s))
                    rel = _rel(s, dest)
                out.append(rel)
            con.execute("UPDATE documents SET removed=1, rel_path=?, rel_path2=?, updated_at=? WHERE id=?", (out[0], out[1], now(), doc_id))
            log(con, doc_id, "removed", {"moved_to": out, "reason": reason})
            con.commit()
        finally:
            con.close()


def restore_document(doc_id):
    """Undo of Remove: the copies come back from _Removed to their folders and the record is active again."""
    s = fix_folder_lang(get_settings())
    with lock:
        con = db(s)
        try:
            d = con.execute("SELECT * FROM documents WHERE id=? AND removed=1", (doc_id,)).fetchone()
            if not d:
                raise ValueError("err_not_found")
            d = dict(d)
            if d.get("family") == "property":
                p = get_property(con, d["property_id"])
                if not p:
                    raise ValueError("err_prop_missing")
                src = doc_abs(s, d, 0)
                if not (src and os.path.exists(src)):
                    raise ValueError("err_file_missing")
                d["stage"] = d.get("stage") or type_stage(d["doc_type"], p)
                folder = doc_folder(s, p, d)
                base = photo_base(folder, p["ref"], s["replace_char"]) if d["doc_type"] == "photos" else prop_doc_name(s, p, d)
                rel = _rel(s, _move_locked(src, folder, base, library(s)))
                con.execute("UPDATE documents SET removed=0, rel_path=?, updated_at=? WHERE id=?", (rel, now(), doc_id))
                log(con, doc_id, "restored", {"file": rel})
                con.commit()
                return {"id": doc_id, "rel_path": rel, "rel_path2": ""}
            company = dict(con.execute("SELECT * FROM companies WHERE id=?", (d["company_id"],)).fetchone())
            base = build_name(s["name_pattern"], dict(d, party_short=d["party_name"], kind_label=kind_label(s, d["kind"])),
                              s["replace_char"], date_fmt=s.get("date_format", "DMY"))
            lib = library(s)
            rel = rel2 = ""
            p2 = doc_abs(s, d, 2)
            if p2 and os.path.exists(p2):
                rel2 = _rel(s, _move_locked(p2, party_folder(s, company, d["kind"], d["party_name"], d["doc_date"], con), base, lib))
            p1 = doc_abs(s, d, 0)
            if p1 and os.path.exists(p1) and not d.get("sent_at"):
                rel = _rel(s, _move_locked(p1, accounting_folder(s, company, d["kind"], d["doc_date"], con), base, lib))
            if not rel and not rel2:
                raise ValueError("err_file_missing")
            con.execute("UPDATE documents SET removed=0, rel_path=?, rel_path2=?, updated_at=? WHERE id=?", (rel, rel2, now(), doc_id))
            log(con, doc_id, "restored", {"file": rel, "file2": rel2})
            con.commit()
            return {"id": doc_id, "rel_path": rel, "rel_path2": rel2}
        finally:
            con.close()


def known_parties(con):
    """Everyone already met: saved supplier names and every supplier/client in the archive, with the last category used."""
    out = {}
    for r in rows(con.execute("SELECT party_name, party_tax, category, doc_date FROM documents WHERE removed=0 AND family='invoice' AND party_name<>'' ORDER BY doc_date")):
        k = (normalize_tax(r["party_tax"], "PT") or {}).get("key") or name_key(r["party_name"])
        out[k] = {"name": r["party_name"], "tax": r["party_tax"] or "", "category": r["category"] or out.get(k, {}).get("category", "")}
    for r in rows(con.execute("SELECT tax_key, short_name, legal_name FROM suppliers")):
        name = r["short_name"] or r["legal_name"] or ""
        if not name:
            continue
        hit = next((v for v in out.values() if v["tax"] and same_tax(v["tax"], r["tax_key"])), None)
        if not hit:
            out[r["tax_key"].upper()] = {"name": name, "tax": r["tax_key"], "category": ""}
    return sorted(out.values(), key=lambda x: x["name"].lower())


def canonical_category(con, cat):
    """'electricity' when 'Electricity' already exists -> 'Electricity'."""
    k = plain(cat).strip()
    same = [c for c in known_categories(con) if plain(c).strip() == k]
    return best_spelling(same) if same else cat.strip()


def known_categories(con):
    return [r[0] for r in con.execute("SELECT category, COUNT(*) n FROM documents WHERE removed=0 AND category<>'' GROUP BY category ORDER BY n DESC")]


def type_names_all(k):
    """Every language's name of a kind of document, so a search for "CPCV", "certidão" or "photos" finds it."""
    if not k:
        return ""
    return " ".join(PROP_TYPE_NAMES.get(l, {}).get(k, "") for l in PROP_TYPE_NAMES) + " " + k.replace("_", " ")


def list_documents(company_id=None, year="", month="", kind="", q="", removed=False, family="", property_id=None, person_id=None,
                   date_from="", date_to=""):
    s = get_settings()
    sql = ("SELECT d.*, c.short AS company_short, p.ref AS prop_ref, p.address AS prop_address FROM documents d "
           "JOIN companies c ON c.id=d.company_id LEFT JOIN properties p ON p.id=d.property_id WHERE d.removed=?")
    args = [1 if removed else 0]
    if company_id:
        sql += " AND d.company_id=?"
        args.append(int(company_id))
    if family in ("invoice", "property"):
        sql += " AND d.family=?"
        args.append(family)
    if property_id:
        sql += " AND d.property_id=?"
        args.append(int(property_id))
    if year:
        sql += " AND substr(d.doc_date,1,4)=?"
        args.append(str(year))
    if month:
        sql += " AND substr(d.doc_date,6,2)=?"
        args.append(f"{int(month):02d}")
    if kind in ("expense", "income"):
        sql += " AND d.kind=?"
        args.append(kind)
    elif kind in PROP_TYPE_KEYS:
        sql += " AND d.family='property' AND d.doc_type=?"
        args.append(kind)
    if person_id:
        sql += " AND d.property_id IN (SELECT property_id FROM process_people WHERE person_id=?)"
        args.append(int(person_id))
    if date_from:
        sql += " AND d.doc_date>=?"
        args.append(date_from)
    if date_to:
        sql += " AND d.doc_date<=?"
        args.append(date_to)
    if q:
        # Every word must be found somewhere: the kind of document (in any language), the process, its people,
        # the number, the issuer, the note, the file name, or the words inside the document.
        hay = ("plain(COALESCE(d.party_name,'') || ' ' || COALESCE(d.number,'') || ' ' || COALESCE(d.party_tax,'') || ' ' || COALESCE(d.category,'') || ' ' || "
               "COALESCE(d.note,'') || ' ' || COALESCE(p.ref,'') || ' ' || COALESCE(p.address,'') || ' ' || COALESCE(p.place,'') || ' ' || "
               "COALESCE(p.artigo,'') || ' ' || COALESCE(d.original_name,'') || ' ' || COALESCE(d.rel_path,'') || ' ' || typename(d.doc_type) || ' ' || "
               "COALESCE((SELECT group_concat(pe.name || ' ' || COALESCE(pe.tax,''), ' ') FROM process_people pp JOIN people pe ON pe.id=pp.person_id "
               "WHERE pp.property_id=d.property_id),'') || ' ' || COALESCE(d.body,''))")
        for w in plain(q).split():
            sql += f" AND {hay} LIKE ?"
            args.append(f"%{w}%")
    sql += " ORDER BY d.doc_date DESC, d.id DESC"
    con = db(s)
    try:
        out = rows(con.execute(sql, args))
        if person_id:
            # the documents about this person first: identification in their role, and every document naming them
            pe = con.execute("SELECT name, tax FROM people WHERE id=?", (int(person_id),)).fetchone()
            roles = {r[0]: r[1] for r in con.execute("SELECT property_id, role FROM process_people WHERE person_id=?", (int(person_id),))}
            name, tax = plain(pe["name"] if pe else ""), (pe["tax"] if pe else "") or ""
            for r in out:
                body = plain(r.get("body") or "") + " " + plain(r.get("party_name") or "")
                role = roles.get(r.get("property_id"), "")
                own_id = (r["doc_type"] == "id_owner" and role == "owner") or (r["doc_type"] == "id_client" and role in ("buyer", "tenant"))
                r["mine"] = bool(own_id or (name and name in body) or (tax and tax in body))
            out.sort(key=lambda r: not r["mine"])
        for r in out:
            r.pop("body", None)
        return out
    finally:
        con.close()


def years_available(con):
    return [r[0] for r in con.execute("SELECT DISTINCT substr(doc_date,1,4) FROM documents WHERE removed=0 ORDER BY 1 DESC")]


# ---------------------------------------------------------------- processes (V2): one mediation process per property

# The stages of a process. A sale runs through seven, a rental through six.
STAGES = {
    "sale": ["angariacao", "mediacao", "preparacao", "comercializacao", "reserva", "escritura", "fecho"],
    "buy": ["cliente", "mediacao", "pesquisa", "reserva", "escritura", "fecho"],
    "rent": ["angariacao", "mediacao", "preparacao", "comercializacao", "arrendamento", "fecho"],
    "transfer": ["angariacao_t", "mediacao", "prep_t", "comercializacao", "promessa_t", "trespasse", "comunicacao", "fecho"],
}
BUSINESSES = ["sale", "buy", "rent", "transfer"]
# the word in the reference: SMI-VENDA-2026-001. Changed in Settings.
BIZ_CODES = {"sale": "VENDA", "buy": "COMPRA", "rent": "ARRENDAMENTO", "transfer": "TRESPASSE"}
ALL_STAGES = ["angariacao", "cliente", "angariacao_t", "mediacao", "preparacao", "prep_t", "comercializacao", "pesquisa", "reserva",
              "promessa_t", "escritura", "trespasse", "arrendamento", "comunicacao", "fecho"]
# where a kind of document goes in a process whose stages do not have its usual stage
HOME_MAP = {"buy": {"angariacao": "cliente", "preparacao": "reserva", "comercializacao": "pesquisa", "arrendamento": "reserva"},
            "transfer": {"angariacao": "angariacao_t", "preparacao": "prep_t", "reserva": "promessa_t", "escritura": "trespasse",
                         "arrendamento": "prep_t"}}
STATES = ["open", "done", "withdrawn"]

# Every kind of document: (key, stage it belongs to, default validity in months, own folder or "").
# Identification and photos have their own folders because every stage uses them.
PROP_TYPES = [
    ("id_owner", "angariacao", 0, "ids"), ("caderneta", "angariacao", 12, ""), ("ficha_angariacao", "angariacao", 0, ""),
    ("avaliacao", "angariacao", 0, ""),
    ("contrato_mediacao", "mediacao", 0, ""),
    ("certidao_permanente", "preparacao", 6, ""), ("licenca_utilizacao", "preparacao", 0, ""), ("certificado_energetico", "preparacao", 120, ""),
    ("ficha_tecnica", "preparacao", 0, ""), ("plantas", "preparacao", 0, ""), ("condominio", "preparacao", 0, ""), ("imi", "preparacao", 0, ""),
    ("procuracao", "preparacao", 0, ""), ("habilitacao", "preparacao", 0, ""), ("photos", "preparacao", 0, "photos"),
    ("ficha_visita", "comercializacao", 0, ""), ("proposta", "comercializacao", 0, ""),
    ("id_client", "reserva", 0, "ids"), ("cpcv", "reserva", 0, ""), ("sinal", "reserva", 0, ""), ("credito", "reserva", 0, ""),
    ("escritura", "escritura", 0, ""), ("distrate", "escritura", 0, ""),
    ("contrato_arrendamento", "arrendamento", 0, ""), ("caucao", "arrendamento", 0, ""),
    ("licenca_atividade", "prep_t", 0, ""), ("contas_inventario", "prep_t", 0, ""),
    ("contrato_gestao", "", 0, ""), ("revogacao_arrendamento", "", 0, ""),
    ("promessa_trespasse", "promessa_t", 0, ""), ("contrato_trespasse", "trespasse", 0, ""), ("comunicacao_senhorio", "comunicacao", 0, ""),
    ("videos", "", 0, "videos"),
    ("fatura_comissao", "fecho", 0, ""), ("despesa", "", 0, "expenses"),
    ("prop_other", "", 0, ""),
]
PROP_TYPE_KEYS = [t[0] for t in PROP_TYPES]
PROP_HOME = {t[0]: t[1] for t in PROP_TYPES}
PROP_VALIDITY = {t[0]: t[2] for t in PROP_TYPES}
PROP_SPECIAL = {t[0]: t[3] for t in PROP_TYPES}
IMAGE_EXT = (".jpg", ".jpeg", ".png", ".tif", ".tiff", ".heic", ".heif", ".webp")
VIDEO_EXT = (".mp4", ".mov", ".m4v", ".avi", ".mkv", ".mts", ".m2ts", ".wmv", ".webm", ".3gp")
RAW_EXT = (".cr2", ".cr3", ".nef", ".arw", ".raf", ".dng", ".orf", ".rw2")

# What each stage needs before it can be called complete. "fatura_comissao" is met by an income invoice linked to the process.
STAGE_DOCS = {
    "angariacao": ["id_owner", "caderneta"], "mediacao": ["contrato_mediacao"],
    "preparacao": ["certidao_permanente", "licenca_utilizacao", "certificado_energetico", "ficha_tecnica", "plantas", "condominio", "photos"],
    "comercializacao": [], "reserva": ["id_client", "cpcv", "sinal"], "escritura": ["escritura"],
    "arrendamento": ["id_client", "contrato_arrendamento"], "fecho": ["fatura_comissao"],
    "cliente": ["id_client"], "pesquisa": [],
    "angariacao_t": ["id_owner"], "prep_t": ["licenca_atividade", "contrato_arrendamento", "contas_inventario"],
    "promessa_t": ["id_client", "promessa_trespasse"], "trespasse": ["contrato_trespasse"], "comunicacao": ["comunicacao_senhorio"],
}
CHECK_KEYS = list(PROP_TYPE_KEYS)

STAGE_TASKS = {
    "pt": {"angariacao": ["Visitar o imóvel", "Fazer a avaliação", "Pedir a identificação do proprietário", "Pedir a caderneta predial"],
           "mediacao": ["Assinar o contrato de mediação", "Arquivar o contrato assinado"],
           "preparacao": ["Pedir a certidão permanente", "Marcar o certificado energético", "Sessão fotográfica", "Confirmar a licença de utilização e a ficha técnica"],
           "comercializacao": ["Publicar o anúncio", "Registar as visitas"],
           "reserva": ["Assinar o CPCV", "Confirmar o pagamento do sinal", "Acompanhar o crédito do comprador"],
           "escritura": ["Marcar a escritura", "Enviar o dossiê ao notário ou solicitador"],
           "arrendamento": ["Assinar o contrato de arrendamento", "Receber a caução e a primeira renda", "Confirmar a comunicação do contrato às Finanças"],
           "cliente": ["Reunir com o cliente", "Definir o que procura e o orçamento", "Pedir a identificação do cliente"],
           "pesquisa": ["Procurar imóveis", "Marcar e registar as visitas", "Apresentar a proposta"],
           "angariacao_t": ["Visitar o estabelecimento", "Avaliar o negócio", "Pedir a identificação do trespassante"],
           "prep_t": ["Pedir a licença de atividade", "Pedir o contrato de arrendamento do espaço", "Pedir as contas e o inventário"],
           "promessa_t": ["Assinar o contrato-promessa de trespasse", "Confirmar o pagamento do sinal"],
           "trespasse": ["Assinar o contrato de trespasse"],
           "comunicacao": ["Comunicar o trespasse ao senhorio (no prazo de um mês)"],
           "fecho": ["Emitir a fatura da comissão", "Confirmar o pagamento da comissão", "Fechar e arquivar o processo"]},
    "en": {"angariacao": ["Visit the property", "Valuation", "Get the owner's identification", "Get the caderneta predial"],
           "mediacao": ["Sign the mediation contract", "File the signed contract"],
           "preparacao": ["Request the certidão permanente", "Book the energy certificate", "Photo session", "Check the use licence and technical sheet"],
           "comercializacao": ["Publish the listing", "Log the visits"],
           "reserva": ["Sign the CPCV", "Confirm the deposit payment", "Follow the buyer's loan"],
           "escritura": ["Book the deed", "Send the dossier to the notary or solicitor"],
           "arrendamento": ["Sign the lease", "Receive the deposit and first rent", "Check the lease was reported to the tax office"],
           "cliente": ["Meet the client", "Agree what they are looking for and the budget", "Get the client's identification"],
           "pesquisa": ["Search for properties", "Book and log the visits", "Present the offer"],
           "angariacao_t": ["Visit the business", "Value the business", "Get the transferor's identification"],
           "prep_t": ["Get the activity licence", "Get the lease of the premises", "Get the accounts and inventory"],
           "promessa_t": ["Sign the promissory transfer contract", "Confirm the deposit payment"],
           "trespasse": ["Sign the transfer contract"],
           "comunicacao": ["Notify the landlord of the transfer (within one month)"],
           "fecho": ["Issue the commission invoice", "Confirm the commission payment", "Close and archive the process"]},
    "fr": {"angariacao": ["Visiter le bien", "Faire l'estimation", "Obtenir l'identité du propriétaire", "Obtenir la caderneta predial"],
           "mediacao": ["Signer le mandat", "Classer le mandat signé"],
           "preparacao": ["Demander la certidão permanente", "Commander le certificat énergétique", "Séance photo", "Vérifier le permis d'habiter et la fiche technique"],
           "comercializacao": ["Publier l'annonce", "Noter les visites"],
           "reserva": ["Signer le CPCV", "Confirmer le paiement de l'acompte", "Suivre le prêt de l'acheteur"],
           "escritura": ["Fixer la date de l'acte", "Envoyer le dossier au notaire"],
           "arrendamento": ["Signer le bail", "Recevoir la caution et le premier loyer", "Vérifier la déclaration du bail aux impôts"],
           "cliente": ["Rencontrer le client", "Définir sa recherche et son budget", "Obtenir l'identité du client"],
           "pesquisa": ["Chercher des biens", "Fixer et noter les visites", "Présenter l'offre"],
           "angariacao_t": ["Visiter le commerce", "Estimer le fonds", "Obtenir l'identité du cédant"],
           "prep_t": ["Obtenir la licence d'activité", "Obtenir le bail du local", "Obtenir les comptes et l'inventaire"],
           "promessa_t": ["Signer la promesse de cession", "Confirmer le paiement de l'acompte"],
           "trespasse": ["Signer l'acte de cession"],
           "comunicacao": ["Informer le bailleur de la cession (dans le mois)"],
           "fecho": ["Émettre la facture de commission", "Confirmer le paiement de la commission", "Clôturer et archiver le dossier"]},
    "es": {"angariacao": ["Visitar el inmueble", "Hacer la valoración", "Pedir la identificación del propietario", "Pedir la caderneta predial"],
           "mediacao": ["Firmar el contrato de mediación", "Archivar el contrato firmado"],
           "preparacao": ["Pedir la certidão permanente", "Encargar el certificado energético", "Sesión de fotos", "Comprobar la licencia de uso y la ficha técnica"],
           "comercializacao": ["Publicar el anuncio", "Registrar las visitas"],
           "reserva": ["Firmar el CPCV", "Confirmar el pago de las arras", "Seguir el préstamo del comprador"],
           "escritura": ["Fijar la escritura", "Enviar el dosier al notario"],
           "arrendamento": ["Firmar el contrato de alquiler", "Recibir la fianza y la primera renta", "Comprobar la comunicación del contrato a Hacienda"],
           "cliente": ["Reunirse con el cliente", "Definir qué busca y el presupuesto", "Pedir la identificación del cliente"],
           "pesquisa": ["Buscar inmuebles", "Fijar y registrar las visitas", "Presentar la oferta"],
           "angariacao_t": ["Visitar el negocio", "Valorar el negocio", "Pedir la identificación del cedente"],
           "prep_t": ["Pedir la licencia de actividad", "Pedir el contrato de alquiler del local", "Pedir las cuentas y el inventario"],
           "promessa_t": ["Firmar el contrato de promesa de traspaso", "Confirmar el pago de las arras"],
           "trespasse": ["Firmar el contrato de traspaso"],
           "comunicacao": ["Comunicar el traspaso al arrendador (en un mes)"],
           "fecho": ["Emitir la factura de comisión", "Confirmar el pago de la comisión", "Cerrar y archivar el proceso"]},
}

PROP_TYPE_NAMES = {
    "pt": {"caderneta": "Caderneta predial", "certidao_permanente": "Certidão permanente", "licenca_utilizacao": "Licença de utilização",
           "certificado_energetico": "Certificado energético", "ficha_tecnica": "Ficha técnica da habitação", "plantas": "Plantas",
           "condominio": "Declaração do condomínio", "imi": "IMI e impostos", "distrate": "Hipoteca e distrate",
           "id_owner": "Identificação do proprietário", "procuracao": "Procuração", "habilitacao": "Habilitação de herdeiros",
           "contrato_mediacao": "Contrato de mediação", "ficha_angariacao": "Ficha de angariação", "ficha_visita": "Ficha de visita",
           "avaliacao": "Avaliação", "proposta": "Proposta", "cpcv": "CPCV", "sinal": "Comprovativo de sinal", "credito": "Crédito e avaliação bancária",
           "escritura": "Escritura ou DPA", "contrato_arrendamento": "Contrato de arrendamento", "caucao": "Caução e rendas",
           "licenca_atividade": "Licença de atividade", "contas_inventario": "Contas e inventário", "contrato_gestao": "Contrato de gestão do arrendamento", "revogacao_arrendamento": "Revogação do arrendamento", "promessa_trespasse": "Contrato-promessa de trespasse", "contrato_trespasse": "Contrato de trespasse", "comunicacao_senhorio": "Comunicação ao senhorio", "videos": "Vídeos", "id_client": "Identificação do cliente", "photos": "Fotografias", "prop_other": "Outro documento", "fatura_comissao": "Fatura emitida (comissão)", "despesa": "Despesa (fatura ou recibo)"},
    "en": {"caderneta": "Property tax record (caderneta)", "certidao_permanente": "Land registry certificate", "licenca_utilizacao": "Use licence",
           "certificado_energetico": "Energy certificate", "ficha_tecnica": "Housing technical sheet", "plantas": "Floor plans",
           "condominio": "Condominium statement", "imi": "Property tax (IMI)", "distrate": "Mortgage and release",
           "id_owner": "Owner identification", "procuracao": "Power of attorney", "habilitacao": "Heirs certificate",
           "contrato_mediacao": "Mediation contract", "ficha_angariacao": "Listing sheet", "ficha_visita": "Visit sheet",
           "avaliacao": "Valuation", "proposta": "Offer", "cpcv": "Promissory contract (CPCV)", "sinal": "Deposit receipt", "credito": "Loan and bank valuation",
           "escritura": "Deed", "contrato_arrendamento": "Lease contract", "caucao": "Deposit and rents",
           "licenca_atividade": "Activity licence", "contas_inventario": "Accounts and inventory", "contrato_gestao": "Lease management contract", "revogacao_arrendamento": "Lease termination agreement", "promessa_trespasse": "Promissory transfer contract", "contrato_trespasse": "Business transfer contract", "comunicacao_senhorio": "Notice to the landlord", "videos": "Videos", "id_client": "Client identification", "photos": "Photos", "prop_other": "Other document", "fatura_comissao": "Invoice issued (commission)", "despesa": "Expense (invoice or receipt)"},
    "es": {"caderneta": "Ficha catastral (caderneta)", "certidao_permanente": "Nota del registro (certidão)", "licenca_utilizacao": "Licencia de uso",
           "certificado_energetico": "Certificado energético", "ficha_tecnica": "Ficha técnica de la vivienda", "plantas": "Planos",
           "condominio": "Certificado de la comunidad", "imi": "IMI e impuestos", "distrate": "Hipoteca y cancelación",
           "id_owner": "Identificación del propietario", "procuracao": "Poder notarial", "habilitacao": "Declaración de herederos",
           "contrato_mediacao": "Contrato de mediación", "ficha_angariacao": "Ficha de captación", "ficha_visita": "Ficha de visita",
           "avaliacao": "Valoración", "proposta": "Oferta", "cpcv": "Contrato de arras (CPCV)", "sinal": "Justificante de arras", "credito": "Préstamo y tasación",
           "escritura": "Escritura", "contrato_arrendamento": "Contrato de alquiler", "caucao": "Fianza y rentas",
           "licenca_atividade": "Licencia de actividad", "contas_inventario": "Cuentas e inventario", "contrato_gestao": "Contrato de gestión del alquiler", "revogacao_arrendamento": "Resolución del alquiler", "promessa_trespasse": "Promesa de traspaso", "contrato_trespasse": "Contrato de traspaso", "comunicacao_senhorio": "Comunicación al arrendador", "videos": "Vídeos", "id_client": "Identificación del cliente", "photos": "Fotos", "prop_other": "Otro documento", "fatura_comissao": "Factura emitida (comisión)", "despesa": "Gasto (factura o recibo)"},
    "fr": {"caderneta": "Fiche fiscale (caderneta)", "certidao_permanente": "Extrait du registre foncier", "licenca_utilizacao": "Permis d'habiter",
           "certificado_energetico": "Certificat énergétique", "ficha_tecnica": "Fiche technique du logement", "plantas": "Plans",
           "condominio": "Attestation de copropriété", "imi": "Impôt foncier (IMI)", "distrate": "Hypothèque et mainlevée",
           "id_owner": "Identité du propriétaire", "procuracao": "Procuration", "habilitacao": "Certificat d'héritiers",
           "contrato_mediacao": "Mandat de vente", "ficha_angariacao": "Fiche de rentrée", "ficha_visita": "Bon de visite",
           "avaliacao": "Estimation", "proposta": "Offre", "cpcv": "Promesse de vente (CPCV)", "sinal": "Reçu d'acompte", "credito": "Prêt et estimation bancaire",
           "escritura": "Acte de vente", "contrato_arrendamento": "Bail", "caucao": "Caution et loyers",
           "licenca_atividade": "Licence d'activité", "contas_inventario": "Comptes et inventaire", "contrato_gestao": "Contrat de gestion locative", "revogacao_arrendamento": "Résiliation du bail", "promessa_trespasse": "Promesse de cession", "contrato_trespasse": "Acte de cession", "comunicacao_senhorio": "Notification au bailleur", "videos": "Vidéos", "id_client": "Identité du client", "photos": "Photos", "prop_other": "Autre document", "fatura_comissao": "Facture émise (commission)", "despesa": "Dépense (facture ou reçu)"},
}
STAGE_NAMES = {
    "pt": {"cliente": "Angariação do cliente", "pesquisa": "Pesquisa e visitas", "angariacao_t": "Angariação", "prep_t": "Preparação", "promessa_t": "Contrato-promessa", "trespasse": "Trespasse", "comunicacao": "Comunicação ao senhorio", "angariacao": "Angariação", "mediacao": "Contrato de mediação", "preparacao": "Preparação", "comercializacao": "Comercialização",
           "reserva": "Reserva e CPCV", "escritura": "Escritura", "arrendamento": "Arrendamento", "fecho": "Fecho"},
    "en": {"cliente": "Client intake", "pesquisa": "Search and visits", "angariacao_t": "Listing", "prep_t": "Preparation", "promessa_t": "Promissory contract", "trespasse": "Transfer", "comunicacao": "Notice to the landlord", "angariacao": "Listing", "mediacao": "Mediation contract", "preparacao": "Preparation", "comercializacao": "Marketing",
           "reserva": "Reservation and CPCV", "escritura": "Deed", "arrendamento": "Lease", "fecho": "Closing"},
    "es": {"cliente": "Captación del cliente", "pesquisa": "Búsqueda y visitas", "angariacao_t": "Captación", "prep_t": "Preparación", "promessa_t": "Promesa", "trespasse": "Traspaso", "comunicacao": "Aviso al arrendador", "angariacao": "Captación", "mediacao": "Contrato de mediación", "preparacao": "Preparación", "comercializacao": "Comercialización",
           "reserva": "Reserva y CPCV", "escritura": "Escritura", "arrendamento": "Alquiler", "fecho": "Cierre"},
    "fr": {"cliente": "Rentrée du client", "pesquisa": "Recherche et visites", "angariacao_t": "Rentrée du commerce", "prep_t": "Préparation", "promessa_t": "Promesse", "trespasse": "Cession", "comunicacao": "Avis au bailleur", "angariacao": "Rentrée du bien", "mediacao": "Mandat", "preparacao": "Préparation", "comercializacao": "Commercialisation",
           "reserva": "Réservation et CPCV", "escritura": "Acte", "arrendamento": "Location", "fecho": "Clôture"},
}
PROP_WORDS = {
    "pt": {"processes": "Processos", "archive": "Arquivo", "videos": "Vídeos", "photos": "Fotografias", "ids": "Identificação", "invoices": "Faturas", "expenses": "Despesas",
           "checklist": "Lista de documentos", "withdrawn": "Retirados"},
    "en": {"processes": "Processes", "archive": "Archive", "videos": "Videos", "photos": "Photos", "ids": "Identification", "invoices": "Invoices", "expenses": "Expenses",
           "checklist": "Document checklist", "withdrawn": "Withdrawn"},
    "es": {"processes": "Procesos", "archive": "Archivo", "videos": "Vídeos", "photos": "Fotos", "ids": "Identificación", "invoices": "Facturas", "expenses": "Gastos",
           "checklist": "Lista de documentos", "withdrawn": "Retirados"},
    "fr": {"processes": "Dossiers", "archive": "Archives", "videos": "Vidéos", "photos": "Photos", "ids": "Identité", "invoices": "Factures", "expenses": "Dépenses",
           "checklist": "Liste des documents", "withdrawn": "Retirés"},
}
ROLES = ["owner", "buyer", "tenant", "notary", "bank", "lawyer", "other"]


def flang(s):
    return s.get("folder_lang") or s.get("ui_lang") or "pt"


def prop_words(s):
    return PROP_WORDS.get(flang(s), PROP_WORDS["en"])


def prop_type_name(key, lang):
    return PROP_TYPE_NAMES.get(lang, PROP_TYPE_NAMES["en"]).get(key, key)


def stage_name(key, lang):
    return STAGE_NAMES.get(lang, STAGE_NAMES["en"]).get(key, key)


def base_business(b, s=None):
    """The built-in kind a business follows: a type made in Settings (PERMUTA, TERRENO...) borrows the stages of one."""
    if b in STAGES:
        return b
    for x in ((s or get_settings()).get("biz_custom") or []):
        if x.get("key") == b and x.get("base") in STAGES:
            return x["base"]
    return "sale"


def biz_code(x):
    return re.sub(r"[^A-Z0-9]", "", plain(str(x or "")).upper())[:16]


def businesses(s=None):
    """Every kind of process: [{key, code, base, custom, name}]."""
    s = s or get_settings()
    codes = s.get("biz_codes") or {}
    out = [{"key": b, "code": biz_code(codes.get(b)) or BIZ_CODES[b], "base": b, "custom": False, "name": ""} for b in BUSINESSES]
    for x in (s.get("biz_custom") or []):
        if x.get("key") and x.get("base") in STAGES:
            out.append({"key": x["key"], "code": biz_code(x.get("code") or x.get("name")), "base": x["base"], "custom": True,
                        "name": x.get("name") or ""})
    return out


def stages_of(p):
    return STAGES[base_business((p or {}).get("business"))]


def stage_docs(s, stage):
    """What a stage needs: the list from Settings, or the default one."""
    want = (s.get("stage_docs") or {}).get(stage)
    if not isinstance(want, list):
        want = STAGE_DOCS.get(stage, [])
    return [k for k in want if k in CHECK_KEYS]


# The starting tasks that wait for a document: filing that document ticks the task. Position in STAGE_TASKS -> kind.
TASK_DOCS = {
    "angariacao": {2: "id_owner", 3: "caderneta"}, "mediacao": {1: "contrato_mediacao"},
    "preparacao": {0: "certidao_permanente", 1: "certificado_energetico", 2: "photos"},
    "reserva": {0: "cpcv", 1: "sinal"}, "arrendamento": {0: "contrato_arrendamento"}, "fecho": {0: "fatura_comissao", 2: "__archive"},
    "cliente": {2: "id_client"}, "angariacao_t": {2: "id_owner"},
    "prep_t": {0: "licenca_atividade", 1: "contrato_arrendamento", 2: "contas_inventario"},
    "promessa_t": {0: "promessa_trespasse"}, "trespasse": {0: "contrato_trespasse"}, "comunicacao": {0: "comunicacao_senhorio"},
}


def task_doc(stage, title):
    """The kind of document a task waits for: found by its title in any language (a task renamed in Settings has none)."""
    t = plain(title)
    for lang in STAGE_TASKS.values():
        for i, x in enumerate(lang.get(stage, [])):
            if plain(x) == t:
                return TASK_DOCS.get(stage, {}).get(i, "")
    return ""


def tick_tasks(con, pid, doc_type):
    """Filing a document ticks the open tasks of the process that wait for that kind of document."""
    n = 0
    for t in rows(con.execute("SELECT id, title FROM tasks WHERE property_id=? AND doc_type=? AND (done_at IS NULL OR done_at='')", (pid, doc_type))):
        con.execute("UPDATE tasks SET done_at=?, done_by=? WHERE id=?", (now(), "auto", t["id"]))
        plog(con, pid, "task_done", {"task": t["title"], "auto": True})
        n += 1
    return n


def renewal_tasks(s=None, today=None):
    """A document of an open process that expires within 15 days (or has expired) and has no newer one gets a task
    "Renovar ..." in its stage, due on the expiry day. Filing the new document ticks it."""
    s = s or get_settings()
    today = today or date.today()
    lang = s.get("ui_lang") or "pt"
    word = {"pt": "Renovar", "en": "Renew", "fr": "Renouveler", "es": "Renovar"}.get(lang, "Renew")
    made = 0
    with lock:
        con = db(s)
        try:
            for p in list_properties(con, include_closed=False):
                newest = {}
                for d in property_docs(con, p["id"]):
                    if d["doc_type"] == "prop_other":
                        continue
                    if d["doc_type"] not in newest or (d.get("expires") or "9999") > (newest[d["doc_type"]].get("expires") or "9999"):
                        newest[d["doc_type"]] = d
                for k, d in newest.items():
                    if not d.get("expires") or (date.fromisoformat(d["expires"]) - today).days > 15:
                        continue
                    key = f"renew:{d['id']}"
                    if con.execute("SELECT 1 FROM tasks WHERE property_id=? AND auto_key=?", (p["id"], key)).fetchone():
                        continue
                    stage = d.get("stage") if d.get("stage") in stages_of(p) else type_stage(k, p)
                    con.execute("INSERT INTO tasks(property_id, stage, title, due, done_at, done_by, created, sort, doc_type, auto_key) "
                                "VALUES(?,?,?,?,?,?,?,?,?,?)",
                                (p["id"], stage, f"{word}: {prop_type_name(k, lang)}", d["expires"], "", "", now(), 99, k, key))
                    plog(con, p["id"], "task_added", {"task": f"{word}: {prop_type_name(k, lang)}", "auto": True})
                    made += 1
            con.commit()
        finally:
            con.close()
    return made


def stage_tasks(s, stage):
    want = (s.get("stage_tasks") or {}).get(stage)
    if isinstance(want, list):
        return [str(x).strip() for x in want if str(x).strip()]
    lang = s.get("ui_lang") or "pt"
    return STAGE_TASKS.get(lang, STAGE_TASKS["en"]).get(stage, [])


def type_stage(doc_type, p, current=None):
    """The stage a kind of document belongs to in this process. A document that fits nowhere goes to the current stage."""
    st = stages_of(p)
    home = PROP_HOME.get(doc_type) or ""
    if home in st:
        return home
    home = HOME_MAP.get(base_business((p or {}).get("business")), {}).get(home, home)
    if home in st:
        return home
    if home in ("reserva", "escritura") and "arrendamento" in st:
        return "arrendamento"
    if home == "arrendamento" and "reserva" in st:
        return "reserva"
    cur = current or (p or {}).get("stage")
    return cur if cur in st else st[0]


def stage_folder_name(p, stage, lang):
    st = stages_of(p)
    n = st.index(stage) + 1 if stage in st else 99
    return f"{n:02d} {stage_name(stage, lang)}"


def checklist_types(s, business):                     # kept for older screens: every document the process needs
    out = []
    for st in STAGES[base_business(business)]:
        out += [k for k in stage_docs(s, st) if k not in out]
    return out


def add_months(iso, months):
    import calendar
    y, m, d = int(iso[:4]), int(iso[5:7]), int(iso[8:10])
    m0 = m - 1 + months
    y, m = y + m0 // 12, m0 % 12 + 1
    d = min(d, calendar.monthrange(y, m)[1])
    return f"{y:04d}-{m:02d}-{d:02d}"


def default_expiry(doc_type, doc_date):
    m = PROP_VALIDITY.get(doc_type, 0)
    if not m or not re.fullmatch(r"\d{4}-\d{2}-\d{2}", doc_date or ""):
        return ""
    return add_months(doc_date, m)


def prop_folder_name(p):
    """REF-0123 - Rua da Liberdade 23. The reference comes first so folders sort by it."""
    ref = clean_part(p.get("ref") or "", " ")
    addr = clean_part(p.get("address") or "", " ")
    name = f"{ref} - {addr}" if addr else ref
    return clean_part(name[:60], " ") or f"Process {p.get('id')}"      # short: Windows paths stop at 260 characters


def property_root(s, p=None):
    w = prop_words(s)
    if p and p.get("archived_year"):
        return os.path.join(library(s), w["archive"], str(p["archived_year"]))
    return os.path.join(library(s), w["processes"])


def property_folder(s, p, stage=None, doc_type=None):
    """The process folder, or the folder of one document inside it."""
    base = os.path.join(property_root(s, p), prop_folder_name(p))
    if doc_type and PROP_SPECIAL.get(doc_type):
        return os.path.join(base, prop_words(s)[PROP_SPECIAL[doc_type]])
    if stage:
        return os.path.join(base, stage_folder_name(p, stage, flang(s)))
    return base


def get_property(con, pid):
    r = con.execute("SELECT * FROM properties WHERE id=?", (pid,)).fetchone()
    if not r:
        return None
    p = dict(r)
    try:
        p["na"] = json.loads(p.get("na") or "[]")
    except ValueError:
        p["na"] = []
    p["stage"] = p.get("stage") if p.get("stage") in stages_of(p) else stages_of(p)[0]
    p["state"] = p.get("state") if p.get("state") in STATES else "open"
    return p


def list_properties(con, include_closed=True):
    out = []
    codes = {}
    for r in con.execute("SELECT property_id, code FROM listings WHERE removed=0 AND code<>''"):
        codes.setdefault(r[0], []).append(r[1])
    for r in con.execute("SELECT id FROM properties ORDER BY ref COLLATE NOCASE"):
        p = get_property(con, r[0])
        if include_closed or (p["state"] == "open" and not p.get("archived_year")):
            p["listing_codes"] = codes.get(p["id"], [])
            out.append(p)
    return out


# ---------------------------------------------------------------- listings (V3.2): where a process is advertised
def list_listings(con, pid):
    return rows(con.execute("SELECT * FROM listings WHERE property_id=? AND removed=0 ORDER BY active DESC, published DESC, id DESC", (pid,)))


def save_listing(b):
    """A listing of a process on a portal: portal, the portal's own ad code (what callers quote), link, date, active."""
    pid = int(b.get("property_id") or 0)
    portal = str(b.get("portal") or "").strip()[:40]
    code = re.sub(r"\s+", "", str(b.get("code") or ""))[:40]
    url = str(b.get("url") or "").strip()[:500]
    if url and not re.match(r"https?://", url, re.I):
        url = "https://" + url
    if not code and url:                     # the ad code is usually the last number of the link
        m = re.findall(r"(\d{5,})", url)
        code = m[-1] if m else ""
    pub = str(b.get("published") or "").strip()[:10]
    if pub:
        try:
            date.fromisoformat(pub)
        except ValueError:
            raise ValueError("err_date")
    if not portal and not code and not url:
        raise ValueError("err_listing_empty")
    s = get_settings()
    with lock:
        con = db(s)
        try:
            if not con.execute("SELECT 1 FROM properties WHERE id=?", (pid,)).fetchone():
                raise ValueError("err_not_found")
            if b.get("id"):
                con.execute("UPDATE listings SET portal=?, code=?, url=?, published=?, active=?, note=? WHERE id=? AND property_id=?",
                            (portal, code, url, pub, 1 if b.get("active", True) else 0, str(b.get("note") or "")[:300], int(b["id"]), pid))
                lid = int(b["id"])
                plog(con, pid, "listing_edited", {"to": f"{portal} {code}".strip()})
            else:
                lid = con.execute("INSERT INTO listings(property_id, portal, code, url, published, active, note, created, user) VALUES(?,?,?,?,?,?,?,?,?)",
                                  (pid, portal, code, url, pub or date.today().isoformat(), 1, str(b.get("note") or "")[:300], now(),
                                   current_user(s))).lastrowid
                plog(con, pid, "listing_added", {"to": f"{portal} {code}".strip()})
            con.commit()
            return {"id": lid}
        finally:
            con.close()


def delete_listing(lid):
    with lock:
        con = db()
        try:
            r = con.execute("SELECT property_id, portal, code FROM listings WHERE id=?", (lid,)).fetchone()
            if r:
                con.execute("UPDATE listings SET removed=1 WHERE id=?", (lid,))
                plog(con, r[0], "listing_removed", {"to": f"{r[1]} {r[2]}".strip()})
                con.commit()
        finally:
            con.close()


def find_by_listing(q):
    """The process of an ad code (or part of a portal link)."""
    q = re.sub(r"\s+", "", str(q or ""))
    if len(q) < 4:
        return []
    con = db()
    try:
        return [r[0] for r in con.execute("SELECT DISTINCT property_id FROM listings WHERE removed=0 AND (code LIKE ? OR url LIKE ?)",
                                          (f"%{q}%", f"%{q}%"))]
    finally:
        con.close()


def norm_ref(x):
    return re.sub(r"[^0-9a-z]", "", plain(x or ""))


def current_user(s=None):
    s = s or get_settings()
    u = s.get("current_user") or ""
    return u if u in (s.get("users") or []) else ""


def plog(con, pid, action, detail=None):
    """History line of a process, with who did it."""
    d = dict(detail or {})
    d["property"] = pid
    u = current_user()
    if u:
        d["user"] = u
    log(con, None, action, d)


PROP_FIELDS = ("ref", "address", "place", "business", "typology", "owner_name", "owner_tax", "artigo", "descricao", "price", "note",
               "commission", "cpcv_date", "deed_date")


def save_property(con, p):
    """Creates or changes a process. Returns (id, old_folder_name or None when the folder name stays)."""
    ref = str(p.get("ref") or "").strip()
    if not ref or not clean_part(ref, " "):
        raise ValueError("err_prop_ref")
    business = p.get("business") if p.get("business") in [b["key"] for b in businesses()] else "sale"
    same = [r for r in con.execute("SELECT id, ref FROM properties")
            if norm_ref(r["ref"]) == norm_ref(ref) and r["id"] != (int(p["id"]) if p.get("id") else -1)]
    if same:
        raise ValueError("err_prop_ref_used")
    vals = {k: str(p.get(k) or "").strip() for k in PROP_FIELDS}
    vals["ref"], vals["business"] = ref, business
    for k in ("price",):                              # the commission stays as typed: "5%" or "9 000 €"
        if vals[k]:
            raw = re.sub(r"[\s€%]|eur", "", vals[k], flags=re.I)
            if re.fullmatch(r"\d{1,3}([.\s']\d{3})+(,\d{1,2})?", raw):      # 185.000 or 1.250.000,00: dots are thousands
                raw = re.sub(r"[.\s']", "", raw)
            a = parse_amount(raw)
            if a is None:
                raise ValueError("err_total")
            vals[k] = a
    for k in ("cpcv_date", "deed_date"):
        if vals[k]:
            try:
                date.fromisoformat(vals[k])
            except ValueError:
                raise ValueError("err_date")
    if p.get("id"):
        old = get_property(con, int(p["id"]))
        if not old:
            raise ValueError("err_not_found")
        if business != old["business"] and old["stage"] not in STAGES[base_business(business)]:
            con.execute("UPDATE properties SET stage=? WHERE id=?", (STAGES[base_business(business)][-2], old["id"]))
        sets = ", ".join(f"{k}=?" for k in vals)
        con.execute(f"UPDATE properties SET {sets}, updated=? WHERE id=?", tuple(vals.values()) + (now(), old["id"]))
        changes = {k: [old.get(k), v] for k, v in vals.items() if str(old.get(k) or "") != str(v)}
        if changes:
            plog(con, old["id"], "property_edited", {"ref": ref, "changes": changes})
        if business != old["business"]:
            add_stage_tasks(con, dict(old, business=business))
        moved = prop_folder_name(old) != prop_folder_name(dict(old, **vals)) or business != old["business"]
        return old["id"], (prop_folder_name(old) if moved else None)
    bst = STAGES[base_business(business)]
    stage = p.get("stage") if p.get("stage") in bst else bst[0]
    cols = list(vals) + ["stage", "state", "na", "created", "updated", "closed_at", "status"]
    cur = con.execute(f"INSERT INTO properties({', '.join(cols)}) VALUES({', '.join('?' * len(cols))})",
                      tuple(vals.values()) + (stage, "open", "[]", now(), now(), "", "open"))
    pid = cur.lastrowid
    pr = get_property(con, pid)
    add_stage_tasks(con, pr, done_before=stage)
    plog(con, pid, "property_created", {"ref": ref, "stage": stage})
    return pid, None


def add_stage_tasks(con, p, done_before=None):
    """The starting tasks of every stage of the process that has none yet. Tasks of stages before done_before are
    marked done: an old process organized now has already been through them."""
    s = get_settings()
    st = stages_of(p)
    have = {r[0] for r in con.execute("SELECT DISTINCT stage FROM tasks WHERE property_id=?", (p["id"],))}
    cut = st.index(done_before) if done_before in st else 0
    for i, stage in enumerate(st):
        if stage in have:
            continue
        for n, title in enumerate(stage_tasks(s, stage)):
            done = now() if i < cut else ""
            con.execute("INSERT INTO tasks(property_id, stage, title, due, done_at, done_by, created, sort, doc_type) VALUES(?,?,?,?,?,?,?,?,?)",
                        (p["id"], stage, title, "", done, "" if not done else "-", now(), n, task_doc(stage, title)))


def save_property_and_move(p):
    """Saves the process; when its reference, address or business changed, every document of it moves to the new folder
    and gets the new reference in its name (through update_document, so each move is in the history)."""
    s = get_settings()
    with lock:
        con = db(s)
        try:
            pid, old_folder = save_property(con, p)
            con.commit()
            pr = get_property(con, pid)
            prefix = _rel(s, property_folder(s, pr)) + "/"
            ids = [r[0] for r in con.execute("SELECT id, rel_path FROM documents WHERE removed=0 AND property_id=? AND family='property'", (pid,))
                   if not (r[1] or "").startswith(prefix)]     # also files left behind by an earlier rename
        finally:
            con.close()
        failed = []
        for i in ids:
            try:
                update_document(i, {})
            except (OSError, ValueError) as e:            # a file open in another program stays where it is
                print("process move: document", i, repr(e), flush=True)
                failed.append(i)
        if old_folder:
            old_dir = os.path.join(property_root(s, pr), old_folder)
            if os.path.isdir(old_dir):
                cleanup_tree(old_dir)
    if failed:
        raise PartialMove(pid, failed)
    return pid


class PartialMove(Exception):
    """The process was saved, but some of its files could not move (open in another program). Saving it again retries."""
    def __init__(self, pid, failed):
        super().__init__("err_prop_move_partial")
        self.pid, self.failed = pid, failed


def delete_property(pid):
    s = get_settings()
    with lock:
        con = db(s)
        try:
            n = con.execute("SELECT COUNT(*) FROM documents WHERE property_id=? AND removed=0", (pid,)).fetchone()[0]
            if n:
                raise ValueError("err_prop_has_docs")
            p = get_property(con, pid)
            if not p:
                raise ValueError("err_not_found")
            con.execute("UPDATE documents SET property_id=NULL WHERE property_id=?", (pid,))
            for t in ("tasks", "notes", "process_people"):
                con.execute(f"DELETE FROM {t} WHERE property_id=?", (pid,))
            con.execute("DELETE FROM properties WHERE id=?", (pid,))
            plog(con, pid, "property_deleted", {"ref": p["ref"]})
            con.commit()
            d = property_folder(s, p)
            if os.path.isdir(d):
                cleanup_tree(d)
        finally:
            con.close()


def cleanup_tree(folder):
    """Removes empty folders inside folder (and folder itself when it ends up empty). Never removes a file."""
    for root, dirs, files in os.walk(folder, topdown=False):
        try:
            if not os.listdir(root):
                os.rmdir(root)
        except OSError:
            pass


def make_process_folders(s, p):
    """All folders of a process exist from the start, so documents can also be dropped in from Explorer or Finder."""
    lang = flang(s)
    try:
        for st in stages_of(p):
            os.makedirs(os.path.join(property_folder(s, p), stage_folder_name(p, st, lang)), exist_ok=True)
        for k in ("photos", "ids"):
            os.makedirs(os.path.join(property_folder(s, p), prop_words(s)[k]), exist_ok=True)
    except OSError:
        pass


# ---- stage, state, archive

def set_stage(pid, stage):
    with lock:
        con = db()
        try:
            p = get_property(con, pid)
            if not p:
                raise ValueError("err_not_found")
            if stage not in stages_of(p):
                raise ValueError("err_stage")
            if p.get("archived_year"):
                raise ValueError("err_archived")
            con.execute("UPDATE properties SET stage=?, updated=? WHERE id=?", (stage, now(), pid))
            plog(con, pid, "stage", {"from": p["stage"], "to": stage})
            con.commit()
        finally:
            con.close()


def _move_process_folder(s, con, p, new_p):
    """Moves the whole process folder (open process <-> archive) and rewrites the paths of its documents."""
    src, dst = property_folder(s, p), property_folder(s, new_p)
    if os.path.normcase(src) == os.path.normcase(dst):
        return
    if os.path.exists(dst) and os.listdir(dst):
        raise ValueError("err_folder_exists")
    os.makedirs(os.path.dirname(dst), exist_ok=True)
    if os.path.isdir(src):
        try:
            if os.path.isdir(dst):
                os.rmdir(dst)
            shutil.move(src, dst)
        except PermissionError:
            raise ValueError("err_file_locked")
    old_rel, new_rel = _rel(s, src) + "/", _rel(s, dst) + "/"
    for d in rows(con.execute("SELECT id, rel_path FROM documents WHERE property_id=? AND family='property' AND removed=0", (p["id"],))):
        if (d["rel_path"] or "").startswith(old_rel):
            con.execute("UPDATE documents SET rel_path=? WHERE id=?", (new_rel + d["rel_path"][len(old_rel):], d["id"]))
    cleanup_empty(os.path.dirname(src), library(s))


def archive_process(pid, state="done", lang="pt"):
    """Closes the process: the folder moves to Arquivo/<year>, the final dossier zip is written inside it."""
    s = get_settings()
    if state not in ("done", "withdrawn"):
        state = "done"
    with lock:
        con = db(s)
        try:
            p = get_property(con, pid)
            if not p:
                raise ValueError("err_not_found")
            if p.get("archived_year"):
                raise ValueError("err_archived")
            year = str(date.today().year)
            new_p = dict(p, archived_year=year)
            _move_process_folder(s, con, p, new_p)
            con.execute("UPDATE properties SET state=?, archived_year=?, closed_at=?, updated=? WHERE id=?", (state, year, now(), now(), pid))
            tick_tasks(con, pid, "__archive")
            plog(con, pid, "archived", {"state": state, "year": year})
            con.commit()
        finally:
            con.close()
    try:
        r = export_dossier(pid, lang, into_process=True)
        return {"dossier": r["path"]}
    except ValueError:
        return {"dossier": ""}


def reopen_process(pid):
    s = get_settings()
    with lock:
        con = db(s)
        try:
            p = get_property(con, pid)
            if not p or not p.get("archived_year"):
                raise ValueError("err_not_found")
            new_p = dict(p, archived_year="")
            _move_process_folder(s, con, p, new_p)
            con.execute("UPDATE properties SET state='open', archived_year='', closed_at='', updated=? WHERE id=?", (now(), pid))
            con.execute("UPDATE tasks SET done_at='', done_by='' WHERE property_id=? AND doc_type='__archive' AND done_by='auto'", (pid,))
            plog(con, pid, "reopened", {})
            con.commit()
        finally:
            con.close()


# ---- tasks, notes, people

def process_tasks(con, pid):
    return rows(con.execute("SELECT * FROM tasks WHERE property_id=? ORDER BY sort, id", (pid,)))


def save_task(t):
    with lock:
        con = db()
        try:
            pid = int(t.get("property_id") or 0)
            p = get_property(con, pid)
            if not p:
                raise ValueError("err_not_found")
            due = (t.get("due") or "").strip()
            if due:
                try:
                    date.fromisoformat(due)
                except ValueError:
                    raise ValueError("err_date")
            if t.get("id"):
                old = con.execute("SELECT * FROM tasks WHERE id=? AND property_id=?", (int(t["id"]), pid)).fetchone()
                if not old:
                    raise ValueError("err_not_found")
                old = dict(old)
                title = str(t.get("title", old["title"]) or "").strip() or old["title"]
                done = old["done_at"]
                by = old["done_by"]
                if "done" in t:
                    if t["done"] and not done:
                        done, by = now(), current_user() or "-"
                    elif not t["done"]:
                        done, by = "", ""
                con.execute("UPDATE tasks SET title=?, due=?, done_at=?, done_by=? WHERE id=?",
                            (title, due if "due" in t else old["due"], done, by, old["id"]))
                if "done" in t and bool(t["done"]) != bool(old["done_at"]):
                    plog(con, pid, "task_done" if t["done"] else "task_undone", {"task": title})
                tid = old["id"]
            else:
                title = str(t.get("title") or "").strip()
                if not title:
                    raise ValueError("err_task_title")
                stage = t.get("stage") if t.get("stage") in stages_of(p) else p["stage"]
                n = con.execute("SELECT COALESCE(MAX(sort),0)+1 FROM tasks WHERE property_id=? AND stage=?", (pid, stage)).fetchone()[0]
                tid = con.execute("INSERT INTO tasks(property_id, stage, title, due, done_at, done_by, created, sort) VALUES(?,?,?,?,?,?,?,?)",
                                  (pid, stage, title, due, "", "", now(), n)).lastrowid
                plog(con, pid, "task_added", {"task": title})
            moved = complete_stages(con, get_property(con, pid)) if t.get("done") else ""
            con.commit()
            LAST_MOVE["stage"] = moved
            return tid
        finally:
            con.close()


def delete_task(tid):
    with lock:
        con = db()
        try:
            t = con.execute("SELECT * FROM tasks WHERE id=?", (tid,)).fetchone()
            if t:
                con.execute("DELETE FROM tasks WHERE id=?", (tid,))
                plog(con, t["property_id"], "task_deleted", {"task": t["title"]})
                con.commit()
        finally:
            con.close()


def add_note(pid, text):
    text = str(text or "").strip()
    if not text:
        raise ValueError("err_note_empty")
    with lock:
        con = db()
        try:
            if not get_property(con, pid):
                raise ValueError("err_not_found")
            con.execute("INSERT INTO notes(property_id, ts, user, text) VALUES(?,?,?,?)", (pid, now(), current_user(), text))
            con.commit()
        finally:
            con.close()


def list_people(con, q=""):
    out = rows(con.execute("SELECT * FROM people ORDER BY name COLLATE NOCASE"))
    if q:
        pq = plain(q)
        out = [x for x in out if pq in plain(" ".join(str(x.get(k) or "") for k in ("name", "tax", "phone", "email", "note")))]
    for x in out:
        x["processes"] = rows(con.execute("SELECT pp.role, p.id, p.ref, p.address FROM process_people pp JOIN properties p ON p.id=pp.property_id "
                                          "WHERE pp.person_id=? ORDER BY p.ref", (x["id"],)))
        x["rentals"] = rows(con.execute("SELECT id, ref, address, active, CASE WHEN owner_id=? THEN 'owner' ELSE 'tenant' END AS role FROM rentals "
                                        "WHERE owner_id=? OR tenant_id=? ORDER BY ref", (x["id"], x["id"], x["id"])))
    return out


PERSON_EXTRA = ["marital", "regime", "spouse", "id_number", "id_valid", "nationality", "profession", "birth"]


def save_person(c):
    name = str(c.get("name") or "").strip()
    if not name:
        raise ValueError("err_person_name")
    tax = str(c.get("tax") or "").strip()
    vals = (name, tax, str(c.get("phone") or "").strip(), str(c.get("email") or "").strip(), str(c.get("address") or "").strip(),
            str(c.get("note") or "").strip())
    with lock:
        con = db()
        try:
            if tax:
                same = con.execute("SELECT id FROM people WHERE tax<>'' AND id<>? ", (int(c.get("id") or 0),)).fetchall()
                for r in same:
                    if same_tax(con.execute("SELECT tax FROM people WHERE id=?", (r[0],)).fetchone()[0], tax):
                        raise ValueError("err_person_tax_used")
            if c.get("id"):
                con.execute("UPDATE people SET name=?, tax=?, phone=?, email=?, address=?, note=? WHERE id=?", vals + (int(c["id"]),))
                pid = int(c["id"])
            else:
                pid = con.execute("INSERT INTO people(name, tax, phone, email, address, note, created) VALUES(?,?,?,?,?,?,?)", vals + (now(),)).lastrowid
            for k in PERSON_EXTRA:
                if k in c:
                    con.execute(f"UPDATE people SET {k}=? WHERE id=?", (str(c.get(k) or "").strip()[:200], pid))
            con.commit()
            return pid
        finally:
            con.close()


def delete_person(person_id):
    with lock:
        con = db()
        try:
            if con.execute("SELECT 1 FROM process_people WHERE person_id=?", (person_id,)).fetchone():
                raise ValueError("err_person_linked")
            con.execute("DELETE FROM people WHERE id=?", (person_id,))
            con.commit()
        finally:
            con.close()


def link_person(pid, person_id, role, on=True):
    role = role if role in ROLES else "other"
    with lock:
        con = db()
        try:
            p = get_property(con, pid)
            who = con.execute("SELECT name FROM people WHERE id=?", (person_id,)).fetchone()
            if not p or not who:
                raise ValueError("err_not_found")
            con.execute("DELETE FROM process_people WHERE property_id=? AND person_id=? AND role=?", (pid, person_id, role))
            if on:
                con.execute("INSERT INTO process_people(property_id, person_id, role) VALUES(?,?,?)", (pid, person_id, role))
            plog(con, pid, "person_linked" if on else "person_unlinked", {"person": who[0], "role": role})
            con.commit()
        finally:
            con.close()


def process_people(con, pid):
    return rows(con.execute("SELECT pp.role, x.* FROM process_people pp JOIN people x ON x.id=pp.person_id WHERE pp.property_id=? "
                            "ORDER BY pp.role, x.name", (pid,)))


# ---- documents of a process

def build_prop_name(pattern, values, rep=" ", date_fmt="YMD", max_len=140):
    vals = {"type": values.get("type", ""), "ref": values.get("ref", ""), "date": format_date(values.get("doc_date", ""), date_fmt),
            "number": values.get("number", ""), "address": values.get("address", ""), "issuer": values.get("issuer", "")}
    out = []
    for part in re.split(r"(\{[a-z]+\})", pattern or "{type}_{ref}_{date}"):
        m = re.fullmatch(r"\{([a-z]+)\}", part)
        if m:
            out.append(clean_part(vals.get(m.group(1), ""), rep))
        else:
            out.append(part if re.fullmatch(r"[ _\-.]*", part) else clean_part(part, rep))
    name = "".join(out)
    name = re.sub(r"(^[_\- ]+|[_\- ]+$)", "", name)
    name = re.sub(r"([_\-])[_\- ]*\1+", r"\1", name)
    name = re.sub(r" {2,}", " ", name)
    name = clean_part(name, rep) or "document"
    return name[:max_len].rstrip(" .")


def prop_doc_name(s, p, f):
    if f.get("doc_type") == "photos":
        return clean_part(p["ref"], s["replace_char"]) + "_001"        # unique_path counts on: _001, _001 (2)... see photo_base
    return build_prop_name(s.get("prop_name_pattern") or DEFAULT_SETTINGS["prop_name_pattern"],
                           {"type": prop_type_name(f["doc_type"], flang(s)), "ref": p["ref"], "doc_date": f["doc_date"],
                            "number": f.get("number", ""), "address": p.get("address", ""), "issuer": f.get("party_name", "")},
                           s["replace_char"], date_fmt=s.get("date_format", "DMY"))


def photo_base(folder, ref, rep):
    """REF-0123_001, _002... the next free number in the photos folder."""
    stem = clean_part(ref, rep) + "_"
    n = 0
    if os.path.isdir(folder):
        for f in os.listdir(folder):
            m = re.fullmatch(re.escape(stem) + r"(\d{3,})(?: \(\d+\))?\.[A-Za-z]+", f)
            if m:
                n = max(n, int(m.group(1)))
    return f"{stem}{n + 1:03d}"


def validate_prop_fields(con, f):
    try:
        pid = int(f.get("property_id") or 0)
    except (TypeError, ValueError):
        pid = 0
    p = get_property(con, pid) if pid else None
    if not p:
        raise ValueError("err_prop_missing")
    f["property_id"] = pid
    if f.get("doc_type") not in PROP_TYPE_KEYS:
        raise ValueError("err_prop_type")
    if not f.get("doc_date"):                 # no date on the document: today's date, never a reason to refuse it
        f["doc_date"] = date.today().isoformat()
    try:
        date.fromisoformat(f.get("doc_date", ""))
    except ValueError:
        raise ValueError("err_date")
    exp = (f.get("expires") or "").strip()
    if exp:
        try:
            date.fromisoformat(exp)
        except ValueError:
            raise ValueError("err_expires")
        if exp < f["doc_date"]:
            raise ValueError("err_expires_before")
    f["expires"] = exp
    st = f.get("stage")
    f["stage"] = st if st in stages_of(p) and f["doc_type"] == "prop_other" else type_stage(f["doc_type"], p)
    return p


def first_company_id(con):
    ensure_default_company(con, get_settings().get("ui_lang") or "pt")
    return con.execute("SELECT MIN(id) FROM companies").fetchone()[0]


def doc_folder(s, p, f):
    return property_folder(s, p, f.get("stage"), f.get("doc_type"))


def file_property_doc(src_path, f, force=False):
    """Files one inbox file as a document of a process: one copy, in the process folder, checked and locked.
    Photos keep their image format; every other image becomes a PDF."""
    s = fix_folder_lang(get_settings())
    with lock:
        con = db(s)
        made = None
        tmp_pdf = None
        try:
            p = validate_prop_fields(con, f)
            ext = os.path.splitext(src_path)[1].lower()
            keep_image = (f["doc_type"] == "photos" and ext in IMAGE_EXT) or ext == ".docx"     # contracts stay Word files
            if ext != ".pdf" and not keep_image:
                tmp_pdf = src_path + ".converting.pdf"
                image_to_pdf(src_path, tmp_pdf)
                source_file = tmp_pdf
            else:
                source_file = src_path
            digest = sha256_file(source_file)
            dups = rows(con.execute("SELECT id, rel_path FROM documents WHERE removed=0 AND sha256=?", (digest,)))
            if dups and not force:
                return {"duplicate": dups}
            folder = doc_folder(s, p, f)
            base = photo_base(folder, p["ref"], s["replace_char"]) if f["doc_type"] == "photos" else prop_doc_name(s, p, f)
            made = _place_copy(source_file, folder, base, digest, ext=(".jpg" if ext == ".jpeg" else ext) if keep_image else ".pdf")
            rel = _rel(s, made)
            cur = con.execute(
                "INSERT INTO documents(company_id, kind, doc_date, number, party_tax, party_name, total, currency, vat, category, paid, note, "
                "rel_path, sha256, original_name, source, atcud, filed_at, updated_at, rel_path2, doc_type, family, property_id, expires, stage) "
                "VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
                (first_company_id(con), "doc", f["doc_date"], str(f.get("number", "")).strip(), "", str(f.get("party_name") or "").strip(),
                 "", "", "", "", 0, str(f.get("note", "")).strip(), rel, digest, os.path.basename(src_path), f.get("source", "manual"),
                 "", now(), now(), "", f["doc_type"], "property", p["id"], f["expires"], f["stage"]))
            doc_id = cur.lastrowid
            try:
                import readers
                con.execute("UPDATE documents SET body=? WHERE id=?", (readers.pdf_text(made), doc_id))
            except Exception:
                pass
            log(con, doc_id, "filed", {"file": rel, "sha256": digest, "from": os.path.basename(src_path), "property": p["id"],
                                       "ref": p["ref"], "user": current_user(s), "forced_duplicate": bool(dups)})
            tick_tasks(con, p["id"], f["doc_type"])
            learn_numbers(con, p, f)
            exp_id = None
            if f["doc_type"] == "despesa":
                exp_id = add_expense(con, {"property_id": p["id"], "exp_date": f["doc_date"], "category": f.get("exp_cat") or guess_exp_cat(f),
                                           "supplier": f.get("party_short") or f.get("party_name") or "", "supplier_tax": f.get("party_tax") or "",
                                           "amount": f.get("total") or "", "note": f.get("note") or "", "doc_id": doc_id}, s)
            advanced = auto_advance(con, p, f)
            advanced = complete_stages(con, p, s) or advanced
            con.commit()
        except Exception:
            if made:
                try:
                    make_writable(made)
                    os.remove(made)
                except OSError:
                    pass
            raise
        finally:
            con.close()
            if tmp_pdf and os.path.exists(tmp_pdf):
                os.remove(tmp_pdf)
        try:
            os.remove(src_path)
        except OSError:
            pass
        if exp_id and s.get("ia_auto"):
            try:
                send_to_ia([exp_id])
            except Exception as e:
                print("Invoice Archive copy failed:", repr(e), flush=True)
        if f["doc_type"] == "fatura_comissao" and s.get("ia_auto_income"):
            try:
                send_docs_to_ia([doc_id])
            except Exception as e:
                print("Invoice Archive copy failed:", repr(e), flush=True)
        return {"id": doc_id, "rel_path": rel, "rel_path2": "", "advanced": advanced, "expense": exp_id}


def auto_advance(con, p, f):
    """A document that belongs to a later stage moves the process to that stage (a CPCV: Reserva e CPCV).
    Never backwards, and never for photos, identification or other documents, which belong to every stage."""
    if p.get("archived_year") or p.get("state", "open") != "open":
        return ""
    if f["doc_type"] == "prop_other" or PROP_SPECIAL.get(f["doc_type"]):
        return ""
    st = stages_of(p)
    to = f.get("stage")
    if to not in st or st.index(to) <= st.index(p["stage"]):
        return ""
    con.execute("UPDATE properties SET stage=?, updated=? WHERE id=?", (to, now(), p["id"]))
    plog(con, p["id"], "stage", {"from": p["stage"], "to": to, "auto": True})
    p["stage"] = to
    return to


def update_property_doc(doc_id, f):
    s = fix_folder_lang(get_settings())
    with lock:
        con = db(s)
        try:
            old = con.execute("SELECT * FROM documents WHERE id=? AND removed=0", (doc_id,)).fetchone()
            if not old:
                raise ValueError("err_not_found")
            old = dict(old)
            merged = dict(old)
            keys = ("doc_date", "number", "party_name", "note", "doc_type", "property_id", "expires", "stage")
            merged.update({k: v for k, v in f.items() if k in keys})
            p = validate_prop_fields(con, merged)
            src = doc_abs(s, old, 0)
            if not (src and os.path.exists(src)):
                raise ValueError("err_file_missing")
            folder = doc_folder(s, p, merged)
            if merged["doc_type"] == "photos":
                same_place = os.path.normcase(os.path.dirname(os.path.abspath(src))) == os.path.normcase(os.path.abspath(folder))
                base = os.path.splitext(os.path.basename(src))[0] if same_place and re.fullmatch(
                    re.escape(clean_part(p["ref"], s["replace_char"])) + r"_\d{3,}( \(\d+\))?", os.path.splitext(os.path.basename(src))[0]) \
                    else photo_base(folder, p["ref"], s["replace_char"])
            else:
                base = prop_doc_name(s, p, merged)
            dest = _move_locked(src, folder, base, library(s))
            rel = _rel(s, dest)
            changes = {k: [old.get(k), merged.get(k)] for k in keys if str(old.get(k) or "") != str(merged.get(k) or "")}
            if rel != old["rel_path"]:
                changes["file"] = [old["rel_path"], rel]
            con.execute("UPDATE documents SET doc_date=?, number=?, party_name=?, note=?, doc_type=?, property_id=?, expires=?, stage=?, rel_path=?, "
                        "updated_at=? WHERE id=?",
                        (merged["doc_date"], str(merged.get("number") or "").strip(), str(merged.get("party_name") or "").strip(),
                         str(merged.get("note") or "").strip(), merged["doc_type"], p["id"], merged["expires"], merged["stage"], rel, now(), doc_id))
            if changes:
                log(con, doc_id, "edited", dict(changes, user=current_user(s)) if current_user(s) else changes)
            con.commit()
            return {"id": doc_id, "rel_path": rel, "rel_path2": ""}
        finally:
            con.close()


def property_docs(con, pid):
    return rows(con.execute("SELECT * FROM documents WHERE removed=0 AND family='property' AND property_id=? ORDER BY doc_date DESC, id DESC", (pid,)))


def property_invoices(con, pid):
    return rows(con.execute("SELECT * FROM documents WHERE removed=0 AND family='invoice' AND property_id=? ORDER BY doc_date DESC, id DESC", (pid,)))


def doc_state(d, today, alert_days):
    """ok, soon (expires within alert_days) or expired, from the document's valid-until date."""
    exp = d.get("expires") or ""
    if not exp:
        return "ok", None
    left = (date.fromisoformat(exp) - today).days
    if left < 0:
        return "expired", left
    if left <= alert_days:
        return "soon", left
    return "ok", left


def checklist(s, p, docs, today=None, invoices=None):
    """One line per document the process needs, stage by stage: its newest document of that kind and how it stands.
    Stages after the current one show their documents as "later"."""
    today = today or date.today()
    days = int(s.get("alert_days") or 30)
    st = stages_of(p)
    cur = st.index(p["stage"]) if p.get("stage") in st else 0
    out = []
    for i, stage in enumerate(st):
        for k in stage_docs(s, stage):
            if k == "fatura_comissao":
                mine = [d for d in docs if d["doc_type"] == k] + [d for d in (invoices or []) if d.get("kind") == "income"]
            else:
                mine = [d for d in docs if d["doc_type"] == k]
            best = max(mine, key=lambda d: (d.get("expires") or "9999", d["doc_date"], d["id"])) if mine else None
            item = {"type": k, "stage": stage, "doc": {"id": best["id"], "doc_date": best["doc_date"], "expires": best.get("expires") or ""} if best else None,
                    "count": len(mine), "left": None}
            if k in (p.get("na") or []):
                item["state"] = "na"
            elif best:
                item["state"], item["left"] = doc_state(best, today, days)
            elif i > cur and not p.get("archived_year"):
                item["state"] = "later"
            else:
                item["state"] = "missing"
            out.append(item)
    return out


def task_flags(tasks, p, today):
    st = stages_of(p)
    cur = st.index(p["stage"]) if p["stage"] in st else 0
    open_ = [t for t in tasks if not t["done_at"]]
    overdue = [t for t in open_ if t["due"] and t["due"] < today.isoformat()]
    now_open = [t for t in open_ if t["stage"] in st and st.index(t["stage"]) <= cur]
    nxt = sorted([t for t in open_ if t["due"]], key=lambda t: t["due"])
    # with no dated task: the first open task of the current stage, then of the stages before it (latest first)
    here = sorted(now_open, key=lambda t: (-st.index(t["stage"]), t.get("sort") or 0, t["id"]))
    return overdue, now_open, (nxt[0] if nxt else (here[0] if here else None))


def property_summary(s, con, p, today=None):
    today = today or date.today()
    docs = property_docs(con, p["id"])
    inv = property_invoices(con, p["id"])
    cl = checklist(s, p, docs, today, inv)
    need = [c for c in cl if c["state"] not in ("na", "later")]
    have = [c for c in need if c["state"] in ("ok", "soon")]
    open_ = p["state"] == "open" and not p.get("archived_year")
    tasks = process_tasks(con, p["id"])
    overdue, now_open, nxt = task_flags(tasks, p, today)
    stage_need = [c for c in cl if c["stage"] == p["stage"] and c["state"] not in ("na", "later")]
    return {"done": len(have), "needed": len(need),
            "missing": len([c for c in need if c["state"] == "missing"]),
            "soon": len([c for c in cl if c["state"] == "soon"]) if open_ else 0,
            "expired": len([c for c in cl if c["state"] == "expired"]) if open_ else 0,
            "overdue": len(overdue) if open_ else 0, "tasks_open": len(now_open),
            "stage_done": len([c for c in stage_need if c["state"] in ("ok", "soon")]), "stage_needed": len(stage_need),
            "next_task": {"title": nxt["title"], "due": nxt["due"]} if nxt else None,
            "deed_days": (date.fromisoformat(p["deed_date"]) - today).days if p.get("deed_date") and open_ else None,
            "docs": len(docs),
            "owners": [x["name"] for x in process_people(con, p["id"]) if x["role"] == "owner"],
            "buyers": [x["name"] for x in process_people(con, p["id"]) if x["role"] == "buyer"]}


def alerts(s=None, today=None):
    """What needs attention in open processes, most urgent first: expired or expiring documents (every document with a
    valid-until date, not only the checklist ones), overdue tasks, a deed within 7 days."""
    s = s or get_settings()
    today = today or date.today()
    days = int(s.get("alert_days") or 30)
    con = db(s)
    try:
        out = []
        for p in list_properties(con, include_closed=False):
            base = {"property_id": p["id"], "ref": p["ref"], "address": p["address"]}
            newest = {}
            for d in property_docs(con, p["id"]):           # an older document replaced by a newer one of the same kind is not an alert
                if d.get("expires") and (d["doc_type"] not in newest or d["expires"] > newest[d["doc_type"]]["expires"]):
                    newest[d["doc_type"]] = d
            for d in newest.values():
                st, left = doc_state(d, today, days)
                if st in ("soon", "expired"):
                    out.append(dict(base, kind="doc", doc_id=d["id"], doc_type=d["doc_type"], expires=d["expires"], left=left, state=st))
            for t in process_tasks(con, p["id"]):
                if not t["done_at"] and t["due"]:
                    left = (date.fromisoformat(t["due"]) - today).days
                    if left < 0 or left <= 2:
                        out.append(dict(base, kind="task", task=t["title"], expires=t["due"], left=left, state="expired" if left < 0 else "soon"))
            if p.get("deed_date"):
                left = (date.fromisoformat(p["deed_date"]) - today).days
                if 0 <= left <= 7:
                    out.append(dict(base, kind="deed", expires=p["deed_date"], left=left, state="soon"))
        return sorted(out, key=lambda a: a["left"])
    finally:
        con.close()


def match_property(con, hints):
    """Finds the process a document belongs to from what the reader found: matrix article, land registry number,
    the reference or the address. Only open processes. Returns (id, how) or (None, '')."""
    props = list_properties(con, include_closed=False)
    art, desc = hints.get("artigo") or "", hints.get("descricao") or ""
    if art:
        hit = [p for p in props if p.get("artigo") and re.sub(r"\D", "", p["artigo"]) == re.sub(r"\D", "", art)]
        if len(hit) == 1:
            return hit[0]["id"], "artigo"
    if desc:
        hit = [p for p in props if p.get("descricao") and re.sub(r"\D", "", p["descricao"]) == re.sub(r"\D", "", desc)]
        if len(hit) == 1:
            return hit[0]["id"], "descricao"
    hay = norm_ref((hints.get("filename") or "") + " " + (hints.get("text") or "")[:4000])
    hit = [p for p in props if len(norm_ref(p["ref"])) >= 3 and norm_ref(p["ref"]) in hay]
    if len(hit) == 1:
        return hit[0]["id"], "ref"
    text = plain(hints.get("text") or "")[:20000]
    if text:
        hit = []
        for p in props:
            a = re.split(r",", plain(p.get("address") or ""))[0].strip()
            if len(a) >= 8 and a in text:
                hit.append(p)
        if len(hit) == 1:
            return hit[0]["id"], "address"
    return None, ""


def build_checklist_xlsx(s, p, cl, docs, invoices, lang):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    W = {"pt": ["Etapa", "Documento", "Estado", "Data", "Válido até", "Ficheiro"], "en": ["Stage", "Document", "Status", "Date", "Valid until", "File"],
         "es": ["Etapa", "Documento", "Estado", "Fecha", "Válido hasta", "Archivo"], "fr": ["Étape", "Document", "Statut", "Date", "Valable jusqu'au", "Fichier"]}
    ST = {"pt": {"ok": "OK", "soon": "Expira em breve", "expired": "Expirado", "missing": "Em falta", "na": "Não se aplica", "later": "Mais tarde"},
          "en": {"ok": "OK", "soon": "Expires soon", "expired": "Expired", "missing": "Missing", "na": "Not applicable", "later": "Later"},
          "es": {"ok": "OK", "soon": "Caduca pronto", "expired": "Caducado", "missing": "Falta", "na": "No aplica", "later": "Más adelante"},
          "fr": {"ok": "OK", "soon": "Expire bientôt", "expired": "Expiré", "missing": "Manquant", "na": "Sans objet", "later": "Plus tard"}}
    head, st = W.get(lang, W["en"]), ST.get(lang, ST["en"])
    by_id = {d["id"]: d for d in docs + list(invoices or [])}
    wb = Workbook()
    ws = wb.active
    ws.title = PROP_WORDS.get(lang, PROP_WORDS["en"])["checklist"][:31]
    ws.append([p["ref"], p.get("address") or "", p.get("place") or ""])
    ws["A1"].font = Font(bold=True, size=13)
    ws.append([])
    ws.append(head)
    for c in ws[3]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="000000")
    for c in cl:
        d = by_id.get(c["doc"]["id"]) if c["doc"] else None
        f = d.get("rel_path") or d.get("rel_path2") or "" if d else ""
        ws.append([stage_name(c["stage"], lang), prop_type_name(c["type"], lang), st.get(c["state"], c["state"]),
                   date.fromisoformat(d["doc_date"]) if d else None,
                   date.fromisoformat(d["expires"]) if d and d.get("expires") else None, os.path.basename(f)])
    listed = {c["doc"]["id"] for c in cl if c["doc"]}
    for d in docs:
        if d["id"] not in listed:
            ws.append([stage_name(d.get("stage") or "", lang), prop_type_name(d["doc_type"], lang), "", date.fromisoformat(d["doc_date"]),
                       date.fromisoformat(d["expires"]) if d.get("expires") else None, os.path.basename(d["rel_path"])])
    for row in ws.iter_rows(min_row=4):
        for c in (row[3], row[4]):
            c.number_format = "yyyy-mm-dd"
    for col, w in zip("ABCDEF", (22, 34, 16, 12, 14, 60)):
        ws.column_dimensions[col].width = w
    if invoices:
        ws2 = wb.create_sheet(PROP_WORDS.get(lang, PROP_WORDS["en"])["invoices"][:31])
        ws2.append(SUMMARY_HEAD.get(lang, SUMMARY_HEAD["en"])[:9])
        for c in ws2[1]:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor="000000")
        for d in invoices:
            ws2.append([date.fromisoformat(d["doc_date"]), kind_label(dict(s, ui_lang=lang), d["kind"]), doc_type_name(d.get("doc_type"), lang),
                        d["party_name"], d["party_tax"], d["number"], signed_total(d), d["currency"], d["vat"]])
        for row in ws2.iter_rows(min_row=2):
            row[0].number_format = "yyyy-mm-dd"
            row[6].number_format = "#,##0.00"
        for col, w in zip("ABCDEFGHI", (12, 11, 20, 34, 18, 22, 12, 9, 10)):
            ws2.column_dimensions[col].width = w
    bio = io.BytesIO()
    brand_xlsx(wb)
    wb.save(bio)
    return bio.getvalue()


def export_dossier(pid, lang="pt", with_invoices=True, into_process=False):
    """One zip with everything about a process: its documents in their folders, its invoices, and the checklist.
    into_process: the zip is written into the (archived) process folder itself, as its final dossier."""
    s = get_settings()
    con = db(s)
    try:
        p = get_property(con, pid)
        if not p:
            raise ValueError("err_not_found")
        docs = property_docs(con, pid)
        invoices = property_invoices(con, pid) if with_invoices else []
    finally:
        con.close()
    if not docs and not invoices:
        raise ValueError("err_nothing_to_export")
    w = PROP_WORDS.get(lang, PROP_WORDS["en"])
    cl = checklist(s, p, docs, invoices=invoices)
    stamp = date.today().isoformat()
    if into_process:
        out_dir = property_folder(s, p)
        out = unique_path(out_dir, clean_part(f"Dossier {p['ref']} {stamp}", " "), ".zip")
    else:
        out_dir = export_dir(s)
        out = unique_path(out_dir, clean_part(f"{prop_folder_name(p)} {stamp}", " "), ".zip")
    os.makedirs(out_dir, exist_ok=True)
    missing = []
    used = set()

    def arc(folder, path):
        name = folder + "/" + os.path.basename(path)
        b, e = os.path.splitext(name)
        n = 2
        while name in used:
            name = f"{b} ({n}){e}"
            n += 1
        used.add(name)
        return name
    base = property_folder(s, p)
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for d in docs:
            pth = doc_abs(s, d)
            if os.path.exists(pth):
                rel = os.path.relpath(os.path.dirname(pth), base).replace("\\", "/")
                z.write(pth, arc(rel if not rel.startswith("..") else "Outros", pth))
            else:
                missing.append(d["rel_path"])
        for d in invoices:
            pth = doc_abs(s, d)
            if os.path.exists(pth):
                z.write(pth, arc(w["invoices"], pth))
            else:
                missing.append(d.get("rel_path") or d.get("rel_path2") or "")
        z.writestr(clean_part(w["checklist"], " ") + ".xlsx", build_checklist_xlsx(s, p, cl, docs, invoices, lang))
    if into_process:
        make_readonly(out)
    con = db(s)
    try:
        plog(con, pid, "dossier_exported", {"ref": p["ref"], "zip": out, "count": len(docs) + len(invoices), "missing": missing})
        con.commit()
    finally:
        con.close()
    return {"path": out, "count": len(docs) + len(invoices), "missing": missing}


# ---- V1 to V2

V1_STATUS_STAGE = {"prospect": "angariacao", "active": "comercializacao", "reserved": "reserva", "closed": "fecho", "withdrawn": "comercializacao"}


def migrate_v1():
    """Once: V1 properties become processes (stage from their status, owner as a person, starting tasks), and their
    documents move from Imóveis/REF/01 Imóvel/... to Processos/REF/<stage folder>/..."""
    s = get_settings()
    if s.get("layout_v", 0) >= 2:
        return {"moved": 0}
    moved = 0
    with lock:
        con = db(s)
        try:
            for r in rows(con.execute("SELECT * FROM properties")):
                if r.get("stage"):
                    continue
                stage = V1_STATUS_STAGE.get(r.get("status") or "", "comercializacao")
                if r.get("business") == "rent" and stage == "reserva":
                    stage = "arrendamento"
                state = "withdrawn" if r.get("status") == "withdrawn" else "open"
                con.execute("UPDATE properties SET stage=?, state=? WHERE id=?", (stage, state, r["id"]))
                p = get_property(con, r["id"])
                add_stage_tasks(con, p, done_before=stage)
                if r.get("owner_name"):
                    pe = con.execute("INSERT INTO people(name, tax, phone, email, address, note, created) VALUES(?,?,?,?,?,?,?)",
                                     (r["owner_name"], r.get("owner_tax") or "", "", "", "", "", now())).lastrowid
                    con.execute("INSERT INTO process_people(property_id, person_id, role) VALUES(?,?,?)", (r["id"], pe, "owner"))
            for d in rows(con.execute("SELECT id, doc_type, property_id FROM documents WHERE family='property' AND (stage IS NULL OR stage='')")):
                p = get_property(con, d["property_id"]) if d["property_id"] else None
                if p:
                    con.execute("UPDATE documents SET stage=? WHERE id=?", (type_stage(d["doc_type"], p), d["id"]))
            con.commit()
            ids = [r[0] for r in con.execute("SELECT id FROM documents WHERE family='property' AND removed=0")]
        finally:
            con.close()
        for i in ids:
            try:
                update_document(i, {})
                moved += 1
            except (OSError, ValueError) as e:
                print("V2 move: document", i, repr(e), flush=True)
        old = os.path.join(library(s), {"pt": "Imóveis", "en": "Properties", "es": "Inmuebles", "fr": "Biens"}.get(flang(s), "Imóveis"))
        if os.path.isdir(old):
            cleanup_tree(old)
        s = get_settings()
        s["layout_v"] = 2
        save_settings(s)
    return {"moved": moved}


# ---------------------------------------------------------------- export

SUMMARY_HEAD = {
    "en": ["Date", "Type", "Document", "Supplier / client", "Tax number", "Document number", "Total", "Currency", "VAT", "Category", "Paid", "File", "SHA-256"],
    "pt": ["Data", "Tipo", "Documento", "Fornecedor / cliente", "NIF", "Número do documento", "Total", "Moeda", "IVA", "Categoria", "Pago", "Ficheiro", "SHA-256"],
    "es": ["Fecha", "Tipo", "Documento", "Proveedor / cliente", "NIF", "Número de documento", "Total", "Moneda", "IVA", "Categoría", "Pagado", "Archivo", "SHA-256"],
    "fr": ["Date", "Type", "Document", "Fournisseur / client", "N° fiscal", "N° de document", "Total", "Devise", "TVA", "Catégorie", "Payé", "Fichier", "SHA-256"],
}
DOC_TYPE_NAMES = {
    "en": {"invoice": "Invoice", "invoice_receipt": "Invoice-receipt", "simplified": "Simplified invoice", "receipt": "Receipt",
           "credit_note": "Credit note", "debit_note": "Debit note", "sale_slip": "Sales slip", "state_payment": "Payment to the State",
           "bank_transfer": "Bank transfer", "direct_debit": "Direct debit", "bank_statement": "Bank statement",
           "proforma": "Quote / pro forma", "contract": "Contract", "other": "Other document"},
    "pt": {"invoice": "Fatura", "invoice_receipt": "Fatura-recibo", "simplified": "Fatura simplificada", "receipt": "Recibo",
           "credit_note": "Nota de crédito", "debit_note": "Nota de débito", "sale_slip": "Talão de venda", "state_payment": "Pagamento ao Estado",
           "bank_transfer": "Transferência bancária", "direct_debit": "Débito direto", "bank_statement": "Extrato bancário",
           "proforma": "Orçamento / pró-forma", "contract": "Contrato", "other": "Outro documento"},
    "es": {"invoice": "Factura", "invoice_receipt": "Factura-recibo", "simplified": "Factura simplificada", "receipt": "Recibo",
           "credit_note": "Nota de crédito", "debit_note": "Nota de débito", "sale_slip": "Tique de venta", "state_payment": "Pago a Hacienda / Estado",
           "bank_transfer": "Transferencia bancaria", "direct_debit": "Domiciliación", "bank_statement": "Extracto bancario",
           "proforma": "Presupuesto / proforma", "contract": "Contrato", "other": "Otro documento"},
    "fr": {"invoice": "Facture", "invoice_receipt": "Facture-reçu", "simplified": "Facture simplifiée", "receipt": "Reçu",
           "credit_note": "Note de crédit", "debit_note": "Note de débit", "sale_slip": "Ticket de caisse", "state_payment": "Paiement à l'État",
           "bank_transfer": "Virement bancaire", "direct_debit": "Prélèvement", "bank_statement": "Relevé bancaire",
           "proforma": "Devis / pro forma", "contract": "Contrat", "other": "Autre document"},
}


def signed_total(d):
    """Totals as numbers; a credit note is money coming back, so it counts negative."""
    v = parse_amount(d.get("total") or "")
    if v is None:
        return None
    x = float(v)
    return -abs(x) if doc_type_of(d.get("doc_type")) == "credit_note" else x


def doc_type_name(t, lang):
    return DOC_TYPE_NAMES.get(lang, DOC_TYPE_NAMES["en"]).get(doc_type_of(t), "")


YES = {"en": ("Yes", "No"), "pt": ("Sim", "Não"), "es": ("Sí", "No"), "fr": ("Oui", "Non")}


def period_docs(company_id, date_from, date_to, kind="", unsent_only=False):
    s = get_settings()
    con = db(s)
    try:
        sql = "SELECT * FROM documents WHERE removed=0 AND family='invoice' AND company_id=? AND doc_date>=? AND doc_date<=?"
        args = [int(company_id), date_from, date_to]
        if unsent_only:
            sql += " AND (sent_at IS NULL OR sent_at='')"
        if kind in ("expense", "income"):
            sql += " AND kind=?"
            args.append(kind)
        sql += " ORDER BY doc_date, id"
        return rows(con.execute(sql, args))
    finally:
        con.close()


def build_summary_xlsx(docs, lang, s):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    wb = Workbook()
    ws = wb.active
    ws.title = {"pt": "Faturas", "fr": "Factures"}.get(lang, "Invoices")
    head = SUMMARY_HEAD.get(lang, SUMMARY_HEAD["en"])
    ws.append(head)
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF", name="Calibri")
        c.fill = PatternFill("solid", fgColor="000000")
        c.alignment = Alignment(vertical="center")
    yes, no = YES.get(lang, YES["en"])
    for d in docs:
        total = signed_total(d)
        vat = float(d["vat"]) if d["vat"] and re.fullmatch(r"-?\d+(\.\d+)?", d["vat"]) else (d["vat"] or None)
        ws.append([date.fromisoformat(d["doc_date"]), kind_label(dict(s, ui_lang=lang), d["kind"]), doc_type_name(d.get("doc_type"), lang), d["party_name"], d["party_tax"], d["number"],
                   total, d["currency"], vat, d["category"], yes if d["paid"] else no, export_arcname(d, s, lang), d["sha256"]])
    for row in ws.iter_rows(min_row=2):
        row[0].number_format = "yyyy-mm-dd"
        row[6].number_format = "#,##0.00"
        if isinstance(row[8].value, float):
            row[8].number_format = "#,##0.00"
    widths = [12, 11, 20, 34, 18, 22, 12, 9, 10, 18, 7, 60, 20]
    for i, w in enumerate(widths):
        ws.column_dimensions[chr(65 + i)].width = w
    ws.freeze_panes = "A2"
    bio = io.BytesIO()
    brand_xlsx(wb)
    wb.save(bio)
    return bio.getvalue()


def build_summary_csv(docs, lang, s):
    bio = io.StringIO()
    w = csv.writer(bio, delimiter=";")
    w.writerow(SUMMARY_HEAD.get(lang, SUMMARY_HEAD["en"]))
    yes, no = YES.get(lang, YES["en"])
    for d in docs:
        w.writerow([d["doc_date"], kind_label(dict(s, ui_lang=lang), d["kind"]), doc_type_name(d.get("doc_type"), lang), d["party_name"], d["party_tax"], d["number"],
                    ("" if signed_total(d) is None else (f"{signed_total(d):.2f}".replace(".", ",") if lang in ("pt", "es", "fr") else f"{signed_total(d):.2f}")), d["currency"],
                    (d["vat"] or "").replace(".", ",") if lang in ("pt", "es", "fr") else d["vat"], d["category"],
                    yes if d["paid"] else no, export_arcname(d, s, lang), d["sha256"]])
    return ("﻿" + bio.getvalue()).encode("utf-8")


def export_arcname(d, s, lang):
    w = folder_words(s)
    return "/".join([d["doc_date"][:4], month_folder(w, d["doc_date"], s), w[d["kind"]],
                     os.path.basename(d.get("rel_path") or d.get("rel_path2") or "")])


def export_zip(company_id, date_from, date_to, kind="", lang="en", label="", unsent_only=False, clear_after=False):
    s = get_settings()
    docs = period_docs(company_id, date_from, date_to, kind, unsent_only)
    if not docs:
        raise ValueError("err_nothing_to_export")
    con = db(s)
    try:
        company = dict(con.execute("SELECT * FROM companies WHERE id=?", (company_id,)).fetchone())
    finally:
        con.close()
    if label:
        pass
    elif date_from[:7] == date_to[:7]:
        label = date_from[:7]
    elif date_from[:4] == date_to[:4] and date_from[5:] == "01-01" and date_to[5:] == "12-31":
        label = date_from[:4]
    else:
        label = {"pt": f"{date_from} a {date_to}", "es": f"{date_from} a {date_to}", "fr": f"{date_from} au {date_to}"}.get(lang, f"{date_from} to {date_to}")
    kind_part = "" if kind not in ("expense", "income") else " " + kind_label(dict(s, ui_lang=lang), kind)
    base = clean_part(f"{company['short']} {label}{kind_part}", " ")
    out_dir = export_dir(s)
    os.makedirs(out_dir, exist_ok=True)
    out = unique_path(out_dir, base, ".zip")
    missing = []
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for d in docs:
            p = doc_abs(s, d)
            if os.path.exists(p):
                z.write(p, export_arcname(d, s, lang))
            else:
                missing.append(d["rel_path"] or d.get("rel_path2") or "")
        sname = {"pt": "Resumo", "es": "Resumen", "fr": "Resume"}.get(lang, "Summary")
        z.writestr(f"{sname}.xlsx", build_summary_xlsx(docs, lang, s))
        z.writestr(f"{sname}.csv", build_summary_csv(docs, lang, s))
    cleared = mark_sent(s, docs, out) if clear_after and not missing else 0
    con = db(s)
    try:
        log(con, None, "exported", {"zip": out, "company": company["short"], "from": date_from, "to": date_to, "count": len(docs),
                                    "missing": missing, "cleared": cleared})
        con.commit()
    finally:
        con.close()
    return {"path": out, "count": len(docs), "missing": missing, "company": company, "cleared": cleared}


def mark_sent(s, docs, zip_path):
    """After a zip for the accountant: each invoice is marked as sent and its accounting copy is cleared, so the
    accounting folder only ever holds what still has to be sent. The supplier/client copy is checked first and stays;
    a copy of the zip is kept in _archive/Sent as the record of what was sent."""
    sent_dir = os.path.join(library(s), "_archive", "Sent")
    os.makedirs(sent_dir, exist_ok=True)
    keep = unique_path(sent_dir, os.path.splitext(os.path.basename(zip_path))[0], ".zip")
    shutil.copy2(zip_path, keep)
    cleared = 0
    with lock:
        con = db(s)
        try:
            for d in docs:
                d = dict(con.execute("SELECT * FROM documents WHERE id=?", (d["id"],)).fetchone())
                p1, p2 = doc_abs(s, d, 0), doc_abs(s, d, 2)
                if not (p2 and os.path.exists(p2) and sha256_file(p2) == d["sha256"]):
                    continue                                # never clear the only good copy
                if p1 and os.path.exists(p1):
                    make_writable(p1)
                    os.remove(p1)
                    cleanup_empty(os.path.dirname(p1), library(s))
                con.execute("UPDATE documents SET rel_path='', sent_at=?, updated_at=? WHERE id=?", (now(), now(), d["id"]))
                log(con, d["id"], "sent", {"zip": _rel(s, keep), "cleared": d.get("rel_path") or ""})
                cleared += 1
            con.commit()
        finally:
            con.close()
    return cleared


# ---------------------------------------------------------------- verification and backup

def verify_all():
    s = get_settings()
    con = db(s)
    bad, missing, ok = [], [], 0
    try:
        for d in rows(con.execute("SELECT * FROM documents WHERE removed=0")):
            for which, key in ((0, "rel_path"), (2, "rel_path2")):
                if not d.get(key):
                    continue
                p = doc_abs(s, d, which)
                if not os.path.exists(p):
                    missing.append(d[key])
                elif sha256_file(p) != d["sha256"]:
                    bad.append(d[key])
                else:
                    ok += 1
        log(con, None, "verified", {"ok": ok, "changed": bad, "missing": missing})
        con.commit()
    finally:
        con.close()
    return {"ok": ok, "changed": bad, "missing": missing}


def backup_now():
    s = get_settings()
    target = s.get("backup_dir", "").strip()
    if not target:
        raise ValueError("err_no_backup_dir")
    target = os.path.abspath(os.path.expanduser(target))
    lib = library(s)
    if os.path.normcase(target).startswith(os.path.normcase(lib + os.sep)) or os.path.normcase(target) == os.path.normcase(lib):
        raise ValueError("err_backup_inside")
    os.makedirs(target, exist_ok=True)
    copied = 0
    with lock:
        for root, dirs, files in os.walk(lib):
            rel_root = os.path.relpath(root, lib)
            if rel_root.split(os.sep)[0] in ("_Inbox",):
                continue
            for fn in files:
                if fn.startswith("archive.db") or fn.endswith(".tmp"):
                    continue
                src = os.path.join(root, fn)
                dst = os.path.join(target, rel_root, fn)
                try:
                    st = os.stat(src)
                    if os.path.exists(dst):
                        dt = os.stat(dst)
                        if dt.st_size == st.st_size and int(dt.st_mtime) >= int(st.st_mtime):
                            continue
                        make_writable(dst)
                    os.makedirs(os.path.dirname(dst), exist_ok=True)
                    shutil.copy2(src, dst)
                    copied += 1
                except OSError:
                    pass
        os.makedirs(os.path.join(target, "_archive"), exist_ok=True)
        src_con = db(s)
        dst_con = sqlite3.connect(os.path.join(target, "_archive", "archive.db"))
        try:
            src_con.backup(dst_con)
        finally:
            dst_con.close()
            src_con.close()
    s["last_backup"] = now()
    save_settings(s)
    return {"copied": copied, "target": target, "when": s["last_backup"]}


def backup_age_days(s=None):
    s = s or get_settings()
    if not s.get("last_backup"):
        return None
    try:
        return (datetime.now() - datetime.fromisoformat(s["last_backup"])).days
    except ValueError:
        return None


def index_bodies(limit=None):
    """Reads once the words of documents filed before V2.2, so the search finds them too. Runs quietly in the background."""
    import readers
    s = get_settings()
    if not library(s):
        return 0
    con = db(s)
    try:
        todo = rows(con.execute("SELECT id, rel_path FROM documents WHERE body IS NULL AND removed=0 ORDER BY id DESC"))
    finally:
        con.close()
    n = 0
    for d in todo[:limit] if limit else todo:
        path = doc_abs(s, d)
        txt = readers.pdf_text(path) if path and os.path.exists(path) else ""
        with lock:
            con = db(s)
            try:
                con.execute("UPDATE documents SET body=? WHERE id=?", (txt, d["id"]))
                con.commit()
            finally:
                con.close()
        n += 1
    return n


def zip_documents(ids, dest):
    """A zip with the chosen documents, in folders by process (REF - address / file)."""
    s = get_settings()
    con = db(s)
    try:
        qs = ",".join("?" * len(ids))
        docs = rows(con.execute(f"SELECT d.*, p.ref AS prop_ref, p.address AS prop_address FROM documents d LEFT JOIN properties p ON p.id=d.property_id "
                                f"WHERE d.removed=0 AND d.id IN ({qs})", [int(i) for i in ids]))
    finally:
        con.close()
    if not docs:
        raise ValueError("err_nothing_to_export")
    used = set()
    with zipfile.ZipFile(dest, "w", zipfile.ZIP_DEFLATED) as z:
        for d in docs:
            src = doc_abs(s, d)
            if not src or not os.path.exists(src):
                continue
            folder = clean_part(" - ".join(x for x in (d.get("prop_ref"), d.get("prop_address")) if x) or "Documentos", s["replace_char"])
            name = os.path.join(folder, os.path.basename(src))
            base, ext = os.path.splitext(name)
            k = 2
            while name in used:
                name = f"{base} ({k}){ext}"
                k += 1
            used.add(name)
            z.write(src, name)
    return {"path": dest, "count": len(used)}



# ---------------------------------------------------------------- expenses of a process (internal control)
EXP_CATS = ["photo_video", "fuel", "advertising", "travel", "fees", "other"]
EXP_WORDS = [("fuel", r"combustivel|gasoleo|gasolina|galp|repsol|\bbp\b|cepsa|prio\b|abastecimento"),
             ("advertising", r"publicidade|banner|lona|placa|anuncio|idealista|imovirtual|casa sapo|flyer|impressao"),
             ("photo_video", r"fotografia|video|filmagem|drone|producao|eiger"),
             ("fees", r"certidao|registo|conservatoria|adene|certificado energetico|emolumento|taxa|predial"),
             ("travel", r"portagem|via verde|estacionamento|parque|comboio|cp\b|hotel|alojamento|refeicao")]


def guess_exp_cat(f):
    txt = plain(" ".join(str(f.get(k) or "") for k in ("party_short", "party_name", "note", "category")))
    for k, pat in EXP_WORDS:
        if re.search(pat, txt):
            return k
    return "other"


def add_expense(con, e, s=None):
    cur = con.execute("INSERT INTO expenses(property_id, exp_date, category, supplier, supplier_tax, amount, note, doc_id, created, user) "
                      "VALUES(?,?,?,?,?,?,?,?,?,?)",
                      (int(e["property_id"]), e.get("exp_date") or date.today().isoformat(), e.get("category") if e.get("category") in EXP_CATS else "other",
                       str(e.get("supplier") or "").strip(), str(e.get("supplier_tax") or "").strip(), money_str(e.get("amount")),
                       str(e.get("note") or "").strip(), e.get("doc_id"), now(), current_user(s or get_settings())))
    plog(con, int(e["property_id"]), "expense", {"supplier": e.get("supplier"), "amount": e.get("amount")})
    return cur.lastrowid


def money_str(v):
    """'1.234,50', '1234.5' or 1234.5 -> '1234.50'."""
    t = str(v if v is not None else "").strip().replace("\u20ac", "").replace(" ", "")
    if not t:
        return ""
    if "," in t:
        t = t.replace(".", "").replace(",", ".")
    try:
        return "%.2f" % float(t)
    except ValueError:
        return ""


def list_expenses(con, pid):
    return rows(con.execute("SELECT e.*, d.rel_path FROM expenses e LEFT JOIN documents d ON d.id=e.doc_id "
                            "WHERE e.property_id=? AND e.removed=0 ORDER BY e.exp_date DESC, e.id DESC", (pid,)))


def save_expense(e):
    s = get_settings()
    with lock:
        con = db(s)
        try:
            if not con.execute("SELECT 1 FROM properties WHERE id=?", (int(e.get("property_id") or 0),)).fetchone():
                raise ValueError("err_prop_missing")
            if e.get("exp_date"):
                date.fromisoformat(e["exp_date"])
            if not money_str(e.get("amount")):
                raise ValueError("err_amount")
            if e.get("id"):
                con.execute("UPDATE expenses SET exp_date=?, category=?, supplier=?, supplier_tax=?, amount=?, note=? WHERE id=?",
                            (e.get("exp_date") or date.today().isoformat(), e.get("category") if e.get("category") in EXP_CATS else "other",
                             str(e.get("supplier") or "").strip(), str(e.get("supplier_tax") or "").strip(), money_str(e.get("amount")),
                             str(e.get("note") or "").strip(), int(e["id"])))
                eid = int(e["id"])
            else:
                eid = add_expense(con, e, s)
            con.commit()
            return {"id": eid}
        except ValueError as x:
            if str(x).startswith("Invalid isoformat"):
                raise ValueError("err_date")
            raise
        finally:
            con.close()


def delete_expense(eid):
    s = get_settings()
    with lock:
        con = db(s)
        try:
            r = con.execute("SELECT property_id FROM expenses WHERE id=?", (eid,)).fetchone()
            con.execute("UPDATE expenses SET removed=1 WHERE id=?", (eid,))
            if r:
                plog(con, r[0], "expense_removed", {"id": eid})
            con.commit()
        finally:
            con.close()


def expenses_xlsx(pid, lang="pt"):
    """The expenses of a process in Excel: date, what, supplier, tax number, amount, receipt file."""
    from openpyxl import Workbook
    from openpyxl.styles import Font
    s = get_settings()
    con = db(s)
    try:
        p = get_property(con, pid)
        ex = list_expenses(con, pid)
    finally:
        con.close()
    head = {"pt": ["Data", "Tipo", "Fornecedor", "NIF", "Valor (EUR)", "Nota", "Recibo"],
            "en": ["Date", "Kind", "Supplier", "Tax number", "Amount (EUR)", "Note", "Receipt"],
            "fr": ["Date", "Type", "Fournisseur", "N. fiscal", "Montant (EUR)", "Note", "Reçu"],
            "es": ["Fecha", "Tipo", "Proveedor", "NIF", "Importe (EUR)", "Nota", "Recibo"]}.get(lang) or ["Date", "Kind", "Supplier", "Tax", "Amount", "Note", "Receipt"]
    cats = EXP_CAT_NAMES.get(lang) or EXP_CAT_NAMES["en"]
    wb = Workbook()
    ws = wb.active
    ws.title = (p["ref"] or "Despesas")[:30]
    ws.append([f"{p['ref']} - {p.get('address') or ''}"])
    ws["A1"].font = Font(bold=True, size=13)
    ws.append([])
    ws.append(head)
    for c in ws[3]:
        c.font = Font(bold=True)
    total = 0.0
    for e in ex:
        v = float(e["amount"] or 0)
        total += v
        ws.append([e["exp_date"], cats.get(e["category"], e["category"]), e["supplier"], e["supplier_tax"], v, e["note"], (e.get("rel_path") or "").split("/")[-1]])
        ws.cell(ws.max_row, 5).number_format = "#,##0.00"
    ws.append([])
    ws.append(["", "", "", "Total", total])
    ws.cell(ws.max_row, 4).font = Font(bold=True)
    ws.cell(ws.max_row, 5).font = Font(bold=True)
    ws.cell(ws.max_row, 5).number_format = "#,##0.00"
    for col, w in zip("ABCDEFG", (12, 20, 32, 14, 14, 30, 40)):
        ws.column_dimensions[col].width = w
    bio = io.BytesIO()
    brand_xlsx(wb)
    wb.save(bio)
    return bio.getvalue(), p


EXP_CAT_NAMES = {
    "pt": {"photo_video": "Fotografia e vídeo", "fuel": "Combustível", "advertising": "Publicidade e placas", "travel": "Deslocações",
           "fees": "Certidões e taxas", "other": "Outro"},
    "en": {"photo_video": "Photo and video", "fuel": "Fuel", "advertising": "Advertising and signs", "travel": "Travel",
           "fees": "Certificates and fees", "other": "Other"},
    "fr": {"photo_video": "Photo et vidéo", "fuel": "Carburant", "advertising": "Publicité et panneaux", "travel": "Déplacements",
           "fees": "Certificats et taxes", "other": "Autre"},
    "es": {"photo_video": "Foto y vídeo", "fuel": "Combustible", "advertising": "Publicidad y carteles", "travel": "Desplazamientos",
           "fees": "Certificados y tasas", "other": "Otro"},
}


# ---------------------------------------------------------------- link to Invoice Archive
def ia_inbox(s=None):
    """Invoice Archive's inbox folder: the one set here, or the one Invoice Archive uses on this computer."""
    s = s or get_settings()
    if s.get("ia_inbox"):
        return os.path.abspath(os.path.expanduser(s["ia_inbox"]))
    homes = []
    if os.name == "nt":
        base = os.environ.get("LOCALAPPDATA") or os.path.join(os.path.expanduser("~"), "AppData", "Local")
        homes.append(os.path.join(base, "Programs", "InvoiceArchive"))
    elif sys.platform == "darwin":
        homes.append(os.path.expanduser("~/Library/Application Support/InvoiceArchive"))
    for h in homes:
        f = os.path.join(h, "data", "settings.json")
        if os.path.isfile(f):
            try:
                with open(f, encoding="utf-8") as fh:
                    st = json.load(fh)
                if st.get("inbox"):
                    return os.path.abspath(os.path.expanduser(st["inbox"]))
                lib = st.get("library") or os.path.join(documents_dir(), "Invoice Archive")
                return os.path.join(os.path.abspath(os.path.expanduser(lib)), "_Inbox")
            except (OSError, ValueError):
                pass
    lib = os.path.join(documents_dir(), "Invoice Archive")
    return os.path.join(lib, "_Inbox") if os.path.isdir(lib) else ""


def send_to_ia(ids):
    """Copies the receipts of these expenses into Invoice Archive's inbox (named REF_supplier_file)."""
    s = get_settings()
    dest = ia_inbox(s)
    if not dest:
        raise ValueError("err_ia_missing")
    os.makedirs(dest, exist_ok=True)
    sent = 0
    with lock:
        con = db(s)
        try:
            for eid in ids:
                e = con.execute("SELECT e.*, d.rel_path, d.rel_path2, p.ref FROM expenses e LEFT JOIN documents d ON d.id=e.doc_id "
                                "LEFT JOIN properties p ON p.id=e.property_id WHERE e.id=?", (int(eid),)).fetchone()
                if not e or not e["rel_path"]:
                    continue
                src = doc_abs(s, dict(e))
                if not os.path.exists(src):
                    continue
                base, ext = os.path.splitext(os.path.basename(src))
                target = unique_path(dest, clean_part(base if (e["ref"] or "") in base else f"{e['ref']}_{base}", s["replace_char"]), ext)
                shutil.copyfile(src, target)
                make_writable(target)
                con.execute("UPDATE expenses SET sent_ia=? WHERE id=?", (now(), int(eid)))
                plog(con, e["property_id"], "expense_sent_ia", {"id": eid, "to": target})
                sent += 1
            con.commit()
        finally:
            con.close()
    return {"sent": sent, "folder": dest}


def send_docs_to_ia(ids):
    """Copies documents of a process (the commission invoice) into Invoice Archive's inbox, where it is filed as income:
    the issuer on its QR code is the agency itself."""
    s = get_settings()
    dest = ia_inbox(s)
    if not dest:
        raise ValueError("err_ia_missing")
    os.makedirs(dest, exist_ok=True)
    sent = 0
    with lock:
        con = db(s)
        try:
            for i in ids:
                d = con.execute("SELECT d.*, p.ref FROM documents d LEFT JOIN properties p ON p.id=d.property_id WHERE d.id=? AND d.removed=0",
                                (int(i),)).fetchone()
                if not d:
                    continue
                src = doc_abs(s, dict(d))
                if not os.path.exists(src):
                    continue
                base, ext = os.path.splitext(os.path.basename(src))
                target = unique_path(dest, clean_part(base if (d["ref"] or "") in base else f"{d['ref'] or ''}_{base}".strip("_"), s["replace_char"]), ext)
                shutil.copyfile(src, target)
                make_writable(target)
                con.execute("UPDATE documents SET sent_ia=? WHERE id=?", (now(), int(i)))
                plog(con, d["property_id"], "doc_sent_ia", {"id": int(i), "to": target})
                sent += 1
            con.commit()
        finally:
            con.close()
    return {"sent": sent, "folder": dest}



LAST_MOVE = {"stage": ""}


def complete_stages(con, p, s=None):
    """When every document the current stage asks for is there (or not applicable) and every task of it is done,
    the process moves on to the next stage, as many times as that holds. Fecho is the end: closing stays a choice."""
    if not p or p.get("archived_year") or p.get("state", "open") != "open":
        return ""
    s = s or get_settings()
    st = stages_of(p)
    moved = ""
    for _ in range(len(st)):
        cur = st.index(p["stage"]) if p["stage"] in st else 0
        if cur >= len(st) - 1:
            break
        docs = property_docs(con, p["id"])
        cl = [c for c in checklist(s, p, docs, None, property_invoices(con, p["id"])) if c["stage"] == p["stage"]]
        if any(c["state"] not in ("ok", "soon", "na") for c in cl):
            break
        open_tasks = con.execute("SELECT COUNT(*) FROM tasks WHERE property_id=? AND stage=? AND (done_at IS NULL OR done_at='')",
                                 (p["id"], p["stage"])).fetchone()[0]
        if open_tasks:
            break
        nxt = st[cur + 1]
        con.execute("UPDATE properties SET stage=?, updated=? WHERE id=?", (nxt, now(), p["id"]))
        plog(con, p["id"], "stage", {"from": p["stage"], "to": nxt, "auto": "complete"})
        p["stage"] = nxt
        moved = nxt
    return moved



def learn_numbers(con, p, f):
    """A filed caderneta or certidão tells the process its article and registry numbers when it did not have them,
    so the next documents of the same property are recognised by themselves."""
    for k, types in (("artigo", ("caderneta", "certidao_permanente", "cpcv", "escritura")), ("descricao", ("certidao_permanente", "cpcv", "escritura"))):
        v = str(f.get(k) or "").strip()
        if v and not (p.get(k) or "").strip() and f.get("doc_type") in types:
            con.execute(f"UPDATE properties SET {k}=?, updated=? WHERE id=?", (v, now(), p["id"]))
            plog(con, p["id"], "learned", {k: v})
            p[k] = v



# ---------------------------------------------------------------- kinds of document added by the user
def register_custom_types(s=None):
    """Adds the user's own kinds of document to the lists every part of the program uses (in place, so every
    reference sees them). Called at start and whenever the list changes."""
    s = s or get_settings()
    for lst in (PROP_TYPES,):
        lst[:] = [x for x in lst if not x[0].startswith("c_")]
    PROP_TYPE_KEYS[:] = [x for x in PROP_TYPE_KEYS if not x.startswith("c_")]
    CHECK_KEYS[:] = [x for x in CHECK_KEYS if not x.startswith("c_")]
    for names in PROP_TYPE_NAMES.values():
        for k in [k for k in names if k.startswith("c_")]:
            del names[k]
    other = next(i for i, x in enumerate(PROP_TYPES) if x[0] == "prop_other")
    for c in s.get("custom_types") or []:
        k, name, stage = c.get("key"), str(c.get("name") or "").strip(), c.get("stage") or ""
        if not (k and k.startswith("c_") and name):
            continue
        PROP_TYPES.insert(other, (k, stage if stage in ALL_STAGES else "", 0, ""))
        other += 1
        PROP_TYPE_KEYS.append(k)
        CHECK_KEYS.append(k)
        for names in PROP_TYPE_NAMES.values():
            names[k] = name
        PROP_HOME[k] = stage if stage in ALL_STAGES else ""
        PROP_VALIDITY[k] = 0
        PROP_SPECIAL[k] = ""


def add_custom_type(name, stage=""):
    name = re.sub(r"\s+", " ", str(name or "")).strip()[:60]
    if not name:
        raise ValueError("err_type_name")
    s = get_settings()
    for k in PROP_TYPE_KEYS:                      # an existing kind with that name: use it
        if plain(prop_type_name(k, s.get("ui_lang") or "pt")) == plain(name):
            return k
    key = "c_" + (re.sub(r"[^a-z0-9]+", "_", plain(name)).strip("_")[:30] or "doc")
    keys = {c.get("key") for c in s.get("custom_types") or []}
    base, n = key, 2
    while key in keys:
        key, n = f"{base}_{n}", n + 1
    s["custom_types"] = (s.get("custom_types") or []) + [{"key": key, "name": name, "stage": stage if stage in ALL_STAGES else ""}]
    save_settings(s)
    register_custom_types(s)
    return key


def remove_custom_type(key):
    s = get_settings()
    con = db(s)
    try:
        used = con.execute("SELECT COUNT(*) FROM documents WHERE doc_type=? AND removed=0", (key,)).fetchone()[0]
    finally:
        con.close()
    if used:
        raise ValueError("err_type_used")
    s["custom_types"] = [c for c in s.get("custom_types") or [] if c.get("key") != key]
    save_settings(s)
    register_custom_types(s)



# ---------------------------------------------------------------- process references made by the program
def ref_prefix(s=None):
    s = s or get_settings()
    p = re.sub(r"[^A-Za-z0-9]", "", str(s.get("ref_prefix") or "")).upper()[:6]
    if p:
        return p
    name = plain((s.get("company") or {}).get("name") or "")
    con = db(s)
    try:
        if not name:
            r = con.execute("SELECT short, name FROM companies ORDER BY id LIMIT 1").fetchone()
            name = plain((r[0] or r[1]) if r else "")
    finally:
        con.close()
    # the initials of the name: Salinas Mediação Imobiliária, Lda gives SMI
    words = [w for w in re.split(r"[^a-z0-9]+", name) if w and w not in ("lda", "unipessoal", "sa", "de", "da", "do", "e")]
    if len(words) >= 2:
        return "".join(w[0] for w in words[:4]).upper()
    return (words[0][:3].upper() if words else "REF")


def next_ref(s=None, business="sale"):
    """The next process reference of a kind of process: SMI-VENDA-2026-001, SMI-VENDA-2026-002... Each kind has its own
    counter and the number starts again every year. A number already used, even typed by hand, is never given again."""
    s = s or get_settings()
    pre, year = ref_prefix(s), date.today().year
    code = next((b["code"] for b in businesses(s) if b["key"] == business), "") or BIZ_CODES["sale"]
    con = db(s)
    try:
        refs = [r[0] for r in con.execute("SELECT ref FROM properties")]
    finally:
        con.close()
    n = 0
    for r in refs:
        m = re.fullmatch(re.escape(pre) + r"-" + re.escape(code) + r"-" + str(year) + r"-(\d+)", str(r or "").strip(), re.I)
        if m:
            n = max(n, int(m.group(1)))
    return f"{pre}-{code}-{year}-{n + 1:03d}"


def next_refs(s=None):
    s = s or get_settings()
    return {b["key"]: next_ref(s, b["key"]) for b in businesses(s)}



# ---------------------------------------------------------------- photos and videos (V3.2)
MEDIA_JOB = {"id": 0, "running": False}


def media_kind(path):
    ext = os.path.splitext(path)[1].lower()
    if ext in VIDEO_EXT:
        return "videos"
    if ext in IMAGE_EXT or ext in RAW_EXT:
        return "photos"
    return ""


def new_media_batch(pid, author="", hired=False, note=""):
    with lock:
        con = db()
        try:
            bid = con.execute("INSERT INTO media_batches(property_id, author, hired, note, created) VALUES(?,?,?,?,?)",
                              (int(pid), str(author or "").strip()[:80], 1 if hired else 0, str(note or "").strip()[:300], now())).lastrowid
            con.commit()
            return bid
        finally:
            con.close()


def import_media(pid, src, batch_id=None, keep_source=True, progress=None):
    """One photo or video into the process: copied (never moved from the user's own folder) in one pass that also takes
    its fingerprint, then locked. Photos go to Fotografias, videos to Vídeos. Returns {id} or {duplicate: id}."""
    s = fix_folder_lang(get_settings())
    kind = media_kind(src)
    if not kind:
        raise ValueError("err_media_type")
    con = db(s)
    try:
        p = get_property(con, int(pid))
    finally:
        con.close()
    if not p:
        raise ValueError("err_prop_missing")
    folder = property_folder(s, p, doc_type=kind)
    os.makedirs(folder, exist_ok=True)
    ext = os.path.splitext(src)[1].lower()
    ext = ".jpg" if ext == ".jpeg" else ext
    part = unique_path(folder, "._copying_" + str(int(time.time() * 1000)), ".part")
    h = hashlib.sha256()
    try:
        with open(src, "rb") as fi, open(part, "wb") as fo:
            while True:
                chunk = fi.read(8 << 20)
                if not chunk:
                    break
                h.update(chunk)
                fo.write(chunk)
                if progress:
                    progress(len(chunk))
        digest = h.hexdigest()
        with lock:
            con = db(s)
            try:
                dup = con.execute("SELECT id FROM documents WHERE removed=0 AND sha256=?", (digest,)).fetchone()
                if dup:
                    os.remove(part)
                    return {"duplicate": dup[0]}
                dest = unique_path(folder, photo_base(folder, p["ref"], s["replace_char"]), ext)
                os.replace(part, dest)
                if os.path.getsize(dest) != os.path.getsize(src):
                    os.remove(dest)
                    raise ValueError("err_copy_check")
                make_readonly(dest)
                rel = _rel(s, dest)
                try:
                    taken = datetime.fromtimestamp(os.path.getmtime(src)).date().isoformat()
                except (OSError, ValueError):
                    taken = date.today().isoformat()
                cur = con.execute(
                    "INSERT INTO documents(company_id, kind, doc_date, number, party_tax, party_name, total, currency, vat, category, paid, note, "
                    "rel_path, sha256, original_name, source, atcud, filed_at, updated_at, rel_path2, doc_type, family, property_id, expires, stage, media_id) "
                    "VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
                    (first_company_id(con), "doc", taken, "", "", "", "", "", "", "", 0, "", rel, digest, os.path.basename(src), "media",
                     "", now(), now(), "", kind, "property", p["id"], "", "", batch_id))
                doc_id = cur.lastrowid
                log(con, doc_id, "filed", {"file": rel, "sha256": digest, "from": os.path.basename(src), "property": p["id"], "ref": p["ref"],
                                           "user": current_user(s)})
                tick_tasks(con, p["id"], kind)
                con.commit()
            finally:
                con.close()
    except BaseException:
        if os.path.exists(part):
            try:
                os.remove(part)
            except OSError:
                pass
        raise
    if not keep_source:
        try:
            os.remove(src)
        except OSError:
            pass
    return {"id": doc_id}


def run_media_job(pid, paths, batch_id, keep_source=True):
    """Copies a batch in the background; the screen follows it through MEDIA_JOB."""
    sizes = []
    for x in paths:
        try:
            sizes.append(os.path.getsize(x))
        except OSError:
            sizes.append(0)
    job = {"id": MEDIA_JOB.get("id", 0) + 1, "running": True, "pid": pid, "total": sum(sizes), "done": 0, "files": len(paths),
           "done_files": 0, "current": "", "dups": 0, "errors": [], "ids": []}
    MEDIA_JOB.clear()
    MEDIA_JOB.update(job)

    def step(n):
        MEDIA_JOB["done"] += n

    def work():
        for x in paths:
            MEDIA_JOB["current"] = os.path.basename(x)
            try:
                r = import_media(pid, x, batch_id, keep_source=keep_source, progress=step)
                if r.get("duplicate"):
                    MEDIA_JOB["dups"] += 1
                else:
                    MEDIA_JOB["ids"].append(r["id"])
            except Exception as e:
                print("media import:", x, repr(e), flush=True)
                MEDIA_JOB["errors"].append(os.path.basename(x) + ": " + (str(e) if isinstance(e, ValueError) else repr(e)))
            MEDIA_JOB["done_files"] += 1
        MEDIA_JOB["current"] = ""
        MEDIA_JOB["running"] = False
        with lock:
            con = db()
            try:
                p = get_property(con, pid)
                if p:
                    complete_stages(con, p)
                con.commit()
            finally:
                con.close()
    threading.Thread(target=work, daemon=True).start()
    return dict(MEDIA_JOB)



# ---------------------------------------------------------------- invoices, reports (V4)
def _num(v):
    x = parse_amount(v or "")
    return float(x) if x is not None else None


def list_invoices(date_from="", date_to="", kind="", pid=None, q="", company_id=None):
    """The invoices: expenses and invoices issued, with their process when they have one."""
    s = get_settings()
    con = db(s)
    try:
        sql = ("SELECT d.*, p.ref AS ref, p.address AS address FROM documents d LEFT JOIN properties p ON p.id=d.property_id "
               "WHERE d.removed=0 AND d.family='invoice'")
        args = []
        if company_id:
            sql += " AND d.company_id=?"
            args.append(int(company_id))
        if date_from:
            sql += " AND d.doc_date>=?"
            args.append(date_from)
        if date_to:
            sql += " AND d.doc_date<=?"
            args.append(date_to)
        if kind in ("expense", "income"):
            sql += " AND d.kind=?"
            args.append(kind)
        if pid == "none":
            sql += " AND (d.property_id IS NULL OR d.property_id=0)"
        elif pid:
            sql += " AND d.property_id=?"
            args.append(int(pid))
        sql += " ORDER BY d.doc_date DESC, d.id DESC"
        out = rows(con.execute(sql, args))
    finally:
        con.close()
    if q:
        words = plain(q).split()
        out = [d for d in out if all(w in plain(" ".join(str(d.get(k) or "") for k in ("party_name", "party_tax", "number", "category", "note", "ref", "address", "total")))
                                     for w in words)]
    for d in out:
        d["amount"] = signed_total(d)
        v = _num(d.get("vat"))
        d["vat_amount"] = -abs(v) if v is not None and d["amount"] is not None and d["amount"] < 0 else v
    return out


def report(year, date_from=None, date_to=None):
    """Income, expenses and the result for a period, month by month, per process and per category, with the VAT on
    both sides (from the invoices' tax QR code or typed in). The VAT figure is an estimate to check with the accountant,
    not the tax return. Process expenses kept without an invoice (V3) are counted as expenses too."""
    y = int(year)
    a = date_from or f"{y}-01-01"
    b = date_to or f"{y}-12-31"
    inv = list_invoices(a, b)
    s = get_settings()
    con = db(s)
    try:
        old = rows(con.execute("SELECT e.*, p.ref AS ref, p.address AS address FROM expenses e LEFT JOIN properties p ON p.id=e.property_id "
                               "WHERE e.removed=0 AND e.exp_date>=? AND e.exp_date<=?", (a, b))) if _has_table(con, "expenses") else []
        props = {r["id"]: dict(r) for r in con.execute("SELECT id, ref, address, business FROM properties")}
    finally:
        con.close()
    months = {}
    per_proc, per_cat = {}, {}
    tot = {"income": 0.0, "expense": 0.0, "vat_out": 0.0, "vat_in": 0.0, "count": 0, "no_amount": 0, "no_vat": 0}

    def add(month, kind, amount, vat, pid, cat):
        m = months.setdefault(month, {"income": 0.0, "expense": 0.0, "vat_out": 0.0, "vat_in": 0.0})
        m[kind] += amount
        tot[kind] += amount
        if vat is not None:
            m["vat_out" if kind == "income" else "vat_in"] += vat
            tot["vat_out" if kind == "income" else "vat_in"] += vat
        key = pid or 0
        pp = per_proc.setdefault(key, {"property_id": pid, "ref": (props.get(pid) or {}).get("ref", ""), "address": (props.get(pid) or {}).get("address", ""),
                                       "income": 0.0, "expense": 0.0})
        pp[kind] += amount
        if kind == "expense":
            c = cat or "-"
            per_cat[c] = per_cat.get(c, 0.0) + amount

    for d in inv:
        tot["count"] += 1
        if d["amount"] is None:
            tot["no_amount"] += 1
            continue
        if d["vat_amount"] is None:
            tot["no_vat"] += 1
        net = d["amount"] - d["vat_amount"] if d["vat_amount"] is not None else d["amount"]   # VAT is the state's, not income
        add(d["doc_date"][:7], d["kind"], net, d["vat_amount"], d.get("property_id"), d.get("category"))
    names = EXP_CAT_NAMES.get(s.get("ui_lang") or "pt", EXP_CAT_NAMES["pt"])
    for e in old:
        amt = _num(e.get("amount"))
        if amt is None:
            continue
        tot["count"] += 1
        tot["no_vat"] += 1
        add((e.get("exp_date") or a)[:7], "expense", amt, None, e.get("property_id"), names.get(e.get("category"), e.get("category")))
    mlist = []
    d0 = date.fromisoformat(a)
    d1 = date.fromisoformat(b)
    cur = date(d0.year, d0.month, 1)
    while cur <= d1:
        k = cur.strftime("%Y-%m")
        m = months.get(k, {"income": 0.0, "expense": 0.0, "vat_out": 0.0, "vat_in": 0.0})
        mlist.append(dict(m, month=k, result=round(m["income"] - m["expense"], 2)))
        cur = date(cur.year + (cur.month == 12), cur.month % 12 + 1, 1)
    quarters = []
    for q in range(4):
        ms = [m for m in mlist if m["month"][:4] == str(y) and (int(m["month"][5:]) - 1) // 3 == q]
        if ms:
            vo, vi = sum(m["vat_out"] for m in ms), sum(m["vat_in"] for m in ms)
            quarters.append({"q": q + 1, "income": sum(m["income"] for m in ms), "expense": sum(m["expense"] for m in ms),
                             "vat_out": round(vo, 2), "vat_in": round(vi, 2), "vat_due": round(vo - vi, 2)})
    procs = sorted(per_proc.values(), key=lambda x: (x["property_id"] is None or x["property_id"] == 0, -(x["income"] - x["expense"])))
    for x in procs:
        x["result"] = round(x["income"] - x["expense"], 2)
    tot["result"] = round(tot["income"] - tot["expense"], 2)
    tot["vat_due"] = round(tot["vat_out"] - tot["vat_in"], 2)
    return {"from": a, "to": b, "totals": tot, "months": mlist, "quarters": quarters, "processes": procs,
            "categories": sorted(({"category": k, "amount": round(v, 2)} for k, v in per_cat.items()), key=lambda x: -x["amount"])}


def _has_table(con, name):
    return bool(con.execute("SELECT 1 FROM sqlite_master WHERE type='table' AND name=?", (name,)).fetchone())


REPORT_WORDS = {
    "pt": {"sheet": "Resumo", "month": "Mês", "income": "Receitas", "expense": "Despesas", "result": "Resultado", "vat_out": "IVA liquidado",
           "vat_in": "IVA dedutível", "vat_due": "IVA a pagar (estimativa)", "quarter": "Trimestre", "process": "Processo", "address": "Morada",
           "none": "Sem processo (geral)", "category": "Categoria", "amount": "Valor", "procs": "Por processo", "cats": "Despesas por categoria",
           "note": "Valores sem IVA quando a fatura o indica. IVA: estimativa feita a partir das faturas arquivadas; confirmar com o contabilista, não substitui a declaração periódica.",
           "total": "Total"},
    "en": {"sheet": "Summary", "month": "Month", "income": "Income", "expense": "Expenses", "result": "Result", "vat_out": "VAT charged",
           "vat_in": "VAT deductible", "vat_due": "VAT to pay (estimate)", "quarter": "Quarter", "process": "Process", "address": "Address",
           "none": "No process (general)", "category": "Category", "amount": "Amount", "procs": "Per process", "cats": "Expenses by category",
           "note": "Amounts without VAT when the invoice states it. VAT: estimate from the archived invoices; confirm with the accountant, it does not replace the VAT return.", "total": "Total"},
}


def report_xlsx(year, date_from=None, date_to=None, lang="pt"):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    r = report(year, date_from, date_to)
    W = REPORT_WORDS.get(lang, REPORT_WORDS["en"])
    wb = Workbook()
    head = lambda ws: [setattr(c, "font", Font(bold=True, color="FFFFFF")) or setattr(c, "fill", PatternFill("solid", fgColor="000000")) for c in ws[ws.max_row]]
    ws = wb.active
    ws.title = W["sheet"]
    ws.append([W["month"], W["income"], W["expense"], W["result"], W["vat_out"], W["vat_in"]])
    head(ws)
    for m in r["months"]:
        ws.append([m["month"], round(m["income"], 2), round(m["expense"], 2), m["result"], round(m["vat_out"], 2), round(m["vat_in"], 2)])
    t = r["totals"]
    ws.append([W["total"], round(t["income"], 2), round(t["expense"], 2), t["result"], round(t["vat_out"], 2), round(t["vat_in"], 2)])
    for c in ws[ws.max_row]:
        c.font = Font(bold=True)
    ws.append([])
    ws.append([W["quarter"], W["income"], W["expense"], W["vat_out"], W["vat_in"], W["vat_due"]])
    head(ws)
    for q in r["quarters"]:
        ws.append([f"Q{q['q']}", round(q["income"], 2), round(q["expense"], 2), q["vat_out"], q["vat_in"], q["vat_due"]])
    ws.append([])
    ws.append([W["note"]])
    for row in ws.iter_rows(min_row=2):
        for c in row[1:]:
            if isinstance(c.value, float):
                c.number_format = "#,##0.00"
    for col, w in zip("ABCDEF", (14, 14, 14, 14, 16, 16)):
        ws.column_dimensions[col].width = w
    ws2 = wb.create_sheet(W["procs"][:31])
    ws2.append([W["process"], W["address"], W["income"], W["expense"], W["result"]])
    head(ws2)
    for x in r["processes"]:
        ws2.append([x["ref"] or W["none"], x["address"] or "", round(x["income"], 2), round(x["expense"], 2), x["result"]])
    for col, w in zip("ABCDE", (28, 40, 14, 14, 14)):
        ws2.column_dimensions[col].width = w
    ws3 = wb.create_sheet(W["cats"][:31])
    ws3.append([W["category"], W["amount"]])
    head(ws3)
    for c in r["categories"]:
        ws3.append([c["category"], c["amount"]])
    ws3.column_dimensions["A"].width = 30
    bio = io.BytesIO()
    brand_xlsx(wb)
    wb.save(bio)
    return bio.getvalue()


# ---------------------------------------------------------------- import from Invoice Archive (V4)
IMPORT_JOB = {"running": False}


def ia_library():
    """Invoice Archive's archive folder on this computer (its settings), or ''."""
    homes = []
    if os.name == "nt":
        base = os.environ.get("LOCALAPPDATA") or os.path.join(os.path.expanduser("~"), "AppData", "Local")
        homes.append(os.path.join(base, "Programs", "InvoiceArchive"))
    elif sys.platform == "darwin":
        homes.append(os.path.expanduser("~/Library/Application Support/InvoiceArchive"))
    extra = os.environ.get("PA_IA_HOME")                 # tests
    if extra:
        homes.insert(0, extra)
    for h in homes:
        f = os.path.join(h, "data", "settings.json")
        if os.path.isfile(f):
            try:
                with open(f, encoding="utf-8") as fh:
                    st = json.load(fh)
                lib = os.path.abspath(os.path.expanduser(st.get("library") or os.path.join(documents_dir(), "Invoice Archive")))
                if os.path.isfile(os.path.join(lib, "_archive", "archive.db")):
                    return lib
            except (OSError, ValueError):
                pass
    lib = os.path.join(documents_dir(), "Invoice Archive")
    return lib if os.path.isfile(os.path.join(lib, "_archive", "archive.db")) else ""


def ia_preview():
    lib = ia_library()
    if not lib:
        return {"found": False}
    import sqlite3
    c = sqlite3.connect(os.path.join(lib, "_archive", "archive.db"))
    try:
        n = c.execute("SELECT COUNT(*) FROM documents WHERE removed=0").fetchone()[0]
    finally:
        c.close()
    return {"found": True, "library": lib, "count": n}


def import_ia():
    """Copies every invoice of Invoice Archive into this archive, filed the same way (accountant's tree, supplier or
    client tree). Invoice Archive itself is only read, never changed. An invoice already here is skipped."""
    lib = ia_library()
    if not lib:
        raise ValueError("err_ia_none")
    if IMPORT_JOB.get("running"):
        raise ValueError("err_media_busy")
    import sqlite3
    c = sqlite3.connect(os.path.join(lib, "_archive", "archive.db"))
    c.row_factory = sqlite3.Row
    try:
        docs = [dict(r) for r in c.execute("SELECT * FROM documents WHERE removed=0 ORDER BY doc_date, id")]
    finally:
        c.close()
    IMPORT_JOB.clear()
    IMPORT_JOB.update({"running": True, "total": len(docs), "done": 0, "added": 0, "dups": 0, "errors": []})

    def work():
        tmpd = os.path.join(APP_DIR, "data", "tmp", "ia_import")
        os.makedirs(tmpd, exist_ok=True)
        con = db()
        try:
            cid = first_company_id(con)
        finally:
            con.close()
        for d in docs:
            try:
                rp = d.get("rel_path") or d.get("rel_path2") or ""
                src = os.path.join(lib, rp.replace("/", os.sep)) if rp else ""
                if not src or not os.path.exists(src):
                    raise ValueError("err_file_missing")
                tmp = unique_path(tmpd, "ia_" + str(d["id"]), os.path.splitext(src)[1] or ".pdf")
                shutil.copyfile(src, tmp)
                make_writable(tmp)
                f = {"company_id": cid, "kind": d.get("kind") if d.get("kind") in ("expense", "income") else "expense",
                     "doc_date": d.get("doc_date") or date.today().isoformat(), "number": d.get("number") or "",
                     "party_tax": d.get("party_tax") or "", "party_name": d.get("party_name") or "-", "party_short": d.get("party_name") or "-",
                     "total": d.get("total") or "", "currency": d.get("currency") or "EUR", "vat": d.get("vat") or "",
                     "category": d.get("category") or "", "paid": d.get("paid") or 0, "note": d.get("note") or "",
                     "atcud": d.get("atcud") or "", "doc_type": d.get("doc_type") or "invoice", "source": "invoice_archive"}
                r = file_document(tmp, f)
                if "duplicate" in r:
                    IMPORT_JOB["dups"] += 1
                    os.remove(tmp)
                else:
                    IMPORT_JOB["added"] += 1
            except Exception as e:
                IMPORT_JOB["errors"].append(f"{d.get('party_name') or ''} {d.get('number') or ''}: {e}")
            IMPORT_JOB["done"] += 1
        IMPORT_JOB["running"] = False
    threading.Thread(target=work, daemon=True).start()
    return dict(IMPORT_JOB)


# ---------------------------------------------------------------- managed rentals (V4.1)
# The agency looks after rentals for owners: rent month by month, expenses paid for the owner, its own fee, and a report
# to the owner. The rent and the owner's expenses are the owner's money: they never count as the agency's income or costs.
# Only the agency's fee is its income, and that comes from the fee invoices it issues (filed in Faturas).

RENT_WORDS = {
    "pt": {"root": "Arrendamentos geridos", "docs": "Documentos", "expenses": "Despesas", "reports": "Relatórios", "code": "GESTAO"},
    "en": {"root": "Managed rentals", "docs": "Documents", "expenses": "Expenses", "reports": "Reports", "code": "GESTAO"},
    "fr": {"root": "Locations gérées", "docs": "Documents", "expenses": "Dépenses", "reports": "Rapports", "code": "GESTAO"},
    "es": {"root": "Alquileres gestionados", "docs": "Documentos", "expenses": "Gastos", "reports": "Informes", "code": "GESTAO"},
}
RENT_MOVE_CATS = ["condominium", "repairs", "insurance", "imi", "utilities", "fees", "other_exp", "other_inc", "deposit"]


def _int(v):
    try:
        return int(v or 0)
    except (TypeError, ValueError):
        return 0


def rent_words(s):
    return RENT_WORDS.get(flang(s), RENT_WORDS["pt"])


def rental_root(s):
    return os.path.join(library(s), rent_words(s)["root"])


def rental_folder(s, r, sub=""):
    name = clean_part(f"{r.get('ref') or ''} - {r.get('address') or ''}"[:60], " ").strip(" -") or f"Rental {r.get('id')}"
    base = os.path.join(rental_root(s), name)
    return os.path.join(base, rent_words(s)[sub]) if sub else base


def owner_reports_folder(s, owner_name):
    return os.path.join(rental_root(s), rent_words(s)["reports"], clean_part(owner_name or "", " ")[:50] or "-")


def next_rental_ref(con, s=None):
    s = s or get_settings()
    pre, year = ref_prefix(s), date.today().year
    code = (s.get("rental_code") or "GESTAO").strip().upper() or "GESTAO"
    n = 0
    for (r,) in con.execute("SELECT ref FROM rentals"):
        m = re.fullmatch(re.escape(pre) + "-" + re.escape(code) + "-" + str(year) + r"-(\d+)", str(r or ""), re.I)
        if m:
            n = max(n, int(m.group(1)))
    return f"{pre}-{code}-{year}-{n + 1:03d}"


def _month(iso):
    return (iso or "")[:7] if re.fullmatch(r"\d{4}-\d{2}(-\d{2})?", iso or "") else ""


def _months_between(a, b):
    """'2026-03', '2026-06' -> ['2026-03', '2026-04', '2026-05', '2026-06']"""
    out = []
    if not a or not b or a > b:
        return out
    y, m = int(a[:4]), int(a[5:7])
    while True:
        p = f"{y:04d}-{m:02d}"
        if p > b:
            break
        out.append(p)
        m += 1
        if m > 12:
            y, m = y + 1, 1
        if len(out) > 600:
            break
    return out


def _clean_rental(d):
    r = {}
    r["address"] = str(d.get("address") or "").strip()[:200]
    r["place"] = str(d.get("place") or "").strip()[:100]
    for k in ("rent", "deposit", "fee_value", "fee_vat"):
        v = str(d.get(k) or "").strip()
        if v:
            t = parse_amount(v)
            if t is None:
                raise ValueError("err_amount")
            v = t
        r[k] = v
    if not r["rent"]:
        raise ValueError("err_rent")
    if not r["address"]:
        raise ValueError("err_rent_address")
    r["due_day"] = min(28, max(1, _int(d.get("due_day")) or 8))
    r["notice_days"] = max(0, _int(d.get("notice_days")) if str(d.get("notice_days") or "") != "" else 120)
    for k in ("start", "end_date"):
        v = str(d.get(k) or "").strip()
        if v and not re.fullmatch(r"\d{4}-\d{2}-\d{2}", v):
            raise ValueError("err_date")
        r[k] = v
    if not r["start"]:
        raise ValueError("err_rent_start")
    if r["end_date"] and r["end_date"] < r["start"]:
        raise ValueError("err_rent_end")
    r["fee_kind"] = d.get("fee_kind") if d.get("fee_kind") in ("pct", "fixed", "none") else "pct"
    r["rent_to_me"] = 1 if d.get("rent_to_me") in (1, True, "1", "true", "on") else 0
    r["note"] = str(d.get("note") or "").strip()[:2000]
    r["owner_id"] = _int(d.get("owner_id")) or None
    r["tenant_id"] = _int(d.get("tenant_id")) or None
    r["property_id"] = _int(d.get("property_id")) or None
    if r["fee_vat"] == "":
        r["fee_vat"] = "0"
    return r


def save_rental(d):
    """Creates or changes a managed rental. Its folder follows its reference and address."""
    s = fix_folder_lang(get_settings())
    r = _clean_rental(d)
    if not r["owner_id"]:
        raise ValueError("err_rent_owner")
    with lock:
        con = db(s)
        try:
            for k in ("owner_id", "tenant_id"):
                if r[k] and not con.execute("SELECT 1 FROM people WHERE id=?", (r[k],)).fetchone():
                    raise ValueError("err_not_found")
            rid = _int(d.get("id"))
            if rid:
                old = con.execute("SELECT * FROM rentals WHERE id=?", (rid,)).fetchone()
                if not old:
                    raise ValueError("err_not_found")
                old = dict(old)
                con.execute("UPDATE rentals SET property_id=?, owner_id=?, tenant_id=?, address=?, place=?, rent=?, due_day=?, start=?, "
                            "end_date=?, notice_days=?, deposit=?, fee_kind=?, fee_value=?, fee_vat=?, rent_to_me=?, note=? WHERE id=?",
                            (r["property_id"], r["owner_id"], r["tenant_id"], r["address"], r["place"], r["rent"], r["due_day"], r["start"],
                             r["end_date"], r["notice_days"], r["deposit"], r["fee_kind"], r["fee_value"], r["fee_vat"], r["rent_to_me"],
                             r["note"], rid))
                new = dict(old, **r)
                if old.get("folder"):                   # the address changed: the folder follows
                    src = os.path.join(library(s), old["folder"].replace("/", os.sep))
                    dst = rental_folder(s, new)
                    if os.path.isdir(src) and os.path.normcase(src) != os.path.normcase(dst) and not os.path.exists(dst):
                        _move_tree(con, s, src, dst)
                    con.execute("UPDATE rentals SET folder=? WHERE id=?", (_rel(s, dst), rid))
                # rent not yet paid follows the new rent
                con.execute("UPDATE rental_months SET due=? WHERE rental_id=? AND (paid IS NULL OR paid='') AND period>=?",
                            (r["rent"], rid, date.today().isoformat()[:7]))
                log(con, None, "rental_changed", {"rental": rid, "user": current_user(s)})
            else:
                ref = str(d.get("ref") or "").strip() or next_rental_ref(con, s)
                rid = con.execute("INSERT INTO rentals(ref, property_id, owner_id, tenant_id, address, place, rent, due_day, start, end_date, "
                                  "notice_days, deposit, fee_kind, fee_value, fee_vat, rent_to_me, note, created) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
                                  (ref, r["property_id"], r["owner_id"], r["tenant_id"], r["address"], r["place"], r["rent"], r["due_day"],
                                   r["start"], r["end_date"], r["notice_days"], r["deposit"], r["fee_kind"], r["fee_value"], r["fee_vat"],
                                   r["rent_to_me"], r["note"], now())).lastrowid
                row = dict(con.execute("SELECT * FROM rentals WHERE id=?", (rid,)).fetchone())
                folder = rental_folder(s, row)
                for sub in ("docs", "expenses"):
                    os.makedirs(rental_folder(s, row, sub), exist_ok=True)
                con.execute("UPDATE rentals SET folder=? WHERE id=?", (_rel(s, folder), rid))
                if r["property_id"]:
                    plog(con, r["property_id"], "rental_started", {"ref": ref})
                log(con, None, "rental_created", {"rental": rid, "ref": ref, "user": current_user(s)})
            con.commit()
            return rid
        finally:
            con.close()


def _move_tree(con, s, src, dst):
    """Moves a rental folder and keeps every recorded path right (the files stay locked)."""
    os.makedirs(os.path.dirname(dst), exist_ok=True)
    for root, dirs, files in os.walk(src):
        for fn in files:
            make_writable(os.path.join(root, fn))
    shutil.move(src, dst)
    old_rel, new_rel = _rel(s, src) + "/", _rel(s, dst) + "/"
    for d in rows(con.execute("SELECT id, rel_path FROM documents WHERE rel_path LIKE ?", (old_rel + "%",))):
        con.execute("UPDATE documents SET rel_path=? WHERE id=?", (new_rel + d["rel_path"][len(old_rel):], d["id"]))
    for root, dirs, files in os.walk(dst):
        for fn in files:
            make_readonly(os.path.join(root, fn))


def end_rental(rid, on=True):
    with lock:
        con = db()
        try:
            con.execute("UPDATE rentals SET active=?, ended=? WHERE id=?", (0 if on else 1, now() if on else None, rid))
            log(con, None, "rental_ended" if on else "rental_reopened", {"rental": rid, "user": current_user()})
            con.commit()
        finally:
            con.close()


def rental_from_process(pid):
    """What a new managed rental takes from a rental process: address, place, owner, tenant, rent."""
    con = db()
    try:
        p = get_property(con, pid)
        if not p:
            raise ValueError("err_not_found")
        ppl = process_people(con, pid)
        owner = next((x for x in ppl if x["role"] == "owner"), None)
        tenant = next((x for x in ppl if x["role"] == "tenant"), None)
        return {"property_id": pid, "address": p.get("address") or "", "place": p.get("place") or "", "rent": p.get("price") or "",
                "owner_id": owner["id"] if owner else None, "tenant_id": tenant["id"] if tenant else None,
                "start": (p.get("deed_date") or p.get("cpcv_date") or "")[:10]}
    finally:
        con.close()


def _sync_months(con, r):
    """One line per month from the start of the lease up to this month (or the end of the lease)."""
    start = _month(r.get("start"))
    last = date.today().isoformat()[:7]
    if r.get("end_date"):
        last = min(last, _month(r["end_date"]))
    have = {x[0] for x in con.execute("SELECT period FROM rental_months WHERE rental_id=?", (r["id"],))}
    for p in _months_between(start, last):
        if p not in have:
            con.execute("INSERT INTO rental_months(rental_id, period, due, paid, paid_date, receipt, note) VALUES(?,?,?,?,?,?,?)",
                        (r["id"], p, r.get("rent") or "", "", "", 0, ""))


def _month_state(m, due_day, today=None):
    today = today or date.today()
    due, paid = _num(m.get("due")) or 0, _num(m.get("paid")) or 0
    if due <= 0 or paid >= due - 0.005:
        return "paid" if paid > 0 or due <= 0 else "due"
    cur = today.isoformat()[:7]
    late = m["period"] < cur or (m["period"] == cur and today.day > (due_day or 8))
    if paid > 0:
        return "partial_late" if late else "partial"
    return "late" if late else "due"


def _lease_alert(r, today=None):
    """'' or 'end' (the lease ends within 60 days) or 'notice' (the last day to give notice is within 30 days)."""
    today = today or date.today()
    if not r.get("end_date"):
        return ""
    try:
        end = date.fromisoformat(r["end_date"])
    except ValueError:
        return ""
    if end < today:
        return "ended"
    from datetime import timedelta
    notice = end - timedelta(days=_int(r.get("notice_days")))
    if today <= notice <= today + timedelta(days=30):
        return "notice"
    if (end - today).days <= 60:
        return "end"
    return ""


def list_rentals(q="", owner_id=None, include_ended=False):
    s = get_settings()
    with lock:
        con = db(s)
        try:
            out = []
            for r in rows(con.execute("SELECT * FROM rentals ORDER BY ref")):
                if not include_ended and not r["active"]:
                    continue
                if owner_id and r["owner_id"] != owner_id:
                    continue
                if r["active"]:
                    _sync_months(con, r)
                r["owner"] = (con.execute("SELECT name FROM people WHERE id=?", (r["owner_id"],)).fetchone() or [""])[0]
                r["tenant"] = (con.execute("SELECT name FROM people WHERE id=?", (r["tenant_id"],)).fetchone() or [""])[0]
                if q and plain(q) not in plain(" ".join(str(r.get(k) or "") for k in ("ref", "address", "place", "owner", "tenant"))):
                    continue
                months = rows(con.execute("SELECT * FROM rental_months WHERE rental_id=? ORDER BY period", (r["id"],)))
                states = [_month_state(m, r["due_day"]) for m in months]
                r["late"] = sum(1 for x in states if x in ("late", "partial_late"))
                r["owed"] = round(sum((_num(m["due"]) or 0) - (_num(m["paid"]) or 0) for m, st in zip(months, states)
                                      if st in ("late", "partial_late")), 2)
                cur = date.today().isoformat()[:7]
                r["this_month"] = next((st for m, st in zip(months, states) if m["period"] == cur), "")
                r["lease_alert"] = _lease_alert(r) if r["active"] else ""
                r["no_receipt"] = sum(1 for m in months if (_num(m["paid"]) or 0) > 0 and not m["receipt"])
                if r.get("property_id"):
                    pr = con.execute("SELECT ref FROM properties WHERE id=?", (r["property_id"],)).fetchone()
                    r["process_ref"] = pr[0] if pr else ""
                out.append(r)
            con.commit()
            return out
        finally:
            con.close()


def rental_alerts():
    try:
        rs = list_rentals()
    except Exception:
        return {"late": 0, "lease": 0}
    return {"late": sum(1 for r in rs if r["late"]), "lease": sum(1 for r in rs if r["lease_alert"] in ("end", "notice"))}


def get_rental(rid):
    s = get_settings()
    with lock:
        con = db(s)
        try:
            r = con.execute("SELECT * FROM rentals WHERE id=?", (rid,)).fetchone()
            if not r:
                raise ValueError("err_not_found")
            r = dict(r)
            if r["active"]:
                _sync_months(con, r)
                con.commit()
            for k in ("owner", "tenant"):
                x = con.execute("SELECT * FROM people WHERE id=?", (r[k + "_id"],)).fetchone()
                r[k] = dict(x) if x else None
            months = rows(con.execute("SELECT * FROM rental_months WHERE rental_id=? ORDER BY period DESC", (rid,)))
            for m in months:
                m["state"] = _month_state(m, r["due_day"])
            r["months"] = months
            r["moves"] = rows(con.execute("SELECT m.*, d.rel_path FROM rental_moves m LEFT JOIN documents d ON d.id=m.doc_id "
                                          "WHERE m.rental_id=? AND m.removed=0 ORDER BY m.mdate DESC, m.id DESC", (rid,)))
            r["docs"] = rows(con.execute("SELECT id, doc_type, doc_date, party_name, total, rel_path, family, kind FROM documents "
                                         "WHERE rental_id=? AND removed=0 ORDER BY doc_date DESC, id DESC", (rid,)))
            r["reports"] = rows(con.execute("SELECT * FROM rental_reports WHERE owner_id=? ORDER BY id DESC", (r["owner_id"],))) if r["owner_id"] else []
            r["lease_alert"] = _lease_alert(r) if r["active"] else ""
            if r.get("property_id"):
                pr = con.execute("SELECT ref, address FROM properties WHERE id=?", (r["property_id"],)).fetchone()
                r["process"] = {"id": r["property_id"], "ref": pr[0], "address": pr[1]} if pr else None
            return r
        finally:
            con.close()


def set_rent_month(rid, period, d):
    if not re.fullmatch(r"\d{4}-\d{2}", period or ""):
        raise ValueError("err_date")
    vals = {}
    for k in ("due", "paid"):
        if k in d:
            v = str(d.get(k) or "").strip()
            if v:
                t = parse_amount(v)
                if t is None:
                    raise ValueError("err_amount")
                v = t
            vals[k] = v
    if "paid_date" in d:
        v = str(d.get("paid_date") or "").strip()
        if v and not re.fullmatch(r"\d{4}-\d{2}-\d{2}", v):
            raise ValueError("err_date")
        vals["paid_date"] = v
    if "receipt" in d:
        vals["receipt"] = 1 if d.get("receipt") in (1, True, "1", "true", "on") else 0
    if "note" in d:
        vals["note"] = str(d.get("note") or "").strip()[:300]
    with lock:
        con = db()
        try:
            r = con.execute("SELECT * FROM rentals WHERE id=?", (rid,)).fetchone()
            if not r:
                raise ValueError("err_not_found")
            if not con.execute("SELECT 1 FROM rental_months WHERE rental_id=? AND period=?", (rid, period)).fetchone():
                con.execute("INSERT INTO rental_months(rental_id, period, due, paid, paid_date, receipt, note) VALUES(?,?,?,?,?,?,?)",
                            (rid, period, r["rent"], "", "", 0, ""))
            if vals.get("paid") and not vals.get("paid_date") and "paid_date" not in d:
                old = con.execute("SELECT paid_date FROM rental_months WHERE rental_id=? AND period=?", (rid, period)).fetchone()
                if not (old and old[0]):
                    vals["paid_date"] = date.today().isoformat()
            for k, v in vals.items():
                con.execute(f"UPDATE rental_months SET {k}=? WHERE rental_id=? AND period=?", (v, rid, period))
            log(con, None, "rent_month", {"rental": rid, "period": period, "values": vals, "user": current_user()})
            con.commit()
        finally:
            con.close()


def add_rental_move(rid, d, con=None):
    kind = d.get("kind") if d.get("kind") in ("income", "expense") else "expense"
    mdate = str(d.get("mdate") or "").strip() or date.today().isoformat()
    if not re.fullmatch(r"\d{4}-\d{2}-\d{2}", mdate):
        raise ValueError("err_date")
    amt = parse_amount(str(d.get("amount") or ""))
    if amt is None or float(amt) == 0:
        raise ValueError("err_amount")
    cat = d.get("category") if d.get("category") in RENT_MOVE_CATS else ("other_inc" if kind == "income" else "other_exp")
    desc = str(d.get("description") or "").strip()[:200]
    own = con is None
    if own:
        lock.acquire()
        con = db()
    try:
        if not con.execute("SELECT 1 FROM rentals WHERE id=?", (rid,)).fetchone():
            raise ValueError("err_not_found")
        mid = con.execute("INSERT INTO rental_moves(rental_id, mdate, kind, category, description, amount, doc_id, created, user) "
                          "VALUES(?,?,?,?,?,?,?,?,?)", (rid, mdate, kind, cat, desc, "%.2f" % abs(float(amt)),
                                                       _int(d.get("doc_id")) or None, now(), current_user())).lastrowid
        log(con, d.get("doc_id"), "rental_move", {"rental": rid, "kind": kind, "amount": amt, "user": current_user()})
        if own:
            con.commit()
        return mid
    finally:
        if own:
            con.close()
            lock.release()


def update_rental_move(mid, d):
    with lock:
        con = db()
        try:
            m = con.execute("SELECT * FROM rental_moves WHERE id=? AND removed=0", (mid,)).fetchone()
            if not m:
                raise ValueError("err_not_found")
            if d.get("remove"):
                con.execute("UPDATE rental_moves SET removed=1 WHERE id=?", (mid,))
                log(con, m["doc_id"], "rental_move_removed", {"move": mid, "user": current_user()})
            else:
                vals = {}
                if "amount" in d:
                    a = parse_amount(str(d["amount"] or ""))
                    if a is None or float(a) == 0:
                        raise ValueError("err_amount")
                    vals["amount"] = "%.2f" % abs(float(a))
                if "mdate" in d:
                    if not re.fullmatch(r"\d{4}-\d{2}-\d{2}", str(d["mdate"] or "")):
                        raise ValueError("err_date")
                    vals["mdate"] = d["mdate"]
                if "description" in d:
                    vals["description"] = str(d["description"] or "").strip()[:200]
                if d.get("category") in RENT_MOVE_CATS:
                    vals["category"] = d["category"]
                for k, v in vals.items():
                    con.execute(f"UPDATE rental_moves SET {k}=? WHERE id=?", (v, mid))
            con.commit()
        finally:
            con.close()


RENT_DOC_EXPENSE = ("despesa",)


def file_rental_doc(src_path, f, force=False):
    """A document of a managed rental: one locked copy in the rental's folder. An expense (condominium, a repair...)
    goes to its Despesas folder and becomes an expense of the rental, with its amount, for the owner's report.
    These are the owner's costs: they are not the agency's invoices and never go to the agency's accountant."""
    s = fix_folder_lang(get_settings())
    rid = _int(f.get("rental_id"))
    with lock:
        con = db(s)
        made, tmp_pdf = None, None
        try:
            r = con.execute("SELECT * FROM rentals WHERE id=?", (rid,)).fetchone()
            if not r:
                raise ValueError("err_not_found")
            r = dict(r)
            dt = f.get("doc_type") or "prop_other"
            ddate = f.get("doc_date") if re.fullmatch(r"\d{4}-\d{2}-\d{2}", f.get("doc_date") or "") else date.today().isoformat()
            is_exp = dt in RENT_DOC_EXPENSE
            amt = parse_amount(str(f.get("total") or "")) if f.get("total") else None
            if is_exp and amt is None:
                raise ValueError("err_total")
            ext = os.path.splitext(src_path)[1].lower()
            keep = ext in (".docx",) or (dt == "photos" and ext in IMAGE_EXT)
            if ext != ".pdf" and not keep:
                tmp_pdf = src_path + ".converting.pdf"
                image_to_pdf(src_path, tmp_pdf)
                source_file = tmp_pdf
            else:
                source_file = src_path
            digest = sha256_file(source_file)
            dups = rows(con.execute("SELECT id, rel_path FROM documents WHERE removed=0 AND sha256=?", (digest,)))
            if dups and not force:
                return {"duplicate": dups}
            folder = rental_folder(s, r, "expenses" if is_exp else "docs")
            party = str(f.get("party_short") or f.get("party_name") or "").strip()
            lang = flang(s)
            parts = [prop_type_name(dt, lang), r["ref"], ddate, party, str(f.get("number") or "")]
            base = clean_part("_".join(x for x in parts if x), s.get("replace_char") or " ")[:140] or "document"
            made = _place_copy(source_file, folder, base, digest, ext=(".jpg" if ext == ".jpeg" else ext) if keep else ".pdf")
            rel = _rel(s, made)
            doc_id = con.execute(
                "INSERT INTO documents(company_id, kind, doc_date, number, party_tax, party_name, total, currency, vat, category, paid, note, "
                "rel_path, sha256, original_name, source, atcud, filed_at, updated_at, rel_path2, doc_type, family, property_id, rental_id) "
                "VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
                (first_company_id(con), "doc", ddate, str(f.get("number") or "").strip(), str(f.get("party_tax") or ""), party,
                 amt or "", "EUR" if amt else "", str(f.get("vat") or "").replace(",", "."), "", 0, str(f.get("note") or "").strip(),
                 rel, digest, os.path.basename(src_path), f.get("source", "manual"), f.get("atcud", ""), now(), now(), "", dt,
                 "rental", r.get("property_id"), rid)).lastrowid
            try:
                import readers
                con.execute("UPDATE documents SET body=? WHERE id=?", (readers.pdf_text(made), doc_id))
            except Exception:
                pass
            log(con, doc_id, "filed", {"file": rel, "sha256": digest, "from": os.path.basename(src_path), "rental": rid,
                                       "user": current_user(s), "forced_duplicate": bool(dups)})
            if is_exp:
                cat = f.get("rent_cat") if f.get("rent_cat") in RENT_MOVE_CATS else guess_rent_cat(f)
                add_rental_move(rid, {"kind": "expense", "mdate": ddate, "category": cat, "amount": amt,
                                      "description": party + (" " + str(f.get("number")) if f.get("number") else ""), "doc_id": doc_id}, con)
            con.commit()
        except Exception:
            if made:
                try:
                    make_writable(made)
                    os.remove(made)
                except OSError:
                    pass
            raise
        finally:
            con.close()
            if tmp_pdf and os.path.exists(tmp_pdf):
                os.remove(tmp_pdf)
        try:
            os.remove(src_path)
        except OSError:
            pass
        return {"id": doc_id, "rel_path": rel, "rental_id": rid}


def guess_rent_cat(f):
    t = plain(" ".join(str(f.get(k) or "") for k in ("party_name", "party_short", "note", "category")))
    for cat, pat in (("condominium", r"condominio|administracao de condominios"), ("insurance", r"seguro|fidelidade|tranquilidade|allianz|ageas|generali"),
                     ("imi", r"\bimi\b|autoridade tributaria|financas"), ("utilities", r"edp|agua|smas|epal|gas|galp|endesa|iberdrola|meo|nos\b|vodafone"),
                     ("repairs", r"repara|canaliz|eletric|obras|pintura|serralh|manuten")):
        if re.search(pat, t):
            return cat
    return "other_exp"


def rental_fee(r, received, months_count):
    """The agency's fee on rent received: a % of it, or a fixed amount per month with rent, plus VAT."""
    v = _num(r.get("fee_value")) or 0
    if r.get("fee_kind") == "none" or v <= 0:
        net = 0.0
    elif r.get("fee_kind") == "fixed":
        net = v * months_count
    else:
        net = received * v / 100
    vat = net * (_num(r.get("fee_vat")) or 0) / 100
    return round(net, 2), round(vat, 2)


def owner_statement(owner_id, date_from, date_to):
    """Everything for an owner's report over a period: per rental, the rent of each month in the period, other income,
    expenses, the agency's fee and the result."""
    a, b = _month(date_from), _month(date_to)
    if not a or not b or a > b:
        raise ValueError("err_period")
    with lock:
        con = db()
        try:
            owner = con.execute("SELECT * FROM people WHERE id=?", (owner_id,)).fetchone()
            if not owner:
                raise ValueError("err_not_found")
            out = {"owner": dict(owner), "date_from": date_from, "date_to": date_to, "rentals": []}
            for r in rows(con.execute("SELECT * FROM rentals WHERE owner_id=? ORDER BY ref", (owner_id,))):
                if r["start"] and _month(r["start"]) > b:
                    continue
                if r["end_date"] and _month(r["end_date"]) < a and not r["active"]:
                    continue
                if r["active"]:
                    _sync_months(con, r)
                tenant = con.execute("SELECT name FROM people WHERE id=?", (r["tenant_id"],)).fetchone()
                months = rows(con.execute("SELECT * FROM rental_months WHERE rental_id=? AND period>=? AND period<=? ORDER BY period",
                                          (r["id"], a, b)))
                for m in months:
                    m["state"] = _month_state(m, r["due_day"])
                moves = rows(con.execute("SELECT * FROM rental_moves WHERE rental_id=? AND removed=0 AND substr(mdate,1,7)>=? "
                                         "AND substr(mdate,1,7)<=? ORDER BY mdate, id", (r["id"], a, b)))
                received = round(sum(_num(m["paid"]) or 0 for m in months), 2)
                due = round(sum(_num(m["due"]) or 0 for m in months), 2)
                with_rent = sum(1 for m in months if (_num(m["paid"]) or 0) > 0)
                other_in = round(sum(_num(x["amount"]) or 0 for x in moves if x["kind"] == "income"), 2)
                exp = round(sum(_num(x["amount"]) or 0 for x in moves if x["kind"] == "expense"), 2)
                fee, fee_vat = rental_fee(r, received, with_rent)
                if r["rent_to_me"]:
                    result = round(received + other_in - exp - fee - fee_vat, 2)
                else:                   # the tenant pays the owner: the owner owes the agency its expenses and fee
                    result = round(-(exp + fee + fee_vat) + other_in, 2)
                out["rentals"].append(dict(r, fee_vat_rate=r["fee_vat"], tenant=tenant[0] if tenant else "", months=months, moves=moves, received=received,
                                           due=due, owed=round(due - received, 2), other_in=other_in, expenses=exp, fee=fee,
                                           fee_vat=fee_vat, result=result))
            con.commit()
            rs = out["rentals"]
            out["totals"] = {k: round(sum(x[k] for x in rs), 2) for k in ("received", "due", "owed", "other_in", "expenses", "fee", "fee_vat", "result")}
            out["rent_to_me"] = all(x["rent_to_me"] for x in rs) if rs else True
            return out
        finally:
            con.close()


def owners_with_rentals():
    con = db()
    try:
        return rows(con.execute("SELECT DISTINCT p.id, p.name FROM rentals r JOIN people p ON p.id=r.owner_id ORDER BY p.name COLLATE NOCASE"))
    finally:
        con.close()


def next_report_number(con):
    y = date.today().year
    n = con.execute("SELECT MAX(number) FROM rental_reports WHERE year=?", (y,)).fetchone()[0] or 0
    return n + 1, y


def brand_xlsx(wb, s=None):
    """Every Excel file the program makes opens with the company's header: the logo on the left (or the name when there
    is no logo yet) and the name, address and contacts on the right, like the Word documents. The table starts on row 5."""
    try:
        from openpyxl.styles import Font, Alignment
        s = s or get_settings()
        c = s.get("company") or {}
        logo = os.path.join(library(s), "_archive", "logo.png")
        has_logo = os.path.exists(logo)
        info = [x for x in (c.get("name") or "", c.get("hq") or c.get("address") or "",
                            " | ".join(x for x in (("Tel. " + c["phone"]) if c.get("phone") else "", c.get("email") or "") if x)) if x]
        if not has_logo and not info:
            return
        for ws in wb.worksheets:
            freeze = ws.freeze_panes
            ws.insert_rows(1, 4)
            if freeze:
                col = re.match(r"([A-Z]+)(\d+)", freeze)
                ws.freeze_panes = f"{col.group(1)}{int(col.group(2)) + 4}" if col else None
            for r in (1, 2, 3):
                ws.row_dimensions[r].height = 17
            last = max(ws.max_column, 3)
            if has_logo:
                from openpyxl.drawing.image import Image as XLImage
                img = XLImage(logo)
                h = 48
                img.width, img.height = int(img.width * h / max(img.height, 1)), h
                if img.width > 200:
                    img.height, img.width = int(img.height * 200 / img.width), 200
                ws.add_image(img, "A1")
                rows = info
                for i, txt in enumerate(rows[:3], start=1):
                    cell = ws.cell(i, last, txt)
                    cell.alignment = Alignment(horizontal="right")
                    cell.font = Font(bold=(i == 1), size=10 if i == 1 else 8, color="000000" if i == 1 else "4D4D4D")
            else:
                ws.cell(1, 1, info[0]).font = Font(bold=True, size=13)
                for i, txt in enumerate(info[1:3], start=2):
                    ws.cell(i, 1, txt).font = Font(size=8, color="4D4D4D")
            ws.oddHeader.left.text = (c.get("name") or "").replace("&", "&&")
            ws.page_setup.orientation = "landscape"
            ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
            ws.sheet_properties.pageSetUpPr.fitToPage = True
    except Exception as e:
        print("brand_xlsx:", repr(e), flush=True)
