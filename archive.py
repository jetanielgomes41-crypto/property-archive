import io
import json
import os
import re
import shutil
import socket
import subprocess
import sys
import threading
import mimetypes
import time
import webbrowser
from datetime import date

from flask import Flask, Response, jsonify, render_template, request, send_file

import core
import contracts
import agreements
import lookup as lk
import readers

def _own_status():
    """Works out for itself whether this file runs from the update folder. (The launcher of versions up to V2.4.1
    passed this on only after loading the update, so an update never got its own screens: this no longer depends on it.)"""
    try:
        st = json.loads(os.environ.get("PROPERTY_ARCHIVE_STATUS") or "{}")
    except ValueError:
        st = {}
    try:
        from build_info import BUILD as built_in
    except ImportError:
        built_in = st.get("build", "")
    upd_dir = os.path.join(core.APP_DIR, "update")
    here = os.path.normcase(os.path.dirname(os.path.abspath(__file__)))
    active = here == os.path.normcase(os.path.abspath(upd_dir))
    ub = ""
    try:
        with open(os.path.join(upd_dir, "BUILD.txt"), encoding="utf-8") as f:
            ub = f.read().strip()
    except OSError:
        pass
    st.update(build=built_in or st.get("build", ""), update=ub or st.get("update", ""), active=active or bool(st.get("active")))
    return (upd_dir if st["active"] else ""), st


UPDATE_DIR, STATUS = _own_status()
app = Flask(__name__, template_folder=os.path.join(core.RES_DIR, "templates"), static_folder=None)
app.json.sort_keys = False
if UPDATE_DIR and os.path.isdir(os.path.join(UPDATE_DIR, "templates")):
    from jinja2 import ChoiceLoader, FileSystemLoader
    app.jinja_loader = ChoiceLoader([FileSystemLoader(os.path.join(UPDATE_DIR, "templates")), app.jinja_loader])


@app.route("/static/<path:name>")
def static_files(name):
    """Files in update/static replace the built-in ones while an update is active."""
    for base in ([os.path.join(UPDATE_DIR, "static")] if UPDATE_DIR else []) + [os.path.join(core.RES_DIR, "static")]:
        p = os.path.abspath(os.path.join(base, name))
        if p.startswith(os.path.abspath(base)) and os.path.isfile(p):
            return send_file(p, max_age=0)
    return "", 404
app.config["MAX_CONTENT_LENGTH"] = 4 * 1024 * 1024 * 1024     # V3.2: videos dropped on a process (larger ones: the file picker)
WINDOW = {"w": None}
# The version people see: V<major>.<minor>.<fix>. Major: a new generation of the program. Minor: new features.
# Fix: corrections only. Raised by hand for every release; the build date below it is set automatically.
APP_VERSION = "4.2.0"
read_cache = {}
uploads_for = {}       # inbox file name -> process it was dropped into (a drop inside a process screen)


def err(key, code=400, **extra):
    return jsonify(error=key, **extra), code


# ---------------------------------------------------------------- pages and fonts

@app.route("/")
def index():
    r = Response(render_template("index.html", v=APP_VERSION + "-" + (current_build() or "0")))
    r.headers["Cache-Control"] = "no-store"
    return r


@app.after_request
def no_cache(resp):
    """The window must never keep an old copy of the screens or translations after an update."""
    if request.path.startswith(("/static/", "/api/", "/user-fonts.css")):
        resp.headers["Cache-Control"] = "no-cache, no-store, must-revalidate"
    return resp


def _font_family(path):
    import struct
    try:
        with open(path, "rb") as f:
            head = f.read(12)
            if head[:4] not in (b"\x00\x01\x00\x00", b"OTTO", b"true"):
                return None
            n = struct.unpack(">H", head[4:6])[0]
            table = None
            for _ in range(n):
                rec = f.read(16)
                if rec[:4] == b"name":
                    table = struct.unpack(">II", rec[8:16])
            if not table:
                return None
            f.seek(table[0])
            data = f.read(table[1])
        cnt, soff = struct.unpack(">HH", data[2:6])
        names = {}
        for i in range(cnt):
            pid, eid, lid, nid, ln, o = struct.unpack(">HHHHHH", data[6 + i * 12: 18 + i * 12])
            raw = data[soff + o: soff + o + ln]
            try:
                txt = raw.decode("utf-16-be") if pid in (0, 3) else raw.decode("mac_roman")
            except Exception:
                continue
            if txt and (nid not in names or pid == 3):
                names[nid] = txt
        return names.get(1), names.get(2, "Regular")
    except Exception:
        return None


@app.route("/user-fonts.css")
def user_fonts_css():
    """Fonts put in the 'fonts' folder next to the program override the bundled ones (for example a licensed Calibri)."""
    css = []
    try:
        for fn in sorted(os.listdir(core.USER_FONTS)):
            if fn.lower().endswith((".ttf", ".otf")):
                info = _font_family(os.path.join(core.USER_FONTS, fn))
                if info and info[0]:
                    bold = "bold" in (info[1] or "").lower()
                    italic = "italic" in (info[1] or "").lower()
                    css.append("@font-face{font-family:'%s';src:url('/user-font/%s');font-weight:%s;font-style:%s}"
                               % (info[0].replace("'", ""), fn, 700 if bold else 400, "italic" if italic else "normal"))
    except OSError:
        pass
    return Response("\n".join(css), mimetype="text/css")


@app.route("/user-font/<name>")
def user_font(name):
    return send_file(os.path.join(core.USER_FONTS, os.path.basename(name)))


# ---------------------------------------------------------------- state and settings

def safe(fn, *a):
    try:
        return fn(*a)
    except Exception:
        return ""


def state():
    s = core.get_settings()
    safe(contracts.list_templates, s)      # templates with their defaults (kinds, bold, header) for the screen
    base = {"settings": s, "library": core.library(s), "inbox": core.inbox_dir(s), "export_dir": core.export_dir(s),
            "data_dir": core.APP_DIR, "fonts_dir": core.USER_FONTS, "program": STATUS, "update_dir": os.path.join(core.APP_DIR, "update"),
            "can_install": can_install(), "installed": is_installed(), "install_target": install_target() if can_install() else "",
            "folder_words": core.folder_words(s), "ia_inbox": core.ia_inbox(s), "ocr": readers.ocr_status(), "heic": core.HEIC_OK,
            "has_logo": bool(safe(lambda: os.path.exists(contracts.logo_path(s)))),
            "video_ext": core.VIDEO_EXT, "image_ext": core.IMAGE_EXT, "raw_ext": core.RAW_EXT, "next_ref": safe(core.next_ref, s), "next_refs": safe(core.next_refs, s) or {},
            "businesses": core.businesses(s),
            "ref_prefix_used": safe(core.ref_prefix, s), "sources": contracts.SOURCES, "person_extra": core.PERSON_EXTRA, "exp_cats": core.EXP_CATS, "exp_cat_names": core.EXP_CAT_NAMES,
            "build_label": build_label(current_build(), s.get("date_format", "DMY")), "version": version_label()}
    problem = core.library_problem(s)
    if problem:                                   # the screen asks for another folder instead of failing silently
        print("Archive folder not writable:", problem, flush=True)
        return dict(base, library_error=problem, companies=[], years=[], backup_age=None)
    con = core.db(s)
    try:
        core.ensure_default_company(con, s.get("ui_lang") or "en")
        core.sync_company(con, s)
        comps = core.companies(con)
        years = core.years_available(con)
        counts = {r[0]: r[1] for r in con.execute("SELECT company_id, COUNT(*) FROM documents WHERE removed=0 GROUP BY company_id")}
        parties, cats = core.known_parties(con), core.known_categories(con)
    finally:
        con.close()
    for c in comps:
        c["count"] = counts.get(c["id"], 0)
    return dict(base, library_error="", companies=comps, years=years, backup_age=core.backup_age_days(s), parties=parties,
                categories=cats, doc_types=core.DOC_TYPES, **property_state(s))


renewal_checked = [""]


def property_state(s):
    """The properties with how complete their documents are, the alerts, and the lists the screens need."""
    if renewal_checked[0] != time.strftime("%Y-%m-%d %H"):       # renewal tasks: checked once an hour, not on every screen update
        renewal_checked[0] = time.strftime("%Y-%m-%d %H")
        try:
            core.renewal_tasks(s)
        except Exception as e:
            print("renewal tasks:", repr(e), flush=True)
    con = core.db(s)
    try:
        props = core.list_properties(con)
        for p in props:
            p["summary"] = core.property_summary(s, con, p)
    finally:
        con.close()
    lang = s.get("ui_lang") or "pt"
    return {"properties": props, "alerts": core.alerts(s), "prop_types": [x for x in core.PROP_TYPES if x[0] != "videos"], "stages": core.STAGES,
            "stage_names": core.STAGE_NAMES, "home_map": core.HOME_MAP, "all_stages": core.ALL_STAGES, "roles": core.ROLES, "check_keys": core.CHECK_KEYS,
            "stage_docs": {st: core.stage_docs(s, st) for st in core.ALL_STAGES}, "default_stage_docs": core.STAGE_DOCS,
            "stage_tasks": {st: core.stage_tasks(s, st) for st in core.ALL_STAGES},
            "default_stage_tasks": core.STAGE_TASKS.get(lang, core.STAGE_TASKS["en"]),
            "prop_words": core.prop_words(s), "prop_words_all": core.PROP_WORDS, "prop_type_names": core.PROP_TYPE_NAMES,
            "users": s.get("users") or [], "current_user": core.current_user(s),
            "rental_alerts": safe(core.rental_alerts) or {"late": 0, "lease": 0}, "rent_cats": core.RENT_MOVE_CATS,
            "rentals_brief": safe(rentals_brief) or []}


def rentals_brief():
    con = core.db()
    try:
        return core.rows(con.execute("SELECT r.id, r.ref, r.address, r.property_id, p.name AS owner FROM rentals r "
                                     "LEFT JOIN people p ON p.id=r.owner_id WHERE r.active=1 ORDER BY r.ref"))
    finally:
        con.close()


@app.route("/api/state")
def state_api():
    return jsonify(state())


@app.route("/api/settings", methods=["POST"])
def settings_api():
    body = request.get_json() or {}
    with core.lock:
        s = core.get_settings()
        before = (s.get("library"), s.get("inbox"))
        for k, v in body.items():
            if k in core.DEFAULT_SETTINGS and k != "last_backup":
                s[k] = v
        if s.get("date_format") not in ("DMY", "MDY", "YMD"):
            s["date_format"] = "DMY"
        if s.get("month_folder") not in ("name", "number_name"):
            s["month_folder"] = "name"
        for k in ("online_lookup", "setup_done", "backup_reminder", "auto_file", "ia_auto", "ia_auto_income"):
            s[k] = bool(s[k])
        try:
            s["alert_days"] = max(0, min(365, int(s.get("alert_days") or 30)))
        except (TypeError, ValueError):
            s["alert_days"] = 30
        if isinstance(s.get("stage_docs"), dict):
            s["stage_docs"] = {st: [x for x in v if x in core.CHECK_KEYS] for st, v in s["stage_docs"].items()
                               if st in core.ALL_STAGES and isinstance(v, list)}
        else:
            s["stage_docs"] = None
        if isinstance(s.get("stage_tasks"), dict):
            s["stage_tasks"] = {st: [str(x).strip()[:200] for x in v if str(x).strip()] for st, v in s["stage_tasks"].items()
                                if st in core.ALL_STAGES and isinstance(v, list)}
        else:
            s["stage_tasks"] = None
        users = []
        for u in s.get("users") or []:
            u = str(u).strip()[:40]
            if u and u not in users:
                users.append(u)
        s["users"] = users
        if s.get("current_user") not in users:
            s["current_user"] = users[0] if users else ""
        if "{" not in (s.get("prop_name_pattern") or ""):
            s["prop_name_pattern"] = core.DEFAULT_SETTINGS["prop_name_pattern"]
        if s["replace_char"] not in (" ", "-", "_"):
            s["replace_char"] = "-"
        if s.get("folder_lang") not in core.FOLDER_WORDS:
            s["folder_lang"] = ""
        if "{" not in (s["name_pattern"] or ""):
            s["name_pattern"] = core.DEFAULT_SETTINGS["name_pattern"]
        s["library"] = s["library"].strip() or core.DEFAULT_LIBRARY
        if not isinstance(s.get("company"), dict):
            s["company"] = {}
        s["company"] = {str(k)[:40]: str(v or "").strip()[:300] for k, v in s["company"].items()}
        codes = s.get("biz_codes") if isinstance(s.get("biz_codes"), dict) else {}
        s["biz_codes"] = {k: core.biz_code(v) for k, v in codes.items() if k in core.BUSINESSES and core.biz_code(v)}
        custom, seen = [], set(core.BUSINESSES)
        for x in (s.get("biz_custom") if isinstance(s.get("biz_custom"), list) else []):
            if not isinstance(x, dict) or x.get("base") not in core.STAGES:
                continue
            name = str(x.get("name") or "").strip()[:40]
            code = core.biz_code(x.get("code") or name)
            key = str(x.get("key") or "") or "x_" + code.lower()
            if not name or not code or key in seen:
                continue
            seen.add(key)
            custom.append({"key": key, "name": name, "code": code, "base": x["base"]})
        old = [x for x in (core.get_settings().get("biz_custom") or []) if x.get("key") not in seen]
        if old:                                   # a kind still used by a process is never removed
            con = core.db(s)
            try:
                used = {r[0] for r in con.execute("SELECT DISTINCT business FROM properties")}
            finally:
                con.close()
            custom += [x for x in old if x.get("key") in used]
        s["biz_custom"] = custom
        portals = s.get("listing_portals") if isinstance(s.get("listing_portals"), list) else []
        s["listing_portals"] = [str(x).strip()[:40] for x in portals if str(x).strip()][:20]
        try:
            s["video_warn_gb"] = max(0, min(500, float(s.get("video_warn_gb") or 0)))
        except (TypeError, ValueError):
            s["video_warn_gb"] = 2
        core.save_settings(s)
        if s.get("setup_done") and not core.library_problem(s):
            try:
                if not s.get("starter_done"):
                    contracts.make_starter()
                if not core.get_settings().get("cmi_done"):
                    contracts.make_cmi()
            except Exception as e:
                print("starter template:", repr(e), flush=True)
        if core.library_problem(s):
            return jsonify(dict(state(), warn="err_folder"))
    if (s.get("library"), s.get("inbox")) != before:     # only a new folder means the inbox must be read again
        read_cache.clear()
    return jsonify(state())


@app.route("/api/name-preview", methods=["POST"])
def name_preview():
    b = request.get_json() or {}
    s = core.get_settings()
    pattern = b.get("pattern") or s["name_pattern"]
    rep = b.get("replace_char", s["replace_char"])
    f = b.get("fields") or {"doc_date": "2026-11-03", "party_name": "EDP Comercial SA", "number": "FT 2026/123", "total": "45.60", "currency": "EUR"}
    return jsonify(name=core.build_name(pattern, dict(f, kind_label=core.kind_label(s, f.get("kind", "expense"))), rep,
                                        date_fmt=b.get("date_format") or s.get("date_format", "DMY")) + ".pdf")


@app.route("/api/companies", methods=["POST"])
def company_save():
    with core.lock:
        con = core.db()
        try:
            core.save_company(con, request.get_json() or {})
            con.commit()
        except ValueError as e:
            return err(str(e))
        except OSError:
            return err("err_folder")
        finally:
            con.close()
    return jsonify(state())


@app.route("/api/companies/<int:cid>", methods=["DELETE"])
def company_delete(cid):
    with core.lock:
        con = core.db()
        try:
            n = con.execute("SELECT COUNT(*) FROM documents WHERE company_id=?", (cid,)).fetchone()[0]
            if n:
                return err("err_company_has_docs")
            con.execute("DELETE FROM companies WHERE id=?", (cid,))
            con.commit()
        finally:
            con.close()
    return jsonify(state())


# ---------------------------------------------------------------- inbox

def inbox_files():
    d = core.inbox_dir()
    os.makedirs(d, exist_ok=True)
    out = []
    for fn in sorted(os.listdir(d), key=lambda x: x.lower()):
        p = os.path.join(d, fn)
        if os.path.isfile(p) and fn.lower().endswith(core.FILE_TYPES) and not fn.startswith((".", "~")) and ".converting." not in fn:
            st = os.stat(p)
            out.append((fn, p, st.st_size, st.st_mtime))
    return out


def suggestion(found, comps, con):
    """Works out company, expense or income, and the other party from what the reader found."""
    s = {"company_id": None, "kind": "expense", "party_tax": "", "party_name": "", "party_short": "", "party_legal": "",
         "known": False, "doc_date": found.get("doc_date", ""), "number": found.get("number", ""), "total": found.get("total", ""),
         "vat": found.get("vat", ""), "currency": found.get("currency", ""), "atcud": found.get("atcud", ""), "source": found.get("source", "manual"),
         "doc_type": core.doc_type_of(found.get("doc_type", ""))}
    issuer, buyer = found.get("issuer_tax", ""), found.get("buyer_tax", "")
    for c in comps:
        if c["tax_id"] and buyer and core.same_tax(c["tax_id"], buyer):
            s.update(company_id=c["id"], kind="expense")
            break
        if c["tax_id"] and issuer and core.same_tax(c["tax_id"], issuer):
            s.update(company_id=c["id"], kind="income")
            break
    if s["company_id"] is None and len(comps) == 1:
        s["company_id"] = comps[0]["id"]
    if s["company_id"] is None:
        want = {"swiss_qr": "CH", "at_qr": "PT"}.get(found.get("source"))
        match = [c for c in comps if c["country"] == want]
        if len(match) == 1:
            s["company_id"] = match[0]["id"]
    company = next((c for c in comps if c["id"] == s["company_id"]), None)
    own = company["tax_id"] if company else ""
    if s["kind"] == "income":
        party = buyer
        s["party_name"] = found.get("buyer_name", "")
    else:
        party = issuer
        if not party:
            for t in found.get("tax_candidates", []):
                if not (own and core.same_tax(own, t)):
                    party = t
                    break
        s["party_name"] = found.get("party_name", "")
    tax = core.normalize_tax(party, company["country"] if company else "PT")
    if tax and s["company_id"] is None:
        match = [c for c in comps if c["country"] == tax["country"]]
        if len(match) == 1:
            s["company_id"] = match[0]["id"]
            company = match[0]
    if tax:
        s["party_tax"] = tax["display"]
        s["tax_valid"] = tax["valid"]
        sup = core.supplier(con, tax["key"])
        if sup:
            s["known"] = True
            s["party_legal"] = sup.get("legal_name") or ""
            s["party_short"] = sup.get("short_name") or core.suggest_short(sup.get("legal_name"))
            s["party_name"] = s["party_short"] or s["party_legal"]
    if s["company_id"] is None and comps:
        s["company_id"] = comps[0]["id"]
        company = comps[0]
    # Whatever the reader missed, the archive may know: the same tax number, the same name, or a known name
    # printed at the top of the invoice. Fills the name, the tax number and the last category used.
    known = core.known_parties(con)
    hit = None
    if s["party_tax"]:
        hit = next((p for p in known if p["tax"] and core.same_tax(p["tax"], s["party_tax"])), None)
    if not hit and s["party_name"]:
        hit = next((p for p in known if p["name"].lower() == s["party_name"].lower()), None)
    if not hit and not s["party_tax"]:
        text = " ".join(found.get("header_lines") or []).lower()
        for t in found.get("tax_candidates", []):
            hit = next((p for p in known if p["tax"] and core.same_tax(p["tax"], t) and not (own and core.same_tax(own, t))), None)
            if hit:
                break
        if not hit and text:
            hit = next((p for p in sorted(known, key=lambda p: -len(p["name"])) if len(p["name"]) >= 4 and p["name"].lower() in text), None)
    if hit:
        if not s["party_name"] or not s["known"]:
            s["party_name"] = s["party_short"] = hit["name"]
        if hit["tax"] and not s["party_tax"]:
            t2 = core.normalize_tax(hit["tax"], company["country"] if company else "PT")
            s["party_tax"] = t2["display"] if t2 else hit["tax"]
            s["tax_valid"] = t2["valid"] if t2 else None
        s["known"] = True
        s["category"] = hit.get("category") or ""
    if s["doc_type"] in ("invoice_receipt", "receipt", "simplified", "sale_slip"):
        s["paid"] = True                                   # these are only issued once paid
    if not s["party_name"]:
        guess = name_from_text(found.get("header_lines") or [])
        if guess:
            s["party_name"] = guess
            s["guessed"] = True
    if s["party_name"] and not s["party_short"]:
        s["party_short"] = s["party_name"] if len(s["party_name"]) <= 40 else core.suggest_short(s["party_name"])
    if not s["currency"]:
        s["currency"] = company["currency"] if company else "EUR"
    s["cancelled"] = bool(found.get("cancelled"))
    s["header_lines"] = found.get("header_lines", [])
    return s


COMPANY_END = re.compile(r"\b(lda\.?|limitada|s\.?\s?a\.?|sa|unipessoal|s[àa]rl|ag|gmbh|sas|sarl|s\.?l\.?u?\.?|ltd\.?|llc|inc\.?|bv|srl)\s*$", re.I)


def name_from_text(lines):
    """A company name printed at the top of the invoice text, used when no register gives one."""
    for line in lines[:6]:
        t = re.sub(r"\s+", " ", line).strip(" .,-")
        if 3 <= len(t) <= 70 and COMPANY_END.search(t) and not re.search(r"\d{5,}", t):
            return t
    return ""


def big_photo(filename):
    """A camera photo is large (3000 px and more); a scanned card or page is much smaller."""
    try:
        from PIL import Image
        with Image.open(os.path.join(core.inbox_dir(), filename)) as im:
            return max(im.size) >= 2000
    except Exception:
        return False


CAMERA_NAMES = re.compile(r"^(img|dsc|dscn|dscf|pxl|p\d{7}|gopr|dji|photo|foto|whatsapp image|image|imagem|screenshot_\d|_mg)", re.I)
SCAN_NAMES = re.compile(r"scan|digitaliz|documento|\bdoc\b|\bcc\b|cartao|cart[aã]o|passaporte|\bbi\b|identifica|recibo|contrato|declara", re.I)


def looks_like_paper(filename):
    """A scanned or photographed page is mostly white paper with little colour; a photo of a house is not."""
    try:
        from PIL import Image
        with Image.open(os.path.join(core.inbox_dir(), filename)) as im:
            hsv = im.convert("RGB").resize((96, 96)).convert("HSV")
            px = list(hsv.getdata())
        paper = sum(1 for h, sat, v in px if v > 210 and sat < 32)
        return paper / len(px) > 0.45
    except Exception:
        return False


def image_is_photo(filename):
    """An image with no text on it is a photo of the property, unless its name or its look says it is a scanned page
    (an ID card, a receipt): those stay for a human to say what they are."""
    ext = os.path.splitext(filename)[1].lower()
    name = os.path.splitext(os.path.basename(filename))[0]
    if ext in (".tif", ".tiff"):                       # scanners write TIF, cameras don't
        return False
    if CAMERA_NAMES.search(name):
        return not looks_like_paper(filename)
    if SCAN_NAMES.search(name):
        return False
    return big_photo(filename) or not looks_like_paper(filename)


def photo_date(filename):
    """The day a photo was taken (from the camera's data), or today."""
    try:
        from PIL import Image
        with Image.open(os.path.join(core.inbox_dir(), filename)) as im:
            ex = im.getexif()
            v = ex.get_ifd(0x8769).get(36867) or ex.get(306) or ""
        m = re.match(r"(\d{4}):(\d{2}):(\d{2})", str(v))
        if m:
            return f"{m.group(1)}-{m.group(2)}-{m.group(3)}"
    except Exception:
        pass
    return date.today().isoformat()


def prop_suggestion(r, filename, sug, con):
    """Adds what a property document needs: invoice or property document, the kind of document, its property,
    its dates. The property is found from the matrix article, the land registry number, the reference or the address."""
    found = r.get("found") or {}
    prop = found.get("prop") or {}
    # V2.2: every file is a document of a process. An invoice (AT QR code) issued by the agency is the commission
    # invoice; any other invoice waits for a human to say what it is. Business accounting lives in Invoice Archive.
    if not prop.get("prop_type") and path_hint.get(filename):
        h = readers.classify_property("", path_hint[filename].replace("/", " ") + " x")
        if not h.get("prop_type"):
            hp = readers._plain(path_hint[filename])
            for k, pat in (("photos", r"\bfotos?\b|fotografias|\bphotos?\b|imagens"), ("id_owner", r"identifica|\bcc\b|cartao|documentos? pessoais|\bbi\b")):
                if re.search(pat, hp):
                    h = {"prop_type": k, "prop_score": 3}
                    break
        if h.get("prop_type"):
            prop = dict(prop, prop_type=h["prop_type"], prop_score=h.get("prop_score", 0))
    was_invoice = found.get("family") == "invoice"
    sug["family"] = "property"
    if was_invoice:                                   # the words of an invoice (mediação...) don't make it a contract
        # issued by the agency: the commission invoice; issued to it: an expense of the process
        prop = dict(prop, prop_type="fatura_comissao" if sug.get("kind") == "income" else "despesa")
        if not prop.get("doc_date") and sug.get("doc_date"):
            prop["doc_date"] = sug["doc_date"]
    if uploads_for.get(filename):                      # dropped inside a process: that process, whatever the text says
        pid, how = uploads_for[filename], "chosen"
    else:
        pid, how = core.match_property(con, {"artigo": prop.get("artigo"), "descricao": prop.get("descricao"),
                                              "filename": filename, "text": r.get("text") or ""})
    sug["property_id"] = pid
    sug["property_how"] = how
    sug["inv_type_guess"] = sug.get("doc_type") or "invoice"
    sug["prop_type_guess"] = prop.get("prop_type") or ""
    sug["artigo"] = prop.get("artigo") or ""
    sug["descricao"] = prop.get("descricao") or ""
    if sug["family"] == "property":
        if os.path.splitext(filename)[1].lower() in core.IMAGE_EXT and not r.get("has_text") and not prop.get("prop_type") \
                and image_is_photo(filename):
            prop = dict(prop, prop_type="photos")      # a large camera image without text: a photo of the property, not a scan
        sug["doc_type"] = prop.get("prop_type") or ""
        sug["doc_date"] = prop.get("doc_date") or sug.get("doc_date") or ""
        if sug["doc_type"] == "photos" and not prop.get("doc_date"):
            sug["doc_date"] = photo_date(filename)
        sug["expires"] = prop.get("expires") or ""
        if not sug["expires"] and sug["doc_type"] and sug["doc_date"]:
            sug["expires"] = core.default_expiry(sug["doc_type"], sug["doc_date"])
            sug["expires_auto"] = bool(sug["expires"])
        if sug["doc_type"] == "certidao_permanente" and sug["expires"] and not prop.get("doc_date"):
            sug["doc_date"] = core.add_months(sug["expires"], -6)   # the certificate shows its end; it runs 6 months
        sug["number"] = prop.get("number") or ""
        if was_invoice:                               # keep who issued it, the invoice number and the amount
            sug["party_name"] = sug["party_short"] = sug.get("party_short") or sug.get("party_name") or ""
            sug["number"] = sug["number"] or (r.get("found") or {}).get("number") or ""
            if sug["doc_type"] == "despesa" and not sug["party_short"]:     # the supplier: its name on top of the invoice
                first = next((l.strip() for l in (r.get("text") or "").splitlines() if len(l.strip()) > 2), "")
                sug["party_name"] = sug["party_short"] = first[:60] if not re.search(r"\d{4}", first) else ""
            if sug["doc_type"] == "despesa":
                sug["exp_cat"] = core.guess_exp_cat(dict(sug, note=(r.get("text") or "")[:600]))
            if sug["doc_type"] == "fatura_comissao" and not sug["party_short"] and sug.get("property_id"):
                # the invoice the agency issued: its client is the process's client (the owner; the buyer in a purchase)
                pp = core.process_people(con, sug["property_id"])
                pr = core.get_property(con, sug["property_id"]) or {}
                want = "buyer" if core.base_business(pr.get("business")) == "buy" else "owner"
                who = next((x for x in pp if x["role"] == want), None) or (pp[0] if pp else None)
                if who:
                    sug["party_name"] = sug["party_short"] = who["name"]
                    sug["party_tax"] = sug.get("party_tax") or who.get("tax") or ""
        else:
            sug["party_name"] = sug["party_short"] = ""
        sug["guessed"] = False
        # Sure enough to file without asking: the process is known for certain, and the kind of document is clear
        # (its title or file name says it, a photo, or an invoice with its tax QR code).
        structured = (r.get("found") or {}).get("source") in ("at_qr", "es_qr", "swiss_qr", "facturx")
        sug["sure"] = bool(sug["property_id"] and how in ("chosen", "artigo", "descricao", "ref") and sug["doc_type"]
                           and sug["doc_type"] != "prop_other"
                           and (prop.get("prop_score", 0) >= 3 or sug["doc_type"] == "photos" or (was_invoice and structured)))
    return sug


def ready_flags(sug):
    """Which fields still need a look before filing. An empty list means the row can be filed as it is."""
    if sug.get("family") == "property":
        need = []
        if sug.get("doc_type") in core.INVOICE_PROP_TYPES:      # an invoice: the process is optional, who issued it is not
            if not (sug.get("party_short") or sug.get("party_name") or "").strip():
                need.append("party")
            return need
        if not sug.get("property_id"):
            need.append("property")
        if not sug.get("doc_type"):
            need.append("doc_type")
        return need                                   # no date is never a reason to wait (the file date is used)
    need = []
    if not sug.get("party_short") and not sug.get("party_name"):
        need.append("party")
    if not re.fullmatch(r"\d{4}-\d{2}-\d{2}", sug.get("doc_date") or ""):
        need.append("date")
    if not (sug.get("number") or "").strip():
        need.append("number")
    if sug.get("guessed"):
        need.append("guessed")
    if sug.get("cancelled"):
        need.append("cancelled")
    return need


# Reading happens in one background worker, newest request first in line, so the list answers at once:
# files not read yet come back as "reading" and fill in on the next poll, one by one.
_read_lock = threading.Lock()
_read_wake = threading.Event()
_reading = {"now": ""}


def _read_one(key, p):
    try:
        r = readers.read_document(p)
    except Exception as e:
        import traceback
        print("read failed:", os.path.basename(p), repr(e), flush=True)
        traceback.print_exc()
        r = {"found": {"source": "manual"}, "sources": [], "has_text": False, "qr": [], "error": repr(e)[:150]}
    read_cache[key] = r


_first_seen = {}
_started = {"done": False}      # files already in the inbox when the program opens are read at once


def _reader_loop():
    while True:
        _read_wake.wait(2)
        _read_wake.clear()
        try:
            if library_problem_cached():
                continue
            now = time.time()
            for fn, p, size, mtime in inbox_files():
                key = (fn, size, int(mtime))
                if key in read_cache:
                    continue
                seen = _first_seen.setdefault(key, now - (5 if not _started["done"] else 0))
                if now - seen < 0.8:                      # just appeared: let the scanner or the copy finish
                    continue
                with _read_lock:
                    if key in read_cache:
                        continue
                    _reading["now"] = fn
                    t0 = time.time()
                    _read_one(key, p)
                    _reading["now"] = ""
                    print(f"read {fn}: {read_cache[key]['found'].get('source', '?')} in {time.time() - t0:.1f}s", flush=True)
                _first_seen.pop(key, None)
            _started["done"] = True
            if len(_first_seen) > 500:
                _first_seen.clear()
        except Exception as e:
            _reading["now"] = ""
            print("reader:", repr(e), flush=True)
            time.sleep(2)


_lib_check = {"t": 0.0, "problem": ""}


def library_problem_cached():
    """The write test touches the disk, so a good result is kept for 30 seconds; a problem is checked again each time."""
    now = time.time()
    if not _lib_check["problem"] and now - _lib_check["t"] < 30:
        return ""
    _lib_check.update(t=now, problem=core.library_problem(core.get_settings()))
    return _lib_check["problem"]


_reader = {"t": None}


def ensure_reader():
    """Starts the reader, and starts it again if it ever stopped."""
    t = _reader["t"]
    if t is None or not t.is_alive():
        if t is not None:
            print("reader restarted", flush=True)
        _reader["t"] = threading.Thread(target=_reader_loop, daemon=True)
        _reader["t"].start()
    _read_wake.set()


ensure_reader()



_unify = {"done": [], "ran": False}


def unify_in_background():
    """Once per start: one name and one folder per supplier/client (see core.unify_parties)."""
    def run():
        time.sleep(3)
        try:
            if library_problem_cached():
                return
            core.numbered_month_folders()
            res = core.unify_parties()
            _unify["done"] = res
            if res:
                print("unified:", res, flush=True)
        except Exception as e:
            print("unify failed:", repr(e), flush=True)
        _unify["ran"] = True
    threading.Thread(target=run, daemon=True).start()


@app.route("/api/unify", methods=["POST"])
def unify_now():
    res = core.unify_parties()
    _unify["done"] = res
    return jsonify(merged=res)


@app.route("/api/unify/last")
def unify_last():
    r = _unify["done"]
    _unify["done"] = []
    return jsonify(ran=_unify["ran"], merged=r)


def already_filed(con, r, path, sug):
    """The same invoice already in the archive: the same file, or the same number from the same supplier/client."""
    if "sha256" not in r:
        try:
            r["sha256"] = core.sha256_file(path)
        except OSError:
            r["sha256"] = ""
    try:
        number = "" if sug.get("family") == "property" else (sug.get("number") or "").strip()
        hits = core.find_duplicates(con, sug.get("company_id"), sug.get("party_tax", ""), number, r["sha256"])
    except Exception:
        return None
    if not hits:
        return None
    d = con.execute("SELECT d.party_name, d.number, d.doc_date, d.sent_at, d.family, d.doc_type, p.ref FROM documents d "
                    "LEFT JOIN properties p ON p.id=d.property_id WHERE d.id=?", (hits[0]["id"],)).fetchone()
    if not d:
        return None
    if d["family"] == "property":
        lang = core.get_settings().get("ui_lang") or "pt"
        return {"id": hits[0]["id"], "party": (d["ref"] or "") + " " + core.prop_type_name(d["doc_type"], lang), "number": d["number"],
                "date": d["doc_date"], "sent": False}
    return {"id": hits[0]["id"], "party": d["party_name"], "number": d["number"], "date": d["doc_date"], "sent": bool(d["sent_at"])}


@app.route("/api/inbox")
def inbox_api():
    force = request.args.get("force") == "1"
    s0 = core.get_settings()
    if library_problem_cached():
        return jsonify(files=[], inbox=core.inbox_dir(s0), error="err_library")
    files = inbox_files()
    live = set()
    pending = 0
    s = core.get_settings()
    con = core.db(s)
    try:
        comps = core.companies(con)
        out = []
        for fn, p, size, mtime in files:
            key = (fn, size, int(mtime))
            live.add(key)
            r = read_cache.get(key)
            if r is None:
                # Safety net: if the background reader has not got to a file after a few seconds (or Refresh was
                # pressed), read it right here, so a file can never stay on "reading".
                waited = time.time() - _first_seen.get(key, time.time())
                if (force or waited > 6) and _read_lock.acquire(timeout=0.1 if not force else 30):
                    try:
                        if key not in read_cache:
                            _reading["now"] = fn
                            _read_one(key, p)
                            _reading["now"] = ""
                            print(f"read {fn} (direct)", flush=True)
                    finally:
                        _read_lock.release()
                    r = read_cache.get(key)
            if r is None:
                _first_seen.setdefault(key, time.time())
                pending += 1
                out.append({"file": fn, "size": size, "modified": int(mtime), "reading": True,
                            "read": {}, "suggest": {"source": "reading", "kind": "expense"}, "need": ["reading"]})
                continue
            groups = readers.split_groups(r.get("page_types") or [])
            if groups and split_file(p, groups, fn):          # several documents scanned in one file: one file each
                continue
            sug = suggestion(r["found"], comps, con)
            prop_suggestion(r, fn, sug, con)
            need = ready_flags(sug)
            dup = already_filed(con, r, p, sug)
            if dup:
                need.append("dup")
            out.append({"file": fn, "size": size, "modified": int(mtime), "reading": False, "dup": dup,
                        "read": {k: v for k, v in r.items() if k not in ("qr", "sha256", "text")}, "suggest": sug, "need": need})
        # parts of one scan belong to the same process: one part recognised (or already filed) tells it for the others
        known = dict(split_pid)
        for it in out:
            par = split_parent.get(it["file"])
            if par and not it["reading"] and it["suggest"].get("property_id"):
                known.setdefault(par, it["suggest"]["property_id"])
        for it in out:
            par, sg = split_parent.get(it["file"]), it["suggest"]
            if par and par in known and not it["reading"] and not sg.get("property_id"):
                sg["property_id"], sg["property_how"] = known[par], "sibling"
                sg["sure"] = bool(sg.get("doc_type") and sg["doc_type"] != "prop_other")
                it["need"] = [n for n in it["need"] if n != "property"]
    finally:
        con.close()
    for k in list(read_cache):
        if k not in live:
            read_cache.pop(k, None)
    if pending:
        ensure_reader()
    for k in list(_first_seen):
        if k not in live:
            _first_seen.pop(k, None)
    return jsonify(files=out, inbox=core.inbox_dir(s), pending=pending, reading_now=_reading["now"])


# ---------------------------------------------------------------- installing an update file from inside the program

UPDATE_FILES = ("core.py", "lookup.py", "readers.py", "contracts.py", "agreements.py", "archive.py", "BUILD.txt")


def _update_members(files):
    """files: {path inside the zip or folder: bytes}. Returns {path in the update folder: bytes},
    or None when this is not an Property Archive update. A top folder around everything is fine."""
    names = [n.replace("\\", "/").lstrip("/") for n in files]
    data = {n.replace("\\", "/").lstrip("/"): b for n, b in files.items()}
    builds = [n for n in names if n == "BUILD.txt" or n.endswith("/BUILD.txt")]
    builds = [n for n in builds if (n[:-len("BUILD.txt")] + "archive.py") in data]
    if not builds:
        return None
    root = min(builds, key=len)[:-len("BUILD.txt")]          # the folder that holds BUILD.txt and archive.py
    keep = {}
    for n in names:
        if not n.startswith(root):
            continue
        rel = n[len(root):]
        if not rel or ".." in rel.split("/") or ":" in rel:
            continue
        if rel in UPDATE_FILES or rel.startswith(("templates/", "static/")):
            keep[rel] = data[n]
    return keep if "BUILD.txt" in keep and "archive.py" in keep else None


@app.route("/api/update/install", methods=["POST"])
def update_install():
    """Installs an update: the UPDATE zip itself, or the files of an unzipped update folder.
    Checks it, then puts it in the update folder. Nothing is changed when anything is wrong."""
    import io
    import zipfile
    files = {}
    for f in request.files.getlist("files") + request.files.getlist("file"):
        name = (f.filename or "").replace("\\", "/")
        raw = f.read()
        if name.lower().endswith(".zip"):
            try:
                zf = zipfile.ZipFile(io.BytesIO(raw))
                for n in zf.namelist():
                    if not n.endswith("/"):
                        files[n] = zf.read(n)
            except zipfile.BadZipFile:
                return err("upd_not_update")
        else:
            files[name] = raw
    keep = _update_members(files) if files else None
    if not keep:
        print("update refused, files:", list(files)[:12], flush=True)
        return err("upd_not_update")
    build = keep["BUILD.txt"].decode("utf-8", "replace").strip()
    m = re.search(r'^APP_VERSION = "([^"]+)"', keep["archive.py"].decode("utf-8", "replace"), re.M)
    version = "V" + m.group(1) if m else ""
    if not re.fullmatch(r"\d{8}-\d{6}", build):
        return err("upd_not_update")
    if build <= (STATUS.get("build") or "0"):
        return err("upd_older", version=version)
    if build == current_build():
        return err("upd_same", version=version)
    dst = os.path.join(core.APP_DIR, "update")
    try:
        os.makedirs(dst, exist_ok=True)
        # clear what an earlier update left (old files, a folder from a manual unzip); keep nothing but what is new
        for name in os.listdir(dst):
            pth = os.path.join(dst, name)
            for i in range(5):
                try:
                    shutil.rmtree(pth) if os.path.isdir(pth) else os.remove(pth)
                    break
                except FileNotFoundError:
                    break
                except OSError:
                    time.sleep(0.3)
        # BUILD.txt last: until it is written, a half-copied update is never used
        for rel in sorted(keep, key=lambda r: r == "BUILD.txt"):
            out = os.path.join(dst, *rel.split("/"))
            os.makedirs(os.path.dirname(out), exist_ok=True)
            for i in range(5):
                try:
                    with open(out, "wb") as o:
                        o.write(keep[rel])
                    break
                except OSError:
                    if i == 4:
                        raise
                    time.sleep(0.3)
    except OSError as e:
        import traceback
        traceback.print_exc()
        return err("upd_failed", 500, detail=f"{e.strerror or e} ({getattr(e, 'filename', '') or dst})")
    print("update installed:", version, build, flush=True)
    return jsonify(ok=True, version=version, build_label=build_label(build, core.get_settings().get("date_format", "DMY")),
                   can_restart=getattr(sys, "frozen", False))


@app.route("/api/restart", methods=["POST"])
def restart():
    """Opens the program again a moment after this copy has closed, so the new update is used.
    The new copy is started by a small helper that waits ~2 seconds: two copies never share the window engine."""
    if not getattr(sys, "frozen", False):
        return err("upd_restart_manual")
    env = {k: v for k, v in os.environ.items()
           if not k.startswith(("PROPERTY_ARCHIVE_", "_PYI_", "_MEIPASS")) and k != "PYINSTALLER_RESET_ENVIRONMENT"}
    env["PYINSTALLER_RESET_ENVIRONMENT"] = "1"           # the new copy is a fresh program, not a child of this one
    exe = sys.executable
    try:
        if os.name == "nt":
            # The new copy is told to wait until this one has closed (no cmd window, no quoting problems).
            subprocess.Popen([exe, "--after", str(os.getpid())], cwd=os.path.dirname(exe), env=env,
                             creationflags=0x00000008 | 0x00000200, close_fds=True)
        else:
            app_path = exe.split(".app/")[0] + ".app" if ".app/" in exe else exe
            subprocess.Popen(["/bin/sh", "-c", f'sleep 2; open -n "{app_path}"'], env=env, start_new_session=True)
    except OSError as e:
        print("restart failed:", repr(e), flush=True)
        return err("upd_restart_manual")
    print("restarting", flush=True)

    def bye():
        try:
            if WINDOW.get("w"):
                WINDOW["w"].destroy()
        except Exception:
            pass
        os._exit(0)
    threading.Timer(0.6, bye).start()
    return jsonify(ok=True)


@app.route("/api/inbox/upload", methods=["POST"])
def inbox_upload():
    d = core.inbox_dir()
    try:
        os.makedirs(d, exist_ok=True)
    except OSError as e:
        return err("err_upload", 500, detail=f"{e.strerror or e}: {d}")
    saved, refused = [], []
    paths = request.form.getlist("paths")
    for i, f in enumerate(request.files.getlist("files")):
        name = os.path.basename(f.filename or "file")
        if not name.lower().endswith(core.FILE_TYPES):
            refused.append(name)
            continue
        base, ext = os.path.splitext(core.clean_part(name, " ") or "scan.pdf")
        dest = core.unique_path(d, base, ext.lower())
        try:
            f.save(dest)
        except OSError as e:
            print("Upload failed:", repr(e), flush=True)
            return err("err_upload", 500, detail=f"{e.strerror or e}: {d}", saved=saved)
        saved.append(os.path.basename(dest))
        folder = os.path.dirname((paths[i] if i < len(paths) else "") or "").replace("\\", "/")
        if folder:                                  # the folders it came from (an old process kept in folders) help tell what it is
            path_hint[os.path.basename(dest)] = folder
        try:
            if request.form.get("property"):
                uploads_for[os.path.basename(dest)] = int(request.form["property"])
        except ValueError:
            pass
    return jsonify(saved=saved, refused=refused)


def inbox_path(name):
    p = os.path.join(core.inbox_dir(), os.path.basename(name or ""))
    if not os.path.isfile(p):
        raise FileNotFoundError
    return p


@app.route("/inbox-file/<path:name>")
def inbox_file(name):
    try:
        return send_file(inbox_path(name), conditional=True)
    except FileNotFoundError:
        return "", 404


_PREVIEW_CACHE = {}          # (path, size, mtime, page) -> png; the last pages shown, so going back is instant
_PREVIEW_MAX = 40


def _read_bytes(path, tries=6):
    """The whole file in memory. Retries while a scanner, OneDrive or an antivirus still holds it."""
    last = None
    for i in range(tries):
        try:
            with open(path, "rb") as f:
                data = f.read()
            if data:
                return data
        except OSError as e:
            last = e
        time.sleep(0.25 * (i + 1))
    raise last or OSError("empty file")


def render_page(path, page, width=1100):
    """PNG of one page, so the preview looks the same in every window (Windows, Mac, browser)."""
    import io
    st = os.stat(path)
    key = (path, st.st_size, st.st_mtime, page, width)
    if key in _PREVIEW_CACHE:
        return _PREVIEW_CACHE[key]
    data = _read_bytes(path)
    if path.lower().endswith(".pdf"):
        import pypdfium2 as pdfium
        with readers.PDF_LOCK:                      # PDFium is not thread-safe
            pdf = pdfium.PdfDocument(data)
            try:
                n = len(pdf)
                pg = pdf[min(max(page, 0), n - 1)]
                w = pg.get_width()
                bm = pg.render(scale=width / w if w else 1.5)
                img = bm.to_pil().copy()               # own copy, so nothing points into PDFium memory later
                bm.close()
                pg.close()
            finally:
                pdf.close()
    else:
        from PIL import Image, ImageOps
        img = ImageOps.exif_transpose(Image.open(io.BytesIO(data))).convert("RGB")
        img.thumbnail((width * 2, width * 3))
        n = 1
    bio = io.BytesIO()
    img.convert("RGB").save(bio, "PNG", optimize=False)
    out = (bio.getvalue(), n)
    if len(_PREVIEW_CACHE) >= _PREVIEW_MAX:
        _PREVIEW_CACHE.pop(next(iter(_PREVIEW_CACHE)))
    _PREVIEW_CACHE[key] = out
    return out


def page_count(path):
    if not path.lower().endswith(".pdf"):
        return 1
    try:
        import pypdfium2 as pdfium
        data = _read_bytes(path)
        with readers.PDF_LOCK:
            pdf = pdfium.PdfDocument(data)
            try:
                return len(pdf)
            finally:
                pdf.close()
    except Exception:
        return 1


def docx_picture(path, w=0):
    """A picture of the first page of a Word file (its text on a white page), for lists and side panels."""
    from PIL import Image, ImageDraw, ImageFont
    W, H = 1240, 1754
    im = Image.new("RGB", (W, H), (255, 255, 255))
    d = ImageDraw.Draw(im)
    font = None
    for f in ("Carlito-Regular.ttf", "DejaVuSans.ttf", "arial.ttf"):
        for base in (os.path.join(core.RES_DIR, "static", "fonts"), ""):
            try:
                font = ImageFont.truetype(os.path.join(base, f) if base else f, 26)
                break
            except OSError:
                continue
        if font:
            break
    font = font or ImageFont.load_default()
    y = 110
    import textwrap
    for line in contracts.text_lines(path, 120):
        for part in (textwrap.wrap(line, 78) or [""]):
            d.text((110, y), part, fill=(20, 20, 20), font=font)
            y += 36
            if y > H - 110:
                break
        if y > H - 110:
            break
    if w:
        im.thumbnail((w * 2, w * 3))
    bio = io.BytesIO()
    im.save(bio, "PNG")
    return bio.getvalue()


def _preview_response(path):
    page = int(request.args.get("page", 0))
    if path.lower().endswith(".docx"):
        r = Response(docx_picture(path, int(request.args.get("w", 0) or 0)), mimetype="image/png")
        r.headers["Cache-Control"] = "no-store"
        return r
    last = None
    for i in range(3):                              # a page that failed once usually works a moment later
        try:
            w = int(request.args.get("w", 0) or 0)
            if w and os.path.splitext(path)[1].lower() not in core.IMAGE_EXT:    # small picture of a PDF's first page
                from PIL import Image
                png, _ = render_page(path, page)
                with Image.open(io.BytesIO(png)) as im:
                    im = im.convert("RGB")
                    im.thumbnail((w * 2, w * 3))
                    bio = io.BytesIO()
                    im.save(bio, "JPEG", quality=80)
                r = Response(bio.getvalue(), mimetype="image/jpeg")
                r.headers["Cache-Control"] = "max-age=600"
                return r
            if w and os.path.splitext(path)[1].lower() in core.IMAGE_EXT:     # small picture for the photo strip
                from PIL import Image, ImageOps
                with Image.open(path) as im:
                    im = ImageOps.exif_transpose(im).convert("RGB")
                    im.thumbnail((w * 2, w * 2))
                    bio = io.BytesIO()
                    im.save(bio, "JPEG", quality=80)
                r = Response(bio.getvalue(), mimetype="image/jpeg")
                r.headers["Cache-Control"] = "max-age=3600"
                return r
            png, _ = render_page(path, page)
            r = Response(png, mimetype="image/png")
            r.headers["Cache-Control"] = "no-store"
            return r
        except Exception as e:
            last = e
            time.sleep(0.3 * (i + 1))
    print("preview failed:", os.path.basename(path), page, repr(last), flush=True)
    return "", 404


@app.route("/preview/inbox/<path:name>")
def preview_inbox(name):
    try:
        p = inbox_path(name)
    except FileNotFoundError:
        return "", 404
    return _preview_response(p)


@app.route("/preview/doc/<int:doc_id>")
def preview_doc(doc_id):
    d = get_doc(doc_id)
    if not d:
        return "", 404
    return _preview_response(core.doc_abs(core.get_settings(), d))


@app.route("/api/pages")
def pages_api():
    if request.args.get("doc"):
        d = get_doc(int(request.args["doc"]))
        p = core.doc_abs(core.get_settings(), d) if d else ""
    else:
        try:
            p = inbox_path(request.args.get("file", ""))
        except FileNotFoundError:
            p = ""
    return jsonify(pages=page_count(p) if p and os.path.exists(p) else 0)


@app.route("/api/inbox/file", methods=["POST"])
def inbox_file_it():
    b = request.get_json() or {}
    try:
        p = inbox_path(b.get("file"))
    except FileNotFoundError:
        return err("err_file_missing", 404)
    try:
        r = core.file_document(p, b.get("fields") or {}, force=bool(b.get("force")))
    except ValueError as e:
        return err(str(e))
    except PermissionError:
        return err("err_file_locked")
    if "duplicate" in r:
        return jsonify(duplicate=r["duplicate"]), 409
    return jsonify(r)


@app.route("/api/inbox/file-many", methods=["POST"])
def inbox_file_many():
    """Files a list of inbox files in one go. Duplicates and errors are reported per file and left in the inbox."""
    out = []
    for item in (request.get_json() or {}).get("items", []):
        name = item.get("file")
        try:
            p = inbox_path(name)
            r = core.file_document(p, item.get("fields") or {}, force=bool(item.get("force")))
            if r.get("id") and split_parent.get(name):
                split_pid[split_parent[name]] = (item.get("fields") or {}).get("property_id")
            if "duplicate" in r:
                out.append({"file": name, "status": "duplicate", "duplicate": r["duplicate"]})
            else:
                out.append({"file": name, "status": "ok", "id": r["id"], "rel_path": r["rel_path"], "rel_path2": r["rel_path2"],
                            "advanced": r.get("advanced", ""), "property_id": (item.get("fields") or {}).get("property_id")})
        except FileNotFoundError:
            out.append({"file": name, "status": "error", "error": "err_file_missing"})
        except ValueError as e:
            out.append({"file": name, "status": "error", "error": str(e)})
        except PermissionError:
            out.append({"file": name, "status": "error", "error": "err_file_locked"})
        except OSError as e:
            out.append({"file": name, "status": "error", "error": "err_generic", "detail": str(e)})
    return jsonify(results=out)


@app.route("/api/inbox/discard", methods=["POST"])
def inbox_discard():
    b = request.get_json() or {}
    try:
        p = inbox_path(b.get("file"))
    except FileNotFoundError:
        return err("err_file_missing", 404)
    d = os.path.join(core.removed_dir(), "_Inbox")
    os.makedirs(d, exist_ok=True)
    base, ext = os.path.splitext(os.path.basename(p))
    dest = core.unique_path(d, base, ext)
    shutil.move(p, dest)
    con = core.db()
    try:
        core.log(con, None, "inbox_discarded", {"file": os.path.basename(p), "to": os.path.basename(dest)})
        con.commit()
    finally:
        con.close()
    return jsonify(ok=True, removed=os.path.basename(dest), file=os.path.basename(p))


@app.route("/api/inbox/restore", methods=["POST"])
def inbox_restore():
    """Undo of Discard: the file comes back from _Removed to the inbox under its old name."""
    b = request.get_json() or {}
    src_dir = os.path.join(core.removed_dir(), "_Inbox")
    src = os.path.abspath(os.path.join(src_dir, os.path.basename(b.get("removed", ""))))
    if not src.startswith(os.path.abspath(src_dir)) or not os.path.isfile(src):
        return err("err_file_missing", 404)
    base, ext = os.path.splitext(os.path.basename(b.get("file") or src))
    dest = core.unique_path(core.inbox_dir(), base, ext)
    shutil.move(src, dest)
    return jsonify(ok=True, file=os.path.basename(dest))


@app.route("/api/docs/<int:doc_id>/unfile", methods=["POST"])
def doc_unfile(doc_id):
    """Undo of filing: the invoice goes back to the inbox; the filed copies go to _Removed (nothing is deleted)."""
    s = core.get_settings()
    d = get_doc(doc_id)
    if not d or d.get("removed"):
        return err("err_not_found", 404)
    src = core.doc_abs(s, d, 2)
    if not (src and os.path.exists(src)):
        src = core.doc_abs(s, d, 1)
    if not (src and os.path.exists(src)):
        return err("err_file_missing", 404)
    base, ext = os.path.splitext(d.get("original_name") or os.path.basename(src))
    dest = core.unique_path(core.inbox_dir(s), base, os.path.splitext(src)[1] or ext)
    shutil.copy2(src, dest)
    core.make_writable(dest)
    try:
        core.remove_document(doc_id, "undo of filing")
    except Exception as e:
        os.remove(dest)
        return err("err_generic", 500, detail=str(e))
    if d.get("property_id"):                          # back in the inbox of the process it came from
        uploads_for[os.path.basename(dest)] = d["property_id"]
    return jsonify(ok=True, file=os.path.basename(dest))


@app.route("/api/docs/<int:doc_id>/restore", methods=["POST"])
def doc_restore(doc_id):
    try:
        return jsonify(core.restore_document(doc_id))
    except ValueError as e:
        return err(str(e))


@app.route("/api/lookup")
def lookup_api():
    s = core.get_settings()
    tax = core.normalize_tax(request.args.get("tax", ""), request.args.get("country", "PT"))
    if not tax:
        return err("err_tax_format")
    con = core.db(s)
    try:
        sup = core.supplier(con, tax["key"])
        if sup and sup.get("legal_name") and not request.args.get("refresh"):
            return jsonify(name=sup["legal_name"], short=sup.get("short_name") or core.suggest_short(sup["legal_name"]),
                           address=sup.get("address", ""), source="saved", tax=tax)
        r = lk.lookup(tax, s)
        if r.get("name"):
            short = (sup or {}).get("short_name") or core.suggest_short(r["name"])
            core.save_supplier(con, tax["key"], legal_name=r["name"], short_name=short, address=r.get("address", ""),
                               country=tax["country"], source=r.get("source"))
            con.commit()
            return jsonify(name=r["name"], short=short, address=r.get("address", ""), source=r.get("source"), tax=tax)
        return jsonify(error=r.get("error", "err_service"), detail=r.get("detail", ""), tax=tax), 404
    finally:
        con.close()


# ---------------------------------------------------------------- properties

@app.route("/api/properties", methods=["POST"])
def property_save():
    b = request.get_json() or {}
    new = not b.get("id")
    try:
        pid = core.save_property_and_move(b)
    except core.PartialMove as e:
        return jsonify(dict(state(), saved_id=e.pid, warn="err_prop_move_partial", failed=len(e.failed)))
    except ValueError as e:
        return err(str(e))
    except PermissionError:
        return err("err_file_locked")
    s = core.get_settings()
    con = core.db(s)
    try:
        p = core.get_property(con, pid)
        if new and b.get("owner_name"):                 # the owner typed in the form becomes a person of the process
            person = core.save_person({"name": b["owner_name"], "tax": b.get("owner_tax") or ""}) if not b.get("owner_id") else int(b["owner_id"])
            # a purchase: the person in the form is the client who buys
            core.link_person(pid, person, "buyer" if core.base_business(p.get("business"), s) == "buy" else "owner")
    except ValueError:
        pass
    finally:
        con.close()
    if p and not p.get("archived_year"):
        core.make_process_folders(s, p)
    return jsonify(dict(state(), saved_id=pid))


@app.route("/api/properties/<int:pid>")
def property_detail(pid):
    s = core.get_settings()
    con = core.db(s)
    try:
        p = core.get_property(con, pid)
        if not p:
            return err("err_not_found", 404)
        docs = core.property_docs(con, pid)
        inv = core.property_invoices(con, pid)
        cl = core.checklist(s, p, docs, invoices=inv)
        summary = core.property_summary(s, con, p)
        tasks = core.process_tasks(con, pid)
        notes = core.rows(con.execute("SELECT * FROM notes WHERE property_id=? ORDER BY id DESC", (pid,)))
        people = core.process_people(con, pid)
        expenses = core.list_expenses(con, pid)
        listings = core.list_listings(con, pid)
        media = core.rows(con.execute("SELECT * FROM media_batches WHERE property_id=? ORDER BY id", (pid,)))
        hist = core.rows(con.execute("SELECT ts, action, detail, doc_id FROM audit WHERE detail LIKE ? ORDER BY id DESC LIMIT 600",
                                     ('%"property": ' + str(pid) + "%",)))
    finally:
        con.close()
    mine = []
    for h in hist:
        try:
            dd = json.loads(h["detail"] or "{}")
        except ValueError:
            continue
        if dd.get("property") == pid:
            mine.append({"ts": h["ts"], "action": h["action"], "user": dd.get("user", ""),
                         "what": dd.get("task") or dd.get("person") or dd.get("supplier") or dd.get("to") or (os.path.basename(dd.get("file", "")) if dd.get("file") else "")})
    totals = {}
    for d in inv:
        v = core.signed_total(d)
        if v is not None:
            k = (d["kind"], d["currency"] or "")
            totals[k] = totals.get(k, 0) + v
    waiting = [k[0] for k, r in list(read_cache.items()) if os.path.exists(os.path.join(core.inbox_dir(), k[0]))
               and uploads_for.get(k[0]) == pid]
    return jsonify(property=p, docs=docs, invoices=inv, checklist=cl, summary=summary, tasks=tasks, notes=notes, people=people,
                   totals=[{"kind": k[0], "currency": k[1], "sum": round(v, 2)} for k, v in sorted(totals.items())],
                   folder=core.property_folder(s, p), history=mine[:60], waiting=waiting, expenses=expenses, contracts=contracts.register(pid),
                   listings=listings, media=media,
                   ia_inbox=core.ia_inbox(s))


# ---------------------------------------------------------------- expenses
@app.route("/api/types", methods=["POST"])
def types_add():
    b = request.get_json() or {}
    try:
        k = core.add_custom_type(b.get("name"), b.get("stage") or "")
    except ValueError as e:
        return err(str(e))
    return jsonify(key=k, state=state())


@app.route("/api/types/<key>", methods=["DELETE"])
def types_remove(key):
    try:
        core.remove_custom_type(key)
    except ValueError as e:
        return err(str(e))
    return jsonify(state())


# ---------------------------------------------------------------- contract templates
@app.route("/api/templates", methods=["POST"])
def template_add():
    f = request.files.get("file")
    if not f or not f.filename.lower().endswith(".docx"):
        return err("err_template_docx")
    tmpd = os.path.join(core.APP_DIR, "data", "tmp")
    os.makedirs(tmpd, exist_ok=True)
    tmp = os.path.join(tmpd, "upload_template.docx")
    f.save(tmp)
    try:
        t = contracts.add_template(tmp, request.form.get("name") or os.path.splitext(f.filename)[0], request.form.get("doc_type") or "prop_other")
    except Exception as e:
        print("template read failed:", repr(e), flush=True)
        return err("err_template_read", detail=str(e))
    finally:
        if os.path.exists(tmp):
            os.remove(tmp)
    return jsonify(template=t, state=state())


@app.route("/api/templates/<tid>", methods=["POST"])
def template_save(tid):
    b = request.get_json() or {}
    b["id"] = tid
    return jsonify(template=contracts.save_template(b), state=state())


@app.route("/api/templates/<tid>", methods=["DELETE"])
def template_remove(tid):
    contracts.remove_template(tid)
    return jsonify(state())


@app.route("/api/templates/<tid>/preview", methods=["POST"])
def template_preview(tid):
    """The document with the values typed so far, as HTML, for the live preview."""
    b = request.get_json() or {}
    t = contracts.get_template(tid)
    if not t:
        return err("err_not_found", 404)
    vals = contracts.values_for(b.get("property_id") or None, fields=t.get("fields"), picked=(b.get("values") or {}).get("_picked"))
    if t.get("numbered"):
        con = core.db()
        try:
            n, y = contracts.next_number(con, tid)
        finally:
            con.close()
        vals["contract.number"] = f"{n:03d}/{y}"
        vals["contract.seq"], vals["contract.year"] = f"{n:03d}", str(y)
    vals.update({k: v for k, v in (b.get("values") or {}).items() if k != "_picked"})
    contracts.derive(vals, b.get("values"))
    return jsonify(html=contracts.preview_html(contracts.template_path(t), t["fields"], vals, highlight=b.get("highlight", True)), known=vals)


@app.route("/api/templates/<tid>/generate", methods=["POST"])
def template_generate(tid):
    b = request.get_json() or {}
    try:
        return jsonify(contracts.generate(tid, int(b.get("property_id") or 0) or None, b.get("values") or {}))
    except ValueError as e:
        return err(str(e))


@app.route("/api/contracts/<int:cid>/html")
def contract_html(cid):
    p = contracts.contract_file(cid)
    if not p or not os.path.exists(p):
        return err("err_file_missing", 404)
    return jsonify(html=contracts.preview_html(p, [], {}, highlight=False))


@app.route("/api/contracts/<int:cid>/open", methods=["POST"])
def contract_open(cid):
    p = contracts.contract_file(cid)
    if not p or not os.path.exists(p):
        return err("err_file_missing", 404)
    open_path(p, reveal=bool((request.get_json() or {}).get("reveal")))
    return jsonify(ok=True)


@app.route("/api/contracts/<int:cid>/save-copy", methods=["POST"])
def contract_save_copy(cid):
    p = contracts.contract_file(cid)
    if not p or not os.path.exists(p):
        return err("err_file_missing", 404)
    name = os.path.basename(p)
    dest, e = pick_dialog("save", filename=name, start=downloads_dir())
    if e == "cancelled":
        return jsonify(cancelled=True)
    if not dest:
        base, ext = os.path.splitext(name)
        dest = core.unique_path(downloads_dir(), base, ext)
    shutil.copyfile(p, dest)
    core.make_writable(dest)
    return jsonify(path=dest)


@app.route("/api/contracts/<int:cid>/link", methods=["POST"])
def contract_link(cid):
    try:
        return jsonify(contracts.link_contract(cid, int((request.get_json() or {}).get("property_id") or 0)))
    except ValueError as e:
        return err(str(e))


@app.route("/api/templates/cmi-restore", methods=["POST"])
def cmi_restore():
    try:
        t = contracts.make_cmi_again()
        return jsonify(ok=True, id=t["id"])
    except Exception as e:
        print("CMI restore:", repr(e), flush=True)
        return err(str(e) if isinstance(e, ValueError) else "err_cmi_detail", detail=repr(e))


@app.route("/api/company/logo", methods=["GET", "POST", "DELETE"])
def company_logo():
    p = contracts.logo_path()
    if request.method == "GET":
        if not os.path.exists(p):
            return "", 404
        return send_file(p, mimetype="image/png", max_age=0)
    if request.method == "DELETE":
        if os.path.exists(p):
            core.make_writable(p)
            rem = core.removed_dir()
            os.makedirs(rem, exist_ok=True)
            shutil.move(p, core.unique_path(rem, "logo", ".png"))
        return jsonify(ok=True)
    f = request.files.get("file")
    if not f:
        return err("err_upload")
    try:
        return jsonify(contracts.save_logo(f.read()))
    except Exception as e:
        print("logo:", repr(e), flush=True)
        return err("err_logo")


@app.route("/api/contracts")
def contracts_list():
    return jsonify(contracts.register(int(request.args["property"]) if request.args.get("property") else None))


@app.route("/api/agreements/spec")
def agreements_spec():
    return jsonify(dict(agreements.spec(core.get_settings().get("ui_lang") or "pt"), library=agreements.library()))


@app.route("/api/agreements/prefill", methods=["POST"])
def agreements_prefill():
    b = request.get_json(force=True) or {}
    if b.get("from_contract"):
        try:
            d = agreements.saved_data(int(b["from_contract"]))
        except (ValueError, TypeError):
            return err("err_not_found", 404)
        for k in ("sign_date",):
            d[k] = date.today().isoformat()
        return jsonify(d)
    kind = b.get("kind") if b.get("kind") in agreements.KINDS else "lease"
    return jsonify(agreements.prefill(kind, core._int(b.get("property_id")) or None, core._int(b.get("rental_id")) or None,
                                      core._int(b.get("person_id")) or None))


@app.route("/api/agreements/person/<int:person_id>")
def agreements_person(person_id):
    con = core.db()
    try:
        x = con.execute("SELECT * FROM people WHERE id=?", (person_id,)).fetchone()
    finally:
        con.close()
    if not x:
        return err("err_not_found", 404)
    return jsonify(agreements.person_fields(dict(x), request.args.get("prefix") or "t_"))


@app.route("/api/agreements/clauses", methods=["POST"])
def agreements_clauses():
    b = request.get_json(force=True) or {}
    return jsonify(clauses=agreements.default_clauses(b.get("kind") or "lease", b))


@app.route("/api/agreements/preview", methods=["POST"])
def agreements_preview():
    b = request.get_json(force=True) or {}
    labels = {f["key"]: f["label"] for sec in agreements.spec(core.get_settings().get("ui_lang") or "pt")[b.get("kind") or "lease"] for f in sec["fields"]}
    r = agreements.render(b)
    return jsonify(html=agreements.preview_html(r, labels), missing=[{"key": k, "label": labels.get(k, k)} for k in r["missing"]],
                   warnings=r["warnings"], refs=[x[2] for x in r["refs"]])


@app.route("/api/agreements/generate", methods=["POST"])
def agreements_generate():
    b = request.get_json(force=True) or {}
    try:
        r = agreements.generate(b)
    except ValueError as e:
        return err(str(e))
    except PermissionError:
        return err("err_file_locked")
    return jsonify(r)


@app.route("/api/agreements/library", methods=["POST"])
def agreements_library_add():
    b = request.get_json(force=True) or {}
    try:
        return jsonify(library=agreements.library_add(b.get("kind"), b.get("title"), b.get("text")))
    except ValueError as e:
        return err(str(e))


@app.route("/api/agreements/library/<lid>", methods=["DELETE"])
def agreements_library_del(lid):
    return jsonify(library=agreements.library_remove(lid))


@app.route("/api/contracts.xlsx", methods=["POST"])
def contracts_xlsx():
    name = "Registo_de_contratos_" + date.today().isoformat() + ".xlsx"
    dest, e = pick_dialog("save", filename=name, start=downloads_dir())
    if e == "cancelled":
        return jsonify(cancelled=True)
    if not dest:
        base, ext = os.path.splitext(name)
        dest = core.unique_path(downloads_dir(), base, ext)
    with open(dest, "wb") as fh:
        fh.write(contracts.register_xlsx())
    return jsonify(path=dest)


@app.route("/api/docs/<int:doc_id>/html")
def doc_html(doc_id):
    """A filed Word file shown in the viewer."""
    d = get_doc(doc_id)
    p = core.doc_abs(core.get_settings(), d) if d else ""
    if not p or not p.lower().endswith(".docx") or not os.path.exists(p):
        return err("err_file_missing", 404)
    return jsonify(html=contracts.preview_html(p, [], {}, highlight=False))


@app.route("/api/listings", methods=["POST"])
def listing_save():
    try:
        return jsonify(core.save_listing(request.get_json() or {}))
    except ValueError as e:
        return err(str(e))


@app.route("/api/listings/<int:lid>", methods=["DELETE"])
def listing_delete(lid):
    core.delete_listing(lid)
    return jsonify(ok=True)


@app.route("/api/expenses", methods=["POST"])
def expense_save():
    try:
        return jsonify(core.save_expense(request.get_json() or {}))
    except ValueError as e:
        return err(str(e))


@app.route("/api/expenses/<int:eid>", methods=["DELETE"])
def expense_delete(eid):
    core.delete_expense(eid)
    return jsonify(ok=True)


@app.route("/api/expenses/with-file", methods=["POST"])
def expense_with_file():
    """A new expense with its receipt: the receipt is filed in the process (Despesas) and the expense made from it."""
    f = request.files.get("file")
    fields = json.loads(request.form.get("fields") or "{}")
    if not f or not f.filename:
        return err("err_upload")
    ext = os.path.splitext(f.filename)[1].lower()
    if ext not in (".pdf", ".jpg", ".jpeg", ".png", ".tif", ".tiff"):
        return err("err_upload")
    tmpd = os.path.join(core.APP_DIR, "data", "tmp")
    os.makedirs(tmpd, exist_ok=True)
    tmp = core.unique_path(tmpd, core.clean_part(os.path.splitext(f.filename)[0], "_") or "recibo", ext)
    f.save(tmp)
    if not core.money_str(fields.get("amount")):
        os.remove(tmp)
        return err("err_amount")
    fd = {"property_id": fields.get("property_id"), "doc_type": "despesa", "doc_date": fields.get("exp_date") or date.today().isoformat(),
          "party_short": fields.get("supplier", ""), "party_name": fields.get("supplier", ""), "party_tax": fields.get("supplier_tax", ""),
          "total": fields.get("amount"), "exp_cat": fields.get("category"), "note": fields.get("note", ""), "expires": "", "number": ""}
    try:
        r = core.file_property_doc(tmp, fd, force=True)
    except ValueError as e:
        return err(str(e))
    finally:
        if os.path.exists(tmp):
            os.remove(tmp)
    return jsonify(r)


@app.route("/api/docs/send-ia", methods=["POST"])
def docs_send_ia():
    try:
        return jsonify(core.send_docs_to_ia((request.get_json() or {}).get("ids") or []))
    except ValueError as e:
        return err(str(e))


@app.route("/api/expenses/send-ia", methods=["POST"])
def expense_send_ia():
    try:
        return jsonify(core.send_to_ia((request.get_json() or {}).get("ids") or []))
    except ValueError as e:
        return err(str(e))
    except OSError as e:
        return err("err_ia_copy", 500, detail=str(e))


@app.route("/api/properties/<int:pid>/expenses.xlsx", methods=["POST"])
def expenses_export(pid):
    data, p = core.expenses_xlsx(pid, (request.get_json() or {}).get("lang") or core.get_settings()["ui_lang"])
    name = core.clean_part(f"Despesas_{p['ref']}", "_") + ".xlsx"
    dest, e = pick_dialog("save", filename=name, start=downloads_dir())
    if e == "cancelled":
        return jsonify(cancelled=True)
    if not dest:
        base, ext = os.path.splitext(name)
        dest = core.unique_path(downloads_dir(), base, ext)
    with open(dest, "wb") as fh:
        fh.write(data)
    return jsonify(path=dest)


@app.route("/api/inbox/split", methods=["POST"])
def inbox_split():
    """A scan holding several documents: one PDF per page group, back in the inbox; the original goes to _Removed."""
    b = request.get_json() or {}
    try:
        p = inbox_path(b.get("file"))
    except FileNotFoundError:
        return err("err_file_missing", 404)
    if not p.lower().endswith(".pdf"):
        return err("err_split_pdf")
    from pypdf import PdfReader, PdfWriter
    reader = PdfReader(p)
    n = len(reader.pages)
    # parts: "1-2,3,4-6"; empty: one file per page
    spec = (b.get("parts") or "").replace(" ", "")
    groups = []
    try:
        for part in (spec.split(",") if spec else [str(i + 1) for i in range(n)]):
            a, _, z = part.partition("-")
            a, z = int(a), int(z or a)
            if not (1 <= a <= z <= n):
                raise ValueError
            groups.append(list(range(a - 1, z)))
    except ValueError:
        return err("err_split_parts")
    made = split_file(p, groups, os.path.basename(p))
    return jsonify(files=made, pages=n)


path_hint = {}             # inbox file -> the folders it was dropped from ("Processo X/Escrituras")
split_parent = {}          # file made by splitting a scan -> the scan it came from
split_pid = {}             # scan -> the process its parts were filed in


def split_file(p, groups, fn):
    """Writes one PDF per group of pages into the inbox (same process as the original), the original goes to _Removed."""
    try:
        from pypdf import PdfReader, PdfWriter
        reader = PdfReader(p)
    except Exception:
        return []
    base = os.path.splitext(os.path.basename(p))[0]
    made = []
    for g in groups:
        w = PdfWriter()
        for i in g:
            w.add_page(reader.pages[i])
        label = f"p{g[0] + 1}" + (f"-{g[-1] + 1}" if len(g) > 1 else "")
        out = core.unique_path(core.inbox_dir(), f"{base}_{label}", ".pdf")
        with open(out, "wb") as fh:
            w.write(fh)
        if uploads_for.get(fn):
            uploads_for[os.path.basename(out)] = uploads_for[fn]
        split_parent[os.path.basename(out)] = fn
        made.append(os.path.basename(out))
    d = os.path.join(core.removed_dir(), "_Inbox")
    os.makedirs(d, exist_ok=True)
    bb, ext = os.path.splitext(os.path.basename(p))
    shutil.move(p, core.unique_path(d, bb, ext))
    con = core.db()
    try:
        core.log(con, None, "inbox_split", {"file": fn, "into": made})
        con.commit()
    finally:
        con.close()
    print(f"split {fn} into {made}", flush=True)
    return made


@app.route("/api/properties/<int:pid>", methods=["DELETE"])
def property_delete(pid):
    try:
        core.delete_property(pid)
    except ValueError as e:
        return err(str(e))
    return jsonify(state())


@app.route("/api/properties/<int:pid>/stage", methods=["POST"])
def property_stage(pid):
    try:
        core.set_stage(pid, (request.get_json() or {}).get("stage"))
    except ValueError as e:
        return err(str(e))
    return jsonify(state())


@app.route("/api/properties/<int:pid>/archive", methods=["POST"])
def property_archive(pid):
    b = request.get_json() or {}
    try:
        r = core.archive_process(pid, b.get("state") or "done", b.get("lang") or core.get_settings().get("ui_lang") or "pt")
    except ValueError as e:
        return err(str(e))
    except OSError as e:
        return err("err_file_locked", detail=str(e))
    return jsonify(dict(state(), dossier=r.get("dossier", "")))


@app.route("/api/properties/<int:pid>/reopen", methods=["POST"])
def property_reopen(pid):
    try:
        core.reopen_process(pid)
        s = core.get_settings()
        con = core.db(s)
        try:
            core.make_process_folders(s, core.get_property(con, pid))
        finally:
            con.close()
    except ValueError as e:
        return err(str(e))
    except OSError as e:
        return err("err_file_locked", detail=str(e))
    return jsonify(state())


@app.route("/api/properties/<int:pid>/na", methods=["POST"])
def property_na(pid):
    """Marks one checklist document as not applicable for this process (or applicable again)."""
    b = request.get_json() or {}
    with core.lock:
        con = core.db()
        try:
            p = core.get_property(con, pid)
            if not p:
                return err("err_not_found", 404)
            na = [x for x in p["na"] if x != b.get("type")]
            if b.get("na"):
                na.append(b.get("type"))
            con.execute("UPDATE properties SET na=?, updated=? WHERE id=?", (json.dumps([x for x in na if x in core.CHECK_KEYS]), core.now(), pid))
            con.commit()
        finally:
            con.close()
    return jsonify(ok=True)


@app.route("/api/properties/<int:pid>/open", methods=["POST"])
def property_open(pid):
    s = core.get_settings()
    con = core.db(s)
    try:
        p = core.get_property(con, pid)
    finally:
        con.close()
    if not p:
        return err("err_not_found", 404)
    d = core.property_folder(s, p)
    try:
        os.makedirs(d, exist_ok=True)
        open_path(d)
    except Exception as e:
        return err("err_open", 500, detail=str(e))
    return jsonify(ok=True)


@app.route("/api/properties/<int:pid>/dossier", methods=["POST"])
def property_dossier(pid):
    b = request.get_json() or {}
    try:
        r = core.export_dossier(pid, b.get("lang") or core.get_settings().get("ui_lang") or "pt", with_invoices=b.get("invoices", True) is not False)
    except ValueError as e:
        return err(str(e))
    return jsonify(path=r["path"], name=os.path.basename(r["path"]), count=r["count"], missing=r["missing"])


@app.route("/api/properties/<int:pid>/note", methods=["POST"])
def property_note(pid):
    try:
        core.add_note(pid, (request.get_json() or {}).get("text"))
    except ValueError as e:
        return err(str(e))
    return jsonify(ok=True)


@app.route("/api/tasks", methods=["POST"])
def task_save():
    try:
        core.LAST_MOVE["stage"] = ""
        tid = core.save_task(request.get_json() or {})
    except ValueError as e:
        return err(str(e))
    return jsonify(id=tid, moved=core.LAST_MOVE["stage"])


@app.route("/api/tasks/<int:tid>", methods=["DELETE"])
def task_delete(tid):
    core.delete_task(tid)
    return jsonify(ok=True)


@app.route("/api/people")
def people_api():
    con = core.db()
    try:
        return jsonify(core.list_people(con, request.args.get("q", "").strip()))
    finally:
        con.close()


@app.route("/api/people", methods=["POST"])
def person_save():
    b = request.get_json() or {}
    try:
        person = core.save_person(b)
        if b.get("link_property"):
            core.link_person(int(b["link_property"]), person, b.get("role") or "other")
    except ValueError as e:
        return err(str(e))
    return jsonify(id=person)


@app.route("/api/people/<int:person_id>", methods=["DELETE"])
def person_delete(person_id):
    try:
        core.delete_person(person_id)
    except ValueError as e:
        return err(str(e))
    return jsonify(ok=True)


@app.route("/api/properties/<int:pid>/people", methods=["POST"])
def property_people(pid):
    b = request.get_json() or {}
    try:
        core.link_person(pid, int(b.get("person_id") or 0), b.get("role") or "other", on=b.get("on", True) is not False)
    except ValueError as e:
        return err(str(e))
    return jsonify(ok=True)


@app.route("/api/suppliers")
def suppliers_api():
    con = core.db()
    try:
        return jsonify(core.rows(con.execute("SELECT * FROM suppliers ORDER BY COALESCE(NULLIF(short_name,''), legal_name) COLLATE NOCASE")))
    finally:
        con.close()


@app.route("/api/suppliers", methods=["POST"])
def supplier_save():
    b = request.get_json() or {}
    with core.lock:
        con = core.db()
        try:
            core.save_supplier(con, b["tax_key"], short_name=str(b.get("short_name", "")).strip())
            con.commit()
        finally:
            con.close()
    return jsonify(ok=True)


# ---------------------------------------------------------------- archive

@app.route("/api/docs")
def docs_api():
    a = request.args
    return jsonify(core.list_documents(a.get("company"), a.get("year", ""), a.get("month", ""), a.get("kind", ""), a.get("q", "").strip(),
                                       removed=a.get("removed") == "1", family=a.get("family", ""), property_id=a.get("property") or None,
                                       person_id=a.get("person") or None, date_from=a.get("from", ""), date_to=a.get("to", "")))


@app.route("/api/docs/zip", methods=["POST"])
def docs_zip():
    """The chosen documents in one zip: the program asks where to save it (Downloads when there is no window)."""
    ids = (request.get_json() or {}).get("ids") or []
    if not ids:
        return err("err_nothing_to_export")
    s = core.get_settings()
    name = (request.get_json() or {}).get("name") or ("Documentos_" + date.today().isoformat())
    name = core.clean_part(name, s["replace_char"]) + ".zip"
    dest, e = pick_dialog("save", filename=name, start=downloads_dir())
    if e == "cancelled":
        return jsonify(cancelled=True)
    if not dest:
        base, ext = os.path.splitext(name)
        dest = core.unique_path(downloads_dir(), base, ext)
    try:
        return jsonify(core.zip_documents(ids, dest))
    except ValueError as x:
        return err(str(x))


def downloads_dir():
    d = os.path.join(os.path.expanduser("~"), "Downloads")
    return d if os.path.isdir(d) else os.path.expanduser("~")


@app.route("/api/docs/<int:doc_id>/print", methods=["POST"])
def doc_print(doc_id):
    d = get_doc(doc_id)
    p = core.doc_abs(core.get_settings(), d) if d else ""
    if not p or not os.path.exists(p):
        return err("err_file_missing", 404)
    try:
        if os.name == "nt":
            os.startfile(p, "print")
        elif sys.platform == "darwin":
            subprocess.Popen(["lp", p])
        else:
            subprocess.Popen(["lp", p])
    except Exception as x:
        return err("err_open", 500, detail=str(x))
    return jsonify(ok=True)


def get_doc(doc_id):
    con = core.db()
    try:
        r = con.execute("SELECT * FROM documents WHERE id=?", (doc_id,)).fetchone()
        return dict(r) if r else None
    finally:
        con.close()


@app.route("/doc-file/<int:doc_id>")
def doc_file(doc_id):
    d = get_doc(doc_id)
    if not d:
        return "", 404
    p = core.doc_abs(core.get_settings(), d)
    if not os.path.exists(p):
        return "", 404
    ext = os.path.splitext(p)[1].lower()
    if ext in (".heic", ".heif", ".tif", ".tiff") + core.RAW_EXT:       # a picture the screen cannot show: as JPEG
        try:
            from PIL import Image, ImageOps
            with Image.open(p) as im:
                im = ImageOps.exif_transpose(im).convert("RGB")
                bio = io.BytesIO()
                im.save(bio, "JPEG", quality=90)
            return Response(bio.getvalue(), mimetype="image/jpeg")
        except Exception as e:
            print("picture:", os.path.basename(p), repr(e), flush=True)
            return "", 404
    mt = {".mov": "video/quicktime", ".mp4": "video/mp4", ".m4v": "video/mp4", ".webm": "video/webm", ".mkv": "video/x-matroska",
          ".heic": "image/heic"}.get(ext)
    return send_file(p, mimetype=mt or mimetypes.guess_type(p)[0] or "application/pdf", conditional=True)


@app.route("/api/docs/<int:doc_id>", methods=["POST"])
def doc_update(doc_id):
    try:
        return jsonify(core.update_document(doc_id, request.get_json() or {}))
    except ValueError as e:
        return err(str(e))
    except PermissionError:
        return err("err_file_locked")


@app.route("/api/docs/<int:doc_id>/remove", methods=["POST"])
def doc_remove(doc_id):
    try:
        core.remove_document(doc_id, (request.get_json() or {}).get("reason", ""))
    except ValueError as e:
        return err(str(e))
    except PermissionError:
        return err("err_file_locked")
    return jsonify(ok=True)


@app.route("/api/docs/<int:doc_id>/history")
def doc_history(doc_id):
    con = core.db()
    try:
        return jsonify(core.rows(con.execute("SELECT ts, action, detail FROM audit WHERE doc_id=? ORDER BY id", (doc_id,))))
    finally:
        con.close()


def open_path(target, reveal=False):
    if os.name == "nt":
        if reveal and os.path.isfile(target):
            subprocess.Popen(["explorer", "/select,", os.path.normpath(target)])
        else:
            os.startfile(target)
    elif sys.platform == "darwin":
        subprocess.Popen(["open", "-R", target] if reveal and os.path.isfile(target) else ["open", target])
    else:
        subprocess.Popen(["xdg-open", os.path.dirname(target) if reveal and os.path.isfile(target) else target])


@app.route("/api/open", methods=["POST"])
def open_api():
    b = request.get_json() or {}
    s = core.get_settings()
    if b.get("doc"):
        d = get_doc(int(b["doc"]))
        target = core.doc_abs(s, d) if d else ""
    else:
        target = {"library": core.library(s), "inbox": core.inbox_dir(s), "export": core.export_dir(s), "fonts": core.USER_FONTS,
                  "backup": s.get("backup_dir", ""), "update": os.path.join(core.APP_DIR, "update")}.get(b.get("place"), "")
        if b.get("path"):
            p = os.path.abspath(b["path"])
            allowed = [core.export_dir(s), core.library(s)]
            if any(os.path.normcase(p).startswith(os.path.normcase(a)) for a in allowed):
                target = p
    if not target or not os.path.exists(target):
        return err("err_file_missing", 404)
    try:
        open_path(target, reveal=bool(b.get("reveal")))
    except Exception as e:
        return err("err_open", 500, detail=str(e))
    return jsonify(ok=True)


def pick_dialog(kind, filename="", start=""):
    w = WINDOW["w"]
    if not w:
        return None, "no_window"
    import webview
    try:
        if kind == "folder":
            r = w.create_file_dialog(webview.FOLDER_DIALOG, directory=start or "")
        else:
            r = w.create_file_dialog(webview.SAVE_DIALOG, directory=start or "", save_filename=filename)
    except Exception as e:
        return None, repr(e)
    if not r:
        return None, "cancelled"
    return (r[0] if isinstance(r, (list, tuple)) else r), None


def pick_media_files():
    """The system's own file window, several files at once: photos and videos are copied straight from where they are."""
    w = WINDOW["w"]
    if not w:
        return None, "no_window"
    import webview
    exts = ";".join("*" + e for e in core.IMAGE_EXT + core.VIDEO_EXT + core.RAW_EXT)
    try:
        r = w.create_file_dialog(webview.OPEN_DIALOG, allow_multiple=True, file_types=(f"Fotos e vídeos ({exts})", "*.*"))
    except Exception:
        try:
            r = w.create_file_dialog(webview.OPEN_DIALOG, allow_multiple=True)
        except Exception as e:
            return None, repr(e)
    if not r:
        return None, "cancelled"
    return list(r) if isinstance(r, (list, tuple)) else [r], None


@app.route("/api/properties/<int:pid>/media/pick", methods=["POST"])
def media_pick(pid):
    paths, e = pick_media_files()
    if not paths:
        return jsonify(cancelled=True, reason=e)
    out = []
    for x in paths:
        k = core.media_kind(x)
        try:
            size = os.path.getsize(x)
        except OSError:
            size = 0
        out.append({"path": x, "name": os.path.basename(x), "size": size, "kind": k})
    return jsonify(files=out)


@app.route("/api/properties/<int:pid>/media/import", methods=["POST"])
def media_import(pid):
    b = request.get_json() or {}
    if core.MEDIA_JOB.get("running"):
        return err("err_media_busy")
    paths = [x for x in (b.get("paths") or []) if os.path.isfile(x) and core.media_kind(x)]
    if not paths:
        return err("err_media_type")
    bid = core.new_media_batch(pid, b.get("author"), b.get("hired"), b.get("note"))
    return jsonify(core.run_media_job(pid, paths, bid))


@app.route("/api/properties/<int:pid>/media/upload", methods=["POST"])
def media_upload(pid):
    """Photos and videos dropped on a process: kept for a moment, then copied in like the ones picked from a folder."""
    if core.MEDIA_JOB.get("running"):
        return err("err_media_busy")
    tmpd = os.path.join(core.APP_DIR, "data", "tmp", "media")
    os.makedirs(tmpd, exist_ok=True)
    paths = []
    for f in request.files.getlist("files"):
        name = os.path.basename(f.filename or "")
        if not core.media_kind(name):
            continue
        base, ext = os.path.splitext(core.clean_part(name, " ") or "video.mp4")
        dest = core.unique_path(tmpd, base, ext.lower())
        f.save(dest)
        paths.append(dest)
    if not paths:
        return err("err_media_type")
    fields = json.loads(request.form.get("fields") or "{}")
    bid = core.new_media_batch(pid, fields.get("author"), fields.get("hired"), fields.get("note"))
    return jsonify(core.run_media_job(pid, paths, bid, keep_source=False))


@app.route("/api/media/job")
def media_job():
    return jsonify(core.MEDIA_JOB)


@app.route("/api/media/<int:bid>", methods=["POST"])
def media_batch_save(bid):
    b = request.get_json() or {}
    with core.lock:
        con = core.db()
        try:
            con.execute("UPDATE media_batches SET author=?, hired=?, note=?, expense_id=? WHERE id=?",
                        (str(b.get("author") or "")[:80], 1 if b.get("hired") else 0, str(b.get("note") or "")[:300],
                         int(b["expense_id"]) if b.get("expense_id") else None, bid))
            con.commit()
        finally:
            con.close()
    return jsonify(ok=True)


@app.route("/api/pick-folder", methods=["POST"])
def pick_folder():
    path, e = pick_dialog("folder", start=(request.get_json() or {}).get("start", ""))
    if not path:
        return jsonify(cancelled=True, reason=e)
    return jsonify(path=path)


@app.route("/api/docs/<int:doc_id>/save-copy", methods=["POST"])
def save_copy(doc_id):
    s = core.get_settings()
    d = get_doc(doc_id)
    if not d:
        return err("err_not_found", 404)
    src = core.doc_abs(s, d)
    if not os.path.exists(src):
        return err("err_file_missing", 404)
    name = os.path.basename(src)
    dest, e = pick_dialog("save", filename=name, start=downloads_dir())
    if e == "cancelled":
        return jsonify(cancelled=True)
    if not dest:
        base, ext = os.path.splitext(name)
        dest = core.unique_path(downloads_dir(), base, ext)
    shutil.copyfile(src, dest)        # a normal, writable copy: the archive original stays locked
    return jsonify(path=dest)


# ---------------------------------------------------------------- export, verify, backup

@app.route("/api/invoices")
def invoices_api():
    a = request.args
    out = core.list_invoices(a.get("from", ""), a.get("to", ""), a.get("kind", ""), a.get("pid") or None, a.get("q", ""))
    tot = {"income": 0.0, "expense": 0.0, "vat_out": 0.0, "vat_in": 0.0}
    for d in out:
        if d["amount"] is not None:
            tot[d["kind"]] += d["amount"]
        if d["vat_amount"] is not None:
            tot["vat_out" if d["kind"] == "income" else "vat_in"] += d["vat_amount"]
    return jsonify(invoices=out, totals=tot)


@app.route("/api/invoices/<int:doc_id>", methods=["POST"])
def invoice_save(doc_id):
    try:
        return jsonify(core.update_document(doc_id, request.get_json() or {}))
    except ValueError as e:
        return err(str(e))


# ---------------------------------------------------------------- managed rentals (V4.1)

def _rent_call(fn, *a):
    try:
        out = fn(*a)
        return jsonify(out if isinstance(out, dict) else {"ok": True, "result": out})
    except ValueError as e:
        return err(str(e) if str(e).startswith("err_") else "err_amount")


@app.route("/api/rentals")
def rentals_api():
    a = request.args
    return jsonify(rentals=core.list_rentals(a.get("q", ""), int(a.get("owner") or 0) or None, a.get("ended") == "1"),
                   owners=core.owners_with_rentals())


@app.route("/api/rentals", methods=["POST"])
def rental_save():
    try:
        return jsonify(id=core.save_rental(request.get_json() or {}))
    except ValueError as e:
        return err(str(e))


@app.route("/api/rentals/<int:rid>")
def rental_get(rid):
    return _rent_call(core.get_rental, rid)


@app.route("/api/rentals/<int:rid>/end", methods=["POST"])
def rental_end(rid):
    return _rent_call(core.end_rental, rid, bool((request.get_json() or {}).get("on", True)))


@app.route("/api/rentals/from-process/<int:pid>")
def rental_from_process(pid):
    return _rent_call(core.rental_from_process, pid)


@app.route("/api/rentals/<int:rid>/month/<period>", methods=["POST"])
def rental_month(rid, period):
    return _rent_call(core.set_rent_month, rid, period, request.get_json() or {})


@app.route("/api/rentals/<int:rid>/moves", methods=["POST"])
def rental_move_add(rid):
    return _rent_call(core.add_rental_move, rid, request.get_json() or {})


@app.route("/api/rental-moves/<int:mid>", methods=["POST"])
def rental_move_save(mid):
    return _rent_call(core.update_rental_move, mid, request.get_json() or {})


@app.route("/api/owner-statement")
def owner_statement_api():
    a = request.args
    try:
        return jsonify(core.owner_statement(int(a.get("owner") or 0), a.get("from", ""), a.get("to", "")))
    except (ValueError, TypeError) as e:
        return err(str(e) if str(e).startswith("err_") else "err_period")


@app.route("/api/owner-report", methods=["POST"])
def owner_report_api():
    b = request.get_json() or {}
    try:
        r = contracts.make_owner_report(int(b.get("owner") or 0), b.get("from", ""), b.get("to", ""), str(b.get("note") or "").strip()[:2000],
                                        bool(b.get("attach")), core.get_settings().get("ui_lang") or "pt")
    except ValueError as e:
        return err(str(e) if str(e).startswith("err_") else "err_period")
    lib = core.library()
    r["docx_abs"] = os.path.join(lib, r["docx"].replace("/", os.sep))
    r["pdf_abs"] = os.path.join(lib, r["pdf"].replace("/", os.sep))
    return jsonify(r)


@app.route("/api/report-template", methods=["POST"])
def report_template_api():
    """Settings > Rentals: get a copy of the report template to change in Word, put a changed one back, or start again."""
    s = core.get_settings()
    path = contracts.report_template_path(s)
    if request.files.get("file"):
        f = request.files["file"]
        data = f.read()
        try:
            import docx
            d = docx.Document(io.BytesIO(data))
            if not any("[TABELAS]" in p.text for p in d.paragraphs):
                return err("err_tpl_tables")
        except Exception:
            return err("err_tpl_docx")
        os.makedirs(os.path.dirname(path), exist_ok=True)
        if os.path.exists(path):
            core.make_writable(path)
        with open(path, "wb") as fh:
            fh.write(data)
        return jsonify(ok=True)
    b = request.get_json() or {}
    if b.get("reset"):
        if os.path.exists(path):
            core.make_writable(path)
            os.remove(path)
        contracts.ensure_report_template()
        return jsonify(ok=True)
    contracts.ensure_report_template()
    dest, e = pick_dialog("save", filename="Modelo relatorio de gestao.docx", start=downloads_dir())
    if e == "cancelled":
        return jsonify(cancelled=True)
    if not dest:
        dest = core.unique_path(downloads_dir(), "Modelo relatorio de gestao", ".docx")
    shutil.copyfile(path, dest)
    return jsonify(path=dest)


@app.route("/api/reports")
def reports_api():
    a = request.args
    try:
        return jsonify(core.report(int(a.get("year") or date.today().year), a.get("from") or None, a.get("to") or None))
    except (ValueError, TypeError) as e:
        return err(str(e) if isinstance(e, ValueError) and str(e).startswith("err_") else "err_period")


@app.route("/api/reports.xlsx", methods=["POST"])
def reports_xlsx():
    b = request.get_json() or {}
    data = core.report_xlsx(int(b.get("year") or date.today().year), b.get("from") or None, b.get("to") or None,
                            "pt" if (core.get_settings().get("ui_lang") or "pt") in ("pt", "es") else "en")
    name = f"Relatorio {b.get('label') or b.get('year')}.xlsx".replace("/", "-")
    dest, e = pick_dialog("save", filename=name, start=downloads_dir())
    if e == "cancelled":
        return jsonify(cancelled=True)
    if not dest:
        dest = core.unique_path(downloads_dir(), os.path.splitext(name)[0], ".xlsx")
    with open(dest, "wb") as f:
        f.write(data)
    return jsonify(path=dest)


@app.route("/api/import-ia")
def import_ia_preview():
    return jsonify(core.ia_preview())


@app.route("/api/import-ia", methods=["POST"])
def import_ia_start():
    try:
        return jsonify(core.import_ia())
    except ValueError as e:
        return err(str(e))


@app.route("/api/import-ia/job")
def import_ia_job():
    return jsonify(core.IMPORT_JOB)


@app.route("/api/export", methods=["POST"])
def export_api():
    b = request.get_json() or {}
    try:
        date.fromisoformat(b.get("from", ""))
        date.fromisoformat(b.get("to", ""))
    except ValueError:
        return err("err_date")
    if b["from"] > b["to"]:
        return err("err_period")
    try:
        r = core.export_zip(int(b.get("company")), b["from"], b["to"], b.get("kind", ""), b.get("lang") or core.get_settings()["ui_lang"],
                            label=str(b.get("label") or "")[:40], unsent_only=bool(b.get("unsent_only")),
                            clear_after=bool(b.get("clear_after")))
    except ValueError as e:
        return err(str(e))
    except (TypeError, KeyError):
        return err("err_company")
    return jsonify(path=r["path"], name=os.path.basename(r["path"]), count=r["count"], missing=r["missing"], cleared=r.get("cleared", 0),
                   email=r["company"].get("accountant_email", ""), accountant=r["company"].get("accountant_name", ""))


@app.route("/api/export/preview", methods=["POST"])
def export_preview():
    b = request.get_json() or {}
    try:
        docs = core.period_docs(int(b.get("company")), b.get("from", ""), b.get("to", ""), b.get("kind", ""), bool(b.get("unsent_only")))
    except (TypeError, ValueError):
        return jsonify(count=0, totals={}, waiting=0)
    totals = {}
    for d in docs:
        v = core.signed_total(d)
        if v is not None:
            k = (d["kind"], d["currency"] or "")
            totals[k] = totals.get(k, 0) + v
    # invoices of this period still sitting in the inbox (read, not filed): the month would go out incomplete
    a, z = b.get("from", ""), b.get("to", "")
    waiting = 0
    for r in list(read_cache.values()):
        if (r.get("found") or {}).get("family") == "property":
            continue
        if not any(k for k, v in read_cache.items() if v is r and os.path.exists(os.path.join(core.inbox_dir(), k[0]))):
            continue                                   # already filed, the list was not refreshed yet
        dd = (r.get("found") or {}).get("doc_date", "")
        if dd and a <= dd <= z:
            waiting += 1
    return jsonify(count=len(docs), waiting=waiting,
                   totals=[{"kind": k[0], "currency": k[1], "sum": round(v, 2)} for k, v in sorted(totals.items())])


@app.route("/api/mail", methods=["POST"])
def mail_api():
    import urllib.parse
    b = request.get_json() or {}
    url = "mailto:" + urllib.parse.quote(b.get("to", "")) + "?" + urllib.parse.urlencode(
        {"subject": b.get("subject", ""), "body": b.get("body", "")}, quote_via=urllib.parse.quote)
    webbrowser.open(url)
    return jsonify(ok=True)


@app.route("/api/open-url", methods=["POST"])
def open_url_api():
    url = str((request.get_json() or {}).get("url") or "")
    if not re.match(r"https?://", url, re.I):
        return err("err_url")
    webbrowser.open(url)
    return jsonify(ok=True)


@app.route("/api/verify", methods=["POST"])
def verify_api():
    return jsonify(core.verify_all())


@app.route("/api/backup", methods=["POST"])
def backup_api():
    try:
        return jsonify(core.backup_now())
    except ValueError as e:
        return err(str(e))
    except OSError as e:
        return err("err_backup_failed", detail=str(e))


# ---------------------------------------------------------------- window

def free_port():
    sock = socket.socket()
    sock.bind(("127.0.0.1", 0))
    port = sock.getsockname()[1]
    sock.close()
    return port


def serve(port):
    try:
        r = core.migrate_v1()
        if r.get("moved"):
            print("V2 layout: moved", r["moved"], "documents", flush=True)
    except Exception as e:
        print("V2 layout move failed:", repr(e), flush=True)

    def _index():
        try:
            n = core.index_bodies()
            if n:
                print("search: read", n, "documents", flush=True)
        except Exception as e:
            print("search index failed:", repr(e), flush=True)
    threading.Thread(target=_index, daemon=True).start()
    try:
        core.register_custom_types()
    except Exception as e:
        print("custom types:", repr(e), flush=True)
    try:
        if core.library(core.get_settings()) and core.get_settings().get("setup_done"):
            contracts.make_starter()
            contracts.make_cmi()
    except Exception as e:
        print("starter template:", repr(e), flush=True)
    import logging
    import importlib.metadata as md
    try:                                   # Werkzeug 3.1.9 asks for its own version at start; a build without the
        md.version("werkzeug")             # package metadata would stop there and the window never opens
    except md.PackageNotFoundError:
        real = md.version
        md.version = lambda name: "3" if name.lower() == "werkzeug" else real(name)
    logging.getLogger("werkzeug").setLevel(logging.ERROR)
    app.run(host="127.0.0.1", port=port, debug=False, use_reloader=False, threaded=True)


def wait_ready(port, timeout=20):
    end = time.time() + timeout
    while time.time() < end:
        try:
            socket.create_connection(("127.0.0.1", port), timeout=0.5).close()
            return True
        except OSError:
            time.sleep(0.2)
    return False


def message(text):
    if os.name == "nt":
        import ctypes
        ctypes.windll.user32.MessageBoxW(0, text, "Property Archive", 0x10)
    else:
        print(text)


# ---------------------------------------------------------------- Windows install

INSTALL_TEXT = {
    "en": ("Install Property Archive on this computer?\n\nIt will be copied to:\n{dst}\n\nwith shortcuts on the desktop and in the Start menu. "
           "Your documents and settings are kept. The downloaded folder is not changed: keep it to install another computer.",
           "Property Archive is installed.\n\nThe downloaded folder is unchanged: keep it to install another computer, or delete it. To pin it to the taskbar, right-click its taskbar button > Pin to taskbar.",
           "The installation did not work:\n{err}\n\nThe program keeps running from where it is."),
    "pt": ("Instalar o Property Archive neste computador?\n\nVai ser copiado para:\n{dst}\n\ncom atalhos no ambiente de trabalho e no menu Iniciar. "
           "Os seus documentos e definições ficam guardados. A pasta transferida não é alterada: guarde-a para instalar noutro computador.",
           "O Property Archive está instalado.\n\nA pasta transferida fica igual: guarde-a para instalar noutro computador, ou apague-a. Para o fixar na barra de tarefas, clique com o botão direito no botão da barra > Afixar na barra de tarefas.",
           "A instalação não funcionou:\n{err}\n\nO programa continua a funcionar a partir de onde está."),
    "es": ("¿Instalar Property Archive en este ordenador?\n\nSe copiará en:\n{dst}\n\ncon accesos directos en el escritorio y en el menú Inicio. "
           "Sus documentos y ajustes se conservan. La carpeta descargada no cambia: guárdela para instalar otro ordenador.",
           "Property Archive está instalado.\n\nLa carpeta descargada no cambia: guárdela para instalar otro ordenador, o bórrela. Para anclarlo a la barra de tareas, haga clic derecho en su botón > Anclar a la barra de tareas.",
           "La instalación no ha funcionado:\n{err}\n\nEl programa sigue funcionando desde donde está."),
    "fr": ("Installer Property Archive sur cet ordinateur ?\n\nIl sera copié dans :\n{dst}\n\navec des raccourcis sur le bureau et dans le menu Démarrer. "
           "Vos documents et réglages sont conservés. Le dossier téléchargé ne change pas : gardez-le pour installer un autre ordinateur.",
           "Property Archive est installé.\n\nLe dossier téléchargé reste intact : gardez-le pour installer un autre ordinateur, ou supprimez-le. Pour l'épingler à la barre des tâches : clic droit sur son bouton > Épingler à la barre des tâches.",
           "L'installation n'a pas fonctionné :\n{err}\n\nLe programme continue depuis son emplacement actuel."),
}


def win_lang():
    lang = core.get_settings().get("ui_lang")
    if lang in INSTALL_TEXT:
        return lang
    try:
        import ctypes
        primary = ctypes.windll.kernel32.GetUserDefaultUILanguage() & 0x3FF
        return {0x16: "pt", 0x0A: "es", 0x0C: "fr"}.get(primary, "en")
    except Exception:
        return "en"


def install_target():
    return core.windows_home()


def can_install():
    return os.name == "nt" and getattr(sys, "frozen", False)


def is_installed():
    if not can_install():
        return True
    here = os.path.normcase(os.path.abspath(os.path.dirname(sys.executable)))
    return here == os.path.normcase(os.path.abspath(install_target()))


def shortcut_name():
    """Property Archive V2.2.1: the shortcut carries the version in use."""
    return f"Property Archive {version_label()}"


def make_shortcuts(exe):
    """Desktop and Start menu shortcuts named with the version. Older Property Archive shortcuts that start this
    same program are removed first, so there is only ever one of each. A shortcut pinned to the taskbar is left
    alone (renaming it would unpin it); only its hover text is updated."""
    q = lambda x: x.replace("'", "''")                 # PowerShell single-quote escaping
    exe_q, dir_q, name_q = q(exe), q(os.path.dirname(exe)), q(shortcut_name())
    ps = (
        "$w = New-Object -ComObject WScript.Shell; "
        f"$exe = '{exe_q}'; "
        "foreach ($d in @([Environment]::GetFolderPath('Desktop'), [Environment]::GetFolderPath('Programs'))) { "
        "  Get-ChildItem -LiteralPath $d -Filter 'Property Archive*.lnk' -ErrorAction SilentlyContinue | ForEach-Object { "
        "    try { if ($w.CreateShortcut($_.FullName).TargetPath -ieq $exe) { Remove-Item -LiteralPath $_.FullName -Force } } catch {} }; "
        f"  $s = $w.CreateShortcut((Join-Path $d '{name_q}.lnk')); "
        f"  $s.TargetPath = $exe; $s.WorkingDirectory = '{dir_q}'; $s.IconLocation = $exe + ',0'; "
        f"  $s.Description = '{name_q} by Eiger Visuals'; $s.Save() }}; "
        "$pin = Join-Path $env:APPDATA 'Microsoft\\Internet Explorer\\Quick Launch\\User Pinned\\TaskBar'; "
        "Get-ChildItem -LiteralPath $pin -Filter '*.lnk' -ErrorAction SilentlyContinue | ForEach-Object { "
        "  try { $p = $w.CreateShortcut($_.FullName); if ($p.TargetPath -ieq $exe) { "
        f"    $p.Description = '{name_q} by Eiger Visuals'; $p.Save() }} }} catch {{}} }}"
    )
    subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-Command", ps],
                   creationflags=0x08000000, timeout=60, check=False)


def refresh_shortcuts():
    """After an update (or a new version), rename the shortcuts once to the version now in use."""
    try:
        if not can_install() or not is_installed():
            return
        want = shortcut_name()
        s = core.get_settings()
        if s.get("shortcut_name") == want:
            return
        make_shortcuts(os.path.abspath(sys.executable))
        s = core.get_settings()
        s["shortcut_name"] = want
        core.save_settings(s)
        print("Shortcuts renamed:", want, flush=True)
    except Exception as e:
        print("Shortcut rename failed:", repr(e), flush=True)


def do_install():
    """Copies the program folder to the per-user programs folder, makes the shortcuts, starts the installed copy.
    Only reads the downloaded folder: it stays exactly as downloaded, ready to install another computer.
    The data, fonts and update folders already live in the installed folder and are never overwritten."""
    src = os.path.dirname(os.path.abspath(sys.executable))
    dst = install_target()
    os.makedirs(dst, exist_ok=True)
    for name in os.listdir(src):
        if name in ("data", "fonts", "update", "archive.log"):
            continue
        a, b = os.path.join(src, name), os.path.join(dst, name)
        if os.path.isdir(a):
            shutil.copytree(a, b, dirs_exist_ok=True)
        else:
            shutil.copy2(a, b)
    unblock_tree(dst)
    exe = os.path.join(dst, os.path.basename(sys.executable))
    make_shortcuts(exe)
    subprocess.Popen([exe], cwd=dst, creationflags=0x00000008 | 0x00000200)   # detached, own process group
    return dst


def offer_install():
    """First start on Windows from anywhere else: ask once. Returns True when the installed copy was started."""
    if not can_install() or is_installed() or core.get_settings().get("install_declined"):
        return False
    import ctypes
    txt = INSTALL_TEXT[win_lang()]
    answer = ctypes.windll.user32.MessageBoxW(0, txt[0].format(dst=install_target()), "Property Archive", 0x4 | 0x20 | 0x40000)
    if answer != 6:                                    # 6 = Yes
        s = core.get_settings()
        s["install_declined"] = True
        core.save_settings(s)
        return False
    try:
        do_install()
    except Exception as e:
        print("Install failed:", repr(e), flush=True)
        ctypes.windll.user32.MessageBoxW(0, txt[2].format(err=str(e)), "Property Archive", 0x30 | 0x40000)
        return False
    ctypes.windll.user32.MessageBoxW(0, txt[1], "Property Archive", 0x40 | 0x40000)
    return True


@app.route("/api/install", methods=["POST"])
def install_api():
    if not can_install():
        return err("err_install_windows")
    try:
        dst = do_install()
    except Exception as e:
        return err("err_install", detail=str(e))
    threading.Timer(1.5, lambda: os._exit(0)).start()     # the installed copy opens its own window
    return jsonify(path=dst)


def webview2_ok():
    """True when Microsoft's WebView2 runtime is installed. Without it pywebview falls back to the old
    Internet Explorer engine, which cannot run this program's screens, so the Edge app window is used instead."""
    if os.name != "nt":
        return True
    try:
        import winreg
    except ImportError:
        return False
    guid = r"{F3017226-FE2A-4295-8BDF-00C3A9A7E4C5}"
    places = [(winreg.HKEY_LOCAL_MACHINE, "SOFTWARE\\WOW6432Node\\Microsoft\\EdgeUpdate\\Clients\\" + guid),
              (winreg.HKEY_LOCAL_MACHINE, "SOFTWARE\\Microsoft\\EdgeUpdate\\Clients\\" + guid),
              (winreg.HKEY_CURRENT_USER, "SOFTWARE\\Microsoft\\EdgeUpdate\\Clients\\" + guid)]
    for root, key in places:
        try:
            with winreg.OpenKey(root, key) as k:
                pv, _ = winreg.QueryValueEx(k, "pv")
                if pv and pv != "0.0.0.0":
                    return True
        except OSError:
            continue
    return False


WV2_TEXT = {
    "en": ("Property Archive needs a free Microsoft component, WebView2, to show its own window. "
           "Install it now? It takes about a minute.", "WebView2 could not be installed. The program opens in an Edge window for now."),
    "pt": ("O Property Archive precisa de um componente gratuito da Microsoft, o WebView2, para mostrar a sua janela. "
           "Instalar agora? Demora cerca de um minuto.", "Não foi possível instalar o WebView2. Por agora o programa abre numa janela do Edge."),
    "es": ("Property Archive necesita un componente gratuito de Microsoft, WebView2, para mostrar su ventana. "
           "¿Instalarlo ahora? Tarda alrededor de un minuto.", "No se pudo instalar WebView2. Por ahora el programa se abre en una ventana de Edge."),
    "fr": ("Property Archive a besoin d'un composant gratuit de Microsoft, WebView2, pour afficher sa fenêtre. "
           "L'installer maintenant ? Cela prend environ une minute.", "WebView2 n'a pas pu être installé. Le programme s'ouvre pour l'instant dans une fenêtre Edge."),
}


def ensure_webview2():
    """Offers to install Microsoft's WebView2 runtime with the bootstrapper shipped in the program. True when it is there."""
    if webview2_ok():
        return True
    boot = os.path.join(core.RES_DIR, "vendor", "MicrosoftEdgeWebview2Setup.exe")
    if not os.path.exists(boot):
        print("WebView2 missing and no installer bundled", flush=True)
        return False
    import ctypes
    txt = WV2_TEXT[win_lang()]
    if ctypes.windll.user32.MessageBoxW(0, txt[0], "Property Archive", 0x4 | 0x20 | 0x40000) != 6:
        return False
    try:
        subprocess.run([boot, "/silent", "/install"], timeout=900, check=False)
    except Exception as e:
        print("WebView2 install failed:", repr(e), flush=True)
    ok = webview2_ok()
    if not ok:
        ctypes.windll.user32.MessageBoxW(0, txt[1], "Property Archive", 0x30 | 0x40000)
    print("WebView2 after install:", ok, flush=True)
    return ok


@app.route("/api/clientlog", methods=["POST"])
def clientlog_api():
    """Errors from the screen are written to archive.log, so a blank or broken screen can be diagnosed."""
    b = request.get_json(silent=True) or {}
    print("Screen error:", str(b.get("msg", ""))[:500], str(b.get("where", ""))[:200], flush=True)
    return jsonify(ok=True)


def current_build():
    """The build in use: the update's when one is active, else the program's own. Shown in the window and the header."""
    b = STATUS.get("update") if STATUS.get("active") else STATUS.get("build")
    return b or ""


def build_label(b, fmt="DMY"):
    """The build stamp (UTC) shown in this computer's own time, for example 01/12/2026 11:51."""
    m = re.fullmatch(r"(\d{4})(\d{2})(\d{2})-(\d{2})(\d{2})(\d{2})", b or "")
    if not m:
        return ""
    import calendar
    from datetime import datetime
    t = datetime.fromtimestamp(calendar.timegm(tuple(int(x) for x in m.groups()) + (0, 0, 0)))
    return core.format_date(t.strftime("%Y-%m-%d"), fmt, "/" if fmt != "YMD" else "-") + t.strftime(" %H:%M")


def version_label():
    return "V" + APP_VERSION


def window_title():
    label = build_label(current_build(), core.get_settings().get("date_format", "DMY"))
    return f"Property Archive {version_label()}  |  by Eiger Visuals" + (f"  |  {label}" if label else "")


def find_app_browser():
    """Edge or Chrome, which can show the program in its own window without browser tabs or address bar."""
    if os.name == "nt":
        cands = []
        for env in ("PROGRAMFILES(X86)", "PROGRAMFILES", "LOCALAPPDATA"):
            base = os.environ.get(env)
            if base:
                cands += [os.path.join(base, "Microsoft", "Edge", "Application", "msedge.exe"),
                          os.path.join(base, "Google", "Chrome", "Application", "chrome.exe")]
        return next((c for c in cands if os.path.exists(c)), None)
    if sys.platform == "darwin":
        for c in ("/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
                  "/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge"):
            if os.path.exists(c):
                return c
        return None
    return shutil.which("google-chrome") or shutil.which("chromium") or shutil.which("microsoft-edge")


def unblock_tree(folder):
    """Windows marks every file that came from the internet (the "Zone.Identifier" stream). The .NET part of the window
    engine refuses to load a marked DLL, and the own window then fails. Removing the mark is what "Unblock" does
    in the file's properties. Nothing else about the files changes."""
    if os.name != "nt":
        return 0
    n = 0
    for root, dirs, files in os.walk(folder):
        for f in files:
            try:
                os.remove(os.path.join(root, f) + ":Zone.Identifier")
                n += 1
            except OSError:
                pass
    return n


def unblock_self():
    """Once per build: unblock the program's own files (also when it runs from the downloaded folder)."""
    if not (os.name == "nt" and getattr(sys, "frozen", False)):
        return
    mark = os.path.join(core.DATA, "unblocked.txt")
    build = current_build()
    try:
        if open(mark, encoding="utf-8").read().strip() == build:
            return
    except OSError:
        pass
    n = unblock_tree(os.path.dirname(os.path.abspath(sys.executable)))
    print("Unblocked files:", n, flush=True)
    try:
        with open(mark, "w", encoding="utf-8") as f:
            f.write(build)
    except OSError:
        pass


last_hit = [time.time()]


@app.before_request
def _mark_hit():
    last_hit[0] = time.time()


def app_window(url):
    """Opens the program in an Edge or Chrome app window and waits until it is closed."""
    exe = find_app_browser()
    if not exe:
        return False
    profile = os.path.join(core.DATA, "window_profile")
    try:
        subprocess.Popen([exe, f"--app={url}", f"--user-data-dir={profile}", "--window-size=1440,920",
                          "--no-first-run", "--no-default-browser-check", "--disable-features=Translate"]).wait()
        # Edge may hand the window to a copy of itself that is already running and return at once. The page asks
        # the program something every few seconds, so the program stays on until the window has been quiet for 30 s.
        while time.time() - last_hit[0] < 30:
            time.sleep(2)
        return True
    except Exception as e:
        print("App window failed:", repr(e), flush=True)
        return False


def wait_for_previous():
    """Started by Restart now: wait (at most 20 s) until the copy that started us has closed."""
    if "--after" not in sys.argv:
        return
    try:
        pid = int(sys.argv[sys.argv.index("--after") + 1])
    except (ValueError, IndexError):
        return
    if os.name == "nt":
        import ctypes
        h = ctypes.windll.kernel32.OpenProcess(0x00100000, False, pid)        # SYNCHRONIZE
        if h:
            ctypes.windll.kernel32.WaitForSingleObject(h, 20000)
            ctypes.windll.kernel32.CloseHandle(h)
    else:
        for _ in range(100):
            try:
                os.kill(pid, 0)
            except OSError:
                break
            time.sleep(0.2)
    time.sleep(0.5)


def main():
    wait_for_previous()
    unify_in_background()
    if getattr(sys, "frozen", False) or sys.stdout is None:
        sys.stdout = sys.stderr = open(os.path.join(core.APP_DIR, "archive.log"), "a", encoding="utf-8", buffering=1)
    try:                                   # a hard crash writes where it happened into archive.log
        import faulthandler
        faulthandler.enable(file=sys.stderr, all_threads=True)
    except Exception:
        pass
    print("--- start", version_label(), current_build(), time.strftime("%Y-%m-%d %H:%M:%S"), flush=True)
    try:
        unblock_self()
    except Exception as e:
        print("Unblock failed:", repr(e), flush=True)
    try:
        if offer_install():
            os._exit(0)
    except Exception as e:
        print("Install check failed:", repr(e), flush=True)
    try:
        core.ensure_dirs()
    except OSError:
        pass
    threading.Thread(target=refresh_shortcuts, daemon=True).start()
    port = int(os.environ.get("PROPERTY_ARCHIVE_PORT") or 0) or free_port()
    url = f"http://127.0.0.1:{port}"
    threading.Thread(target=serve, args=(port,), daemon=True).start()
    if not wait_ready(port):
        message("The program could not start. Details are in " + os.path.join(core.APP_DIR, "archive.log"))
        sys.exit(1)
    shown = False
    print("Start:", sys.platform, "WebView2:", webview2_ok(), flush=True)
    try:
        if not ensure_webview2():
            raise RuntimeError("WebView2 runtime not installed; using the Edge app window")
        import webview
        WINDOW["w"] = webview.create_window(window_title(), url, width=1280, height=800, maximized=True,
                                            min_size=(1000, 640), background_color="#000000")
        webview.start(gui="edgechromium" if os.name == "nt" else None)
        shown = True
    except Exception as e:
        import traceback
        print("Own window not available:", repr(e), flush=True)
        traceback.print_exc()
    if not shown:
        shown = app_window(url)
    if not shown:
        webbrowser.open(url)
        print("The program is open in your browser. Close this window to quit.", flush=True)
        try:
            while True:
                time.sleep(1)
        except KeyboardInterrupt:
            pass
    os._exit(0)


if __name__ == "__main__":
    main()
