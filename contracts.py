"""Contracts and forms made from the user's own Word templates.

A template is a .docx with blanks: ______, ........, ……, [name], {{name}}, and tick boxes ☐. The program reads it,
finds every blank and box in document order, guesses from the words around each one what goes there (the client's
NIF, the article of the property, the agency's AMI licence...), and the user confirms once. Filling a template writes
the values into the blanks of a copy and leaves every other character, clause and format exactly as written.
"""
import io
import os
import re
import shutil
from datetime import date

import core

BLANK = re.compile(r"_{3,}|\.{5,}|…{2,}|(?:\. ){4,}\.?|\[[^\]\n]{1,40}\]|\{\{[^}\n]{1,40}\}\}|[☐□❑]")
BOX = "☐□❑"
HEADING = re.compile(r"^\s*(cl[aá]usula|artigo|cap[ií]tulo|sec[cç][aã]o|parte)\b|^\s*\d{1,2}\.?[ªºo]?\s*[-–—.)]\s+\S", re.I)


def templates_dir(s=None):
    d = os.path.join(core.library(s or core.get_settings()), "_archive", "templates")
    os.makedirs(d, exist_ok=True)
    return d


# ---------------------------------------------------------------- walking a document
def _paragraphs(doc):
    """Every paragraph of the body in reading order, tables included (cell by cell)."""
    from docx.table import Table
    from docx.text.paragraph import Paragraph
    out = []

    def walk(parent, el):
        for child in el.iterchildren():
            tag = child.tag.rsplit("}", 1)[-1]
            if tag == "p":
                out.append(Paragraph(child, parent))
            elif tag == "tbl":
                t = Table(child, parent)
                for row in t.rows:
                    seen = set()
                    for cell in row.cells:
                        if id(cell._tc) in seen:      # merged cells repeat
                            continue
                        seen.add(id(cell._tc))
                        walk(cell, cell._tc)
            elif tag == "sdt":                     # content controls
                content = child.find("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}sdtContent")
                if content is not None:
                    walk(parent, content)
    walk(doc, doc.element.body)
    return out


def _is_heading(p):
    t = p.text.strip()
    if not t or len(t) > 120:
        return False
    if p.style is not None and str(p.style.name).lower().startswith(("heading", "título", "titulo", "title")):
        return True
    if HEADING.match(t):
        # "Cláusula 2.ª" or "1. Imóvel" are headings; "2 — Qualquer alteração ao preço ... à Mediadora." is a numbered sentence
        return not re.match(r"^\s*\d", t) or (len(t) < 70 and not t.endswith((".", ":", ";")))
    runs = [r for r in p.runs if r.text.strip()]
    return bool(runs) and all(r.bold for r in runs) and len(t) < 90 and not BLANK.search(t)


# ---------------------------------------------------------------- what goes in a blank
# (pattern on the words just before the blank, source). Checked on lower case text without accents, last match wins
# within the nearest words: the rules are tried in order and the first one that matches the tail is used.
RULES = [
    (r"(por extenso|\(extenso)", "deal.price_words"),
    (r"(contrato|minuta)[^,;]{0,40}n\.?\s*[oº°]?\.?\s*$", "contract.number"),
    (r"(licenca|alvara)[^,;]{0,30}ami[^,;]{0,10}$|\bami\b[^,;]{0,15}$|licenca n\.?\s*[oº°]?\.?\s*$", "company.ami"),
    (r"(capital social)[^,;]{0,20}$", "company.capital"),
    (r"(registo comercial|matriculad[ao])[^,;]{0,40}$", "company.registry"),
    (r"(apolice)[^,;]{0,20}$", "company.policy"),
    (r"(seguradora|companhia de seguros)[^,;]{0,20}$", "company.insurer"),
    (r"(seguro|responsabilidade civil)[^,;]{0,60}(montante|valor|capital)[^,;]{0,20}$", "company.insured_amount"),
    (r"(sitio|site|endereco eletronico|www)[^,;]{0,20}$", "company.ral_site"),
    (r"(resolucao alternativa|entidade de resolucao|centro de arbitragem)[^,;]{0,60}$", "company.ral"),
    (r"(angariador)[^,;]{0,40}$", "company.agent"),
    (r"(estado civil)[^,;]{0,10}$", "{p}.marital"),
    (r"(regime de bens|regime)[^,;]{0,15}$", "{p}.regime"),
    (r"(conjuge|casad[oa] com)[^,;]{0,10}$|^.*regime[^,;]*,\s*com\s*$", "{p}.spouse"),
    (r"(nacionalidade)[^,;]{0,10}$", "{p}.nationality"),
    (r"(profissao)[^,;]{0,10}$", "{p}.profession"),
    (r"(cartao de cidadao|bilhete de identidade|\bb\.?i\.?\b|\bc\.?c\.?\b|passaporte|documento de identificacao|identificacao civil)[^,;]{0,25}$", "{p}.id_number"),
    (r"(valido ate|validade)[^,;]{0,10}$", "{p}.id_valid"),
    (r"(nipc|pessoa coletiva|n\.?\s*i\.?\s*p\.?\s*c)[^,;]{0,15}$", "company.nipc"),
    (r"(nif|contribuinte|identificacao fiscal)[^,;]{0,15}$", "{p}.tax"),
    (r"(sede)[^,;]{0,15}$", "company.hq"),
    (r"(firma|denominacao|sociedade)[^,;]{0,15}$", "company.name"),
    (r"(^|\s)(mediadora|empresa de mediacao)\s*:?\s*$", "company.name"),
    (r"(^|\s)entre\s*$", "{p}.name"),
    (r"(residente|residencia|morada|domicilio)[^,;]{0,15}$", "{p}.address"),
    (r"(conservatoria do registo predial|registo predial de)[^,;]{0,20}$", "property.registry_office"),
    (r"(descrit[oa]|descricao|ficha)[^,;]{0,30}n\.?\s*[oº°]?\.?\s*$", "property.descricao"),
    (r"(artigo|matriz)[^,;]{0,40}$", "property.artigo"),
    (r"(licenca de utilizacao|autorizacao de utilizacao|alvara de utilizacao)[^,;]{0,20}$", "property.license"),
    (r"(freguesia)[^,;]{0,10}$", "property.parish"),
    (r"(concelho|municipio)[^,;]{0,10}$", "property.municipality"),
    (r"(tipologia|assoalhadas|divisoes|quartos)[^,;]{0,10}$", "property.typology"),
    (r"(area|m2|metros)[^,;]{0,20}$", "property.area"),
    (r"(sit[oa] (na|em|no)|localizad[oa]|sito)[^,;]{0,15}$", "property.address"),
    (r"(referencia)[^,;]{0,10}$", "process.ref"),
    (r"(preco|valor de venda|valor da renda|renda mensal|pelo valor)[^,;]{0,20}$", "deal.price"),
    (r"(remuneracao|comissao)[^,;]{0,40}$", "deal.commission"),
    (r"(iva|taxa legal)[^,;]{0,15}$", "deal.vat"),
    (r"(prazo|duracao|periodo de)[^,;]{0,25}$", "deal.duration"),
    (r"(telefone|telemovel|contacto)[^,;]{0,10}$", "{p}.phone"),
    (r"(e-?mail|correio eletronico)[^,;]{0,10}$", "{p}.email"),
    (r"(gerente|representad[ao] por|legal representante)[^,;]{0,20}$", "company.manager"),
    (r"(aos|data|em)\s*$", "contract.date"),
    (r"(nome)[^,;]{0,10}$", "{p}.name"),
]
# who a person field is about: the words of the paragraph and of its section decide
BUYER = re.compile(r"comprador|arrendatari|inquilin|visitante|interessad|promitente[- ]comprador|segundo outorgante")
AGENCY = re.compile(r"mediador|empresa de mediacao|primeir[oa] contratante|primeir[oa] outorgante")

SOURCES = ["company.name", "company.nipc", "company.hq", "company.address", "company.capital", "company.registry", "company.ami",
           "company.insurer", "company.policy", "company.insured_amount", "company.ral", "company.ral_site", "company.manager",
           "company.agent", "company.phone", "company.email",
           "owner.name", "owner.tax", "owner.address", "owner.marital", "owner.regime", "owner.spouse", "owner.id_number",
           "owner.id_valid", "owner.nationality", "owner.profession", "owner.phone", "owner.email",
           "buyer.name", "buyer.tax", "buyer.address", "buyer.marital", "buyer.regime", "buyer.spouse", "buyer.id_number",
           "buyer.id_valid", "buyer.nationality", "buyer.profession", "buyer.phone", "buyer.email",
           "property.address", "property.place", "property.parish", "property.municipality", "property.registry_office",
           "property.descricao", "property.artigo", "property.license", "property.typology", "property.area", "property.type",
           "deal.price", "deal.price_words", "deal.commission", "deal.vat", "deal.duration",
           "process.ref", "contract.number", "contract.date", "contract.place",
           # V3.3, for the official model
           "company.registry_no", "owner.role_word", "property.rooms", "deal.commission_pct", "deal.commission_amount",
           "deal.commission_words", "deal.vat_pct", "deal.vat_fixed", "contract.seq", "contract.year", "contract.day", "contract.month", "manual"]


AFTER = [(r"^\s*(euros?\s*,?\s*)?\)?\s*,?\s*por extenso", "deal.price_words"), (r"^\s*(meses|dias|anos)\b", "deal.duration"),
         (r"^\s*%", None), (r"^\s*,\s*(aos|em)\s", "contract.place")]


def guess_source(before, para, section, after=""):
    """The data a blank asks for, from the words in front of it (and whose data it is, from the paragraph)."""
    tail = core.plain(before)[-90:]
    ap = core.plain(after)[:40]
    for pat, src in AFTER:
        if src and re.search(pat, ap):
            if src == "deal.price_words" and not re.search(r"extenso", tail + ap):
                continue
            return src
    who_txt = core.plain(para + " " + section)
    who = "buyer" if BUYER.search(who_txt) and not re.search(r"proprietari|vendedor|senhori", core.plain(before)[-160:]) else "owner"
    for pat, src in RULES:
        if re.search(pat, tail):
            if src == "{p}.address" and re.search(r"imovel|predio|fracao", core.plain(section)) \
                    and not re.search(r"residen|domicil", tail):
                return "property.address"
            if src.startswith("{p}"):
                agency = AGENCY.search(core.plain(before)[-160:]) or (src == "{p}.name" and re.search(r"sociedade|mediadora|ami", core.plain(after)[:200]))
                if who == "owner" and agency and src[4:] in ("name", "tax", "address"):
                    return {"name": "company.name", "tax": "company.nipc", "address": "company.hq"}[src[4:]]
                return src.replace("{p}", who)
            return src
    return "manual"


def _label(before, after):
    b = re.sub(r"\s+", " ", BLANK.sub(" ", before)).strip()[-45:]
    a = re.sub(r"\s+", " ", BLANK.sub(" ", after)).strip()[:25]
    return (("…" + b) if b else "") + " ___ " + (a + "…" if a else "")


# ---------------------------------------------------------------- reading a template
def analyse(path):
    """Every blank and box of the document in order: [{id, kind, source, label, section, context}]."""
    import docx
    doc = docx.Document(path)
    fields, section, n = [], "", 0
    for p in _paragraphs(doc):
        t = p.text
        if _is_heading(p) and not BLANK.search(t):
            section = t.strip()[:80]
            continue
        if _is_heading(p):
            section = BLANK.sub("", t).strip()[:80] or section
        for m in BLANK.finditer(t):
            n += 1
            before, after = t[:m.start()], t[m.end():]
            if m.group(0) in BOX:
                label = re.split(r"[☐□❑☒,;.]", after)[0].strip()[:60] or ("☐ " + core.plain(before)[-30:])
                fields.append({"id": f"f{n}", "kind": "check", "source": guess_check(label), "label": label, "section": section,
                               "context": t.strip()[:240]})
            else:
                inner = m.group(0).strip("[]{} ")
                src = guess_source(before, t, section, after)
                if m.group(0).startswith(("[", "{{")) and src == "manual":
                    src = guess_source(inner + " ", t, section)
                fields.append({"id": f"f{n}", "kind": "text", "source": src,
                               "label": inner if m.group(0).startswith(("[", "{{")) else _label(before, after),
                               "section": section, "context": t.strip()[:240]})
    return fields


def guess_check(label):
    l = core.plain(label)
    if re.search(r"\b(venda|compra)\b", l):
        return "check.sale"
    if re.search(r"arrendamento|locacao", l):
        return "check.rent"
    if re.search(r"trespasse", l):
        return "check.trespasse"
    if re.search(r"nao exclusiv|sem exclusiv", l):
        return "check.nonexclusive"
    if re.search(r"exclusiv", l):
        return "check.exclusive"
    if re.search(r"livre de (quaisquer )?onus", l):
        return "check.free"
    if re.search(r"\bautoriza\b", l) and not re.search(r"nao autoriza", l):
        return "check.consent_yes"
    if re.search(r"nao autoriza", l):
        return "check.consent_no"
    return "check.manual"


# ---------------------------------------------------------------- the data of a process
def one_party(fields):
    """A contract with only one client (a mediation contract): its person blanks read as the owner's, whoever the client is."""
    return not any(str(f.get("source") or "").startswith("buyer.") for f in (fields or []))


def derive(vals, typed):
    """Values that follow from what was typed in the form: the price in words from the price."""
    typed = typed or {}
    if "deal.price" in typed and "deal.price_words" not in typed:
        amt = core.money_str(str(typed["deal.price"]).replace(".", "").replace(",", ".")) if re.search(r"\d", str(typed["deal.price"])) else ""
        vals["deal.price_words"] = euros_words(float(amt)) if amt else ""
    return vals


def person_row(pid):
    """A person of People, for a contract made without a process."""
    try:
        con = core.db()
        try:
            r = con.execute("SELECT * FROM people WHERE id=?", (int(pid),)).fetchone()
            return dict(r) if r else None
        finally:
            con.close()
    except (TypeError, ValueError):
        return None


def values_for(pid, extra=None, fields=None, picked=None):
    """Every known value for the blanks: the agency (Settings), the process, its owner and its buyer or tenant."""
    s = core.get_settings()
    comp = dict(s.get("company") or {})
    con = core.db(s)
    try:
        p = core.get_property(con, pid) if pid else None
        ppl = core.process_people(con, pid) if pid else []
        first = con.execute("SELECT name, short, tax_id FROM companies ORDER BY id LIMIT 1").fetchone()
    finally:
        con.close()
    if first:
        comp.setdefault("name", first[0] or "")
        comp.setdefault("nipc", first[2] or "")
    v = {"company." + k: str(val or "") for k, val in comp.items()}
    base = core.base_business((p or {}).get("business"), s)
    for role_key, roles in (("owner", ("owner",)), ("buyer", ("buyer", "tenant"))):
        who = next((x for x in ppl if x.get("role") in roles), None)
        if role_key == "owner" and base == "buy" and one_party(fields):
            # a purchase: the agency's client is the buyer; a one-client contract (mediation) asks for the client where it says owner
            who = next((x for x in ppl if x.get("role") == "buyer"), None)
        pick = (picked or {}).get(role_key)                 # the person chosen in the form, when the process has several
        if pick:
            who = next((x for x in ppl if str(x.get("id")) == str(pick)), None) or person_row(pick) or who
        if who:
            for k in ("name", "tax", "address", "phone", "email") + tuple(core.PERSON_EXTRA):
                v[f"{role_key}.{k}"] = str(who.get(k) or "")
            if v.get(f"{role_key}.id_valid"):
                v[f"{role_key}.id_valid"] = fmt_date(v[f"{role_key}.id_valid"])
    if p:
        v.update({"property.address": p.get("address") or "", "property.place": p.get("place") or "", "property.artigo": p.get("artigo") or "",
                  "property.descricao": p.get("descricao") or "", "property.typology": p.get("typology") or "", "process.ref": p.get("ref") or "",
                  "property.municipality": p.get("place") or ""})
        price = core.money_str(p.get("price"))
        if price:
            v["deal.price"] = money_pt(price)
            v["deal.price_words"] = euros_words(float(price))
        c = str(p.get("commission") or "").strip()
        if c:
            v["deal.commission"] = c
            if "%" in c:                          # 5%: the percentage clause; 9 000 €: the fixed amount clause
                v["deal.commission_pct"] = c.replace("%", "").strip()
                v["check.comm_pct"] = True
            else:
                amt = core.money_str(re.sub(r"[^\d,.]", "", c).replace(".", "").replace(",", ".") if re.search(r"\d", c) else "")
                if amt:
                    v["deal.commission_amount"] = money_pt(amt)
                    v["deal.commission_words"] = euros_words(float(amt))
                    v["check.comm_fixed"] = True
        m = re.search(r"\bT\s*(\d+)", p.get("typology") or "", re.I)
        if m:
            v["property.rooms"] = m.group(1)
        v["owner.role_word"] = {"rent": "Senhorio", "transfer": "Trespassante", "buy": "Outro"}.get(base, "Proprietário")
        v["check.sale"] = base in ("sale", "buy")
        v["check.rent"] = base == "rent"
        v["check.trespasse"] = base == "transfer"
    v["contract.date"] = fmt_date(date.today().isoformat(), long=True)
    today = date.today()
    v["contract.day"], v["contract.year"] = str(today.day), str(today.year)
    v["contract.month"] = ["janeiro", "fevereiro", "março", "abril", "maio", "junho", "julho", "agosto", "setembro", "outubro", "novembro",
                           "dezembro"][today.month - 1]
    if not v.get("company.registry_no"):           # the commercial registry number is the NIPC
        v["company.registry_no"] = comp.get("nipc") or ""
    v.setdefault("deal.vat", "23")
    if v.get("check.comm_pct"):                    # the VAT goes in the remuneration clause that is used
        v["deal.vat_pct"] = v["deal.vat"]
    if v.get("check.comm_fixed"):
        v["deal.vat_fixed"] = v["deal.vat"]
    v["contract.place"] = comp.get("city") or ""
    v.update(extra or {})
    return v


def fmt_date(iso, long=False):
    try:
        d = date.fromisoformat(str(iso)[:10])
    except ValueError:
        return str(iso or "")
    if long:
        months = ["janeiro", "fevereiro", "março", "abril", "maio", "junho", "julho", "agosto", "setembro", "outubro", "novembro", "dezembro"]
        return f"{d.day} de {months[d.month - 1]} de {d.year}"
    return d.strftime("%d/%m/%Y")


def money_pt(v):
    """185000.00 -> '185.000,00'."""
    t = "%.2f" % float(v)
    whole, cents = t.split(".")
    whole = f"{int(whole):,}".replace(",", ".")
    return f"{whole},{cents}"


_UN = ["zero", "um", "dois", "três", "quatro", "cinco", "seis", "sete", "oito", "nove", "dez", "onze", "doze", "treze", "catorze",
       "quinze", "dezasseis", "dezassete", "dezoito", "dezanove"]
_DEZ = ["", "", "vinte", "trinta", "quarenta", "cinquenta", "sessenta", "setenta", "oitenta", "noventa"]
_CEN = ["", "cento", "duzentos", "trezentos", "quatrocentos", "quinhentos", "seiscentos", "setecentos", "oitocentos", "novecentos"]


def _words999(n):
    if n == 100:
        return "cem"
    c, r = divmod(n, 100)
    parts = [_CEN[c]] if c else []
    if r:
        if r < 20:
            parts.append(_UN[r])
        else:
            d, u = divmod(r, 10)
            parts.append(_DEZ[d] + (" e " + _UN[u] if u else ""))
    return " e ".join(parts)


def number_words(n):
    """Portuguese (Portugal) words for a whole number: 185000 -> 'cento e oitenta e cinco mil'."""
    if n == 0:
        return "zero"
    groups = []
    while n:
        n, g = divmod(n, 1000)
        groups.append(g)
    names = [("", ""), ("mil", "mil"), ("milhão", "milhões"), ("mil milhões", "mil milhões")]
    parts = []
    for i in range(len(groups) - 1, -1, -1):
        g = groups[i]
        if not g:
            continue
        if i == 1 and g == 1:
            w = "mil"
        else:
            w = _words999(g) + (" " + (names[i][0] if g == 1 else names[i][1]) if i else "")
        parts.append((i, g, w))
    out = ""
    for k, (i, g, w) in enumerate(parts):
        if k:
            last = k == len(parts) - 1
            out += " e " if last and i == 0 and (g < 100 or g % 100 == 0) else " "
        out += w
    return out


def euros_words(v):
    e = int(round(v * 100))
    whole, cents = divmod(e, 100)
    txt = number_words(whole) + (" euro" if whole == 1 else (" de euros" if whole and whole % 1000000 == 0 else " euros"))
    if cents:
        txt += " e " + number_words(cents) + (" cêntimo" if cents == 1 else " cêntimos")
    return txt


# ---------------------------------------------------------------- filling
def _replace_span(p, start, end, new, bold=False):
    """Replaces characters start..end of the paragraph text, keeping the format of the run where the span starts.
    bold: the new text in a run of its own, in bold, the rest of the run as it was."""
    import copy
    pos = 0
    first = True
    for r in list(p.runs):
        t = r.text
        a, b = pos, pos + len(t)
        pos = b
        if b <= start or a >= end:
            continue
        s0, e0 = max(start, a) - a, min(end, b) - a
        if first:
            first = False
            if not bold:
                r.text = t[:s0] + new + t[e0:]
                continue
            before, after = t[:s0], t[e0:]
            mid = copy.deepcopy(r._r)
            r._r.addnext(mid)
            from docx.text.run import Run
            rm = Run(mid, r._parent)
            rm.text = new
            rm.bold = True
            if after:
                tail = copy.deepcopy(r._r)
                mid.addnext(tail)
                Run(tail, r._parent).text = after
            r.text = before
        else:
            r.text = t[:s0] + t[e0:]


def fit(val, after):
    """A value as it reads in its place: no second 'euros' or '%' when the template already has it after the blank."""
    v = str(val)
    a = core.plain(after).lstrip()
    if a.startswith("euro"):
        v = re.sub(r"\s*(euros?|€)\s*$", "", v, flags=re.I)
    if a.startswith("%"):
        v = re.sub(r"\s*%\s*$", "", v)
    return v


LOGO_H_CM, LOGO_MAX_W_CM = 1.6, 5.0


def logo_path(s=None):
    return os.path.join(core.library(s or core.get_settings()), "_archive", "logo.png")


def save_logo(data):
    """The agency's logo, ready for every document: empty margins (white or transparent) cut away, so the same height
    on the page means the same visible size; stored as PNG."""
    from PIL import Image
    im = Image.open(io.BytesIO(data))
    im.load()
    im = im.convert("RGBA")
    px = im.copy()
    bg = Image.new("RGBA", im.size, (255, 255, 255, 0))
    # what counts as content: not transparent and not (almost) white
    mask = Image.eval(px.split()[3], lambda a: 255 if a > 12 else 0)
    rgb = px.convert("RGB")
    nonwhite = Image.eval(rgb.convert("L"), lambda v: 255 if v < 245 else 0)
    from PIL import ImageChops
    content = ImageChops.multiply(mask, nonwhite) if im.split()[3].getextrema()[0] < 255 else nonwhite
    box = content.getbbox()
    if box:
        pad = max(2, int(min(im.size) * 0.01))
        box = (max(0, box[0] - pad), max(0, box[1] - pad), min(im.width, box[2] + pad), min(im.height, box[3] + pad))
        im = im.crop(box)
    if im.height > 600:
        im = im.resize((max(1, round(im.width * 600 / im.height)), 600), Image.LANCZOS)
    dest = logo_path()
    os.makedirs(os.path.dirname(dest), exist_ok=True)
    if os.path.exists(dest):
        core.make_writable(dest)
    im.save(dest, "PNG")
    del bg
    return {"width": im.width, "height": im.height}


def logo_size_cm(path):
    """Height 1.6 cm, width from the proportions; a very wide logo is held to 5 cm wide (and so is a little lower)."""
    from PIL import Image
    with Image.open(path) as im:
        w, h = im.size
    if not h:
        return None, None
    wcm = LOGO_H_CM * w / h
    if wcm > LOGO_MAX_W_CM:
        return LOGO_MAX_W_CM, LOGO_MAX_W_CM * h / w
    return wcm, LOGO_H_CM


def has_header(path):
    """Whether a template already has its own header (text or a picture): then the program's is off by default."""
    try:
        import docx
        d = docx.Document(path)
        for sec in d.sections:
            h = sec.header
            if h.is_linked_to_previous and sec is not d.sections[0]:
                continue
            if any(p.text.strip() for p in h.paragraphs) or h._element.xpath(".//w:drawing") or \
                    any(c.text.strip() for t in h.tables for r in t.rows for c in r.cells):
                return True
    except Exception:
        return False
    return False


def apply_header(doc):
    """The agency's header on every page: logo on the left, name, address and contacts on the right."""
    from docx.shared import Pt, Cm, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.enum.text import WD_BREAK
    s = core.get_settings()
    c = s.get("company") or {}
    logo = logo_path(s)
    lines = [x for x in (c.get("hq") or c.get("address"),
                         " | ".join(x for x in (("Tel. " + c["phone"]) if c.get("phone") else "", c.get("email") or "") if x),
                         " | ".join(x for x in (c.get("website") or "", ("AMI " + c["ami"]) if c.get("ami") else "") if x)) if x]
    for sec in doc.sections:
        h = sec.header
        h.is_linked_to_previous = False
        for p in list(h.paragraphs):
            p._element.getparent().remove(p._element)
        for t in list(h.tables):
            t._element.getparent().remove(t._element)
        width = sec.page_width - sec.left_margin - sec.right_margin
        tbl = h.add_table(rows=1, cols=2, width=width)
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        tbl.autofit = False
        left, right = tbl.rows[0].cells
        left.width, right.width = int(width * 0.45), int(width * 0.55)
        if os.path.exists(logo):
            wcm, hcm = logo_size_cm(logo)
            if wcm:
                left.paragraphs[0].add_run().add_picture(logo, width=Cm(wcm), height=Cm(hcm))
        elif c.get("name"):
            r = left.paragraphs[0].add_run(c["name"])
            r.bold = True
            r.font.size = Pt(12)
        p = right.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        r = p.add_run(c.get("name") or "")
        r.bold = True
        r.font.size = Pt(9.5)
        for ln in lines:
            r.add_break(WD_BREAK.LINE)
            r = p.add_run(ln)
            r.font.size = Pt(8)
            r.font.color.rgb = RGBColor(0x4D, 0x4D, 0x4D)
        h.add_paragraph()        # a little room between the header and the text
        sec.header_distance = Cm(1.0)


KEEP_WHOLE_CHARS = 1800      # about half a page: a clause up to this moves whole to the next page rather than split


def keep_clauses(doc):
    """Word's own rules, written into the file, so a clause is never cut in a bad place whatever is typed in it:
    its heading always goes with its text; a short or medium clause stays whole on one page; a long one may break only
    between its paragraphs, and never leaves one or two lines alone. Word applies them each time it lays out the pages."""
    groups, cur = [], None
    for p in doc.paragraphs:
        if _is_heading(p):
            if cur is None or cur["body"]:
                cur = {"head": [], "body": []}
                groups.append(cur)
            cur["head"].append(p)
        elif cur is not None and p.text.strip():
            cur["body"].append(p)
    for g in groups:
        if not g["body"]:
            continue
        for h in g["head"]:
            h.paragraph_format.keep_with_next = True
            h.paragraph_format.keep_together = True
        size = sum(len(p.text) for p in g["body"])
        whole = size <= KEEP_WHOLE_CHARS
        for i, p in enumerate(g["body"]):
            pf = p.paragraph_format
            pf.widow_control = True
            if len(p.text) < 700:
                pf.keep_together = True
            last = i == len(g["body"]) - 1
            short_link = len(p.text.strip()) < 12          # "OU", "e": always with what follows
            if not last and (whole or short_link or i == 0 and len(p.text) < 250):
                pf.keep_with_next = True


def fill(path, fields, values, out_path, bold=False, header=False, keep=True):
    """Writes a copy of the template with every known value in its blank. Unknown blanks stay as they were."""
    import docx
    doc = docx.Document(path)
    byid = {f["id"]: f for f in fields}
    n = 0
    for p in _paragraphs(doc):
        t = p.text
        reps = []
        for m in BLANK.finditer(t):
            n += 1
            f = byid.get(f"f{n}")
            if not f:
                continue
            val = values.get(f["id"])
            if val is None:
                val = values.get(f["source"]) if f["source"] not in ("manual", "check.manual") else None
            if f["kind"] == "check":
                if val is True or str(val).lower() in ("1", "true", "x", "sim"):
                    reps.append((m.start(), m.end(), "☒"))
            elif val not in (None, ""):
                reps.append((m.start(), m.end(), fit(val, t[m.end():])))
        # the run text must match the paragraph text (no fields or hyperlinks in between); checked once,
        # before any change, since each replacement changes the length
        if reps and p.runs and sum(len(r.text) for r in p.runs) == len(t):
            for a, b, new in reversed(reps):
                _replace_span(p, a, b, new, bold=bold)
    if header:
        apply_header(doc)
    if keep:
        keep_clauses(doc)
    doc.save(out_path)
    return out_path


# ---------------------------------------------------------------- preview (HTML)
def _esc(x):
    return x.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def preview_html(path, fields, values, highlight=True):
    """The document as HTML with the values in place: filled blanks marked, empty ones visible, for the live preview."""
    import docx
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    doc = docx.Document(path)
    byid = {f["id"]: f for f in fields}
    html, n = [], 0
    align = {WD_ALIGN_PARAGRAPH.CENTER: "center", WD_ALIGN_PARAGRAPH.RIGHT: "right", WD_ALIGN_PARAGRAPH.JUSTIFY: "justify"}
    for p in _paragraphs(doc):
        chars = []
        for r in p.runs:
            fmt = (bool(r.bold), bool(r.italic), bool(r.underline))
            chars += [(ch, fmt) for ch in r.text]
        t = "".join(c for c, _ in chars)
        if len(t) != len(p.text):
            chars = [(ch, (False, False, False)) for ch in p.text]
            t = p.text
        out, pos = [], 0

        def span(a, b):
            seg, cur, buf = [], None, ""
            for ch, f in chars[a:b]:
                if f != cur and buf:
                    seg.append((buf, cur))
                    buf = ""
                cur = f
                buf += ch
            if buf:
                seg.append((buf, cur))
            o = ""
            for txt, f in seg:
                x = _esc(txt)
                if f and f[0]:
                    x = f"<b>{x}</b>"
                if f and f[1]:
                    x = f"<i>{x}</i>"
                if f and f[2]:
                    x = f"<u>{x}</u>"
                o += x
            return o
        for m in BLANK.finditer(t):
            n += 1
            out.append(span(pos, m.start()))
            f = byid.get(f"f{n}")
            fid = f"f{n}"
            val = values.get(fid)
            if f and val is None and f["source"] not in ("manual", "check.manual"):
                val = values.get(f["source"])
            if f and f["kind"] == "check":
                on = val is True or str(val).lower() in ("1", "true", "x", "sim")
                out.append(f'<span class="cbx {"on" if on else ""}" data-f="{fid}">{"☒" if on else "☐"}</span>')
            elif val not in (None, ""):
                val = fit(val, t[m.end():])
                out.append(f'<mark data-f="{fid}">{_esc(val)}</mark>' if highlight else _esc(val))
            elif not highlight:
                out.append(_esc(m.group(0)))  # plain view of a document: the page as it is
            else:
                out.append(f'<span class="blank" data-f="{fid}">{_esc(m.group(0))}</span>')
            pos = m.end()
        out.append(span(pos, len(t)))
        body = "".join(out).strip() or "&nbsp;"
        cls = "h" if _is_heading(p) else ""
        st = f' style="text-align:{align[p.alignment]}"' if p.alignment in align else ""
        html.append(f'<p class="{cls}"{st}>{body}</p>')
    return "\n".join(html)


def text_lines(path, limit=80):
    """Plain lines of a Word file, for a picture of its first page in lists."""
    import docx
    doc = docx.Document(path)
    out = []
    for p in _paragraphs(doc):
        out.append(p.text)
        if len(out) >= limit:
            break
    return out


# ---------------------------------------------------------------- the list of templates (in Settings)
BIZ_OF_TYPE = {"contrato_arrendamento": ["rent"], "caucao": ["rent"], "cpcv": ["sale", "buy"], "sinal": ["sale", "buy", "transfer"],
               "escritura": ["sale", "buy"], "contrato_trespasse": ["transfer"], "promessa_trespasse": ["transfer"],
               "comunicacao_senhorio": ["transfer"], "ficha_angariacao": ["sale", "rent", "transfer"]}


def default_biz(doc_type):
    """The kinds of process a template is for, from what it is: a lease only in rentals. Empty: every kind."""
    return list(BIZ_OF_TYPE.get(doc_type, []))


def list_templates(s=None):
    s = s or core.get_settings()
    out = s.get("templates") or []
    for t in out:                              # V3.2 templates: the kinds come from what they are
        if not isinstance(t.get("biz"), list):
            t["biz"] = default_biz(t.get("doc_type"))
        t.setdefault("bold", True)             # V3.4: filled data in bold; the agency's header unless the model has its own
        if "header" not in t:
            try:
                t["header"] = not has_header(template_path(t, s))
            except Exception:
                t["header"] = False
    return out


def get_template(tid, s=None):
    return next((t for t in list_templates(s) if t.get("id") == tid), None)


def template_path(t, s=None):
    return os.path.join(templates_dir(s), t["file"])


def add_template(src_path, name, doc_type="prop_other", numbered=False):
    s = core.get_settings()
    base = re.sub(r"[^a-z0-9]+", "_", core.plain(name)).strip("_")[:30] or "modelo"
    ids = {t["id"] for t in list_templates(s)}
    tid, k = base, 2
    while tid in ids:
        tid, k = f"{base}_{k}", k + 1
    dest = os.path.join(templates_dir(s), tid + ".docx")
    shutil.copyfile(src_path, dest)
    fields = analyse(dest)
    t = {"id": tid, "name": name.strip()[:80] or tid, "file": tid + ".docx", "doc_type": doc_type if doc_type in core.PROP_TYPE_KEYS else "prop_other",
         "numbered": bool(numbered or any(f["source"] == "contract.number" for f in fields)), "fields": fields,
         "added": date.today().isoformat(), "checked": False, "biz": default_biz(doc_type)}
    s["templates"] = list_templates(s) + [t]
    core.save_settings(s)
    return t


def save_template(t_new):
    s = core.get_settings()
    out = []
    for t in list_templates(s):
        if t["id"] == t_new.get("id"):
            byid = {f["id"]: f for f in t_new.get("fields") or []}
            for f in t["fields"]:
                g = byid.get(f["id"])
                if g:
                    if g.get("source") in SOURCES or str(g.get("source", "")).startswith("check."):
                        f["source"] = g["source"]
                    if g.get("label"):
                        f["label"] = str(g["label"])[:80]
            t["name"] = str(t_new.get("name") or t["name"])[:80]
            if t_new.get("doc_type") in core.PROP_TYPE_KEYS:
                t["doc_type"] = t_new["doc_type"]
            t["numbered"] = bool(t_new.get("numbered", t.get("numbered")))
            for k in ("bold", "header", "keep"):
                if k in t_new:
                    t[k] = bool(t_new[k])
            if isinstance(t_new.get("biz"), list):
                t["biz"] = [b for b in core.BUSINESSES if b in t_new["biz"]]
            t["checked"] = True
        out.append(t)
    s["templates"] = out
    core.save_settings(s)
    return get_template(t_new.get("id"), s)


def remove_template(tid):
    s = core.get_settings()
    t = get_template(tid, s)
    s["templates"] = [x for x in list_templates(s) if x["id"] != tid]
    core.save_settings(s)
    if t:
        try:
            os.replace(template_path(t, s), os.path.join(templates_dir(s), "_removed_" + t["file"]))
        except OSError:
            pass


# ---------------------------------------------------------------- the register of contracts
def next_number(con, tid):
    y = date.today().year
    r = con.execute("SELECT MAX(number) FROM contracts WHERE template_id=? AND year=?", (tid, y)).fetchone()
    return (r[0] or 0) + 1, y


def free_dir(s=None):
    """Where contracts made without a process are kept: Contratos/<year> in the archive."""
    s = s or core.get_settings()
    word = {"pt": "Contratos", "es": "Contratos", "fr": "Contrats"}.get(s.get("folder_lang") or s.get("lang") or "pt", "Contracts")
    return os.path.join(core.library(s), word, str(date.today().year))


def generate(tid, pid, values):
    """Makes the document: fills the template; with a process it is filed in the process, without one it goes to
    Contratos/<year>; either way it is numbered (when the template is) and recorded."""
    s = core.get_settings()
    t = get_template(tid, s)
    if not t:
        raise ValueError("err_not_found")
    con = core.db(s)
    try:
        p = core.get_property(con, pid) if pid else None
        if pid and not p:
            raise ValueError("err_prop_missing")
        num, year = next_number(con, tid) if t.get("numbered") else (None, date.today().year)
    finally:
        con.close()
    if not p:
        return generate_free(t, num, year, values, s)
    vals = values_for(pid, fields=t.get("fields"), picked=(values or {}).get("_picked"))
    if num:
        vals["contract.number"] = f"{num:03d}/{year}"
        vals["contract.seq"], vals["contract.year"] = f"{num:03d}", str(year)
    vals.update({k: v for k, v in (values or {}).items() if k != "_picked"})
    derive(vals, values)
    tmpd = os.path.join(core.APP_DIR, "data", "tmp")
    os.makedirs(tmpd, exist_ok=True)
    out = core.unique_path(tmpd, core.clean_part(f"{t['name']}_{p['ref']}", "_"), ".docx")
    fill(template_path(t, s), t["fields"], vals, out, bold=t.get("bold", True), header=t.get("header", False), keep=t.get("keep", True))
    owner = vals.get("owner.name") or ""
    f = {"property_id": pid, "doc_type": t.get("doc_type") or "prop_other", "doc_date": date.today().isoformat(), "expires": "",
         "number": vals.get("contract.number") or "", "party_name": owner, "party_short": owner,
         "note": t["name"], "source": "template"}
    r = core.file_property_doc(out, f, force=True)
    con = core.db(s)
    try:
        con.execute("INSERT INTO contracts(template_id, template_name, number, year, property_id, doc_id, parties, created, user) VALUES(?,?,?,?,?,?,?,?,?)",
                    (tid, t["name"], num, year, pid, r["id"], " / ".join(x for x in (vals.get("owner.name"), vals.get("buyer.name")) if x),
                     core.now(), core.current_user(s)))
        core.plog(con, pid, "contract", {"name": t["name"], "number": vals.get("contract.number") or ""})
        con.commit()
    finally:
        con.close()
    if os.path.exists(out):
        os.remove(out)
    return dict(r, number=vals.get("contract.number") or "")


def generate_free(t, num, year, values, s):
    vals = values_for(None, fields=t.get("fields"), picked=(values or {}).get("_picked"))
    if num:
        vals["contract.number"] = f"{num:03d}/{year}"
        vals["contract.seq"], vals["contract.year"] = f"{num:03d}", str(year)
    vals.update({k: v for k, v in (values or {}).items() if k != "_picked"})
    derive(vals, values)
    folder = free_dir(s)
    os.makedirs(folder, exist_ok=True)
    who = vals.get("owner.name") or vals.get("buyer.name") or ""
    base = core.clean_part(" ".join(x for x in (t["name"][:60], vals.get("contract.number", "").replace("/", "-"), who[:40]) if x), s["replace_char"])
    out = core.unique_path(folder, base, ".docx")
    fill(template_path(t, s), t["fields"], vals, out, bold=t.get("bold", True), header=t.get("header", False), keep=t.get("keep", True))
    core.make_readonly(out)
    rel = os.path.relpath(out, core.library(s)).replace("\\", "/")
    con = core.db(s)
    try:
        cid = con.execute("INSERT INTO contracts(template_id, template_name, number, year, property_id, doc_id, parties, created, user, rel_path, title) "
                          "VALUES(?,?,?,?,?,?,?,?,?,?,?)",
                          (t["id"], t["name"], num, year, None, None, " / ".join(x for x in (vals.get("owner.name"), vals.get("buyer.name")) if x),
                           core.now(), core.current_user(s), rel, str(vals.get("property.address") or "")[:200])).lastrowid
        con.commit()
    finally:
        con.close()
    return {"contract_id": cid, "number": vals.get("contract.number") or "", "file": rel}


def contract_file(cid):
    """The Word file of a contract: in its process, or in Contratos when it has none."""
    s = core.get_settings()
    con = core.db(s)
    try:
        c = con.execute("SELECT * FROM contracts WHERE id=?", (cid,)).fetchone()
        if not c:
            return None
        if c["doc_id"]:
            d = con.execute("SELECT * FROM documents WHERE id=?", (c["doc_id"],)).fetchone()
            return core.doc_abs(s, dict(d)) if d else None
    finally:
        con.close()
    return os.path.join(core.library(s), c["rel_path"]) if c["rel_path"] else None


def link_contract(cid, pid):
    """A contract made without a process, given to one: filed in the process like one made there. The loose copy goes to
    _Removed (nothing is deleted); the record keeps its number."""
    s = core.get_settings()
    con = core.db(s)
    try:
        c = con.execute("SELECT * FROM contracts WHERE id=?", (cid,)).fetchone()
        p = core.get_property(con, pid)
    finally:
        con.close()
    if not c or not p:
        raise ValueError("err_not_found")
    if c["property_id"]:
        raise ValueError("err_contract_linked")
    src = os.path.join(core.library(s), c["rel_path"] or "")
    if not os.path.exists(src):
        raise ValueError("err_file_missing")
    t = get_template(c["template_id"], s) or {}
    tmpd = os.path.join(core.APP_DIR, "data", "tmp")
    os.makedirs(tmpd, exist_ok=True)
    tmp = core.unique_path(tmpd, os.path.splitext(os.path.basename(src))[0], ".docx")
    shutil.copyfile(src, tmp)
    core.make_writable(tmp)
    num = f"{c['number']:03d}/{c['year']}" if c["number"] else ""
    first = (c["parties"] or "").split(" / ")[0]
    f = {"property_id": pid, "doc_type": t.get("doc_type") or "prop_other", "doc_date": (c["created"] or "")[:10] or date.today().isoformat(),
         "expires": "", "number": num, "party_name": first, "party_short": first, "note": c["template_name"], "source": "template"}
    r = core.file_property_doc(tmp, f, force=True)
    rem = core.removed_dir(s)
    os.makedirs(rem, exist_ok=True)
    core.make_writable(src)
    shutil.move(src, core.unique_path(rem, os.path.splitext(os.path.basename(src))[0], ".docx"))
    con = core.db(s)
    try:
        con.execute("UPDATE contracts SET property_id=?, doc_id=?, rel_path='' WHERE id=?", (pid, r["id"], cid))
        core.plog(con, pid, "contract", {"name": c["template_name"], "number": num})
        con.commit()
    finally:
        con.close()
    return {"id": r["id"]}


def make_cmi_again():
    """Settings > Restore the official model: made again, even if it was deleted."""
    s = core.get_settings()
    s["cmi_done"] = False
    s["templates"] = [x for x in list_templates(s) if x.get("id") != CMI_ID]
    core.save_settings(s)
    t = make_cmi()
    if not t:
        raise ValueError("err_cmi")
    return t


def register(pid=None):
    con = core.db()
    try:
        q = ("SELECT c.*, p.ref, p.address, p.business FROM contracts c LEFT JOIN properties p ON p.id=c.property_id"
             + (" WHERE c.property_id=?" if pid else "") + " ORDER BY c.year DESC, c.id DESC")
        return core.rows(con.execute(q, (pid,) if pid else ()))
    finally:
        con.close()


def register_xlsx():
    from openpyxl import Workbook
    from openpyxl.styles import Font
    wb = Workbook()
    ws = wb.active
    ws.title = "Registo de contratos"
    ws.append(["N.º", "Ano", "Modelo", "Processo", "Morada", "Partes", "Data", "Utilizador"])
    for c in ws[1]:
        c.font = Font(bold=True)
    for r in register():
        ws.append([f"{r['number']:03d}/{r['year']}" if r.get("number") else "", r["year"], r["template_name"], r.get("ref") or "",
                   r.get("address") or "", r.get("parties") or "", (r.get("created") or "")[:10], r.get("user") or ""])
    for col, w in zip("ABCDEFGH", (10, 8, 34, 16, 34, 40, 12, 14)):
        ws.column_dimensions[col].width = w
    bio = io.BytesIO()
    wb.save(bio)
    return bio.getvalue()


# ---------------------------------------------------------------- the starter template
def make_starter():
    """A visit form written for this program (not a regulated document): the Contracts tab works from day one,
    and the user can change it in Word or delete it."""
    import docx
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.shared import Pt
    s = core.get_settings()
    if s.get("starter_done"):
        return None
    d = docx.Document()
    st = d.styles["Normal"]
    st.font.name = "Calibri"
    st.font.size = Pt(11)
    B = "________________"

    def para(text, bold=False, center=False, size=None):
        p = d.add_paragraph()
        r = p.add_run(text)
        r.bold = bold
        if size:
            r.font.size = Pt(size)
        if center:
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        return p
    para("FICHA DE VISITA", bold=True, center=True, size=16)
    para(f"Mediadora: {B}, licença AMI n.º {B}")
    para("1. Imóvel", bold=True)
    para(f"Referência {B}. Morada: {B}. Freguesia de {B}, concelho de {B}.")
    para(f"Artigo matricial {B}. Preço pedido: {B} euros.")
    para("2. Visitante", bold=True)
    para(f"Nome do visitante: {B}, NIF {B}, cartão de cidadão n.º {B}, telefone {B}, e-mail {B}.")
    para("3. Visita", bold=True)
    para(f"Data {B}, hora {B}. Acompanhado por {B}.")
    para("4. Declaração", bold=True)
    para("O visitante declara que visitou o imóvel acima identificado, que lhe foi apresentado pela mediadora, e que "
         "tomou conhecimento das suas características e do preço pedido.")
    para("5. Interesse", bold=True)
    para("☐ Muito interessado    ☐ Interessado    ☐ Sem interesse")
    para(f"Observações: {B}")
    para("6. Dados pessoais", bold=True)
    para("☐ Autorizo    ☐ Não autorizo que a mediadora guarde os meus dados para lhe apresentar outros imóveis.")
    para("")
    para(f"O visitante {B}                    A mediadora {B}")
    tmpd = os.path.join(core.APP_DIR, "data", "tmp")
    os.makedirs(tmpd, exist_ok=True)
    tmp = os.path.join(tmpd, "ficha_de_visita.docx")
    d.save(tmp)
    t = add_template(tmp, "Ficha de visita", "ficha_visita")
    os.remove(tmp)
    s = core.get_settings()
    s["starter_done"] = True
    for x in s.get("templates") or []:
        if x["id"] == t["id"]:
            x["checked"] = True
            # the starter is known: say what each blank is, in the order they appear
            plan = [("company.name", "Mediadora"), ("company.ami", "Licença AMI"), ("process.ref", "Referência"),
                    ("property.address", "Morada do imóvel"), ("property.parish", "Freguesia"), ("property.municipality", "Concelho"),
                    ("property.artigo", "Artigo matricial"), ("deal.price", "Preço pedido"),
                    ("manual", "Nome do visitante"), ("manual", "NIF do visitante"), ("manual", "Cartão de cidadão do visitante"),
                    ("manual", "Telefone do visitante"), ("manual", "E-mail do visitante"),
                    ("manual", "Data da visita"), ("manual", "Hora da visita"), ("company.manager", "Acompanhado por"),
                    ("check.manual", "Muito interessado"), ("check.manual", "Interessado"), ("check.manual", "Sem interesse"),
                    ("manual", "Observações"), ("check.manual", "Autorizo"), ("check.manual", "Não autorizo"),
                    ("manual", "Assinatura do visitante (deixar em branco)"), ("manual", "Assinatura da mediadora (deixar em branco)")]
            if len(plan) == len(x["fields"]):
                for f, (src, label) in zip(x["fields"], plan):
                    f["source"], f["label"] = src, label
    core.save_settings(s)
    return t


# ---------------------------------------------------------------- the official mediation contract (V3.3)
# Annex of Portaria n.º 228/2018, de 13 de agosto (Diário da República, 1.ª série, n.º 155), word for word.
# Official legal texts are not protected by copyright. The lines where a choice is marked with an X are boxes (☐) here,
# so the program can tick them; nothing else differs from the published model.
CMI_ID = "cmi_oficial"
CMI_NAME = "Contrato de mediação imobiliária (modelo oficial, Portaria 228/2018)"
CMI_PARAS = [
    ('title', 'Contrato de mediação imobiliária n.º___/_______'),
    ('body', 'Entre'),
    ('body', '__________________________________, com sede social na _____________________________________, com o capital social de _____________ Euros, e com o NIPC ___________________, matriculada na Conservatória do Registo Comercial de ______________________, sob o n.º __________________, detentora da licença AMI n.º _____________, emitida pelo Instituto dos Mercados Públicos, do Imobiliário e da Construção I. P. (IMPIC, I. P.), adiante designada como Mediadora,'),
    ('body', 'e'),
    ('body', '________________________________________ (nome do cliente pessoa singular ou coletiva), (estado civil) ______________, sob o regime de bens ___________________, com (cônjuge) ________________________________________, residente(s) na __________________________________, em _______________, portador(es) do(s) CC/BI n.os _______________ e ________________, e contribuinte(s) fiscal(is) n.os _______________ e _________________, aqui representada pelo seu sócio gerente/administrador/procurador/gestor de negócios com poderes para o ato, com domicílio profissional na sede da sua representada, adiante designado(s) como Segundo(s) Contratante(s) na qualidade de ________________________ (Proprietário; Senhorio; Trespassante; Outro), é celebrado o presente Contrato de Mediação Imobiliária que se rege pelas seguintes cláusulas:'),
    ('clause', 'Cláusula 1.ª'),
    ('ctitle', 'Identificação do Imóvel'),
    ('body', 'O Segundo Contratante é proprietário e legítimo possuidor da fração autónoma/prédio (rústico/urbano)/estabelecimento comercial, destinado(a) a ___________________, sendo constituído por ____ divisões assoalhadas, com área total de ____ m², sito na (Rua, Avenida) ___________________________________, em _________________, (freguesia) _________________, (concelho) ___________________, descrito na Conservatória do Registo Predial de ________________, sob a ficha n.º _____, com licença de construção/utilização n.º ____, emitida pela Câmara Municipal de __________________, em ___/___/_____ e inscrito na matriz predial (urbana/rústica) com o artigo n.º _________ da freguesia de ____________________.'),
    ('clause', 'Cláusula 2.ª'),
    ('ctitle', 'Identificação do Negócio'),
    ('body', '1 — A Mediadora obriga-se a diligenciar no sentido de conseguir interessado na ☐ Compra ☐ Trespasse ☐ Arrendamento ___________________, pelo preço de _______________ Euros (____________________________________), desenvolvendo para o efeito ações de promoção e recolha de informações sobre os negócios pretendidos e características dos respetivos imóveis.'),
    ('body', '2 — Qualquer alteração ao preço fixado no número anterior deverá ser comunicada de imediato e por escrito à Mediadora.'),
    ('clause', 'Cláusula 3.ª'),
    ('ctitle', 'Ónus e Encargos'),
    ('body', 'O imóvel encontra-se livre de quaisquer ónus ou encargos.'),
    ('or', 'OU'),
    ('body', 'O Segundo Contratante declara que sobre o imóvel descrito na cláusula 1.ª recaem os seguintes ónus e encargos (hipotecas e penhoras) ______________, pelo valor de ________________ Euros.'),
    ('clause', 'Cláusula 4.ª'),
    ('ctitle', 'Regime de Contratação'),
    ('body', '1 — O Segundo Contratante contrata a Mediadora em regime de ☐ não exclusividade/☐ exclusividade.'),
    ('body', '2 — O regime de exclusividade previsto no presente contrato implica que só a Mediadora contratada tem o direito de promover o negócio objeto do contrato de mediação imobiliária durante o respetivo período de vigência.'),
    ('clause', 'Cláusula 5.ª'),
    ('ctitle', 'Remuneração'),
    ('body', '1 — A remuneração só será devida se a Mediadora conseguir interessado que concretize o negócio visado pelo presente contrato, nos termos e com as exceções previstas no artigo 19.º da Lei n.º 15/2013, de 8 de fevereiro.'),
    ('body', '2 — O Segundo Contratante obriga-se a pagar à Mediadora a título de remuneração:'),
    ('body', '☐ A quantia de ____% calculada sobre o preço pelo qual o negócio é efetivamente concretizado, acrescida de IVA à taxa legal de ____%.'),
    ('or', 'OU'),
    ('body', '☐ A quantia de _________________ Euros (_________________________________), acrescida do IVA à taxa legal de ____%.'),
    ('body', '3 — O pagamento da remuneração apenas será efetuado nas seguintes condições:'),
    ('body', '☐ O total da remuneração aquando da celebração da escritura ou conclusão do negócio visado.'),
    ('or', 'OU'),
    ('body', '☐ ___ % após a celebração do contrato-promessa e o remanescente ____% na celebração da escritura ou conclusão do negócio.'),
    ('or', 'OU'),
    ('body', '☐ O total da remuneração aquando da celebração do contrato-promessa.'),
    ('clause', 'Cláusula 6.ª'),
    ('ctitle', 'Obtenção de Documentos'),
    ('body', '1 — No âmbito do presente contrato, a Mediadora, na qualidade de mandatária sem representação, obriga-se a prestar os serviços conducentes à obtenção da documentação necessária à concretização do(s) negócio(s) visado(s) pela mediação.'),
    ('body', '2 — Pela prestação de serviços previstos no número anterior:'),
    ('body', 'a) O segundo contratante pagará a quantia de ______________ (__________), acrescida de IVA à taxa legal de ____%.'),
    ('or', 'OU'),
    ('body', 'b) A remuneração pelos serviços referidos no número anterior considera-se incluída no montante acordado na cláusula 5.ª e só será devida nos termos aí descritos.'),
    ('body', '3 — Sem prejuízo do disposto no n.º 2, a Mediadora mantém, sempre, o direito ao reembolso das despesas efetuadas com a obtenção da documentação.'),
    ('note', '(Esta cláusula é facultativa e só deverá ser preenchida se as partes assim o pretenderem e acordarem.)'),
    ('clause', 'Cláusula 7.ª'),
    ('ctitle', 'Garantias da Atividade de Mediação'),
    ('body', 'Para garantia da responsabilidade emergente da sua atividade profissional, a Mediadora celebrou um contrato de seguro obrigatório de responsabilidade civil no valor de ________________________ Euros, apólice n.º ___________________, através da seguradora _______________________________________.'),
    ('clause', 'Cláusula 8.ª'),
    ('ctitle', 'Prazo de Duração do Contrato'),
    ('body', 'O presente contrato tem uma validade de ____ (dias/meses) contados a partir da data da sua celebração renovando-se automaticamente por iguais e sucessivos períodos de tempo, caso não seja denunciado por qualquer das partes contratantes através de carta registada com aviso de receção ou outro meio equivalente, com a antecedência mínima de 10 dias em relação ao seu termo.'),
    ('clause', 'Cláusula 9.ª'),
    ('ctitle', 'Dever de Colaboração e Obrigações do Segundo Contratante'),
    ('body', '1 — O Segundo Contratante colaborará com a Mediadora na entrega de todos os elementos julgados necessários e úteis no prazo de _______ dias, a contar da data de assinatura do presente contrato.'),
    ('body', '2 — O Segundo Contratante declara e garante que, no âmbito das disposições legais aplicáveis de natureza preventiva e repressiva de combate ao branqueamento de capitais e ao financiamento do terrorismo, e em relação a todos os atos e operações abrangidas pelo presente contrato, se obriga a cooperar na disponibilização de informação relevante à Mediadora, designadamente sobre a identidade das partes contratantes, do objeto do negócio imobiliário e dos meios de pagamento das transações imobiliárias.'),
    ('body', '3 — O Segundo Contratante obriga-se ainda a cumprir todas as disposições legais e regulamentares decorrentes do Sistema de Certificação Energética, designadamente a obrigação de providenciar, nos termos e prazos devidos, pela emissão do respetivo Certificado Energético em relação ao imóvel objeto do presente contrato (se aplicável).'),
    ('body', '4 — O Segundo Contratante obriga-se, também, a dar cumprimento às regras referentes à Ficha Técnica da Habitação, nos termos do disposto no Decreto-Lei n.º 68/2004, de 25 de março, nos termos e prazos devidos (se aplicável).'),
    ('clause', 'Cláusula 10.ª'),
    ('ctitle', 'Angariador Imobiliário'),
    ('body', 'Na preparação do presente contrato de mediação imobiliária colaborou o angariador imobiliário (nome) ________________________________________, portador do Cartão de Cidadão/Bilhete de Identidade n.º __________ e/ou Contribuinte Fiscal n.º__________.'),
    ('clause', 'Cláusula 11.ª'),
    ('ctitle', 'Foro Competente'),
    ('body', 'Para dirimir quaisquer litígios emergentes da execução do presente contrato, as partes acordam entre si estabelecer como competente o Foro da Comarca de __________________, com a expressa renúncia a qualquer outro.'),
    ('note', '(Esta cláusula é facultativa e só deverá ser preenchida se as partes assim o pretenderem e acordarem.)'),
    ('clause', 'Cláusula 12.ª'),
    ('ctitle', 'Resolução Alternativa de Litígios'),
    ('body', '1 — Nos termos do disposto no artigo 18.º da Lei n.º 144/2015, de 8 de setembro, na redação atual, em caso de litígio ou insatisfação com o serviço prestado poderá o Segundo Contratante recorrer ao Centro de resolução alternativa de litígios de consumo________________________ com o sítio eletrónico na Internet ________________, de que a Mediadora é aderente.'),
    ('body', '2 — O disposto no número anterior não priva o consumidor do direito que lhe assiste de submeter o litígio a apreciação e decisão de um tribunal judicial.'),
    ('note', '(Esta cláusula só deverá ser preenchida se a empresa de mediação imobiliária for aderente de alguma entidade de resolução alternativa de litígios de consumo, ao abrigo do disposto na Lei n.º 144/2015, de 8 de setembro, na redação atual.)'),
    ('clause', 'Cláusula 13.ª'),
    ('ctitle', 'Limites aos pagamentos em numerário'),
    ('body', 'Os intervenientes no presente contrato abstêm-se de celebrar ou de algum modo participar em quaisquer negócios de que, no âmbito da sua atividade profissional, resulte a violação dos limites à utilização de numerário, previstos no artigo 63.º-E da Lei Geral Tributária, aprovada pelo Decreto-Lei n.º 398/98, de 17 de dezembro, aditado pela Lei n.º 92/2017, de 22 de agosto, e de acordo com o artigo 10.º da Lei n.º 83/2017, de 18 de agosto.'),
    ('clause', 'Cláusula 14.ª'),
    ('ctitle', 'Proteção de Dados Pessoais'),
    ('body', '1 — Em cumprimento do disposto no Regulamento (EU) 2016/679 do Parlamento Europeu e do Conselho, de 27 de abril (RGPD), e demais legislação aplicável, no que diz respeito ao tratamento de dados pessoais e à livre circulação desses dados, o Segundo Contratante ☐ autoriza/☐ não autoriza que os seus dados pessoais recolhidos, transmitidos ou processados informaticamente pela Mediadora sejam incorporados na sua base de dados. Estes dados destinam-se a processamentos administrativos, estatísticos e de apresentação/divulgação de produtos e serviços comercializados.'),
    ('body', '2 — A Mediadora compromete-se a, designadamente, não copiar, reproduzir, adaptar, modificar, alterar, apagar, destruir, divulgar ou por qualquer outra forma colocar à disposição de terceiros os dados pessoais do Segundo Contratante a que tenha tido acesso no âmbito do presente contrato, sem que para tal tenha sido expressamente autorizada, comprometendo-se a utilizá-los exclusivamente para as finalidades referidas.'),
    ('body', '3 — Mais se declara que, nos termos e para os efeitos previstos nos artigos 12.º a 23.º do RGPD, a Mediadora informou o Segundo Contratante e este tomou conhecimento dos direitos que lhe assistem relativamente aos seus dados pessoais.'),
    ('body', 'Depois de lido e ratificado, as partes comprometem-se a cumprir este contrato segundo os ditames da boa-fé, e vão assinar.'),
    ('body', 'Feito em duplicado, destinando-se um exemplar a cada uma das partes intervenientes.'),
    ('body', '____________________, _____ de ________________ de _____.'),
    ('sign', 'A Mediadora O Segundo Contratante')
]


def make_cmi():
    """Writes the official model as a Word file and adds it to the templates, once. Its blanks are mapped to the data
    of the program; the ones only the people signing know stay to be filled in."""
    import docx
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.shared import Pt, Cm
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
    s = core.get_settings()
    if s.get("cmi_done") or get_template(CMI_ID, s):
        return None
    d = docx.Document()
    sec = d.sections[0]
    sec.top_margin = sec.bottom_margin = Cm(2)
    sec.left_margin = sec.right_margin = Cm(2.2)
    st = d.styles["Normal"]
    st.font.name = "Calibri"
    st.font.size = Pt(10.5)
    st.paragraph_format.space_after = Pt(4)
    st.paragraph_format.line_spacing = 1.0
    for kind, text in CMI_PARAS:
        if kind == "sign":
            t = d.add_table(rows=1, cols=2)
            for cell, who in zip(t.rows[0].cells, ("A Mediadora", "O Segundo Contratante")):
                cell.paragraphs[0].add_run("\n\n")
                p = cell.add_paragraph(who)
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                pPr = p._p.get_or_add_pPr()
                bdr = OxmlElement("w:pBdr")
                top = OxmlElement("w:top")
                for k, v in (("w:val", "single"), ("w:sz", "4"), ("w:space", "4"), ("w:color", "000000")):
                    top.set(qn(k), v)
                bdr.append(top)
                pPr.append(bdr)
            continue
        p = d.add_paragraph()
        r = p.add_run(text)
        if kind == "title":
            r.bold = True
            r.font.size = Pt(13)
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_after = Pt(12)
        elif kind in ("clause", "ctitle"):
            r.bold = True
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Pt(8 if kind == "clause" else 0)
            p.paragraph_format.space_after = Pt(0 if kind == "clause" else 4)
            p.paragraph_format.keep_with_next = True
        elif kind == "note":
            r.italic = True
            r.font.size = Pt(9.5)
        else:
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    tmpd = os.path.join(core.APP_DIR, "data", "tmp")
    os.makedirs(tmpd, exist_ok=True)
    tmp = os.path.join(tmpd, "cmi_oficial.docx")
    d.save(tmp)
    fields = analyse(tmp)
    dest = os.path.join(templates_dir(s), CMI_ID + ".docx")
    shutil.copyfile(tmp, dest)
    os.remove(tmp)
    plan = cmi_plan(fields)
    for f, (src, label) in zip(fields, plan):
        f["source"] = src
        if label:
            f["label"] = label
    t = {"id": CMI_ID, "name": CMI_NAME, "file": CMI_ID + ".docx", "doc_type": "contrato_mediacao", "numbered": True,
         "fields": fields, "added": date.today().isoformat(), "checked": True, "biz": ["sale", "rent", "transfer"], "official": True, "bold": True, "header": True}
    s = core.get_settings()
    s["templates"] = [t] + [x for x in list_templates(s) if x.get("id") != CMI_ID]
    s["cmi_done"] = True
    core.save_settings(s)
    return t


def cmi_plan(fields):
    """What each blank of the official model is, in order. If the count ever differs, the guesses stay."""
    M = "manual"
    plan = [("contract.seq", "N.º do contrato"), ("contract.year", "Ano do contrato"),
            ("company.name", ""), ("company.hq", ""), ("company.capital", ""), ("company.nipc", ""), ("company.registry", ""),
            ("company.registry_no", ""), ("company.ami", ""),
            ("owner.name", ""), ("owner.marital", ""), ("owner.regime", ""), ("owner.spouse", ""), ("owner.address", ""),
            (M, "Localidade da residência"), ("owner.id_number", ""), (M, "CC/BI do cônjuge"), ("owner.tax", ""), (M, "NIF do cônjuge"),
            ("owner.role_word", ""),
            (M, "Destinado a (habitação, comércio...)"), ("property.rooms", ""), ("property.area", ""), ("property.address", ""),
            ("property.place", ""), ("property.parish", ""), ("property.municipality", ""), ("property.registry_office", ""),
            ("property.descricao", ""), ("property.license", ""), ("property.municipality", "Câmara Municipal da licença"),
            (M, "Licença: dia"), (M, "Licença: mês"), (M, "Licença: ano"), ("property.artigo", ""), ("property.parish", "Freguesia da matriz"),
            ("check.sale", "Compra"), ("check.trespasse", "Trespasse"), ("check.rent", "Arrendamento"),
            (M, "Outro negócio (se não for nenhum dos três)"), ("deal.price", ""), ("deal.price_words", ""),
            (M, "Ónus e encargos (hipotecas, penhoras), se houver"), (M, "Valor dos ónus (euros)"),
            ("check.nonexclusive", "Não exclusividade"), ("check.exclusive", "Exclusividade"),
            ("check.comm_pct", "Remuneração em percentagem"), ("deal.commission_pct", ""), ("deal.vat_pct", ""),
            ("check.comm_fixed", "Remuneração em valor fixo"), ("deal.commission_amount", ""), ("deal.commission_words", ""), ("deal.vat_fixed", ""),
            ("check.manual", "Pagamento: total na escritura ou conclusão"), ("check.manual", "Pagamento: parte no contrato-promessa"),
            (M, "% no contrato-promessa"), (M, "% na escritura"), ("check.manual", "Pagamento: total no contrato-promessa"),
            (M, "Obtenção de documentos: valor (facultativo)"), (M, "Obtenção de documentos: por extenso"), (M, "Obtenção de documentos: IVA %"),
            ("company.insured_amount", ""), ("company.policy", ""), ("company.insurer", ""),
            ("deal.duration", "Validade do contrato (escreva também dias ou meses)"), (M, "Prazo para entregar os elementos (dias)"),
            ("company.agent", ""), (M, "CC/BI do angariador"), (M, "NIF do angariador"), (M, "Foro da comarca (facultativo)"),
            ("company.ral", ""), ("company.ral_site", ""),
            ("check.consent_yes", "Autoriza os dados"), ("check.consent_no", "Não autoriza os dados"),
            ("contract.place", ""), ("contract.day", ""), ("contract.month", ""), ("contract.year", "")]
    if len(plan) != len(fields):
        print("CMI: the model has", len(fields), "blanks, the plan", len(plan), flush=True)
        return [(f["source"], "") for f in fields]
    return plan
