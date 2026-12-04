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
        return True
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
           "process.ref", "contract.number", "contract.date", "contract.place", "manual"]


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
            who = next((x for x in ppl if str(x.get("id")) == str(pick)), who)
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
        v["check.sale"] = base in ("sale", "buy")
        v["check.rent"] = base == "rent"
        v["check.trespasse"] = base == "transfer"
    v["contract.date"] = fmt_date(date.today().isoformat(), long=True)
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
def _replace_span(p, start, end, new):
    """Replaces characters start..end of the paragraph text, keeping the format of the run where the span starts."""
    pos = 0
    first = True
    for r in p.runs:
        t = r.text
        a, b = pos, pos + len(t)
        pos = b
        if b <= start or a >= end:
            continue
        s0, e0 = max(start, a) - a, min(end, b) - a
        if first:
            r.text = t[:s0] + new + t[e0:]
            first = False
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


def fill(path, fields, values, out_path):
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
                _replace_span(p, a, b, new)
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


def generate(tid, pid, values):
    """Makes the document for a process: fills the template, files the Word file in the process, records it."""
    s = core.get_settings()
    t = get_template(tid, s)
    if not t:
        raise ValueError("err_not_found")
    con = core.db(s)
    try:
        p = core.get_property(con, pid)
        if not p:
            raise ValueError("err_prop_missing")
        num, year = next_number(con, tid) if t.get("numbered") else (None, date.today().year)
    finally:
        con.close()
    vals = values_for(pid, fields=t.get("fields"), picked=(values or {}).get("_picked"))
    if num:
        vals["contract.number"] = f"{num:03d}/{year}"
    vals.update({k: v for k, v in (values or {}).items() if k != "_picked"})
    tmpd = os.path.join(core.APP_DIR, "data", "tmp")
    os.makedirs(tmpd, exist_ok=True)
    out = core.unique_path(tmpd, core.clean_part(f"{t['name']}_{p['ref']}", "_"), ".docx")
    fill(template_path(t, s), t["fields"], vals, out)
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


def register(pid=None):
    con = core.db()
    try:
        q = ("SELECT c.*, p.ref, p.address FROM contracts c LEFT JOIN properties p ON p.id=c.property_id"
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
