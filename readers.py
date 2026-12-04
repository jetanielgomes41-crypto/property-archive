"""Reads invoice data out of a PDF or image.

Order of trust:
1. Portuguese AT QR code (Portaria 195/2020): NIFs, date, number, ATCUD, VAT, total.
   Spanish VeriFactu and TicketBAI QR codes: issuer NIF, number, date, total.
2. Factur-X / ZUGFeRD / XRechnung XML embedded in the PDF.
3. Swiss QR-bill (creditor, amount, currency, Swico billing info with invoice number, date and UID).
4. EPC / GiroCode QR (SEPA transfer: beneficiary, amount).
5. Text of the PDF (guesses that must be checked).
Scans without text and without a QR code are not read: the fields are filled by hand.
"""
import io
import os
import re
import threading
import xml.etree.ElementTree as ET
from datetime import date
from decimal import Decimal, InvalidOperation


def _d(v):
    try:
        return str(Decimal(str(v).replace(",", ".")).quantize(Decimal("0.01")))
    except (InvalidOperation, ValueError):
        return ""


# ---------------------------------------------------------------- QR codes

def qr_texts_from_images(images):
    try:
        import zxingcpp
    except ImportError:
        return []
    out = []
    for im in images:
        for scale in (1.0, 1.6):
            try:
                img = im if scale == 1.0 else im.resize((int(im.width * scale), int(im.height * scale)))
                found = zxingcpp.read_barcodes(img)
            except Exception:
                found = []
            texts = [b.text for b in found if getattr(b, "text", "")]
            for t in texts:
                if t not in out:
                    out.append(t)
            if texts:
                break
    return out


# PDFium is not thread-safe: two pages opened at the same time (the preview and the reader, or several
# preview pages) can fail at random. Every PDFium call in the program goes through this lock.
PDF_LOCK = threading.RLock()


def pdf_page_images(raw, max_pages=3, dpi=220):
    try:
        import pypdfium2 as pdfium
    except ImportError:
        return []
    imgs = []
    try:
        with PDF_LOCK:
            pdf = pdfium.PdfDocument(raw)
            try:
                n = len(pdf)
                idx = list(range(min(n, max_pages - 1)))
                if n - 1 not in idx:
                    idx.append(n - 1)            # the AT QR code is often on the last page
                for i in idx:
                    page = pdf[i]
                    bm = page.render(scale=dpi / 72)
                    imgs.append(bm.to_pil().convert("L"))     # convert makes its own copy
                    bm.close()
                    page.close()
            finally:
                pdf.close()
    except Exception:
        pass
    return imgs


def parse_at_qr(text):
    if not re.match(r"^A:\d{9}\*B:", text or ""):
        return None
    f = {}
    for part in text.split("*"):
        if ":" in part:
            k, v = part.split(":", 1)
            f[k] = v
    out = {"source": "at_qr", "issuer_tax": f.get("A", ""), "buyer_tax": f.get("B", ""), "buyer_country": f.get("C", ""),
           "doc_type": f.get("D", ""), "number": f.get("G", ""), "atcud": f.get("H", ""), "currency": "EUR"}
    if re.fullmatch(r"\d{8}", f.get("F", "")):
        out["doc_date"] = f"{f['F'][:4]}-{f['F'][4:6]}-{f['F'][6:]}"
    if f.get("O"):
        out["total"] = _d(f["O"])
    if f.get("N"):
        out["vat"] = _d(f["N"])
    if f.get("B") in ("999999990", "999999999"):
        out["buyer_tax"] = ""              # final consumer
    out["cancelled"] = f.get("E") == "A"
    return out


def _query(text):
    from urllib.parse import parse_qs, urlparse
    try:
        u = urlparse(text.strip())
    except ValueError:
        return None, {}
    return u, {k: v[0] for k, v in parse_qs(u.query).items() if v}


def parse_verifactu(text):
    """Spain, VeriFactu QR (Agencia Tributaria): issuer NIF, invoice number, date and total."""
    if "agenciatributaria" not in (text or "") or "nif=" not in text:
        return None
    _, q = _query(text)
    out = {"source": "es_qr", "issuer_tax": "ES" + q.get("nif", "").strip().upper(), "number": q.get("numserie", "").strip(), "currency": "EUR"}
    m = re.fullmatch(r"(\d{2})-(\d{2})-(\d{4})", q.get("fecha", "").strip())
    if m:
        out["doc_date"] = f"{m.group(3)}-{m.group(2)}-{m.group(1)}"
    if q.get("importe"):
        out["total"] = _d(q["importe"])
    return out


def parse_ticketbai(text):
    """Spain, Basque Country TicketBAI QR: issuer NIF and date from the TBAI code, series, number and total."""
    if "TBAI-" not in (text or ""):
        return None
    _, q = _query(text)
    m = re.match(r"TBAI-([0-9A-Z]{9})-(\d{2})(\d{2})(\d{2})-", q.get("id", ""))
    if not m:
        return None
    out = {"source": "es_qr", "issuer_tax": "ES" + m.group(1), "doc_date": f"20{m.group(4)}-{m.group(3)}-{m.group(2)}", "currency": "EUR"}
    num = " ".join(x for x in (q.get("s", "").strip(), q.get("nf", "").strip()) if x)
    if num:
        out["number"] = num
    if q.get("i"):
        out["total"] = _d(q["i"])
    return out


def parse_swiss_qr(text):
    lines = (text or "").replace("\r\n", "\n").replace("\r", "\n").split("\n")
    if len(lines) < 31 or lines[0] != "SPC":
        return None
    g = lambda i: lines[i].strip() if i < len(lines) else ""
    # 0 SPC, 3 IBAN, 5 creditor name, 18 amount, 19 currency, 27 ref type, 28 reference, 29 message, 30 EPD, 31 billing info
    out = {"source": "swiss_qr", "party_name": g(5), "issuer_iban": g(3), "currency": g(19) or "CHF",
           "reference": g(28), "message": g(29), "buyer_name": g(21)}
    out["total"] = _d(g(18)) if g(18) else ""
    billing = g(31)
    if billing.startswith("//S1/"):
        parts = billing[5:].split("/")
        vals = {}
        i = 0
        while i + 1 < len(parts):
            vals[parts[i]] = parts[i + 1].replace("\\/", "/")
            i += 2
        if vals.get("10"):
            out["number"] = vals["10"]
        d = vals.get("11", "")
        if re.fullmatch(r"\d{6}", d[:6]):
            out["doc_date"] = f"20{d[:2]}-{d[2:4]}-{d[4:6]}"
        if re.fullmatch(r"\d{9}", vals.get("30", "")):
            out["issuer_tax"] = "CHE" + vals["30"]
        if vals.get("32"):
            out["vat_rates"] = vals["32"]
    if not out.get("number") and out.get("message"):
        m = re.search(r"(?:facture|rechnung|invoice|fattura|nr\.?|n°|no\.?)\s*[:#]?\s*([A-Z0-9][A-Z0-9\-/.]{2,})", out["message"], re.I)
        if m:
            out["number"] = m.group(1)
    return out


def parse_epc_qr(text):
    lines = (text or "").replace("\r\n", "\n").split("\n")
    if len(lines) < 7 or lines[0] != "BCD" or lines[3] != "SCT":
        return None
    out = {"source": "epc_qr", "party_name": lines[5].strip(), "issuer_iban": lines[6].strip()}
    if len(lines) > 7 and lines[7].startswith("EUR"):
        out["total"] = _d(lines[7][3:])
        out["currency"] = "EUR"
    rest = " ".join(l for l in lines[9:12] if l.strip()) if len(lines) > 9 else ""
    m = re.search(r"([A-Z]{1,5}\s?\d{1,6}\s?[/\-]\s?\d{1,8}|[A-Z]{1,4}[\- ]?\d{3,})", rest)
    if m:
        out["number"] = m.group(1)
    return out


# ---------------------------------------------------------------- Factur-X / ZUGFeRD

def _local(tag):
    return tag.rsplit("}", 1)[-1]


def _find(el, path):
    cur = [el]
    for name in path.split("/"):
        nxt = []
        for c in cur:
            nxt += [x for x in c if _local(x.tag) == name]
        cur = nxt
        if not cur:
            return None
    return cur[0]


def _text(el, path):
    x = _find(el, path)
    return (x.text or "").strip() if x is not None and x.text else ""


def parse_cii(xml_bytes):
    try:
        root = ET.fromstring(xml_bytes)
    except ET.ParseError:
        return None
    if _local(root.tag) != "CrossIndustryInvoice":
        return parse_ubl(root)
    doc = _find(root, "ExchangedDocument")
    tr = _find(root, "SupplyChainTradeTransaction")
    if doc is None or tr is None:
        return None
    out = {"source": "facturx", "number": _text(doc, "ID")}
    d = _text(doc, "IssueDateTime/DateTimeString")
    if re.fullmatch(r"\d{8}", d):
        out["doc_date"] = f"{d[:4]}-{d[4:6]}-{d[6:]}"
    ag = _find(tr, "ApplicableHeaderTradeAgreement")
    if ag is not None:
        seller = _find(ag, "SellerTradeParty")
        buyer = _find(ag, "BuyerTradeParty")
        if seller is not None:
            out["party_name"] = _text(seller, "Name")
            for reg in [x for x in seller if _local(x.tag) == "SpecifiedTaxRegistration"]:
                v = _text(reg, "ID")
                if v:
                    out["issuer_tax"] = v
        if buyer is not None:
            out["buyer_name"] = _text(buyer, "Name")
            for reg in [x for x in buyer if _local(x.tag) == "SpecifiedTaxRegistration"]:
                v = _text(reg, "ID")
                if v:
                    out["buyer_tax"] = v
    st = _find(tr, "ApplicableHeaderTradeSettlement")
    if st is not None:
        out["currency"] = _text(st, "InvoiceCurrencyCode")
        summ = _find(st, "SpecifiedTradeSettlementHeaderMonetarySummation")
        if summ is not None:
            out["total"] = _d(_text(summ, "GrandTotalAmount") or _text(summ, "DuePayableAmount"))
            vat = _text(summ, "TaxTotalAmount")
            if vat:
                out["vat"] = _d(vat)
    return out


def parse_ubl(root):
    if _local(root.tag) not in ("Invoice", "CreditNote"):
        return None
    out = {"source": "facturx", "number": _text(root, "ID"), "currency": _text(root, "DocumentCurrencyCode")}
    d = _text(root, "IssueDate")
    if re.fullmatch(r"\d{4}-\d{2}-\d{2}", d):
        out["doc_date"] = d
    sp = _find(root, "AccountingSupplierParty/Party")
    if sp is not None:
        out["party_name"] = _text(sp, "PartyLegalEntity/RegistrationName") or _text(sp, "PartyName/Name")
        out["issuer_tax"] = _text(sp, "PartyTaxScheme/CompanyID")
    cp = _find(root, "AccountingCustomerParty/Party")
    if cp is not None:
        out["buyer_tax"] = _text(cp, "PartyTaxScheme/CompanyID")
    out["total"] = _d(_text(root, "LegalMonetaryTotal/PayableAmount"))
    vat = _text(root, "TaxTotal/TaxAmount")
    if vat:
        out["vat"] = _d(vat)
    return out


def embedded_xml(reader):
    try:
        att = reader.attachments
    except Exception:
        return None
    for name, contents in (att or {}).items():
        if name.lower().endswith(".xml") and contents:
            r = parse_cii(contents[0])
            if r and (r.get("number") or r.get("total")):
                return r
    return None


# ---------------------------------------------------------------- text

AMOUNT = r"(\d{1,3}(?:[ .\u202f']\d{3})*[.,]\d{2}|\d+[.,]\d{2})"


def to_amount(txt):
    t = re.sub(r"[ \u202f']", "", txt)
    if "," in t and "." in t:
        t = t.replace(".", "").replace(",", ".") if t.rfind(",") > t.rfind(".") else t.replace(",", "")
    else:
        t = t.replace(",", ".")
    return _d(t)


def parse_text(text):
    out = {"source": "text"}
    m = re.search(r"(?:fatura(?:-recibo)?|factura|facture|invoice|rechnung|recibo|receipt)\s*(?:n\.?\s?[°ºo]?|no\.?|nr\.?|#|number|número)?\s*[:\-]?\s*"
                  r"([A-Z]{1,6}\s?[A-Z0-9]{0,8}\s?/\s?\d{1,8}|[A-Z]{0,4}[\- ]?\d{3,}[\-/]?\d*)", text, re.I)
    if m:
        out["number"] = re.sub(r"\s+", " ", m.group(1)).strip()
    m = re.search(r"\b(\d{4})-(\d{2})-(\d{2})\b", text)
    if m:
        out["doc_date"] = f"{m.group(1)}-{m.group(2)}-{m.group(3)}"
    else:
        m = re.search(r"\b(\d{1,2})[/.\-](\d{1,2})[/.\-](\d{4})\b", text)
        if m and 1 <= int(m.group(2)) <= 12 and 1 <= int(m.group(1)) <= 31:
            out["doc_date"] = f"{m.group(3)}-{int(m.group(2)):02d}-{int(m.group(1)):02d}"
    for code in ("EUR", "CHF", "USD", "GBP"):
        if re.search(r"\b%s\b" % code, text):
            out["currency"] = code
            break
    else:
        if "€" in text:
            out["currency"] = "EUR"
    totals = []
    for line in text.splitlines():
        if re.search(r"total|montant|amount due|a pagar|importe|gesamt|to pay|à payer", line, re.I) and not re.search(
                r"sub\s?-?total|total (sem|sans|excl|net|s/)|base", line, re.I):
            amts = re.findall(AMOUNT, line)
            if amts:
                totals.append(to_amount(amts[-1]))
    totals = [t for t in totals if t]
    if totals:
        out["total"] = max(totals, key=lambda x: Decimal(x))
    taxes = []
    for m in re.finditer(r"(?:NIF|NIPC|N\.?\s?I\.?\s?F\.?|contribuinte|VAT(?:\s?(?:no|number|reg))?|TVA|UID|IDE|MWST)\s*(?:n\.?\s?[°ºo]?)?\s*[:.]?\s*"
                         r"((?:PT|CHE[\s\-]?)?[\d][\d\s.\-]{7,14}\d)", text, re.I):
        v = re.sub(r"[\s.]", "", m.group(1))
        if v not in taxes:
            taxes.append(v)
    if not taxes:
        for m in re.finditer(r"CHE[\s\-]?\d{3}[.\s]?\d{3}[.\s]?\d{3}", text):
            taxes.append(m.group(0))
    out["tax_candidates"] = taxes[:4]
    first = [l.strip() for l in text.splitlines() if len(l.strip()) > 3][:6]
    out["header_lines"] = first
    return out



# ---------------------------------------------------------------- property documents

def _plain(t):
    import unicodedata
    return "".join(c for c in unicodedata.normalize("NFKD", t or "") if not unicodedata.combining(c)).lower()


# Words that show what a property document is. Checked on the text without accents, in lower case.
# The title area (start of the text and the file name) counts three times as much as the rest.
PROP_SIGNS = [
    ("promessa_trespasse", r"contrato[\s-]*promessa de trespasse|promitentes?[\s-]*trespass"),
    ("contrato_trespasse", r"contrato de trespasse|\btrespassante\b|\btrespassario\b|trespasse do estabelecimento|trespasse do (seu )?estabelecimento comercial"),
    ("comunicacao_senhorio", r"comunicacao (ao|do) senhorio|notificacao (ao|do) senhorio|comunica(r|mos)? (o|que) trespasse"),
    ("licenca_atividade", r"licenca de (exploracao|atividade|funcionamento)|alvara sanitario|mera comunicacao previa|balcao do empreendedor"),
    ("contas_inventario", r"\binventario\b|\bbalancete\b|demonstracao de resultados|informacao empresarial simplificada"),
    ("cpcv", r"contrato[\s-]*promessa de compra e venda|promitentes?[\s-]*vendedor|promitentes?[\s-]*comprador|\bcpcv\b"),
    ("contrato_arrendamento", r"contrato de arrendamento|\bsenhorio\b|\barrendatario\b|\barrendamento urbano\b"),
    ("contrato_mediacao", r"contrato de mediacao imobiliaria|mediacao imobiliaria|\bami\s*n|regime exclusivo|\bmediadora?\b"),
    ("escritura", r"\bescrituras?\b|documento particular autenticado|titulo de compra e venda|casa pronta"),
    ("certidao_permanente", r"certidao permanente|registo predial|conservatoria do registo|descricao predial|predialonline|codigo de acesso"),
    ("caderneta", r"caderneta predial|artigo matricial|matriz predial|valor patrimonial|servico de financas"),
    ("certificado_energetico", r"certificado energetico|certificado de desempenho energetico|\badene\b|classe energetica|certificacao energetica|pre-certificado"),
    ("licenca_utilizacao", r"licenca de utilizacao|autorizacao de utilizacao|alvara de (licenca|autorizacao) de utilizacao|licenca de habitacao"),
    ("ficha_tecnica", r"ficha tecnica da habitacao|ficha tecnica de habitacao"),
    ("condominio", r"declaracao (de|do) condominio|dividas? ao condominio|administracao do condominio|encargos de condominio"),
    ("distrate", r"\bdistrate\b|cancelamento (de|da) hipoteca|extincao da hipoteca"),
    ("imi", r"imposto municipal sobre imoveis|nota de cobranca|\bimi\b|\baimi\b"),
    ("procuracao", r"\bprocuracao\b"),
    ("habilitacao", r"habilitacao de herdeiros"),
    ("ficha_visita", r"ficha de visita|declaracao de visita|visita ao imovel"),
    ("ficha_angariacao", r"ficha de angariacao|angariacao"),
    ("proposta", r"proposta de (compra|aquisicao|arrendamento)|\bproposta\b"),
    ("credito", r"relatorio de avaliacao|avaliacao bancaria|aprovacao de credito|credito (a|a) habitacao|credito habitacao|\bfin\b ficha de informacao"),
    ("sinal", r"\bsinal\b e principio de pagamento|comprovativo de sinal|a titulo de sinal"),
    ("plantas", r"\bplantas?\b|\balcados?\b|\bcortes?\b"),
    ("id_owner", r"cartao de cidadao|citizen card|\bpassaporte\b|bilhete de identidade|autorizacao de residencia"),
]
_DATE = r"(\d{1,2}[/.\-]\d{1,2}[/.\-]\d{4}|\d{4}-\d{2}-\d{2})"
_MONTHS_PT = {"janeiro": 1, "fevereiro": 2, "marco": 3, "abril": 4, "maio": 5, "junho": 6, "julho": 7, "agosto": 8,
              "setembro": 9, "outubro": 10, "novembro": 11, "dezembro": 12}


def _iso(txt):
    txt = txt.strip()
    m = re.fullmatch(r"(\d{4})-(\d{2})-(\d{2})", txt)
    if m:
        y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
    else:
        m = re.fullmatch(r"(\d{1,2})[/.\-](\d{1,2})[/.\-](\d{4})", txt)
        if not m:
            m2 = re.fullmatch(r"(\d{1,2}) ?de ?([a-z]+?) ?de ?(\d{4})", txt)
            if not m2 or m2.group(2) not in _MONTHS_PT:
                return ""
            d, mo, y = int(m2.group(1)), _MONTHS_PT[m2.group(2)], int(m2.group(3))
        else:
            d, mo, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
    try:
        return date(y, mo, d).isoformat()
    except ValueError:
        return ""


def _sq(pat):
    """The same pattern for text read from a scan with the spaces lost ("CADERNETAPREDIAL"): spaces become optional."""
    return pat.replace(r"\b", "").replace(r"\s*", "").replace(r"\s+", "").replace(r"[\s-]*", "-?").replace(" ", "")


def _find_date(pt, patterns, sq=False):
    for pat in patterns:
        full = pat + r"\s*[:\-]?\s*(?:a|em|de)?\s*" + r"(\d{1,2}[/.\-]\d{1,2}[/.\-]\d{4}|\d{4}-\d{2}-\d{2}|\d{1,2} de [a-z]+ de \d{4})"
        m = re.search(_sq(full) if sq else full, pt)
        if m:
            v = _iso(m.group(1))
            if v:
                return v
    return ""


def classify_property(text, filename="", ocr=False):
    """What kind of property document this is, with the dates and numbers that identify it.
    Returns {} when nothing points to a property document. Text read from a scan may have lost its spaces;
    then every pattern is used with optional spaces."""
    pt = _plain(text)
    sq = bool(ocr and pt.strip())
    if sq:
        pt = re.sub(r"\s+", "", pt)
    R = (lambda p: _sq(p)) if sq else (lambda p: p)
    fn = _plain(os.path.splitext(os.path.basename(filename or ""))[0]).replace("_", " ").replace("-", " ")
    head = fn + " " + pt[:900]
    scores = {}
    for key, pat in PROP_SIGNS:
        n = 3 * len(re.findall(pat, fn)) + 3 * len(re.findall(R(pat), pt[:900])) + len(re.findall(R(pat), pt[900:20000]))
        if n:
            scores[key] = scores.get(key, 0) + n
    out = {}
    if sq:
        out["ocr_squashed"] = True
    if scores:
        out["prop_type"] = max(scores, key=lambda k: (scores[k], -[x[0] for x in PROP_SIGNS].index(k)))
        out["prop_score"] = scores[out["prop_type"]]
    exp = _find_date(pt, [r"v[a]lid[oa]s? ate", r"data de validade", r"validade(?: do certificado)?", r"valido ate", r"caduca em"], sq)
    if exp:
        out["expires"] = exp
    issued = _find_date(pt, [r"data de emissao", r"emitid[oa] em", r"data do pedido", r"pedido em", r"subscrita em", r"data de registo do certificado",
                             r"\bem\b \d{1,2} de [a-z]+ de \d{4}"], sq)
    if not issued:
        # Contracts end with the place and date of signing: "Rio Maior, 15 de outubro de 2026". Otherwise the most
        # recent date in the text that is not the end of validity and not in the future.
        longs = [_iso(m.group(0)) for m in re.finditer(R(r"\d{1,2} de (?:%s) de \d{4}" % "|".join(_MONTHS_PT)), pt)]
        longs = [d for d in longs if d and d != exp]
        if longs:
            issued = longs[-1]
        else:
            today = date.today().isoformat()
            nums = [_iso(m.group(1)) for m in re.finditer(_DATE, pt)]
            nums = [d for d in nums if d and d != exp and d <= today]
            if nums:
                issued = max(nums)
    if issued:
        out["doc_date"] = issued
    m = re.search(R(r"artigo(?: matricial)?(?: urbano| rustico)?\s*(?:n\.?\s*[o\u00ba\u00b0]?\.?)?\s*[:.]?\s*([urUR]?-?\d{1,6})"), pt)
    if m:
        out["artigo"] = m.group(1)
    m = re.search(R(r"descricao(?: predial)?\s*(?:n\.?\s*[o\u00ba\u00b0]?\.?)?\s*[:.]?\s*(\d{1,6})"), pt)
    if m:
        out["descricao"] = m.group(1)
    m = re.search(R(r"(?:n\.?\s*[o\u00ba\u00b0]?\s*(?:do )?certificado|certificado n\.?\s*[o\u00ba\u00b0]?)\s*[:.]?\s*([a-z]{0,4}\d{6,}[a-z0-9]*)"), pt)
    if m:
        out["number"] = m.group(1).upper()
    m = re.search(r"([a-z]{2}-\d{4}-\d{5}-\d{6}-\d{6})", pt)     # access code of a certidão permanente
    if m and not out.get("number"):
        out["number"] = m.group(1).upper()
    return out

# ---------------------------------------------------------------- main entry

def read_document(path):
    """Returns {found: {...best values...}, sources: [...], text: bool, qr: [...]}."""
    ext = os.path.splitext(path)[1].lower()
    with open(path, "rb") as f:
        raw = f.read()
    sources, qrs, text = [], [], ""
    images = []
    page_count = 1
    if ext == ".pdf":
        try:
            from pypdf import PdfReader
            reader = PdfReader(io.BytesIO(raw))
            if reader.is_encrypted:
                reader.decrypt("")
            page_count = len(reader.pages)
            x = embedded_xml(reader)
            if x:
                sources.append(x)
            text = "\n".join((p.extract_text() or "") for p in reader.pages[:4])
        except Exception:
            pass
        images = pdf_page_images(raw)
    else:
        try:
            from PIL import Image, ImageOps
            im = ImageOps.exif_transpose(Image.open(io.BytesIO(raw))).convert("L")
            images = [im]
        except Exception:
            images = []
    for t in qr_texts_from_images(images):
        qrs.append(t)
        for parser in (parse_at_qr, parse_verifactu, parse_ticketbai, parse_swiss_qr, parse_epc_qr):
            r = parser(t)
            if r:
                sources.append(r)
                break
    ocr = False
    if len(text.strip()) < 40 and images:            # a scan: the page is a picture, read the words in it
        t2 = ocr_text(images[:2])
        if t2.strip():
            text, ocr = t2, True
    if text.strip():
        sources.append(parse_text(text))
    order = {"at_qr": 0, "es_qr": 0, "facturx": 1, "swiss_qr": 2, "epc_qr": 3, "text": 4}
    sources.sort(key=lambda r: order.get(r["source"], 9))
    found = {}
    for r in sources:
        for k, v in r.items():
            if v not in ("", None, []) and k not in found:
                found[k] = v
    if sources:
        found["source"] = sources[0]["source"]
    else:
        found["source"] = "manual"
    if found.get("doc_date"):
        try:
            date.fromisoformat(found["doc_date"])
        except ValueError:
            found.pop("doc_date")
    # Invoice or property document. A tax QR code or e-invoice data means an invoice; otherwise the words decide.
    prop = classify_property(text, path, ocr=ocr)
    found["prop"] = prop
    structured = found["source"] in ("at_qr", "es_qr", "swiss_qr", "facturx")
    inv_words = len(re.findall(r"\b(fatura|factura|facture|invoice|recibo|nota de credito|rechnung)\b", _plain(text)[:3000]))
    if structured:
        found["family"] = "invoice"
    elif prop.get("prop_score", 0) >= 2 or (prop.get("prop_type") and prop.get("prop_score", 0) > inv_words):
        found["family"] = "property"
    elif inv_words and found.get("total"):
        found["family"] = "invoice"
    else:
        found["family"] = "property"          # a scan without text: most of what is scanned here is property paperwork
    page_types = []
    if ext == ".pdf" and 2 <= page_count <= 12 and not structured:
        page_types = pages_by_title(raw, page_count)
    return {"found": found, "sources": [r["source"] for r in sources], "has_text": bool(text.strip()), "qr": qrs, "pages": page_count,
            "text": text[:20000], "ocr": ocr, "page_types": page_types}


def pdf_text(path, max_pages=30):
    """The words of a PDF, for searching. Scans without text give nothing."""
    if not path.lower().endswith(".pdf"):
        return ""
    try:
        from pypdf import PdfReader
        reader = PdfReader(path)
        if reader.is_encrypted:
            reader.decrypt("")
        return "\n".join((p.extract_text() or "") for p in reader.pages[:max_pages])[:60000]
    except Exception:
        return ""


# ---------------------------------------------------------------- reading scans (OCR)
_OCR = {"engine": None, "failed": False}
_OCR_LOCK = threading.Lock()


def ocr_text(images):
    """The words on scanned pages, read by the text recognition built into the program. '' when it is not available."""
    if _OCR["failed"]:
        return ""
    try:
        import numpy as np
        with _OCR_LOCK:
            if _OCR["engine"] is None:
                from rapidocr_onnxruntime import RapidOCR
                _OCR["engine"] = RapidOCR()
            out = []
            for im in images:
                im = im.convert("RGB")
                k = 1800 / max(im.size)
                if k < 1:
                    im = im.resize((int(im.size[0] * k), int(im.size[1] * k)))
                out.append("\n".join(_ocr_lines(_OCR["engine"](np.array(im)))))
            return "\n".join(out)
    except Exception as e:
        print("OCR not available:", repr(e), flush=True)
        _OCR["failed"] = True
        return ""



# Documents that start with their own title page; only these split a scan in several documents.
TITLE_TYPES = {"contrato_trespasse", "promessa_trespasse", "licenca_atividade", "caderneta", "certidao_permanente", "certificado_energetico", "licenca_utilizacao", "ficha_tecnica", "cpcv", "contrato_mediacao",
               "contrato_arrendamento", "escritura", "condominio", "distrate", "imi", "procuracao", "habilitacao", "id_owner"}


def pages_by_title(raw, n):
    """For a PDF of a few pages: the kind of document each page starts, read from the title at its top (None: no title,
    a page that continues the one before). Several titles in one file mean several documents scanned together."""
    out = []
    try:
        from pypdf import PdfReader
        reader = PdfReader(io.BytesIO(raw))
        texts = [(reader.pages[i].extract_text() or "") for i in range(n)]
    except Exception:
        texts = [""] * n
    for i in range(n):
        t, ocr = texts[i], False
        if len(t.strip()) < 40:
            imgs = pdf_page_images_at(raw, i)
            t, ocr = ocr_text(imgs) if imgs else "", True
        top = "\n".join(t.strip().splitlines()[:2])          # the title area
        c = classify_property(top, "", ocr=ocr) if top else {}
        out.append(c.get("prop_type") if c.get("prop_score", 0) >= 3 and c.get("prop_type") in TITLE_TYPES else None)
    return out


def pdf_page_images_at(raw, i, dpi=200):
    try:
        import pypdfium2 as pdfium
        with PDF_LOCK:
            pdf = pdfium.PdfDocument(raw)
            try:
                bm = pdf[i].render(scale=dpi / 72)
                im = bm.to_pil().convert("RGB")
                bm.close()
            finally:
                pdf.close()
        return [im]
    except Exception:
        return []


def split_groups(page_types):
    """Consecutive pages that belong together: a page with its own title starts a new document."""
    groups, cur = [], None
    for i, k in enumerate(page_types):
        if not groups or (k and k != cur):
            groups.append([i])
            cur = k or cur
        else:
            groups[-1].append(i)
    return groups if len([g for g in groups]) > 1 and len({k for k in page_types if k}) > 1 else []



def _ocr_lines(res):
    """The recognised lines, whatever shape the engine version returns: (boxes, time) or an object with txts."""
    if isinstance(res, tuple):
        res = res[0]
    if hasattr(res, "txts"):
        return [str(x) for x in (res.txts or [])]
    out = []
    for r in res or []:
        if isinstance(r, (list, tuple)) and len(r) > 1:
            out.append(str(r[1][0] if isinstance(r[1], (list, tuple)) else r[1]))
    return out


def ocr_status():
    """'ok' when scans can be read on this computer, otherwise the reason."""
    if _OCR["engine"] is not None:
        return "ok"
    if _OCR["failed"]:
        return "failed"
    try:
        import rapidocr_onnxruntime  # noqa: F401
        return "ok"
    except Exception as e:
        return "missing: " + type(e).__name__
