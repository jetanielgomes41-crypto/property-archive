"""Finds the registered name of a company from its tax number.

PT and other EU countries: VIES (European Commission, free, no key). Some countries (Germany, Spain and a few
others) never give out the name. VIES only lists VAT-registered businesses.
PT fallback: NIF.PT, only with the user's own API key (Settings).
CH: the federal UID register, public services (limited, no login).
"""
import json
import re
import socket
import ssl
import urllib.error
import urllib.parse
import urllib.request

UA = {"User-Agent": "PropertyArchive (by Eiger Visuals)"}


def _contexts():
    out = []
    try:
        import truststore
        out.append(truststore.SSLContext(ssl.PROTOCOL_TLS_CLIENT))
    except Exception:
        pass
    try:
        import certifi
        out.append(ssl.create_default_context(cafile=certifi.where()))
    except Exception:
        pass
    out.append(ssl.create_default_context())
    return out


def _fetch(url, data=None, headers=None, timeout=12):
    req = urllib.request.Request(url, data=data, headers=dict(UA, **(headers or {})))
    last = None
    for ctx in _contexts():
        try:
            with urllib.request.urlopen(req, timeout=timeout, context=ctx) as r:
                return r.read()
        except urllib.error.HTTPError:
            raise
        except (ssl.SSLError, urllib.error.URLError) as e:
            last = e
            if not isinstance(getattr(e, "reason", e), ssl.SSLError) and not isinstance(e, ssl.SSLError):
                break
    raise last


def _clean(s):
    s = re.sub(r"\s+", " ", (s or "").replace("\n", ", ")).strip(" ,")
    return "" if s in ("---", "-", "") else s


def vies(country, number):
    url = f"https://ec.europa.eu/taxation_customs/vies/rest-api/ms/{country}/vat/{urllib.parse.quote(number)}"
    data = json.loads(_fetch(url).decode("utf-8"))
    if data.get("userError") not in (None, "VALID", "INVALID"):
        raise RuntimeError("vies_busy")
    if not data.get("isValid"):
        return {"valid": False}
    return {"valid": True, "name": _clean(data.get("name")), "address": _clean(data.get("address")), "source": "VIES"}


def nifpt(number, key):
    url = "https://www.nif.pt/?" + urllib.parse.urlencode({"json": 1, "q": number, "key": key})
    data = json.loads(_fetch(url).decode("utf-8"))
    if data.get("result") != "success":
        raise RuntimeError(data.get("message") or "nifpt_error")
    rec = (data.get("records") or {}).get(str(number)) or {}
    name = _clean(rec.get("title"))
    addr = ", ".join(x for x in (_clean(rec.get("address")), " ".join(str(x) for x in (rec.get("pc4"), rec.get("pc3")) if x), _clean(rec.get("city"))) if x)
    return {"valid": bool(name), "name": name, "address": addr, "source": "NIF.PT"}


UID_URL = "https://www.uid-wse.admin.ch/V5.0/PublicServices.svc"


def swiss_uid(number):
    body = (
        '<soapenv:Envelope xmlns:soapenv="http://schemas.xmlsoap.org/soap/envelope/" '
        'xmlns:uid="http://www.uid.admin.ch/xmlns/uid-wse" xmlns:ns="http://www.ech.ch/xmlns/eCH-0097/5">'
        "<soapenv:Body><uid:GetByUID><uid:uid>"
        "<ns:uidOrganisationIdCategorie>CHE</ns:uidOrganisationIdCategorie>"
        f"<ns:uidOrganisationId>{int(number)}</ns:uidOrganisationId>"
        "</uid:uid></uid:GetByUID></soapenv:Body></soapenv:Envelope>"
    ).encode("utf-8")
    raw = _fetch(UID_URL, data=body, headers={"Content-Type": "text/xml; charset=utf-8",
                                              "SOAPAction": '"http://www.uid.admin.ch/xmlns/uid-wse/IPublicServices/GetByUID"'}).decode("utf-8", "replace")
    name = re.search(r"<(?:\w+:)?organisationName>([^<]+)<", raw)
    if not name:
        name = re.search(r"<(?:\w+:)?organisationLegalName>([^<]+)<", raw)
    if not name:
        return {"valid": False}
    street = re.search(r"<(?:\w+:)?street>([^<]+)<", raw)
    house = re.search(r"<(?:\w+:)?houseNumber>([^<]+)<", raw)
    town = re.search(r"<(?:\w+:)?town>([^<]+)<", raw)
    zipc = re.search(r"<(?:\w+:)?swissZipCode>([^<]+)<", raw)
    addr = ", ".join(x for x in (" ".join(m.group(1) for m in (street, house) if m), " ".join(m.group(1) for m in (zipc, town) if m)) if x)
    import html
    return {"valid": True, "name": html.unescape(name.group(1).strip()), "address": html.unescape(addr), "source": "UID register"}


def lookup(tax, settings):
    """tax is the dict from core.normalize_tax. Returns {name, address, source} or {error}."""
    if not tax:
        return {"error": "err_tax_format"}
    if not tax.get("valid"):
        return {"error": "err_tax_check"}
    if not settings.get("online_lookup", True):
        return {"error": "err_lookup_off"}
    cc, n = tax["country"], tax["number"]
    tried = []
    try:
        if cc == "CH":
            r = swiss_uid(n)
            if r.get("valid"):
                return r
            return {"error": "err_not_listed"}
        if cc and cc != "XX":
            try:
                r = vies(cc, n)
                tried.append("VIES")
                if r.get("valid") and r.get("name"):
                    return r
            except RuntimeError:
                tried.append("VIES busy")
            if cc == "PT" and settings.get("nifpt_key"):
                r = nifpt(n, settings["nifpt_key"].strip())
                if r.get("valid"):
                    return r
            return {"error": "err_no_name", "tried": tried}
        return {"error": "err_tax_format"}
    except urllib.error.HTTPError as e:
        return {"error": "err_service", "detail": f"HTTP {e.code}"}
    except (socket.gaierror, socket.timeout, TimeoutError, ConnectionError, urllib.error.URLError, OSError) as e:
        return {"error": "err_offline", "detail": repr(e)[:120]}
    except Exception as e:
        return {"error": "err_service", "detail": repr(e)[:120]}
