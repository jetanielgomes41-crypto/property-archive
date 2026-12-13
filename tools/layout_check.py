"""Layout check: opens every tab and window of Property Archive at several screen sizes and fails when something is not neat.

What counts as not neat:
- the page is wider than the window (the whole window scrolls sideways)
- a button, tab, chip, status word, money figure or field label wraps onto two lines, or its text is cut
- a choice list (select) is too narrow for the choice shown in it
- two boxes, buttons or fields overlap
- something sticks out of the window or out of its own box
- a big empty band on the right of a page on a wide screen (the page does not use the width it has)
Runs before every release (and in the build); a problem stops the release.
Usage: python tools/layout_check.py [--shots folder] [--sizes 1366x768,1920x1080]
"""
import asyncio
import json
import os
import shutil
import socket
import subprocess
import sys
import tempfile
import time
import urllib.request
from datetime import date

HERE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

SIZES = {
    "small-1024x640": (1024, 640),
    "laptop-1280x720": (1280, 720),
    "laptop-1366x768": (1366, 768),
    "laptop-1536x864": (1536, 864),
    "fullhd-1920x1080": (1920, 1080),
    "qhd-2560x1440": (2560, 1440),
}

CHECK_JS = r"""
() => {
  const out = [];
  const W = document.documentElement.clientWidth;
  const vis = el => { if (!el || !el.getBoundingClientRect) return false; const r = el.getBoundingClientRect(); const s = getComputedStyle(el);
    return r.width > 0 && r.height > 0 && s.visibility !== "hidden" && s.display !== "none" && !el.closest("#toast") && !el.closest(".tsug"); };
  const name = el => (el.id ? "#" + el.id : el.tagName.toLowerCase() + (el.className && typeof el.className === "string" ? "." + el.className.trim().split(/\s+/).slice(0, 2).join(".") : "")) +
    ` "${(el.innerText || el.value || el.placeholder || "").trim().replace(/\s+/g, " ").slice(0, 34)}"`;
  const modalOn = getComputedStyle(document.getElementById("modal")).display !== "none";
  const scope = modalOn ? document.getElementById("modal") : (document.querySelector(".view.on") || document.body);
  const inScope = el => scope.contains(el) || (!modalOn && el.closest("header, nav"));
  const all = sel => [...document.querySelectorAll(sel)].filter(el => vis(el) && inScope(el));
  // 1. the whole page wider than the window
  if (document.documentElement.scrollWidth > W + 1) out.push(`page wider than window: ${document.documentElement.scrollWidth} > ${W}`);
  // 2. one-line things that wrap or are cut
  const lines = el => {
    const walker = document.createTreeWalker(el, NodeFilter.SHOW_TEXT); let wrapped = false;
    for (let n = walker.nextNode(); n; n = walker.nextNode()) {
      if (!n.textContent.trim() || !vis(n.parentElement)) continue;
      const rng = document.createRange(); rng.selectNodeContents(n);
      const rects = [...rng.getClientRects()].filter(r => r.width > 1);
      const lh = parseFloat(getComputedStyle(n.parentElement).lineHeight) || parseFloat(getComputedStyle(n.parentElement).fontSize) * 1.3;
      if (rects.length > 1 && Math.max(...rects.map(r => r.top)) - Math.min(...rects.map(r => r.top)) > lh * 0.6) wrapped = true;
    }
    return wrapped;
  };
  for (const el of all("nav button, button, .btn, .chip, .ms, .state, .tag, th, .money label, .money b, .kbd, .step .sl")) {
    if (el.closest(".pickrow") || el.closest(".qth") || el.classList.contains("pickrow")) continue;   // list rows of names may take two lines
    if (lines(el)) out.push(`wraps: ${name(el)}`);
    const s = getComputedStyle(el);
    if (el.scrollWidth > el.clientWidth + 2 && s.overflow !== "visible") out.push(`text cut: ${name(el)}`);
  }
  // 2b. field labels above inputs in a row of fields: two lines push the field below out of line
  for (const el of all(".grid2 > div > label, .grid3 > div > label")) if (lines(el)) out.push(`label wraps: ${name(el)}`);
  // 2c. a choice list too narrow for the choice it shows
  const cv = document.createElement("canvas").getContext("2d");
  for (const el of all("select")) {
    const o = el.options[el.selectedIndex]; if (!o) continue;
    const s = getComputedStyle(el); cv.font = `${s.fontWeight} ${s.fontSize} ${s.fontFamily}`;
    const need = cv.measureText(o.text).width + parseFloat(s.paddingLeft) + 22;
    if (need > el.clientWidth + 2) out.push(`select cut: ${name(el)} needs ${Math.round(need)} has ${el.clientWidth}`);
  }
  // 2d. a word split over two lines in a narrow cell
  for (const el of all("td, .kv > span, .person b")) {
    const walker = document.createTreeWalker(el, NodeFilter.SHOW_TEXT);
    for (let n = walker.nextNode(); n; n = walker.nextNode()) {
      for (const m of n.textContent.matchAll(/[^\s\-\/]{3,}/g)) {
        const r = document.createRange(); r.setStart(n, m.index); r.setEnd(n, m.index + m[0].length);
        const tops = new Set([...r.getClientRects()].filter(x => x.width > 0).map(x => Math.round(x.top)));
        if (tops.size > 1) { out.push(`word split: "${m[0].slice(0, 20)}" in ${name(el)}`); break; }
      }
    }
  }
  // 3. sticks out of the window
  for (const el of all(".card, button, input, select, textarea, table, h1, h2, .money > div, .modalbox, #modalBox")) {
    const r = el.getBoundingClientRect();
    const sc = el.closest(".tablewrap, .qstrip, .stepper, .pages");
    if ((r.right > W + 1 || r.left < -1) && !(sc && sc.scrollWidth > sc.clientWidth)) out.push(`outside window: ${name(el)} right=${Math.round(r.right)} > ${W}`);
  }
  // 4. sticks out of its own box
  for (const box of all(".card, #modalBox, .money > div")) {
    const b = box.getBoundingClientRect();
    for (const el of box.querySelectorAll("button, input, select, textarea, .chip, b, table")) {
      if (!vis(el) || el.closest(".tablewrap") || el.closest(".pages")) continue;
      const r = el.getBoundingClientRect();
      if (r.right > b.right + 1 || r.left < b.left - 1) out.push(`outside its box: ${name(el)} in ${name(box)}`);
    }
  }
  // 5. neighbours that overlap
  const sel = ".card, button, .btn, input, select, textarea, label, h1, h2, h3, table, .money > div, .chip";
  const parents = new Set(all(sel).map(e => e.parentElement));
  for (const p of parents) {
    const kids = [...p.children].filter(e => e.matches(sel) && vis(e) && !["fixed", "absolute"].includes(getComputedStyle(e).position));
    for (let i = 0; i < kids.length; i++) for (let j = i + 1; j < kids.length; j++) {
      const a = kids[i].getBoundingClientRect(), b = kids[j].getBoundingClientRect();
      const ox = Math.min(a.right, b.right) - Math.max(a.left, b.left), oy = Math.min(a.bottom, b.bottom) - Math.max(a.top, b.top);
      if (ox > 2 && oy > 2) out.push(`overlap: ${name(kids[i])} / ${name(kids[j])}`);
    }
  }
  // 5b. a row that must stay on one line and does not fit: the top bar, the steps of a process, card titles, button rows
  for (const el of all("nav, .stepper, .phead, .chead, .actions, .money, .qhead, .qfoot")) {
    if (el.scrollWidth > el.clientWidth + 2 && getComputedStyle(el).flexWrap !== "wrap") out.push(`row does not fit: ${name(el)} ${el.scrollWidth} > ${el.clientWidth}`);
  }
  // 6. the page does not use the width it has: a wide empty band on the right of the cards
  if (!modalOn) {
    const cards = all(".card").filter(c => !c.closest("#modal"));
    if (cards.length) {
      const right = Math.max(...cards.map(c => c.getBoundingClientRect().right));
      const view = (document.querySelector(".view.on") || document.body).getBoundingClientRect();
      const empty = view.right - right;
      if (empty > Math.max(220, view.width * 0.22)) out.push(`unused width: ${Math.round(empty)}px empty on the right of the page`);
    }
  }
  return [...new Set(out)];
}
"""


def free_port():
    s = socket.socket()
    s.bind(("127.0.0.1", 0))
    p = s.getsockname()[1]
    s.close()
    return p


def serve_copy(run, lib, port):
    """Second process: a fresh copy of the program with its own settings and archive folder, served on a port."""
    os.chdir(run)
    sys.path.insert(0, run)
    import core
    s = core.get_settings()
    s.update(library=lib, online_lookup=False, ui_lang="pt", folder_lang="pt", setup_done=True, company_done=True, backup_reminder=False,
             users=["Rui Salinas", "Marta Oliveira"], current_user="Rui Salinas",
             company={"name": "Salinas Mediação Imobiliária, Lda", "nipc": "516234560", "ami": "17571", "hq": "Rua Jornal Riomaiorense, 23, 2040-000 Rio Maior",
                      "phone": "+351 243 000 000", "email": "geral@salinasimobiliaria.pt", "website": "www.salinasimobiliaria.pt",
                      "insurer": "Fidelidade", "policy": "RC-2026-0001", "insured_amount": "150000"})
    core.save_settings(s)
    import archive
    archive.serve(port)


def call(base, path, body=None):
    data = None if body is None else json.dumps(body).encode()
    req = urllib.request.Request(base + path, data=data, method="GET" if body is None else "POST", headers={"Content-Type": "application/json"})
    with urllib.request.urlopen(req, timeout=60) as r:
        return json.loads(r.read() or b"{}")


def seed(base, run, lib):
    """A small agency with real-looking content, long names included, so the screens are full."""
    st = call(base, "/api/state")
    refs = st.get("next_refs") or {}
    ids = {}
    for key, biz, addr, place, price, comm in (("sale", "sale", "Rua Doutor Francisco Barbosa de Magalhães, 1234, 3.º Direito", "Rio Maior", "285000", "5%"),
                                              ("rent", "rent", "Rua Serpa Pinto, 12, 2.º Esquerdo", "Rio Maior", "750", ""),
                                              ("buy", "buy", "Quinta da Ribeira de São João, Lote 7", "Santarém", "190000", "3%"),
                                              ("transfer", "transfer", "Praça da República, 8, Café Central", "Rio Maior", "45000", "5%")):
        r = call(base, "/api/properties", {"ref": refs.get(biz) or "", "address": addr, "place": place, "business": biz, "price": price, "commission": comm,
                                          "artigo": "4567", "descricao": "1234"})
        ids[key] = r.get("saved_id")
        refs = call(base, "/api/state").get("next_refs") or refs
    o = call(base, "/api/people", {"name": "Maria Helena Albuquerque Duarte", "tax": "123456789", "phone": "912 345 678", "email": "maria.duarte@example.pt",
                                    "link_property": ids["rent"], "role": "owner"})["id"]
    call(base, "/api/people", {"name": "João Pedro Gonçalves Pires", "phone": "913 222 111", "link_property": ids["rent"], "role": "tenant"})
    call(base, "/api/people", {"name": "Ana Maria Costa", "tax": "213456780", "link_property": ids["sale"], "role": "owner"})
    call(base, "/api/people", {"name": "Rui Manuel Teixeira", "tax": "245678901", "link_property": ids["sale"], "role": "buyer"})
    tenant = [p for p in call(base, "/api/people") if p["name"].startswith("João")][0]["id"]
    y = date.today().year
    rid = call(base, "/api/rentals", {"owner_id": o, "tenant_id": tenant, "property_id": ids["rent"], "address": "Rua Serpa Pinto, 12, 2.º Esquerdo",
                                      "place": "Rio Maior", "rent": "750", "due_day": 8, "start": f"{y - 1}-09-01", "end_date": f"{y + 1}-08-31",
                                      "deposit": "1500", "fee_kind": "pct", "fee_value": "8", "fee_vat": "23", "rent_to_me": True})["id"]
    call(base, "/api/rentals", {"owner_id": o, "address": "Largo do Município, 3, Loja B", "place": "Rio Maior", "rent": "1250", "start": f"{y}-01-01",
                                "fee_kind": "fixed", "fee_value": "60", "fee_vat": "23", "rent_to_me": False})
    months = call(base, f"/api/rentals/{rid}")["months"]
    for m in months[2:]:
        call(base, f"/api/rentals/{rid}/month/{m['period']}", {"paid": "750", "receipt": True})
    call(base, f"/api/rentals/{rid}/month/{months[1]['period']}", {"paid": "300"})
    call(base, f"/api/rentals/{rid}/moves", {"kind": "expense", "mdate": f"{y}-03-15", "category": "repairs", "description": "Substituição da torneira da cozinha e do sifão", "amount": "185,50"})
    call(base, f"/api/rentals/{rid}/moves", {"kind": "expense", "mdate": f"{y}-04-02", "category": "condominium", "description": "Quotas do condomínio, 2.º trimestre", "amount": "96"})
    call(base, "/api/owner-report", {"owner": o, "from": f"{y}-01-01", "to": f"{y}-03-31"})
    # a file waiting in To identify
    sys.path.insert(0, run)
    import contracts
    pdf = contracts.MiniPDF()
    pdf.text(60, 760, "Fatura FT 2026/41 - Papelaria Central de Rio Maior", 14, True)
    pdf.text(60, 730, "Total 45,30 EUR", 11)
    inbox = call(base, "/api/state")["inbox"]
    os.makedirs(inbox, exist_ok=True)
    pdf.save(os.path.join(inbox, "Fatura papelaria novembro.pdf"))
    return {"rental": rid, "owner": o, **ids}


async def run(shots, sizes):
    from playwright.async_api import async_playwright
    tmp = tempfile.mkdtemp(prefix="pa_layout_")
    run_dir, lib = os.path.join(tmp, "run"), os.path.join(tmp, "lib")
    shutil.copytree(HERE, run_dir, ignore=shutil.ignore_patterns(".git", "data", "__pycache__", "dist", "build", "_fonts"))
    port = free_port()
    srv = subprocess.Popen([sys.executable, os.path.abspath(__file__), "--serve", run_dir, lib, str(port)],
                           stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    base = f"http://127.0.0.1:{port}"
    problems = {}
    try:
        for _ in range(200):
            try:
                urllib.request.urlopen(base + "/api/state", timeout=2)
                break
            except Exception:
                time.sleep(0.2)
        ids = seed(base, run_dir, lib)
        async with async_playwright() as p:
            exe = os.environ.get("CHROME_PATH")
            br = await p.chromium.launch(executable_path=exe, args=["--no-sandbox"]) if exe else await p.chromium.launch()
            for size, (w, h) in sizes.items():
                ctx = await br.new_context(viewport={"width": w, "height": h}, locale="pt-PT")
                pg = await ctx.new_page()
                errs = []
                pg.on("pageerror", lambda e: errs.append(str(e)))
                pg.on("dialog", lambda d: asyncio.ensure_future(d.dismiss()))

                async def check(label, js=None, wait=700):
                    if js:
                        await pg.evaluate("closeModal()")
                        await pg.evaluate("void " + js if not js.startswith("void") else js)
                    await pg.wait_for_timeout(wait)
                    found = await pg.evaluate(CHECK_JS)
                    found += [f"script error: {e}" for e in errs]
                    errs.clear()
                    if found:
                        problems[f"{size} | {label}"] = found
                    if shots:
                        await pg.screenshot(path=os.path.join(shots, f"{size}__{label}.png"))

                await pg.goto(base + "/")
                await pg.wait_for_timeout(2500)
                for v in ["board", "queue", "archive", "contracts", "invoices", "export", "rentals", "reports", "people", "settings"]:
                    await check(v, f"show('{v}')", 1200)
                for tab in ["angariacao", "photos", "ids", "expenses", "contracts"]:
                    await check(f"process-sale-{tab}", f"openProc({ids['sale']}, '{tab}')", 1200)
                await check("process-rent", f"openProc({ids['rent']})", 1200)
                await check("rental", f"openRental({ids['rental']})", 1200)
                await check("person", f"openPerson({ids['owner']})", 1200)
                await check("form-rental", "rentalForm(rentalData)", 900)
                await check("form-owner-report", f"ownerReport({ids['owner']})", 1200)
                await check("form-rent-month", "rentMonth(rentalData.months[1].period)", 500)
                await check("form-rent-move", "rentMove('expense')", 500)
                await check("form-process", "propForm({}, false)", 800)
                await check("form-company", "companyForm(false)", 800)
                await check("form-person-add", f"addPersonTo({ids['sale']})", 800)
                await check("contract-picker", "agPick({})", 700)
                await check("contract-picker-rental", f"closeModal(); agPick({{rid: {ids['rental']}}})", 700)
                await check("cpcv", f"closeModal(); agStart('cpcv', {{pid: {ids['sale']}}})", 1700)
                await check("cpcv-clause-open", "agOpen(1)", 900)
                await check("lease", f"openAgreement('lease', {{rid: {ids['rental']}}})", 1700)
                await check("lease-parking", "agSet('unit_kind', 'parking', true)", 1300)
                await check("gestao", f"openAgreement('gestao', {{rid: {ids['rental']}}})", 1700)
                await check("lease-end", f"openAgreement('end', {{rid: {ids['rental']}}})", 1700)
                await check("trespasse", f"agStart('trespasse_p', {{pid: {ids['transfer']}}})", 1700)
                await check("trespasse-new-clause", "agAdd()", 900)
                await check("proc-contracts-sale", f"openProc({ids['sale']}, 'contracts')", 1400)
                await check("proc-contracts-transfer", f"openProc({ids['transfer']}, 'contracts')", 1400)
                await check("contracts-page", "show('contracts')", 1200)
                await pg.evaluate("closeModal()")
                await ctx.close()
            await br.close()
    finally:
        srv.terminate()
        shutil.rmtree(tmp, ignore_errors=True)
    return problems


def main():
    if "--serve" in sys.argv:
        i = sys.argv.index("--serve")
        serve_copy(sys.argv[i + 1], sys.argv[i + 2], int(sys.argv[i + 3]))
        return
    shots = None
    if "--shots" in sys.argv:
        shots = sys.argv[sys.argv.index("--shots") + 1]
        os.makedirs(shots, exist_ok=True)
    sizes = SIZES
    if "--sizes" in sys.argv:
        want = sys.argv[sys.argv.index("--sizes") + 1].split(",")
        sizes = {k: v for k, v in SIZES.items() if any(k.endswith(x) for x in want)}
    problems = asyncio.run(run(shots, sizes))
    if problems:
        for where, items in problems.items():
            print(f"\n{where}")
            for it in items:
                print("   ", it)
        print(f"\nLayout check: {sum(map(len, problems.values()))} problems on {len(problems)} screens")
        sys.exit(1)
    print(f"Layout check: every screen neat at {len(sizes)} screen sizes")


if __name__ == "__main__":
    main()
