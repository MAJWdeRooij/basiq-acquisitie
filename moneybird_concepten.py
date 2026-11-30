"""
Concept-offertes in Moneybird aanmaken vanuit de acquisitie-app (Basiq Cleaning)

De app zet een aanvraag in SharePoint:
  Debiteuren (klanten)/Projecten/Calculatie 2026/Wachtrij Moneybird/<datum> <klant> <id>.json
Dit script (GitHub Actions, elk uur op werkdagen):
  1. zoekt het contact in Moneybird op e-mail of bedrijfsnaam, en maakt het aan als het niet bestaat
  2. maakt een CONCEPT-offerte aan met inleiding, regels en slottekst
  3. voegt de opnamefoto's toe als één PDF (Foto's opname <klant>.pdf) en de PDF's uit
     Calculatie 2026/Bijlagen offerte (bijv. algemene voorwaarden) als bijlage
  4. schrijft het resultaat terug in de aanvraag (status, Moneybird-id), zodat de app het concept toont
Het script VERSTUURT NOOIT een offerte. Versturen doet Bobby zelf in Moneybird.

Geheimen: TOKEN_CLEANING (Moneybird, met rechten voor offertes en contacten),
          AZURE_TENANT_ID, SHAREPOINT_CLIENT_ID, SHAREPOINT_CLIENT_SECRET
"""
import datetime as dt, io, json, os, sys, time, urllib.error, urllib.parse, urllib.request, uuid

ADMIN = os.environ.get("MONEYBIRD_ADMIN_CLEANING", "243496530102715618")
DRIVE = os.environ.get("ACQ_DRIVE_ID", "b!o-TwAoXfU0O_GZ104FuXBVzKrtaWhvFNj3fvWC0rZBNwno48FVofTZbfzxkuDlse")
WACHTRIJ = "Debiteuren (klanten)/Projecten/Calculatie 2026/Wachtrij Moneybird"
BIJLAGEN = "Debiteuren (klanten)/Projecten/Calculatie 2026/Bijlagen offerte"
MAX_BIJLAGEN = 9 * 1024 * 1024        # Moneybird staat maximaal 10 MB aan bijlagen per offerte toe
MB = f"https://moneybird.com/api/v2/{ADMIN}"


def http(method, url, headers=None, data=None):
    for i in range(4):
        try:
            with urllib.request.urlopen(urllib.request.Request(url, data=data, method=method, headers=headers or {}), timeout=90) as r:
                return r.status, r.read()
        except urllib.error.HTTPError as e:
            if e.code in (429, 500, 502, 503, 504) and i < 3:
                time.sleep(int(e.headers.get("Retry-After") or 10 * (i + 1)) if str(e.headers.get("Retry-After") or "").isdigit() else 10 * (i + 1))
                continue
            return e.code, e.read()


# ---------- Microsoft Graph ----------
def graph_token():
    body = urllib.parse.urlencode({"client_id": os.environ["SHAREPOINT_CLIENT_ID"], "client_secret": os.environ["SHAREPOINT_CLIENT_SECRET"],
                                   "scope": "https://graph.microsoft.com/.default", "grant_type": "client_credentials"}).encode()
    s, b = http("POST", f"https://login.microsoftonline.com/{os.environ['AZURE_TENANT_ID']}/oauth2/v2.0/token",
                {"Content-Type": "application/x-www-form-urlencoded"}, body)
    if s != 200: sys.exit(f"Geen Microsoft-token ({s})")
    return json.loads(b)["access_token"]
GT = None
gpad = lambda p: f"https://graph.microsoft.com/v1.0/drives/{DRIVE}/root:/{urllib.parse.quote(p)}"
def g_list(p):
    s, b = http("GET", gpad(p) + ":/children?$select=name,file&$top=999", {"Authorization": f"Bearer {GT}"})
    return [] if s == 404 else json.loads(b).get("value", []) if s == 200 else sys.exit(f"Wachtrij lezen mislukt ({s})")
def g_read(p):
    s, b = http("GET", gpad(p) + ":/content", {"Authorization": f"Bearer {GT}"})
    return b if s == 200 else None
def g_write(p, data):
    s, b = http("PUT", gpad(p) + ":/content", {"Authorization": f"Bearer {GT}", "Content-Type": "application/octet-stream"}, data)
    if s not in (200, 201): print(f"  Terugschrijven mislukt ({s})")


# ---------- Moneybird ----------
MT = os.environ.get("TOKEN_CLEANING", "")
def mb(method, pad, body=None, ctype="application/json"):
    data = json.dumps(body).encode() if isinstance(body, (dict, list)) else body
    s, b = http(method, MB + pad, {"Authorization": f"Bearer {MT}", "Accept": "application/json", **({"Content-Type": ctype} if data else {})}, data)
    if s >= 400:
        raise RuntimeError(f"Moneybird {method} {pad.split('?')[0]} -> {s}: {b[:300].decode(errors='ignore')}")
    return json.loads(b) if b else {}

_TAX = {}
def btw_id(pct):
    if pct not in _TAX:
        rates = mb("GET", "/tax_rates.json?filter=" + urllib.parse.quote("tax_rate_type:sales_invoice"))
        hit = [r for r in rates if r.get("active", True) and abs(float(r.get("percentage") or 0) - pct) < 0.01]
        _TAX[pct] = hit[0]["id"] if hit else None
    return _TAX[pct]

_LEDGER = []
def omzet_rekening():
    """Neem de omzetrekening over van de meest recente offerte, zodat nieuwe concepten hetzelfde boeken."""
    if not _LEDGER:
        try:
            recent = mb("GET", "/estimates.json?per_page=10&filter=" + urllib.parse.quote("state:all"))
            ids = [d.get("ledger_account_id") for e in recent for d in (e.get("details") or []) if d.get("ledger_account_id")]
            _LEDGER.append(max(set(ids), key=ids.count) if ids else None)
        except RuntimeError:
            _LEDGER.append(None)
    return _LEDGER[0]

def contact_voor(k):
    for q in [k.get("email"), k.get("bedrijf")]:
        if not q: continue
        res = mb("GET", "/contacts.json?query=" + urllib.parse.quote(q))
        for c in res:
            naam = (c.get("company_name") or f"{c.get('firstname') or ''} {c.get('lastname') or ''}").strip().lower()
            if (k.get("email") and k["email"].lower() == (c.get("email") or "").lower()) or naam == (k.get("bedrijf") or "").strip().lower():
                return c["id"], False
    delen = (k.get("contact") or "").split()
    nieuw = {"contact": {"company_name": "" if k.get("particulier") else k.get("bedrijf", ""),
                         "firstname": delen[0] if delen else "", "lastname": " ".join(delen[1:]) if len(delen) > 1 else ("" if delen else k.get("bedrijf", "")),
                         "email": k.get("email", ""), "phone": k.get("telefoon", ""), "city": k.get("plaats", "")}}
    return mb("POST", "/contacts.json", nieuw)["id"], True

def multipart(naam, data, ctype="application/pdf"):
    grens = uuid.uuid4().hex
    body = (f"--{grens}\r\nContent-Disposition: form-data; name=\"file\"; filename=\"{naam}\"\r\nContent-Type: {ctype}\r\n\r\n").encode() + data + f"\r\n--{grens}--\r\n".encode()
    return body, f"multipart/form-data; boundary={grens}"

def fotos_pdf(beelden, budget):
    """Alle opnamefoto's in één PDF (zoals nu met fotos.pdf), verkleind tot hij binnen het budget past."""
    from PIL import Image
    imgs = []
    for b in beelden:
        try: imgs.append(Image.open(io.BytesIO(b)).convert("RGB"))
        except Exception: pass
    if not imgs: return None
    for maat, kwal in [(1600, 80), (1280, 72), (1024, 65), (800, 60)]:
        kl = []
        for im in imgs:
            c = im.copy(); c.thumbnail((maat, maat)); kl.append(c)
        out = io.BytesIO(); kl[0].save(out, "PDF", save_all=True, append_images=kl[1:], quality=kwal, resolution=150)
        if out.tell() <= budget: return out.getvalue()
    return out.getvalue() if out.tell() <= budget else None


def verwerk(item):
    pad = f"{WACHTRIJ}/{item['name']}"
    req = json.loads(g_read(pad) or b"{}")
    if req.get("status") != "wachtrij":
        return None
    try:
        cid, nieuw = contact_voor(req["klant"])
        tax = btw_id(float(req.get("btw") or 21))
        led = omzet_rekening()
        regels = {}
        for i, r in enumerate(req["regels"]):
            d = {"description": r["omschrijving"], "amount": f"{float(r['aantal']):g}", "price": f"{float(r['prijs']):.2f}"}
            if tax: d["tax_rate_id"] = tax
            if led: d["ledger_account_id"] = led
            regels[str(i)] = d
        est = mb("POST", "/estimates.json", {"estimate": {"contact_id": cid, "reference": req.get("referentie", "")[:250],
                 "estimate_date": dt.date.today().isoformat(), "prices_are_incl_tax": False,
                 "pre_text": req.get("pre_text", ""), "post_text": req.get("post_text", ""), "details_attributes": regels}})
        bijl, fout = [], []
        for item in g_list(BIJLAGEN):
            if item.get("file") and item["name"].lower().endswith(".pdf"):
                d = g_read(f"{BIJLAGEN}/{item['name']}")
                if d: bijl.append((item["name"], d))
        ruimte = MAX_BIJLAGEN - sum(len(d) for _, d in bijl)
        beelden = [b for b in (g_read(f) for f in req.get("fotos", [])) if b]
        if beelden:
            pdf = fotos_pdf(beelden, max(ruimte, 0))
            if pdf: bijl.append((f"Foto's opname {req['klant']['bedrijf']}.pdf"[:120], pdf))
            else: fout.append("foto's (te groot)")
        for naam, d in bijl:
            body, ct = multipart(naam, d)
            try: mb("POST", f"/estimates/{est['id']}/attachments.json", body, ct)
            except RuntimeError as e: fout.append(naam); print("  Bijlage:", e)
        fotos_ok, fotos_fout = len(beelden), fout
        req.update(status="concept", moneybird={"estimateId": est["id"], "contactId": cid, "nieuwContact": nieuw, "fotos": fotos_ok,
                   "fotosMislukt": fotos_fout, "verwerkt": dt.datetime.now(dt.timezone.utc).isoformat(timespec="seconds")})
        print(f"  {req['klant']['bedrijf']}: concept {est['id']}{' (nieuw contact)' if nieuw else ''}, {fotos_ok} foto's")
    except RuntimeError as e:
        req.update(status="fout", fout=str(e)[:400])
        print(f"  {req['klant'].get('bedrijf')}: FOUT {e}")
        if " 401" in str(e) or " 403" in str(e):
            print("  -> De Moneybird-token mist rechten. Maak in Moneybird een API-token met rechten voor Offertes en Contacten en zet die in TOKEN_CLEANING.")
    g_write(pad, json.dumps(req, ensure_ascii=False, indent=1).encode())
    return req["status"]


def main():
    global GT
    if not MT: sys.exit("TOKEN_CLEANING ontbreekt")
    GT = graph_token()
    items = [i for i in g_list(WACHTRIJ) if i.get("file") and i["name"].endswith(".json")]
    res = [r for r in (verwerk(i) for i in items) if r]
    print(f"Wachtrij: {len(items)} bestanden, {res.count('concept')} concept(en) aangemaakt, {res.count('fout')} fout")


if __name__ == "__main__":
    main()
