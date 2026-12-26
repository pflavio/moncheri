"""Offline-Regressionstest für das Bestellformular (Chromium, keine echten Netzzugriffe).

    uv run --with playwright python tools/test_form.py

Jede Anfrage wird im Browser abgefangen: Seite und Katalog kommen aus docs/, Fotos sind
Platzhalter, die Apps-Script-Brücke ist nachgebaut (mit bridgeClient_ aus Code.gs).
"""
import argparse
import copy
import json
import re
import sys
from pathlib import Path

from playwright.sync_api import expect, sync_playwright

ROOT = Path(__file__).resolve().parents[1]
SITE = "https://moncheri.pflavio.com"
EXEC_PATH = "/macros/s/TEST_offline_mock/exec"
SANDBOX = "https://n-mock-script.googleusercontent.com"
TOKEN = "a" * 64
CATALOG = json.loads((ROOT / "docs" / "katalog.json").read_text(encoding="utf-8"))
PHOTO = ('<svg xmlns="http://www.w3.org/2000/svg" width="800" height="1000">'
         '<rect width="100%" height="100%" fill="#ddd"/></svg>')
VIEWPORTS = {"mobil-320": (320, 640), "mobil-390": (390, 844), "desktop": (1280, 800)}


def arguments():
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--html", type=Path, default=ROOT / "docs" / "index.html")
    parser.add_argument("--back", help="CSS-Selektor, der von der Bestellung zum Sortiment zurückführt")
    parser.add_argument("--headed", action="store_true")
    parser.add_argument("--chromium", help="Pfad zu einer Chromium-Binärdatei")
    parser.add_argument("--screenshots", type=Path, help="Verzeichnis für Bildschirmfotos")
    return parser.parse_args()


ARGS = arguments()


def cents(text):
    """'1.234,50 €' -> 123450"""
    match = re.search(r"(\d[\d.]*),(\d\d)", text)
    assert match, f"Kein Betrag in {text!r}"
    return int(match[1].replace(".", "")) * 100 + int(match[2])


def euro(value):
    return f"{value // 100:,}".replace(",", ".") + f",{value % 100:02d}"


def groups():
    found = {}
    for item in CATALOG:
        found.setdefault(item.get("model") or item["name"], []).append(item)
    return found


def by_id(item_id):
    return next(item for item in CATALOG if item["id"] == item_id)


class Session:
    def __init__(self, browser, size, member=False):
        self.errors, self.blocked, self.calls, self.backend = [], [], [], []
        self.member = member
        self.fail_submits = 0
        self.products = copy.deepcopy(CATALOG)
        for item in self.products:
            item["cents"] = item["baseCents"] + item["stitchCents"]
        self.context = browser.new_context(
            viewport={"width": size[0], "height": size[1]}, locale="de-DE",
            timezone_id="Europe/Berlin", service_workers="block")
        self.context.set_default_timeout(5000)
        self.context.route("**/*", self.route)
        self.context.expose_function("mockRpc", self.rpc)
        self.page = self.context.new_page()
        self.page.on("pageerror", lambda error: self.errors.append(str(error)))
        self.page.goto(SITE + "/" + (f"#k={TOKEN}" if member else ""))
        expect(self.page.locator("button.product").first).to_be_visible()
        if member:
            # Der Katalog erscheint vor der Verbindung; der Testhinweis erst danach.
            expect(self.page.locator("#notice")).to_contain_text("Das ist ein Probelauf.")

    def route(self, route):
        url = route.request.url.split("#")[0]
        path = url.split("?")[0]
        if path in (SITE + "/", SITE + "/index.html"):
            return route.fulfill(body=ARGS.html.read_bytes(), content_type="text/html; charset=utf-8")
        if path == SITE + "/katalog.json":
            return route.fulfill(json=CATALOG)
        if self.member and path == SITE + "/konfiguration.json":
            return route.fulfill(json={"webApp": "https://script.google.com" + EXEC_PATH})
        if self.member and path == "https://script.google.com" + EXEC_PATH:
            self.backend.append(url)
            channel = url.split("bridge=")[1]
            return route.fulfill(content_type="text/html", body=(
                f'<!doctype html><iframe src="{SANDBOX}/bridge?bridge={channel}"></iframe>'))
        if self.member and path == SANDBOX + "/bridge":
            return route.fulfill(content_type="text/html", body=self.bridge(url.split("bridge=")[1]))
        if route.request.resource_type == "image":
            return route.fulfill(body=PHOTO, content_type="image/svg+xml")
        if not path.endswith("/favicon.ico"):
            self.blocked.append(url)
        return route.abort()

    def bridge(self, channel):
        source = (ROOT / "apps-script" / "Code.gs").read_text(encoding="utf-8")
        client = re.search(r"^function bridgeClient_\(.*?^}", source, re.M | re.S)[0]
        stub = """
          const runner=(ok,fail)=>({
            withSuccessHandler:f=>runner(f,fail), withFailureHandler:f=>runner(ok,f),
            getCatalog:(...a)=>call('getCatalog',a,ok,fail), submitOrder:(...a)=>call('submitOrder',a,ok,fail)});
          const call=(method,args,ok,fail)=>window.mockRpc(method,args)
            .then(r=>r.error?fail(new Error(r.error)):ok(r.value));
          window.google={script:{run:runner()}};
        """
        return f"<!doctype html><script>{stub}\n{client}\nbridgeClient_({json.dumps(channel)});</script>"

    def rpc(self, method, args):
        self.calls.append((method, args))
        assert args[0] == TOKEN, "Falscher Einladungsschlüssel"
        if method == "getCatalog":
            return {"value": {"open": True, "deadline": "2099-12-31", "privacy": "",
                              "payment": "Das ist ein Probelauf.\nTestzahlung", "products": self.products}}
        if self.fail_submits:
            self.fail_submits -= 1
            return {"error": "Simulierter Verbindungsfehler."}
        total = sum(line["cents"] * line["qty"] for line in args[1]["items"])
        return {"value": {"ref": "MC-TEST", "total": total, "payment": "Testzahlung"}}

    # --- Bedienung -----------------------------------------------------------

    def dialog(self):
        return self.page.locator("dialog:visible, [role=dialog]:visible").filter(
            has=self.page.locator("form.controls"))

    def open(self, model):
        self.to_catalog()
        self.page.locator("button.product").filter(has_text=model).click()
        expect(self.dialog()).to_have_count(1)
        return self.dialog().locator("form.controls:visible")

    def close(self):
        self.page.keyboard.press("Escape")
        expect(self.dialog()).to_have_count(0)

    def to_cart(self):
        if not self.page.locator("section.cart").is_visible():
            self.page.locator("button#basket").click()
        expect(self.page.locator("section.cart")).to_be_visible()

    def to_catalog(self):
        product = self.page.locator("button.product").first
        if product.is_visible():
            return
        if ARGS.back:
            self.page.locator(ARGS.back).click()
        else:
            names = re.compile(r"zurück|weiter (einkaufen|stöbern|aussuchen)|sortiment|modelle|artikel ansehen", re.I)
            back = self.page.get_by_role("button", name=names).or_(
                self.page.get_by_role("link", name=names)).filter(visible=True)
            if back.count():
                back.first.click()
            elif self.page.locator("button#basket").is_visible():
                self.page.locator("button#basket").click()
                if not product.is_visible():
                    self.page.go_back()
            else:
                self.page.go_back()
        expect(product, "Kein Weg zurück zum Sortiment (ggf. --back SELEKTOR angeben)").to_be_visible()

    # --- Prüfungen -----------------------------------------------------------

    def no_overflow(self, where):
        problems = self.page.evaluate("""() => {
          const out=[], root=document.documentElement, width=root.clientWidth;
          if(root.scrollWidth>width+1) out.push(`Seite ${root.scrollWidth}px > ${width}px`);
          const dialog=[...document.querySelectorAll('dialog,[role=dialog]')].find(d=>d.checkVisibility());
          const scope=dialog||document.body;
          if(dialog){
            const r=dialog.getBoundingClientRect();
            if(r.left<-1||r.right>width+1||r.top<-1||r.bottom>innerHeight+1) out.push('Dialog ragt aus dem Fenster');
            for(const n of [dialog,...dialog.querySelectorAll('*')]){
              const x=getComputedStyle(n).overflowX;
              if((x==='auto'||x==='scroll') && n.scrollWidth>n.clientWidth+1) out.push('Dialog scrollt seitlich');
            }
          }
          for(const n of scope.querySelectorAll('button,input,select,a,p,strong,li,img,label')){
            if(!n.checkVisibility()||n.closest('.sr')) continue;
            const r=n.getBoundingClientRect(), box=(dialog||root).getBoundingClientRect();
            const left=dialog?box.left:0, right=dialog?box.right:width;
            if(r.width && (r.left<left-1||r.right>right+1))
              out.push(`${n.tagName} "${(n.textContent||n.id).trim().slice(0,40)}" ragt seitlich heraus`);
          }
          return out;
        }""")
        assert not problems, f"Überlauf ({where}): " + "; ".join(problems[:5])

    def shot(self, name):
        if ARGS.screenshots:
            ARGS.screenshots.mkdir(parents=True, exist_ok=True)
            self.page.screenshot(path=ARGS.screenshots / f"{name}.png")

    def finish(self):
        assert not self.errors, f"JavaScript-Fehler: {self.errors}"
        assert not self.blocked, f"Unerwartete Netzzugriffe: {self.blocked}"
        self.context.close()


def field(form, label, tag="select"):
    return form.locator("label").filter(has_text=re.compile("^" + re.escape(label))).locator(tag)


def choose_variant(form, item):
    edition, _, cut = (item.get("fit") or "Standard").partition(" · ")
    if field(form, "Ausführung").is_visible():
        field(form, "Ausführung").select_option(edition)
    if cut:
        field(form, "Passform").select_option(cut)


def add(session, item_id, qty=1, own=False, size=None, note=None):
    item = by_id(item_id)
    form = session.open(item.get("model") or item["name"])
    choose_variant(form, item)
    size = size or item["sizes"][0]
    form.locator("label").filter(has_text=re.compile("^Größe")).locator("select").select_option(size)
    field(form, "Farbe").select_option(item["colors"][0])
    field(form, "Menge", "input").fill(str(qty))
    field(form, "Bestellart").select_option("own" if own else "bundle")
    if note is not None:
        field(form, "Wunschtext", "input").fill(note)
    form.locator("button[type=submit]").click()
    if session.dialog().count():
        session.close()


def check_cart(session, expected):
    """expected: Liste aus (item_id, Menge, own)."""
    session.to_cart()
    page = session.page
    lines = page.locator("#lines > li")
    expect(lines).to_have_count(len(expected))
    base = stitch = 0
    for index, (item_id, qty, own) in enumerate(expected):
        item = by_id(item_id)
        line_base = 0 if own else item["baseCents"] * qty
        line_stitch = item["stitchCents"] * qty
        base, stitch = base + line_base, stitch + line_stitch
        line = lines.nth(index)
        expect(line).to_contain_text(f"{qty} ×")
        expect(line).to_contain_text("Nur Veredelung" if own else "Artikel + Veredelung")
        expect(line).to_contain_text(euro(line_base + line_stitch))
    assert cents(page.locator("#total").inner_text()) == base + stitch, "Gesamtbetrag falsch"
    if expected:
        assert cents(page.locator("#base-total").inner_text()) == base, "Artikelkosten falsch"
        assert cents(page.locator("#stitch-total").inner_text()) == stitch, "Veredelungskosten falsch"
        expect(page.locator("#send")).to_be_enabled()
    else:
        expect(page.locator("#subtotals")).to_be_hidden()
        expect(page.locator("#send")).to_be_disabled()
    return base + stitch


def test_variants(browser, name, size):
    session = Session(browser, size)
    expect(session.page.locator("button.product")).to_have_count(len(groups()))
    expect(session.page.locator("#deadline")).to_have_text("30.01.2027")
    expect(session.page.locator(".deadline")).to_contain_text("Bestellung und Zahlung bis")
    session.no_overflow(f"{name} Sortiment")
    session.shot(f"{name}-sortiment")
    for method, count in (("Druck", 1), ("Stick", 5), ("", len(groups()))):
        session.page.locator(f'[data-filter="{method}"]').click()
        expect(session.page.locator("button.product:visible")).to_have_count(count)
    session.page.locator("#help").click()
    expect(session.page.locator("#info details[open]")).to_have_count(2)
    for model, variants in groups().items():
        form = session.open(model)
        for item in variants:
            choose_variant(form, item)
            for label, values in (("Größe", item["sizes"]), ("Farbe", item["colors"])):
                options = form.locator("label").filter(
                    has_text=re.compile("^" + label)).locator("option").all_inner_texts()
                assert options == values, f"{item['id']} {label}: {options} statt {values}"
            total = item["baseCents"] + item["stitchCents"]
            method = field(form, "Bestellart")
            method.select_option("bundle")
            for amount in (item["baseCents"], item["stitchCents"], total):
                expect(form.locator(".breakdown")).to_contain_text(euro(amount))
            expect(form.locator(".self-supply")).to_be_hidden()
            method.select_option("own")
            expect(form.locator(".breakdown")).to_contain_text(re.compile("^Nur .*" + euro(item["stitchCents"])))
            expect(form.locator(".self-supply")).to_be_visible()
            expect(field(form, "Wunschtext", "input")).to_be_hidden()
            session.no_overflow(f"{name} Dialog {item['id']}")
        session.shot(f"{name}-dialog-{variants[0]['id']}")
        session.close()
    session.finish()


def test_demo(browser, name, size):
    session = Session(browser, size)
    page = session.page
    session.to_cart()
    check_cart(session, [])

    tshirt, slim, suit = "stretch-h-normal", "stretch-h-slim", "jako-power-d"
    add(session, tshirt, qty=2)
    add(session, tshirt)                        # gleiche Auswahl wird zusammengefasst
    add(session, slim, own=True)
    add(session, suit, size=by_id(suit)["sizes"][-1])
    check_cart(session, [(tshirt, 3, False), (slim, 1, True), (suit, 1, False)])
    session.no_overflow(f"{name} Bestellung")
    session.shot(f"{name}-bestellung")

    page.locator("#lines > li").nth(1).locator("button.remove").click()
    check_cart(session, [(tshirt, 3, False), (suit, 1, False)])
    while page.locator("#lines button.remove").count():
        page.locator("#lines button.remove").first.click()
    check_cart(session, [])

    add(session, "polo-d", qty=2, own=True)
    total = check_cart(session, [("polo-d", 2, True)])
    page.locator("#send").click()               # Name fehlt: kein Beleg
    expect(page.locator("#receipt")).to_be_hidden()
    page.locator("#who").fill("Test Person")
    page.locator("#send").click()
    expect(page.locator("#receipt")).to_be_visible()
    expect(page.locator("#receipt-title")).to_have_text("Vorschau abgeschlossen")
    assert cents(page.locator("#receipt-total").inner_text()) == total
    expect(page.locator("#ref")).to_have_text("Test Person")
    expect(page.locator("#payment")).to_contain_text("Bitte zahle dafür nichts")
    expect(page.locator("#receipt-note")).to_contain_text("Kiste im Container")
    session.no_overflow(f"{name} Beleg")
    session.shot(f"{name}-beleg")
    session.finish()


def test_member(browser, name, size):
    """Mitgliederlink mit nachgebauter Apps-Script-Brücke: Wunschtext, Fehler, Wiederholung."""
    session = Session(browser, size, member=True)
    page = session.page
    next(p for p in session.products if p["id"] == "polo-h")["custom"] = True
    page.reload()
    expect(page.locator("#notice")).to_contain_text("Das ist ein Probelauf.")
    expect(page.locator("#deadline")).to_have_text("31.12.2099")
    expect(page.locator(".deadline")).to_contain_text("Bestellung und Zahlung bis")
    add(session, "polo-h", qty=2, note="Pétanque")
    add(session, "mt500-d", own=True)
    session.to_cart()
    expect(page.locator("#lines > li").first).to_contain_text("Pétanque")
    total = check_cart(session, [("polo-h", 2, False), ("mt500-d", 1, True)])

    session.fail_submits = 1
    page.locator("#who").fill("Test Person")
    page.locator("#send").click()
    expect(page.locator("#status")).to_contain_text("Simulierter Verbindungsfehler")
    expect(page.locator("#send")).to_have_text("Bestellbestätigung abrufen")
    expect(page.locator("#lines button.remove").first).to_be_disabled()
    page.locator("#send").click()
    expect(page.locator("#receipt")).to_be_visible()
    assert cents(page.locator("#receipt-total").inner_text()) == total

    orders = [args[1] for method, args in session.calls if method == "submitOrder"]
    assert len(orders) == 2 and orders[0] == orders[1], "Wiederholung muss dieselbe Anfrage senden"
    assert orders[0]["name"] == "Test Person"
    sent = [(x["id"], x["qty"], x["mode"], x["cents"], x["text"]) for x in orders[0]["items"]]
    assert sent == [("polo-h", 2, "bundle", 4000, "Pétanque"), ("mt500-d", 1, "own", 1500, "")], sent

    page.reload()                               # Beleg bleibt, keine dritte Bestellung
    expect(page.locator("#receipt")).to_be_visible()
    assert sum(method == "submitOrder" for method, _ in session.calls) == 2
    assert session.backend, "Brücke wurde nicht verwendet"
    session.finish()


def main():
    failures = 0
    with sync_playwright() as playwright:
        browser = playwright.chromium.launch(headless=not ARGS.headed, executable_path=ARGS.chromium)
        for test in (test_variants, test_demo, test_member):
            for name, size in VIEWPORTS.items():
                label = f"{test.__name__} [{name}]"
                try:
                    test(browser, name, size)
                    print("OK    ", label)
                except Exception as error:  # alle Fälle ausführen, dann gesammelt scheitern
                    failures += 1
                    print("FEHLER", label, "\n      ", str(error).strip().replace("\n", "\n       ")[:900])
                finally:
                    for context in browser.contexts:
                        context.close()
        browser.close()
    print(f"\n{failures} Fehler" if failures else "\nAlle Prüfungen bestanden.")
    return bool(failures)


if __name__ == "__main__":
    sys.exit(main())
