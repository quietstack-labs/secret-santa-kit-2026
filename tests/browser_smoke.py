"""Optional end-to-end smoke test of site/index.html in a headless browser (needs `playwright install chromium`).
Run: python tests/browser_smoke.py [outdir]"""
import os
import pathlib
import sys

from playwright.sync_api import sync_playwright

ROOT = pathlib.Path(__file__).resolve().parents[1]
URL = (ROOT / "site" / "index.html").as_uri()
OUT = sys.argv[1] if len(sys.argv) > 1 else None

with sync_playwright() as p:
    b = p.chromium.launch()
    for scheme, vp in (("light", {"width": 1200, "height": 900}), ("dark", {"width": 390, "height": 844})):
        ctx = b.new_context(viewport=vp, color_scheme=scheme)
        ctx.grant_permissions(["clipboard-read", "clipboard-write"])
        pg = ctx.new_page()
        errors = []
        pg.on("pageerror", lambda e: errors.append(str(e)))
        pg.goto(URL)
        pg.fill("#names", "Alex\nSam\nJordan\nTaylor\nMorgan\nRiley")
        pg.fill("#excl", "Alex & Sam\nJordan > Taylor")
        pg.click("#drawBtn")
        assert pg.locator("#people li").count() == 6
        assert "Drawn!" in pg.inner_text("#msg")
        pg.on("dialog", lambda d: d.accept())
        pg.click("#showAll")
        rows = pg.locator("#tbody tr").all_inner_texts()
        pairs = dict(r.split("\t") for r in rows)
        assert pairs["Alex"] != "Sam" and pairs["Sam"] != "Alex" and pairs["Jordan"] != "Taylor"
        assert all(k != v for k, v in pairs.items()) and len(set(pairs.values())) == 6
        if OUT:
            pg.screenshot(path=os.path.join(OUT, f"site-{scheme}.png"), full_page=scheme == "light")
        # private link -> reveal view
        link = pg.evaluate("location.href.split('#')[0]") + "#r=" + pg.evaluate(
            "SecretSanta.encodeReveal({g:'Alex', r:%r, e:'Office party', b:'$25'})" % pairs["Alex"])
        pg.goto(link)
        pg.reload()
        assert pg.is_visible("#revealView") and not pg.is_visible("#tool")
        assert pg.inner_text("#rvHello") == "Hi Alex!"
        assert not pg.is_visible("#rvName")
        pg.click("#rvBtn")
        assert pg.inner_text("#rvName") == pairs["Alex"]
        if OUT:
            pg.screenshot(path=os.path.join(OUT, f"reveal-{scheme}.png"))
        # impossible case
        pg.click("#rvOwn")
        pg.fill("#names", "A\nB\nC\nD")
        pg.fill("#excl", "A, B, C")
        pg.click("#drawBtn")
        assert "impossible" in pg.inner_text("#msg")
        # no horizontal scroll on mobile
        assert pg.evaluate("document.documentElement.scrollWidth <= window.innerWidth + 1")
        assert not errors, errors
        ctx.close()
    b.close()
print("browser smoke OK")
