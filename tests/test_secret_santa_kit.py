import json
import os
import re
import shutil
import subprocess
import sys
import zipfile

import pytest
from openpyxl import load_workbook

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
import build  # noqa: E402

DIST = os.path.join(ROOT, "dist")
IMG = os.path.join(ROOT, "images")
SITE = os.path.join(ROOT, "site")
XLSX = os.path.join(DIST, "secret-santa-kit-2026.xlsx")
PDFS = {"Letter": os.path.join(DIST, "secret-santa-kit-2026-printable-USLetter.pdf"),
        "A4": os.path.join(DIST, "secret-santa-kit-2026-printable-A4.pdf")}
SAMPLE = os.path.join(DIST, "secret-santa-kit-2026-free-sample.pdf")
EXPECTED_SHEETS = ["Start", "Participants", "Exclusions", "Draw Template", "Assignments", "Wishlists",
                   "Gift Tracker", "Swap Game", "Party Checklist"]
KIT_URL = "https://playmaster72.gumroad.com/l/secret-santa-kit-2026"
HOLIDAY_CYBER = "https://playmaster72.gumroad.com/l/holiday-planner-2026?offer_code=CYBER40"
LIVE = "https://quietstack-labs.github.io/secret-santa-kit-2026/"

needs_dist = pytest.mark.skipif(not os.path.exists(XLSX), reason="run build.py first (dist/ is not in the repo)")


@pytest.fixture(scope="session")
def wb():
    return load_workbook(XLSX)


# ---------------------------------------------------------------- draw templates (pure python)
def test_draw_templates_are_valid_single_cycle_derangements():
    tpl = build.draw_templates()
    assert len(tpl) == build.DT_SETS
    for s in tpl:
        for n, rec in tpl[s].items():
            assert sorted(rec) == list(range(1, n + 1)), (s, n)
            assert all(r != g for g, r in enumerate(rec, 1)), (s, n)
            # single cycle: following giver -> receiver visits everyone
            seen, cur = set(), 1
            while cur not in seen:
                seen.add(cur)
                cur = rec[cur - 1]
            assert len(seen) == n
            if n > 2:  # no two people simply swap gifts
                assert all(rec[rec[g - 1] - 1] != g for g in range(1, n + 1))


def test_draw_templates_are_deterministic_and_differ_between_sets():
    a, b = build.draw_templates(), build.draw_templates()
    assert a == b
    assert a[0][10] != a[1][10] or a[1][10] != a[2][10]


def test_sattolo_small_sizes():
    import random
    rng = random.Random(1)
    for n in range(2, 40):
        p = build.sattolo(n, rng)
        assert sorted(p) == list(range(n)) and all(p[i] != i for i in range(n))


# ---------------------------------------------------------------- workbook
@needs_dist
def test_sheet_names_and_no_macros(wb):
    assert wb.sheetnames == EXPECTED_SHEETS
    with zipfile.ZipFile(XLSX) as z:
        assert not any("vbaProject" in n for n in z.namelist())


@needs_dist
def test_draw_template_sheet_has_no_formulas_and_matches_build(wb):
    ws = wb["Draw Template"]
    tpl = build.draw_templates()
    for row in ws.iter_rows():
        for c in row:
            assert not (isinstance(c.value, str) and c.value.startswith("=")), c.coordinate
    width = len(build.DT_SIZES) + 2
    for s in range(build.DT_SETS):
        start = 1 + s * width
        assert ws.cell(row=build.DT_ROW0 - 3, column=start).value == f"DRAW {'ABC'[s]}"
        for k, n in enumerate(build.DT_SIZES):
            col = start + 1 + k
            assert ws.cell(row=build.DT_ROW0 - 2, column=col).value == n
            got = [ws.cell(row=build.DT_ROW0 + g, column=col).value for g in range(n)]
            assert got == tpl[s][n]
            assert ws.cell(row=build.DT_ROW0 + n, column=col).value is None


@needs_dist
def test_participants_numbered_1_to_30(wb):
    ws = wb["Participants"]
    assert [ws[f"A{r}"].value for r in range(build.P_FIRST, build.P_LAST + 1)] == list(range(1, 31))
    assert ws["C4"].value == "Email (optional)"


@needs_dist
def test_assignment_checks(wb):
    ws = wb["Assignments"]
    r = build.AS_FIRST
    assert ws[f"B{r}"].value == f'=IF(Participants!B{build.P_FIRST}="","",Participants!B{build.P_FIRST})'
    f = ws[f"E{r}"].value
    for needle in ("Draws themselves!", "Receiver used twice!", "Excluded pair!", "Both ways", "COUNTIFS"):
        assert needle in f
    assert "INDEX(Participants!" in ws[f"D{r}"].value


@needs_dist
def test_exclusions_validation(wb):
    ws = wb["Exclusions"]
    formulas = [dv.formula1 for dv in ws.data_validations.dataValidation]
    assert any("Participants!$B$5:$B$34" in f for f in formulas)
    assert any("Both ways" in f for f in formulas)


@needs_dist
def test_tracker_swap_checklist(wb):
    ws = wb["Gift Tracker"]
    assert ws["A5"].value == "=Assignments!B5" and ws["B5"].value == "=Assignments!D5"
    assert "Start!$C$7" in ws["D5"].value
    sw = wb["Swap Game"]
    assert sw["C3"].value == 3
    assert "COUNTIFS" in sw[f"F{build.SW_FIRST}"].value and "FROZEN" in sw[f"G{build.SW_FIRST}"].value
    rules = [sw.cell(row=5 + i, column=10).value for i in range(len(build.SWAP_RULES))]
    assert rules == build.SWAP_RULES
    pc = wb["Party Checklist"]
    tasks = [pc[f"B{r}"].value for r in range(5, 60) if pc[f"B{r}"].value]
    assert sum(len(t) for _, t in build.CHECKLIST) <= len(tasks)


@needs_dist
def test_start_links(wb):
    ws = wb["Start"]
    links = [c.hyperlink.target for row in ws.iter_rows() for c in row if c.hyperlink]
    assert LIVE in links and build.HOLIDAY_URL in links


# ---------------------------------------------------------------- PDFs / images / zip
@needs_dist
@pytest.mark.parametrize("size", ["Letter", "A4"])
def test_printable_pdf(size):
    fitz = pytest.importorskip("pymupdf")
    doc = fitz.open(PDFS[size])
    assert doc.page_count == len(build.page_plan()) == 11
    text = "".join(p.get_text() for p in doc)
    for needle in ("You're invited!", "My wishlist", "YOU ARE THE SECRET SANTA FOR", "Merry & Bright",
                   "Secret Santa rules", "White Elephant rules", "Yankee Swap rules", "Swap turn tracker",
                   "Party checklist"):
        assert needle in text, needle
    w = doc[0].rect.width
    assert abs(w - (612 if size == "Letter" else 595.3)) < 1


@needs_dist
def test_free_sample_is_one_page_and_published():
    fitz = pytest.importorskip("pymupdf")
    doc = fitz.open(SAMPLE)
    assert doc.page_count == 1
    assert "Free sample" in doc[0].get_text()
    with open(SAMPLE, "rb") as a, open(os.path.join(SITE, os.path.basename(SAMPLE)), "rb") as b:
        assert a.read() == b.read()


@needs_dist
def test_images():
    from PIL import Image
    sizes = {"cover-1280x720.png": (1280, 720), "thumbnail-600.png": (600, 600),
             "preview-1-printables.png": (1280, 720), "preview-2-rules.png": (1280, 720),
             "preview-3-spreadsheet.png": (1280, 720)}
    for n, s in sizes.items():
        assert Image.open(os.path.join(IMG, n)).size == s


@needs_dist
def test_release_zip():
    assert os.path.exists(build.ZIP_PATH)
    with zipfile.ZipFile(build.ZIP_PATH) as z:
        names = set(z.namelist())
    expected = {f"secret-santa-kit-2026/{f}" for f in build.RELEASE_FILES + ["README.md", "LICENSE.txt"]}
    assert names == expected


# ---------------------------------------------------------------- site
def read(path):
    with open(os.path.join(SITE, path), encoding="utf-8") as f:
        return f.read()


def test_site_seo():
    html = read("index.html")
    assert "<title>Free Secret Santa Generator (No Sign-Up, With Exclusions) 2026</title>" in html
    assert re.search(r'<meta name="description" content="[^"]{80,170}">', html)
    assert f'<link rel="canonical" href="{LIVE}">' in html
    for p in ("og:title", "og:description", "og:image", "og:url", "twitter:card"):
        assert p in html
    blocks = re.findall(r'<script type="application/ld\+json">(.*?)</script>', html, re.S)
    data = [json.loads(b) for b in blocks]
    faq = next(d for d in data if d["@type"] == "FAQPage")
    questions = [q["name"] for q in faq["mainEntity"]]
    assert len(questions) >= 5
    for q in questions:  # visible FAQ matches structured data
        assert f"<summary>{q}</summary>" in html, q
    assert "sitemap.xml" in read("robots.txt") and LIVE in read("sitemap.xml")


def test_site_links_and_privacy():
    html = read("index.html")
    assert f'href="{KIT_URL}"' in html
    assert f'href="{HOLIDAY_CYBER}"' in html and "CYBER40" in html
    assert 'href="https://quietstack-labs.github.io/"' in html
    assert '<script src="draw.js"></script>' in html
    # no third-party scripts, analytics or form posts
    assert not re.search(r'<script[^>]+src="https?://', html)
    for bad in ("googletagmanager", "google-analytics", "gtag(", "fetch(", "XMLHttpRequest", "<form action"):
        assert bad not in html
    assert "innerHTML" not in html  # user-supplied names are only ever written with textContent
    assert 'name="viewport"' in html and "prefers-color-scheme: dark" in html


def test_paid_files_are_not_in_site():
    for root, _, files in os.walk(SITE):
        if ".git" in root:
            continue
        for f in files:
            assert not f.endswith((".xlsx", ".zip")), f
            assert not (f.endswith(".pdf") and "printable" in f), f


@pytest.mark.skipif(shutil.which("node") is None, reason="node not installed")
def test_draw_js_unit_tests_pass_in_node():
    r = subprocess.run(["node", "--test", os.path.join(ROOT, "tests", "draw.test.js")],
                       capture_output=True, text=True, encoding="utf-8")
    assert r.returncode == 0, r.stdout + r.stderr
    m = re.search(r"pass (\d+)", r.stdout)
    assert m and int(m.group(1)) >= 10
