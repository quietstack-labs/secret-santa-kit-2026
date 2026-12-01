"""Build script for the Secret Santa & Gift Exchange Organizer Kit 2026 (Quietstack Labs).

Produces:
  dist/secret-santa-kit-2026.xlsx
  dist/secret-santa-kit-2026-printable-USLetter.pdf
  dist/secret-santa-kit-2026-printable-A4.pdf
  dist/secret-santa-kit-2026-free-sample.pdf      (1 page: gift tags)
  site/secret-santa-kit-2026-free-sample.pdf      (copy for the landing page)
  images/cover-1280x720.png, images/thumbnail-600.png, images/preview-1..3.png (+ copies in site/img)
  ../secret-santa-kit-2026-v1.0.zip               (release zip: xlsx + PDFs + sample + README + LICENSE)
"""
import os
import random
import shutil
import zipfile

from openpyxl import Workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as CL
from openpyxl.worksheet.datavalidation import DataValidation

YEAR = 2026
VERSION = "1.0"
HERE = os.path.dirname(os.path.abspath(__file__))
DIST = os.path.join(HERE, "dist")
IMG = os.path.join(HERE, "images")
SITE = os.path.join(HERE, "site")
BRAND = "Quietstack Labs"
TITLE = "Secret Santa & Gift Exchange Organizer Kit 2026"
NAME = "secret-santa-kit-2026"
ZIP_PATH = os.path.join(os.path.dirname(HERE), f"{NAME}-v{VERSION}.zip")
TOOL_URL = "https://quietstack-labs.github.io/secret-santa-kit-2026/"
KIT_URL = "https://quietstack-labs.github.io/secret-santa-kit-2026/"
HOLIDAY_URL = "https://quietstack-labs.github.io/holiday-tipping-2026/"

SHEETS = ["Start", "Participants", "Exclusions", "Draw Template", "Assignments", "Wishlists",
          "Gift Tracker", "Swap Game", "Party Checklist"]

# ---------------------------------------------------------------- XLSX layout
MAXP = 30                          # participants supported by the spreadsheet
P_FIRST = 5                        # Participants: first data row (participant #1)
P_LAST = P_FIRST + MAXP - 1        # 34
EX_FIRST, EX_LAST = 5, 34          # Exclusions rows
AS_FIRST = 5                       # Assignments first row
AS_LAST = AS_FIRST + MAXP - 1
DT_SIZES = list(range(3, MAXP + 1))  # Draw Template: group sizes 3..30
DT_ROW0 = 8                        # Draw Template: row of giver #1
DT_SETS = 3                        # three alternative pre-generated draws (A, B, C)
SW_FIRST, SW_LAST = 6, 55          # Swap Game turn tracker rows
DRAW_SEED = 20261128
NAMES_EXAMPLE = ["Alex (example)", "Sam (example)", "Jordan (example)", "Taylor (example)"]

RED = "B23A48"       # berry red
PINE = "1F5F4A"      # evergreen
GOLD = "E2B04A"
F_TITLE = Font(name="Calibri", size=18, bold=True, color=RED)
F_SUB = Font(name="Calibri", size=10, italic=True, color="666666")
F_HEAD = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
F_BOLD = Font(name="Calibri", size=11, bold=True)
F_LINK = Font(name="Calibri", size=11, bold=True, color="1F5FBF", underline="single")
FILL_HEAD = PatternFill("solid", fgColor=RED)
FILL_PINE = PatternFill("solid", fgColor=PINE)
FILL_INPUT = PatternFill("solid", fgColor="FFF8E1")
FILL_TOTAL = PatternFill("solid", fgColor="F7E3E6")
FILL_SOFT = PatternFill("solid", fgColor="EAF3EF")
FILL_RED = PatternFill("solid", fgColor="F9D6D5")
FILL_GREEN = PatternFill("solid", fgColor="D5F5E3")
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
NUM = "#,##0.00"
RED_FONT = Font(color="C0392B", bold=True)
CUR = "Start!$C$8"
BUDGET = "Start!$C$7"


def sattolo(n, rng):
    """Random single-cycle permutation of 0..n-1 (no fixed points, no 2-person swaps when n > 2)."""
    p = list(range(n))
    for i in range(n - 1, 0, -1):
        j = rng.randrange(i)
        p[i], p[j] = p[j], p[i]
    return p


def draw_templates():
    """{set_index: {n: [receiver # for giver #1..n]}} — deterministic, pre-generated, formula-free."""
    rng = random.Random(DRAW_SEED)
    out = {}
    for s in range(DT_SETS):
        out[s] = {n: [x + 1 for x in sattolo(n, rng)] for n in DT_SIZES}
    return out


def header_row(ws, row, labels, start_col=1, fill=FILL_HEAD):
    for i, lab in enumerate(labels):
        c = ws.cell(row=row, column=start_col + i, value=lab)
        c.font, c.fill, c.border = F_HEAD, fill, BORDER
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def style_range(ws, ref, fill=None, fmt=None, font=None):
    for row in ws[ref]:
        for c in row:
            c.border = BORDER
            if fill:
                c.fill = fill
            if fmt:
                c.number_format = fmt
            if font:
                c.font = font


def widths(ws, ws_widths):
    for i, w in enumerate(ws_widths):
        ws.column_dimensions[CL(i + 1)].width = w


def title(ws, text, sub):
    ws["A1"] = text
    ws["A1"].font = F_TITLE
    ws["A2"] = sub
    ws["A2"].font = F_SUB


def build_start(wb):
    ws = wb.active
    ws.title = "Start"
    ws["A1"] = TITLE
    ws["A1"].font = Font(name="Calibri", size=20, bold=True, color=RED)
    ws["A2"] = f"by {BRAND}  ·  Excel & Google Sheets  ·  no macros"
    ws["A2"].font = F_SUB
    ws["A4"] = "YOUR EXCHANGE"
    ws["A4"].font = F_BOLD
    settings = [("Event name", "Office Secret Santa 2026"), ("Exchange date", "Fri Dec 18, 2026"),
                ("Spending limit per gift", 25), ("Currency symbol", "$"), ("Sign-up deadline", "Dec 4"),
                ("Draw date", "Dec 5"), ("Location / video link", ""), ("Organizer", "")]
    for i, (k, v) in enumerate(settings):
        r = 5 + i
        ws[f"A{r}"], ws[f"C{r}"] = k, v
        ws[f"C{r}"].fill, ws[f"C{r}"].border = FILL_INPUT, BORDER
    ws["C7"].number_format = NUM
    ws["A14"], ws["C14"] = "Participants signed up", f"=COUNTA(Participants!B{P_FIRST}:B{P_LAST})"
    ws["A15"], ws["C15"] = "Gifts bought", f"=COUNTIF('Gift Tracker'!H{AS_FIRST}:H{AS_LAST},\"?*\")"
    for r in (14, 15):
        style_range(ws, f"A{r}:C{r}", fill=FILL_TOTAL, font=F_BOLD)
    steps = [
        "HOW TO USE",
        "1. Fill in your exchange details above (yellow cells).",
        "2. Participants: list everyone (email optional). Their row number (#) is used for the draw.",
        "3. Exclusions: list couples / housemates who should not draw each other (Both ways or One way).",
        "4. Draw: EITHER use the free online generator (handles exclusions, sends private links):",
        "   " + TOOL_URL,
        "   OR use the Draw Template tab: pick the column for your group size and copy the receiver numbers",
        "   into Assignments column C. The template contains no formulas, so the draw never reshuffles.",
        "5. Assignments: checks every draw automatically (self-draws, duplicates, excluded pairs).",
        "6. Wishlists: collect 3 ideas, sizes, likes and no-go's from each person.",
        "7. Gift Tracker: givers tick Bought / Wrapped / Delivered; over-limit gifts turn red.",
        "8. Swap Game: White Elephant / Yankee Swap rules and a turn-by-turn tracker with steal counts.",
        "9. Party Checklist: a 4-week timeline for an office or family gift-exchange party.",
        "",
        "TIPS",
        "• Yellow cells = inputs. Example rows are marked (example): overwrite or delete them.",
        "• Google Sheets: upload this file to Google Drive and open it with Google Sheets.",
        "• Organizer playing too? Use the online generator so you never see who drew whom.",
        "",
        "Planning the rest of the holidays? Holiday Gift & Budget Planner 2026:",
    ]
    for i, s in enumerate(steps):
        cell = ws.cell(row=17 + i, column=1, value=s)
        if s in ("HOW TO USE", "TIPS"):
            cell.font = F_BOLD
        if s.strip() == TOOL_URL:
            cell.hyperlink = TOOL_URL
            cell.font = F_LINK
    r = 17 + len(steps)
    ws.cell(row=r, column=1, value=HOLIDAY_URL).hyperlink = HOLIDAY_URL
    ws.cell(row=r, column=1).font = F_LINK
    widths(ws, [34, 4, 30])


def build_participants(wb):
    ws = wb.create_sheet("Participants")
    title(ws, "Participants", "Row number (#) = participant number used by the Draw Template  ·  email is optional")
    header_row(ws, 4, ["#", "Name", "Email (optional)", "Team / household", "RSVP", "Wishlist done?",
                       "Delivery address / desk (for remote swaps)", "Notes"])
    dv = DataValidation(type="list", formula1='"Yes,No,Maybe"', allow_blank=True)
    ws.add_data_validation(dv)
    dv.add(f"E{P_FIRST}:E{P_LAST}")
    for i in range(MAXP):
        r = P_FIRST + i
        ws[f"A{r}"] = i + 1
        ws[f"A{r}"].alignment = Alignment(horizontal="center")
        if i < len(NAMES_EXAMPLE):
            ws[f"B{r}"], ws[f"D{r}"], ws[f"E{r}"] = NAMES_EXAMPLE[i], ["Home A", "Home A", "", ""][i], "Yes"
        ws[f"F{r}"] = f'=IF(B{r}="","",IF(COUNTIF(Wishlists!A$5:A$34,B{r})>0,"Yes","Not yet"))'
        style_range(ws, f"A{r}:H{r}")
        for col in "BCDEGH":
            ws[f"{col}{r}"].fill = FILL_INPUT
    ws.conditional_formatting.add(f"F{P_FIRST}:F{P_LAST}",
                                  FormulaRule(formula=[f'F{P_FIRST}="Not yet"'], fill=FILL_RED))
    t = P_LAST + 2
    ws[f"A{t}"] = "Total"
    ws[f"B{t}"] = f"=COUNTA(B{P_FIRST}:B{P_LAST})"
    ws[f"E{t}"] = f'=COUNTIF(E{P_FIRST}:E{P_LAST},"Yes")&" yes"'
    style_range(ws, f"A{t}:H{t}", fill=FILL_TOTAL, font=F_BOLD)
    ws.freeze_panes = "C5"
    widths(ws, [5, 26, 28, 18, 9, 14, 36, 28])


def build_exclusions(wb):
    ws = wb.create_sheet("Exclusions")
    title(ws, "Exclusions", "Pairs who should not draw each other (couples, housemates, last year's match)")
    header_row(ws, 4, ["Person A", "Person B", "Direction", "Reason"])
    names = f"Participants!$B${P_FIRST}:$B${P_LAST}"
    dv_n = DataValidation(type="list", formula1=f"={names}", allow_blank=True)
    dv_d = DataValidation(type="list", formula1='"Both ways,One way (A must not draw B)"', allow_blank=True)
    ws.add_data_validation(dv_n)
    ws.add_data_validation(dv_d)
    dv_n.add(f"A{EX_FIRST}:B{EX_LAST}")
    dv_d.add(f"C{EX_FIRST}:C{EX_LAST}")
    for r in range(EX_FIRST, EX_LAST + 1):
        if r == EX_FIRST:
            ws[f"A{r}"], ws[f"B{r}"], ws[f"C{r}"], ws[f"D{r}"] = (NAMES_EXAMPLE[0], NAMES_EXAMPLE[1],
                                                                  "Both ways", "Couple (example)")
        style_range(ws, f"A{r}:D{r}", fill=FILL_INPUT)
    ws["F4"] = "TIP"
    ws["F4"].font = F_BOLD
    ws["F5"] = "Too many exclusions can make a draw impossible."
    ws["F6"] = "The free online generator checks this for you:"
    ws["F7"] = TOOL_URL
    ws["F7"].hyperlink = TOOL_URL
    ws["F7"].font = F_LINK
    widths(ws, [26, 26, 30, 28, 3, 50])


def build_draw_template(wb):
    ws = wb.create_sheet("Draw Template")
    title(ws, "Draw Template (pre-generated, formula-free)",
          "Each column is a ready-made random draw for that group size: giver # -> receiver #. "
          "Nobody draws themselves and nobody swaps gifts with their own Santa.")
    ws["A3"] = ("HOW: 1) Count your participants.  2) Pick Draw A, B or C (let someone else choose the letter so "
                "the organizer can't plan it).  3) In that block, copy the column for your group size into "
                "Assignments column C.  Exclusions? Use the online generator instead.")
    ws["A3"].alignment = Alignment(wrap_text=True, vertical="top")
    ws.merge_cells(start_row=3, start_column=1, end_row=3, end_column=12)
    ws.row_dimensions[3].height = 45
    tpl = draw_templates()
    col = 1
    for s in range(DT_SETS):
        start = col
        ws.cell(row=DT_ROW0 - 3, column=start, value=f"DRAW {'ABC'[s]}").font = Font(bold=True, size=13, color=PINE)
        header_row(ws, DT_ROW0 - 2, ["Group size →"] + DT_SIZES, start_col=start, fill=FILL_PINE)
        header_row(ws, DT_ROW0 - 1, ["Giver #"] + ["gets #"] * len(DT_SIZES), start_col=start)
        for g in range(1, MAXP + 1):
            c = ws.cell(row=DT_ROW0 + g - 1, column=start, value=g)
            c.font, c.border, c.fill = F_BOLD, BORDER, FILL_TOTAL
            c.alignment = Alignment(horizontal="center")
            for k, n in enumerate(DT_SIZES):
                cell = ws.cell(row=DT_ROW0 + g - 1, column=start + 1 + k)
                cell.border = BORDER
                cell.alignment = Alignment(horizontal="center")
                if g <= n:
                    cell.value = tpl[s][n][g - 1]
                else:
                    cell.fill = PatternFill("solid", fgColor="EEEEEE")
        for k in range(len(DT_SIZES) + 1):
            ws.column_dimensions[CL(start + k)].width = 8 if k == 0 else 4.5
        ws.column_dimensions[CL(start + len(DT_SIZES) + 1)].width = 3
        col = start + len(DT_SIZES) + 2
    ws.freeze_panes = ws.cell(row=DT_ROW0, column=2)
    return tpl


def build_assignments(wb):
    ws = wb.create_sheet("Assignments")
    title(ws, "Assignments", "Type the receiver # (from the Draw Template or the online generator) in column C. "
                             "Column E checks the draw.")
    header_row(ws, 4, ["Giver #", "Giver", "Receiver #", "Receiver", "Check", "Told them? (x)"])
    for i in range(MAXP):
        r = AS_FIRST + i
        pr = P_FIRST + i
        ws[f"A{r}"] = i + 1
        ws[f"B{r}"] = f'=IF(Participants!B{pr}="","",Participants!B{pr})'
        ws[f"D{r}"] = (f'=IF(OR(B{r}="",C{r}=""),"",IF(OR(C{r}<1,C{r}>{MAXP}),"?",'
                       f'INDEX(Participants!$B${P_FIRST}:$B${P_LAST},C{r})))')
        ws[f"E{r}"] = (f'=IF(OR(B{r}="",C{r}=""),"",IF(OR(D{r}="",D{r}="?"),"No such participant",'
                       f'IF(C{r}=A{r},"Draws themselves!",'
                       f'IF(COUNTIF($C${AS_FIRST}:$C${AS_LAST},C{r})>1,"Receiver used twice!",'
                       f'IF(COUNTIFS(Exclusions!$A${EX_FIRST}:$A${EX_LAST},B{r},Exclusions!$B${EX_FIRST}:$B${EX_LAST},D{r})'
                       f'+COUNTIFS(Exclusions!$A${EX_FIRST}:$A${EX_LAST},D{r},Exclusions!$B${EX_FIRST}:$B${EX_LAST},B{r},'
                       f'Exclusions!$C${EX_FIRST}:$C${EX_LAST},"Both ways")>0,"Excluded pair!","OK")))))')
        style_range(ws, f"A{r}:F{r}")
        for c in "CF":
            ws[f"{c}{r}"].fill = FILL_INPUT
        for c in "ACF":
            ws[f"{c}{r}"].alignment = Alignment(horizontal="center")
    rng = f"E{AS_FIRST}:E{AS_LAST}"
    ws.conditional_formatting.add(rng, FormulaRule(formula=[f'E{AS_FIRST}="OK"'], fill=FILL_GREEN))
    ws.conditional_formatting.add(rng, FormulaRule(formula=[f'AND(E{AS_FIRST}<>"",E{AS_FIRST}<>"OK")'],
                                                   fill=FILL_RED, font=RED_FONT))
    t = AS_LAST + 2
    ws[f"A{t}"] = "Draw status"
    ws[f"C{t}"] = (f'=IF(COUNTIF({rng},"OK")=0,"Not drawn yet",IF(COUNTIF({rng},"OK")=COUNTA(Participants!B{P_FIRST}:B{P_LAST}),'
                   f'"All "&COUNTIF({rng},"OK")&" assignments OK",COUNTIF({rng},"OK")&" OK, check the red rows"))')
    style_range(ws, f"A{t}:F{t}", fill=FILL_TOTAL, font=F_BOLD)
    ws[f"A{t + 2}"] = "Privacy tip: hide this tab (right-click > Hide) or use the online generator's private links."
    ws[f"A{t + 2}"].font = F_SUB
    widths(ws, [9, 26, 11, 26, 22, 14])


def build_wishlists(wb):
    ws = wb.create_sheet("Wishlists")
    title(ws, "Wishlists", "One row per person · share this tab with givers or copy ideas into the Gift Tracker")
    header_row(ws, 4, ["Name", "Wish 1", "Wish 2", "Wish 3", "Sizes (clothes, ring...)", "Favourite colours / things",
                       "Hobbies", "Allergies / no-go's", "Link"])
    ex = ["Alex (example)", "Good coffee beans", "Puzzle (1000 pcs)", "Cosy socks", "M / 9", "Green, cats",
          "Hiking", "No scented candles", ""]
    for r in range(5, 35):
        if r == 5:
            for k, v in enumerate(ex):
                ws.cell(row=r, column=k + 1, value=v)
        style_range(ws, f"A{r}:I{r}", fill=FILL_INPUT)
    ws.freeze_panes = "B5"
    widths(ws, [22, 22, 22, 22, 20, 24, 18, 22, 30])


def build_tracker(wb):
    ws = wb.create_sheet("Gift Tracker")
    ws["A1"] = "Gift Tracker"
    ws["A1"].font = F_TITLE
    ws["A2"] = '="Amounts in "&' + CUR + '&"  ·  spending limit "&TEXT(' + BUDGET + ',"0.00")&"  ·  mark Bought / Wrapped / Delivered with an x"'
    ws["A2"].font = F_SUB
    header_row(ws, 4, ["Giver", "Receiver", "Gift idea", "Limit", "Actual cost", "Over / under", "Where to buy",
                       "Bought", "Wrapped", "Delivered", "Status", "Thank-you sent"])
    for i in range(MAXP):
        r = AS_FIRST + i
        ws[f"A{r}"] = f"=Assignments!B{r}"
        ws[f"B{r}"] = f"=Assignments!D{r}"
        ws[f"D{r}"] = f'=IF(A{r}="","",{BUDGET})'
        ws[f"F{r}"] = f'=IF(E{r}="","",D{r}-E{r})'
        ws[f"K{r}"] = (f'=IF(A{r}="","",IF(J{r}<>"","Delivered",IF(I{r}<>"","Wrapped",'
                       f'IF(H{r}<>"","Bought","To buy"))))')
        style_range(ws, f"A{r}:L{r}", fmt=NUM)
        for c in "ABCGHIJKL":
            ws[f"{c}{r}"].number_format = "General"
        for c in "CEGHIJL":
            ws[f"{c}{r}"].fill = FILL_INPUT
        for c in "HIJKL":
            ws[f"{c}{r}"].alignment = Alignment(horizontal="center")
    ws.conditional_formatting.add(f"E{AS_FIRST}:F{AS_LAST}",
                                  FormulaRule(formula=[f'AND($E{AS_FIRST}<>"",$E{AS_FIRST}>$D{AS_FIRST})'],
                                              fill=FILL_RED, font=RED_FONT))
    t = AS_LAST + 2
    ws[f"A{t}"] = "Totals"
    ws[f"E{t}"] = f"=SUM(E{AS_FIRST}:E{AS_LAST})"
    ws[f"K{t}"] = f'=COUNTIF(K{AS_FIRST}:K{AS_LAST},"Delivered")&" delivered"'
    style_range(ws, f"A{t}:L{t}", fill=FILL_TOTAL, font=F_BOLD, fmt=NUM)
    ws.freeze_panes = "C5"
    widths(ws, [20, 20, 26, 9, 11, 12, 20, 8, 8, 9, 11, 12])


SWAP_RULES = [
    "WHITE ELEPHANT / YANKEE SWAP — QUICK RULES",
    "1. Everyone brings one wrapped gift within the spending limit. Gifts go on one table.",
    "2. Draw numbers. Player 1 opens a gift from the pile.",
    "3. Each next player either OPENS a new gift or STEALS an opened gift.",
    "4. A player who is stolen from chooses again: open a new gift or steal (not the one just taken).",
    "5. A gift can be stolen at most 3 times; on the 3rd steal it is 'frozen' with its owner.",
    "6. No immediate steal-backs. One steal per turn chain is usually enough to keep things moving.",
    "7. When the pile is empty, Player 1 gets one final chance to swap with anyone (classic Yankee Swap).",
    "Variations: 'White Elephant' = funny/regift items; 'Yankee Swap' = useful gifts; Dice swap; Left-Right story.",
]


def build_swap(wb):
    ws = wb.create_sheet("Swap Game")
    title(ws, "White Elephant & Yankee Swap", "Rules + turn tracker  ·  steal counts and frozen gifts update themselves")
    ws["A3"] = "Max steals per gift:"
    ws["C3"] = 3
    ws["C3"].fill, ws["C3"].border = FILL_INPUT, BORDER
    header_row(ws, 5, ["Turn", "Player", "Action", "Gift (short name)", "Stolen from", "Times this gift stolen",
                       "Frozen?", "Notes"])
    dv = DataValidation(type="list", formula1='"Open,Steal,Final swap"', allow_blank=True)
    ws.add_data_validation(dv)
    dv.add(f"C{SW_FIRST}:C{SW_LAST}")
    for i, r in enumerate(range(SW_FIRST, SW_LAST + 1)):
        ws[f"A{r}"] = i + 1
        ws[f"F{r}"] = f'=IF(D{r}="","",COUNTIFS(D${SW_FIRST}:D{r},D{r},C${SW_FIRST}:C{r},"Steal"))'
        ws[f"G{r}"] = f'=IF(F{r}="","",IF(F{r}>=$C$3,"FROZEN",""))'
        style_range(ws, f"A{r}:H{r}")
        for c in "BCDEH":
            ws[f"{c}{r}"].fill = FILL_INPUT
        for c in "ACFG":
            ws[f"{c}{r}"].alignment = Alignment(horizontal="center")
    ws.conditional_formatting.add(f"G{SW_FIRST}:G{SW_LAST}",
                                  FormulaRule(formula=[f'G{SW_FIRST}="FROZEN"'], fill=FILL_SOFT, font=Font(bold=True, color=PINE)))
    for i, line in enumerate(SWAP_RULES):
        c = ws.cell(row=5 + i, column=10, value=line)
        if i == 0:
            c.font = F_BOLD
    ws.freeze_panes = "A6"
    widths(ws, [6, 18, 11, 24, 16, 12, 9, 20, 3, 100])


CHECKLIST = [
    ("4 weeks before", ["Pick the format: Secret Santa, White Elephant or Yankee Swap",
                        "Set the date, time, place (or video link) and spending limit",
                        "Check company / family rules (budget, gift guidelines, remote people)",
                        "Send invitations with a sign-up deadline"]),
    ("3 weeks before", ["Collect sign-ups and optional wishlists", "Note exclusions (couples, housemates)",
                        "Book the room / food / drinks", "Ask for dietary needs"]),
    ("2 weeks before", ["Run the draw (online generator or Draw Template)", "Send each giver their private link or slip",
                        "Share wishlists with givers", "Plan games, music and the swap order"]),
    ("1 week before", ["Reminder: spending limit, wrapping, labelling", "Arrange delivery for remote participants",
                       "Buy a few backup gifts for no-shows", "Print gift tags, rules sheet and number slips"]),
    ("On the day", ["Set up the gift table and number slips", "Explain the rules (5 minutes, max)",
                    "Track turns and steals", "Take photos (ask first)", "Collect wrapping paper for recycling"]),
    ("After", ["Thank the organizer team and participants", "Note what worked for next year",
               "Settle any shared costs"]),
]


def build_checklist(wb):
    ws = wb.create_sheet("Party Checklist")
    title(ws, "Office / Family Party Checklist", "Mark done with an x  ·  add your own tasks in the empty rows")
    header_row(ws, 4, ["When", "Task", "Owner", "Due", "Done (x)"])
    r = 5
    for when, tasks in CHECKLIST:
        for t in tasks + [""]:
            ws[f"A{r}"], ws[f"B{r}"] = when, t
            style_range(ws, f"A{r}:E{r}")
            for c in "CDE":
                ws[f"{c}{r}"].fill = FILL_INPUT
            if not t:
                ws[f"B{r}"].fill = FILL_INPUT
            ws[f"E{r}"].alignment = Alignment(horizontal="center")
            r += 1
    last = r - 1
    ws.conditional_formatting.add(f"A5:E{last}", FormulaRule(formula=['$E5<>""'], fill=FILL_GREEN))
    ws[f"A{r + 1}"] = "Progress"
    ws[f"B{r + 1}"] = f'=COUNTIF(E5:E{last},"?*")&" of "&COUNTIF(B5:B{last},"?*")&" tasks done"'
    style_range(ws, f"A{r + 1}:E{r + 1}", fill=FILL_TOTAL, font=F_BOLD)
    widths(ws, [16, 62, 16, 12, 9])


def build_xlsx(path):
    wb = Workbook()
    build_start(wb)
    build_participants(wb)
    build_exclusions(wb)
    build_draw_template(wb)
    build_assignments(wb)
    build_wishlists(wb)
    build_tracker(wb)
    build_swap(wb)
    build_checklist(wb)
    assert wb.sheetnames == SHEETS, wb.sheetnames
    wb.active = 0
    for ws in wb.worksheets:
        ws.sheet_view.showGridLines = False
    wb.calculation.fullCalcOnLoad = True
    wb.save(path)


# ------------------------------------------------------------------ PDF
from reportlab.lib.colors import HexColor  # noqa: E402
from reportlab.lib.pagesizes import A4, LETTER  # noqa: E402
from reportlab.pdfgen import canvas as rl_canvas  # noqa: E402

C_RED = HexColor("#" + RED)
C_PINE = HexColor("#" + PINE)
C_GOLD = HexColor("#" + GOLD)
C_LINE = HexColor("#C8C8C8")
C_TXT = HexColor("#222222")
C_MUTED = HexColor("#8A8A8A")
C_FAINT = HexColor("#F7EEEF")
C_WHITE = HexColor("#FFFFFF")


def page_plan(sample=False):
    if sample:
        return [("tags", None)]
    return [("cover", None), ("guide", None), ("invites", None), ("wishlist", None), ("slips", None),
            ("tags", None), ("rules_ss", None), ("rules_we", None), ("rules_ys", None), ("tracker", None),
            ("checklist", None)]


TITLES = {"guide": "How to run your exchange", "invites": "Invitation cards", "wishlist": "Wishlist cards",
          "slips": "Draw slips", "tags": "Gift tags", "rules_ss": "Secret Santa rules",
          "rules_we": "White Elephant rules", "rules_ys": "Yankee Swap rules", "tracker": "Swap turn tracker",
          "checklist": "Party checklist"}

SS_RULES = [
    ("Sign up", "Everyone who wants to play adds their name (and a short wishlist) by the sign-up deadline."),
    ("The draw", "Each person secretly draws one name. You can't draw yourself or anyone on the exclusion list."),
    ("Keep it secret", "Don't tell anyone who you drew. Ask the organizer if you need a hint about your person."),
    ("Spending limit", "Stay at or under the agreed limit. Thoughtful beats expensive, every time."),
    ("Wrap and label", "Write the receiver's name on the tag. Sign it 'From your Secret Santa'."),
    ("Exchange day", "Gifts are handed out together. Guess your Santa before the big reveal, if you like."),
    ("Be kind", "No gag gifts that could embarrass, nothing too personal, and check allergies on the wishlist."),
    ("Can't make it?", "Tell the organizer early so your gift still arrives. Remote? Ship it to the address given."),
]
WE_RULES = [
    ("Bring one gift", "Everyone brings one wrapped gift within the limit. Funny, odd or regifted is the spirit."),
    ("Draw numbers", "Each player draws a number. That's the order of turns."),
    ("Turn 1", "Player 1 opens any gift from the pile and shows it off."),
    ("Every next turn", "Open a new gift from the pile, OR steal any gift that's already been opened."),
    ("Stolen from?", "Open a new gift or steal from someone else. No immediate steal-backs."),
    ("Steal limit", "A gift is frozen after its 3rd steal and stays with its owner."),
    ("Last turn", "When the pile is empty, Player 1 may swap once with anyone. Then the game ends."),
    ("Keep it light", "Laugh, trade afterwards if you both agree, and keep it inclusive."),
]
YS_RULES = [
    ("Like White Elephant, but useful", "Yankee Swap gifts are things people actually want, within the limit."),
    ("Order", "Draw numbers. Gifts are opened one at a time in number order."),
    ("Your turn", "Steal an opened gift or open a new one. If you're stolen from, you pick again."),
    ("Freeze", "Agree a freeze rule before you start: after 2 or 3 steals, or after the 3rd owner."),
    ("Final swap", "Player 1 gets the last move: keep their gift or swap with anyone."),
    ("Variation: Dice swap", "Roll a die each turn: 1-2 open, 3-4 swap with your left, 5-6 steal anyone's gift."),
    ("Variation: Left-Right", "Read a story aloud; pass gifts left or right on every 'left' or 'right'."),
    ("Variation: Timer", "Set a 10-minute timer. Whatever you hold when it rings is yours."),
]
GUIDE = [
    ("4 weeks before", "Pick the format, date, place and spending limit. Send the invitation cards."),
    ("3 weeks before", "Collect sign-ups and wishlist cards. Write down couples / housemates to exclude."),
    ("2 weeks before", "Run the draw: online at " + TOOL_URL.replace("https://", "") +
     " (free, private links) or with the spreadsheet's Draw Template, or cut out the draw slips."),
    ("1 week before", "Remind everyone of the limit and the date. Print gift tags and the rules sheet."),
    ("On the day", "Set up the gift table, explain the rules in 5 minutes, track turns and steals."),
    ("After", "Say thank you, settle shared costs, and note what to change next year."),
]


class Kit:
    def __init__(self, path, size, sample=False):
        self.W, self.H = size
        self.M = 36
        self.sample = sample
        self.c = rl_canvas.Canvas(path, pagesize=size)
        self.c.setTitle(TITLE + (" — Free Sample" if sample else ""))
        self.c.setAuthor(BRAND)
        self.c.setSubject("Printable Secret Santa, White Elephant and Yankee Swap kit")
        self.pageno = 0
        self.plan = page_plan(sample)

    def header(self, title, sub=None):
        c, M, W, H = self.c, self.M, self.W, self.H
        c.setFillColor(C_RED)
        c.setFont("Helvetica-Bold", 20)
        c.drawString(M, H - M - 18, title)
        if sub:
            c.setFillColor(C_MUTED)
            c.setFont("Helvetica", 10)
            c.drawString(M, H - M - 34, sub)
        c.setFillColor(C_PINE)
        c.setFont("Helvetica-Bold", 9)
        c.drawRightString(W - M, H - M - 14, f"GIFT EXCHANGE {YEAR}")
        c.setStrokeColor(C_RED)
        c.setLineWidth(1.2)
        c.line(M, H - M - 42, W - M, H - M - 42)
        return H - M - 54

    def footer(self):
        c = self.c
        c.setFont("Helvetica", 7.5)
        c.setFillColor(C_MUTED)
        if self.sample:
            c.drawString(self.M, 20, f"Free sample · {TITLE} · {BRAND} · free name drawer: {TOOL_URL}")
        else:
            c.drawString(self.M, 20, f"{TITLE} · {BRAND} · personal use")
            c.drawRightString(self.W - self.M, 20, str(self.pageno))

    def snowflake(self, x, y, r, color):
        c = self.c
        c.setStrokeColor(color)
        c.setLineWidth(max(0.6, r / 8))
        import math
        for k in range(6):
            a = math.pi / 3 * k
            c.line(x, y, x + r * math.cos(a), y + r * math.sin(a))

    def cut_grid(self, top, cols, rows, gap=0):
        """Dashed cut lines; returns list of (x, y, w, h) cells, row-major from the top."""
        c, M, W = self.c, self.M, self.W
        bottom = 40
        w = (W - 2 * M) / cols
        h = (top - bottom) / rows
        c.setStrokeColor(C_LINE)
        c.setLineWidth(0.6)
        c.setDash(4, 3)
        for i in range(cols + 1):
            c.line(M + i * w, bottom, M + i * w, top)
        for j in range(rows + 1):
            c.line(M, bottom + j * h, W - M, bottom + j * h)
        c.setDash()
        return [(M + i * w, top - (j + 1) * h, w, h) for j in range(rows) for i in range(cols)]

    def field(self, x, y, x_end, label, size=9):
        c = self.c
        c.setFillColor(C_TXT)
        c.setFont("Helvetica-Bold", size)
        c.drawString(x, y, label)
        lw = c.stringWidth(label, "Helvetica-Bold", size) + 5
        c.setStrokeColor(C_LINE)
        c.setLineWidth(0.5)
        c.line(x + lw, y - 2, x_end, y - 2)

    def wrap(self, text, x, y, width, font="Helvetica", size=10, lead=None, color=C_TXT):
        c = self.c
        lead = lead or size * 1.35
        c.setFont(font, size)
        c.setFillColor(color)
        line = ""
        for word in text.split():
            t = (line + " " + word).strip()
            if c.stringWidth(t, font, size) > width and line:
                c.drawString(x, y, line)
                y -= lead
                line = word
            else:
                line = t
        if line:
            c.drawString(x, y, line)
            y -= lead
        return y

    # ---------------------------------------------------------- pages
    def p_cover(self, _):
        c, W, H = self.c, self.W, self.H
        c.setFillColor(C_RED)
        c.rect(0, 0, W, H, stroke=0, fill=1)
        rnd = random.Random(4)
        for _i in range(40):
            self.snowflake(rnd.uniform(0, W), rnd.uniform(H * 0.55, H), rnd.uniform(4, 11), HexColor("#D9707D"))
        c.setFillColor(C_WHITE)
        c.setFont("Helvetica-Bold", 40)
        c.drawString(54, H * 0.48, "Secret Santa &")
        c.drawString(54, H * 0.48 - 48, "Gift Exchange Kit")
        c.setFillColor(C_GOLD)
        c.setFont("Helvetica-Bold", 34)
        c.drawString(56, H * 0.48 - 100, str(YEAR))
        c.setFillColor(HexColor("#F6E2E4"))
        c.setFont("Helvetica", 13)
        c.drawString(56, H * 0.48 - 140, "Invitations · wishlist cards · draw slips · gift tags")
        c.drawString(56, H * 0.48 - 160, "Secret Santa, White Elephant & Yankee Swap rules · checklists")
        c.setFont("Helvetica", 11)
        c.drawString(56, 54, BRAND)

    def p_guide(self, _):
        top = self.header(TITLES["guide"], "A simple timeline for an office, family or friends gift exchange")
        c, M, W = self.c, self.M, self.W
        y = top - 10
        self.field(M, y, W / 2 - 10, "Event:")
        self.field(W / 2 + 10, y, W - M, "Date:")
        y -= 26
        self.field(M, y, W / 2 - 10, "Spending limit:")
        self.field(W / 2 + 10, y, W - M, "Format:")
        y -= 26
        self.field(M, y, W / 2 - 10, "Sign up by:")
        self.field(W / 2 + 10, y, W - M, "Draw on:")
        y -= 36
        for when, what in GUIDE:
            c.setFillColor(C_PINE)
            c.roundRect(M, y - 34, 110, 40, 6, stroke=0, fill=1)
            c.setFillColor(C_WHITE)
            c.setFont("Helvetica-Bold", 10.5)
            c.drawCentredString(M + 55, y - 18, when)
            c.setStrokeColor(C_RED)
            c.rect(M + 122, y - 20, 10, 10, stroke=1, fill=0)
            self.wrap(what, M + 142, y - 6, W - 2 * M - 142, size=10.5)
            y -= 62
        y -= 6
        c.setFillColor(C_FAINT)
        c.roundRect(M, y - 70, W - 2 * M, 76, 8, stroke=0, fill=1)
        self.wrap("Organizer playing too? Use the free online Secret Santa generator: it handles exclusions and gives "
                  "every person a private link, so nobody (including you) sees the full list. " +
                  TOOL_URL, M + 14, y - 14, W - 2 * M - 28, size=10.5)

    def p_invites(self, _):
        top = self.header(TITLES["invites"], "4 per page · cut along the dashed lines · fill in by hand")
        c = self.c
        for x, y, w, h in self.cut_grid(top - 4, 2, 2):
            c.setFillColor(C_RED)
            c.rect(x + 10, y + h - 48, w - 20, 38, stroke=0, fill=1)
            c.setFillColor(C_WHITE)
            c.setFont("Helvetica-Bold", 15)
            c.drawCentredString(x + w / 2, y + h - 34, "You're invited!")
            c.setFillColor(C_PINE)
            c.setFont("Helvetica-Bold", 13)
            c.drawCentredString(x + w / 2, y + h - 72, "Secret Santa Gift Exchange")
            yy = y + h - 102
            for lab in ("Date:", "Time:", "Place:", "Spending limit:", "Sign up by:", "RSVP to:"):
                self.field(x + 18, yy, x + w - 18, lab, 10)
                yy -= (h - 140) / 6
            self.snowflake(x + w - 24, y + 22, 8, C_GOLD)

    def p_wishlist(self, _):
        top = self.header(TITLES["wishlist"], "Give one to each participant · collect them before the draw")
        c = self.c
        for x, y, w, h in self.cut_grid(top - 4, 2, 2):
            c.setFillColor(C_PINE)
            c.setFont("Helvetica-Bold", 14)
            c.drawString(x + 16, y + h - 28, "My wishlist")
            self.snowflake(x + w - 24, y + h - 22, 8, C_RED)
            yy = y + h - 54
            labels = ("Name:", "I'd love:", "", "", "Sizes:", "Favourite colours:", "Hobbies:", "Please no:")
            step = (h - 70) / len(labels)
            for lab in labels:
                if lab:
                    self.field(x + 16, yy, x + w - 16, lab, 9.5)
                else:
                    c.setStrokeColor(C_LINE)
                    c.line(x + 16, yy - 2, x + w - 16, yy - 2)
                yy -= step

    def p_slips(self, _):
        top = self.header(TITLES["slips"], "Write one name per slip, fold twice, draw from a hat. Redraw if you get yourself.")
        c = self.c
        for x, y, w, h in self.cut_grid(top - 4, 2, 6):
            c.setFillColor(C_RED)
            c.setFont("Helvetica-Bold", 10)
            c.drawString(x + 14, y + h - 20, "YOU ARE THE SECRET SANTA FOR")
            c.setStrokeColor(C_LINE)
            c.line(x + 14, y + h / 2 - 8, x + w - 14, y + h / 2 - 8)
            c.setFillColor(C_MUTED)
            c.setFont("Helvetica", 8)
            c.drawString(x + 14, y + 10, "Limit: ________   Exchange on: ______________")
            self.snowflake(x + w - 20, y + h - 18, 6, C_GOLD)

    def p_tags(self, _):
        top = self.header(TITLES["tags"], "12 tags · print on card stock · punch a hole in the corner")
        c = self.c
        for k, (x, y, w, h) in enumerate(self.cut_grid(top - 4, 3, 4)):
            col = C_RED if k % 2 == 0 else C_PINE
            c.setStrokeColor(col)
            c.setLineWidth(1.5)
            c.roundRect(x + 10, y + 10, w - 20, h - 20, 10, stroke=1, fill=0)
            c.setFillColor(col)
            c.circle(x + 24, y + h - 24, 4, stroke=0, fill=1)
            c.setFont("Helvetica-Bold", 14)
            c.drawCentredString(x + w / 2, y + h - 46, ["Merry & Bright", "Happy Holidays", "Season's Greetings"][k % 3])
            self.snowflake(x + w / 2, y + h / 2 + 4, 10, C_GOLD)
            self.field(x + 22, y + h / 2 - 26, x + w - 22, "To:", 10)
            self.field(x + 22, y + h / 2 - 50, x + w - 22, "From:", 10)
            c.setFillColor(C_MUTED)
            c.setFont("Helvetica-Oblique", 8)
            c.drawCentredString(x + w / 2, y + 20, "(your Secret Santa)")

    def rules_page(self, key, sub, rules):
        top = self.header(TITLES[key], sub)
        c, M, W = self.c, self.M, self.W
        y = top - 10
        for i, (head, body) in enumerate(rules):
            c.setFillColor(C_RED if i % 2 == 0 else C_PINE)
            c.circle(M + 13, y - 8, 13, stroke=0, fill=1)
            c.setFillColor(C_WHITE)
            c.setFont("Helvetica-Bold", 12)
            c.drawCentredString(M + 13, y - 12, str(i + 1))
            c.setFillColor(C_TXT)
            c.setFont("Helvetica-Bold", 12.5)
            c.drawString(M + 38, y - 6, head)
            yy = self.wrap(body, M + 38, y - 22, W - 2 * M - 40, size=10.5, color=HexColor("#444444"))
            y = min(y - 58, yy - 12)
        c.setFillColor(C_FAINT)
        c.roundRect(M, 50, W - 2 * M, 56, 8, stroke=0, fill=1)
        self.field(M + 14, 84, W / 2 - 10, "Spending limit:", 10)
        self.field(W / 2 + 10, 84, W - M - 14, "Date:", 10)
        self.field(M + 14, 62, W - M - 14, "House rules:", 10)

    def p_rules_ss(self, _):
        self.rules_page("rules_ss", "Print and post it, or share it with your group", SS_RULES)

    def p_rules_we(self, _):
        self.rules_page("rules_we", "The classic gift-stealing game (a.k.a. Dirty Santa)", WE_RULES)

    def p_rules_ys(self, _):
        self.rules_page("rules_ys", "Gift swapping with steals, plus three fun variations", YS_RULES)

    def p_tracker(self, _):
        top = self.header(TITLES["tracker"], "One row per turn · tally steals per gift · 3rd steal = frozen")
        c, M, W = self.c, self.M, self.W
        cols = [("Turn", .08), ("Player", .22), ("Open / Steal", .14), ("Gift", .26), ("Stolen from", .18),
                ("Steals", .12)]
        rh = 21
        c.setFillColor(C_FAINT)
        c.rect(M, top - rh, W - 2 * M, rh, stroke=0, fill=1)
        x = M
        xs = [M]
        for lab, frac in cols:
            x += frac * (W - 2 * M)
            xs.append(x)
        c.setFillColor(C_TXT)
        c.setFont("Helvetica-Bold", 9)
        for (lab, _), x0 in zip(cols, xs):
            c.drawString(x0 + 5, top - 14, lab)
        nrows = int((top - 50 - rh) // rh)
        c.setStrokeColor(C_LINE)
        c.setLineWidth(0.5)
        for i in range(nrows + 2):
            c.line(M, top - i * rh, W - M, top - i * rh)
        for x0 in xs:
            c.line(x0, top, x0, top - (nrows + 1) * rh)
        c.setFont("Helvetica", 8.5)
        c.setFillColor(C_MUTED)
        for i in range(nrows):
            c.drawCentredString((xs[0] + xs[1]) / 2, top - (i + 2) * rh + 7, str(i + 1))
            c.setStrokeColor(C_LINE)
            for k in range(3):
                c.circle(xs[5] + 12 + k * 14, top - (i + 2) * rh + 10, 4, stroke=1, fill=0)

    def p_checklist(self, _):
        top = self.header(TITLES["checklist"], "Office, family or friends party: tick as you go")
        c, M, W = self.c, self.M, self.W
        colw = (W - 2 * M - 20) / 2
        x, y = M, top - 6
        for k, (when, tasks) in enumerate(CHECKLIST):
            if k == 3:
                x, y = M + colw + 20, top - 6
            c.setFillColor(C_PINE)
            c.setFont("Helvetica-Bold", 11)
            c.drawString(x, y - 10, when.upper())
            y -= 26
            for t in tasks + ["", ""]:
                c.setStrokeColor(C_RED)
                c.setLineWidth(0.7)
                c.rect(x, y - 9, 9, 9, stroke=1, fill=0)
                if t:
                    y2 = self.wrap(t, x + 15, y - 8, colw - 18, size=9)
                else:
                    c.setStrokeColor(C_LINE)
                    c.line(x + 15, y - 10, x + colw, y - 10)
                    y2 = y - 8 - 9 * 1.35
                y = y2 - 7
            y -= 10

    def build(self):
        for kind, arg in self.plan:
            self.pageno += 1
            getattr(self, "p_" + kind)(arg)
            if kind != "cover":
                self.footer()
            self.c.showPage()
        self.c.save()
        return len(self.plan)


# ------------------------------------------------------------------ images
def build_images():
    import pymupdf as fitz
    from PIL import Image, ImageDraw, ImageFont

    os.makedirs(IMG, exist_ok=True)
    pdf = fitz.open(os.path.join(DIST, f"{NAME}-printable-USLetter.pdf"))
    plan = page_plan()
    idx = {k: i for i, (k, _) in enumerate(plan)}

    def page_img(key, height):
        pix = pdf[idx[key]].get_pixmap(dpi=150)
        im = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
        w = int(im.width * height / im.height)
        return im.resize((w, height), Image.LANCZOS)

    fonts = r"C:\Windows\Fonts"

    def font(name, size):
        for n in (name, "arial.ttf", "DejaVuSans.ttf"):
            p = os.path.join(fonts, n)
            if os.path.exists(p):
                return ImageFont.truetype(p, size)
        return ImageFont.load_default()

    def shadowed(canvas, im, xy):
        sh = Image.new("RGBA", (im.width + 16, im.height + 16), (0, 0, 0, 0))
        ImageDraw.Draw(sh).rectangle([8, 8, im.width + 8, im.height + 8], fill=(0, 0, 0, 60))
        canvas.paste(sh, (xy[0] - 2, xy[1] + 2), sh)
        canvas.paste(im, xy)

    def flakes(d, w, h, seed):
        rnd = random.Random(seed)
        for _ in range(int(w * h / 8000)):
            x, y, r = rnd.uniform(0, w), rnd.uniform(0, h), rnd.uniform(2, 6)
            col = (217, 112, 125) if rnd.random() < 0.7 else (226, 176, 74)
            d.ellipse([x - r, y - r, x + r, y + r], fill=col)

    bg = (178, 58, 72)
    gold = (226, 176, 74)
    soft = (246, 226, 228)

    cover = Image.new("RGB", (1280, 720), bg)
    d = ImageDraw.Draw(cover)
    flakes(d, 1280, 90, 3)
    d.text((70, 130), "Secret Santa &", font=font("segoeuib.ttf", 70), fill="white")
    d.text((70, 212), "Gift Exchange Kit", font=font("segoeuib.ttf", 70), fill="white")
    d.text((74, 300), str(YEAR), font=font("segoeuib.ttf", 56), fill=gold)
    d.text((76, 392), "Organizer spreadsheet · exclusions · draw checker", font=font("segoeui.ttf", 24), fill=soft)
    d.text((76, 430), "Invites · wishlists · gift tags · swap rules", font=font("segoeui.ttf", 24), fill=soft)
    n_pages = len(plan)
    d.rounded_rectangle([76, 510, 560, 570], radius=10, fill="white")
    d.text((96, 522), f"9-tab sheet + {n_pages}-page printables", font=font("segoeuib.ttf", 22), fill=bg)
    d.text((76, 650), BRAND, font=font("segoeui.ttf", 20), fill=(240, 205, 210))
    p1, p2 = page_img("tags", 440), page_img("invites", 480)
    shadowed(cover, p1, (1280 - p1.width - 30, 190))
    shadowed(cover, p2, (1280 - p1.width - 30 - 200, 130))
    cover.save(os.path.join(IMG, "cover-1280x720.png"))

    thumb = Image.new("RGB", (600, 600), bg)
    d = ImageDraw.Draw(thumb)
    flakes(d, 600, 80, 5)
    d.text((48, 130), "Secret Santa", font=font("segoeuib.ttf", 66), fill="white")
    d.text((48, 210), "& Gift", font=font("segoeuib.ttf", 66), fill="white")
    d.text((48, 290), "Exchange Kit", font=font("segoeuib.ttf", 66), fill="white")
    d.text((50, 385), str(YEAR), font=font("segoeuib.ttf", 54), fill=gold)
    d.text((50, 500), "Sheets + printables", font=font("segoeui.ttf", 28), fill=soft)
    thumb.save(os.path.join(IMG, "thumbnail-600.png"))

    def spread(keys, heading, outname):
        im = Image.new("RGB", (1280, 720), (250, 245, 245))
        dd = ImageDraw.Draw(im)
        dd.text((50, 28), heading, font=font("segoeuib.ttf", 34), fill=bg)
        pages = [page_img(k, 600 if len(keys) < 3 else 510) for k in keys]
        total = sum(p.width for p in pages) + 30 * (len(pages) - 1)
        x = (1280 - total) // 2
        for p in pages:
            shadowed(im, p, (x, 92))
            x += p.width + 30
        im.save(os.path.join(IMG, outname))

    spread(["invites", "wishlist", "tags"], "Invitation cards · wishlist cards · gift tags", "preview-1-printables.png")
    spread(["rules_ss", "rules_we", "rules_ys"], "Secret Santa · White Elephant · Yankee Swap rules",
           "preview-2-rules.png")

    im = Image.new("RGB", (1280, 720), (250, 245, 245))
    dd = ImageDraw.Draw(im)
    dd.text((50, 28), "Inside the organizer spreadsheet (Excel & Google Sheets)", font=font("segoeuib.ttf", 34), fill=bg)
    tiles = [("Participants", "Up to 30 people, emails optional, RSVPs"),
             ("Exclusions", "Couples & housemates, both ways or one way"),
             ("Draw Template", "Pre-generated random draws, no formulas"),
             ("Assignments", "Auto-checks self-draws, duplicates, exclusions"),
             ("Wishlists", "3 ideas, sizes, likes and no-go's"),
             ("Gift Tracker", "Limit vs cost, bought / wrapped / delivered"),
             ("Swap Game", "White Elephant turn tracker, steal counts"),
             ("Party Checklist", "4-week timeline with owners and progress")]
    for k, (t, s) in enumerate(tiles):
        i, j = k % 2, k // 2
        x, y = 50 + i * 600, 100 + j * 150
        dd.rounded_rectangle([x, y, x + 570, y + 130], radius=14, fill="white", outline=(232, 214, 216))
        dd.rectangle([x, y + 20, x + 8, y + 110], fill=bg)
        dd.text((x + 30, y + 25), t, font=font("segoeuib.ttf", 30), fill=(34, 34, 34))
        dd.text((x + 30, y + 75), s, font=font("segoeui.ttf", 22), fill=(110, 110, 110))
    im.save(os.path.join(IMG, "preview-3-spreadsheet.png"))

    site_img = os.path.join(SITE, "img")
    os.makedirs(site_img, exist_ok=True)
    for n in ("cover-1280x720.png", "preview-1-printables.png", "preview-2-rules.png", "preview-3-spreadsheet.png"):
        shutil.copy(os.path.join(IMG, n), os.path.join(site_img, n))


# ------------------------------------------------------------------ release
RELEASE_FILES = [f"{NAME}.xlsx", f"{NAME}-printable-USLetter.pdf", f"{NAME}-printable-A4.pdf",
                 f"{NAME}-free-sample.pdf"]


def build_zip():
    with zipfile.ZipFile(ZIP_PATH, "w", zipfile.ZIP_DEFLATED) as z:
        for f in RELEASE_FILES:
            z.write(os.path.join(DIST, f), f"{NAME}/{f}")
        z.write(os.path.join(HERE, "README.md"), f"{NAME}/README.md")
        z.write(os.path.join(HERE, "LICENSE"), f"{NAME}/LICENSE.txt")
    return ZIP_PATH


def main():
    os.makedirs(DIST, exist_ok=True)
    build_xlsx(os.path.join(DIST, f"{NAME}.xlsx"))
    n1 = Kit(os.path.join(DIST, f"{NAME}-printable-USLetter.pdf"), LETTER).build()
    n2 = Kit(os.path.join(DIST, f"{NAME}-printable-A4.pdf"), A4).build()
    n3 = Kit(os.path.join(DIST, f"{NAME}-free-sample.pdf"), LETTER, sample=True).build()
    shutil.copy(os.path.join(DIST, f"{NAME}-free-sample.pdf"), os.path.join(SITE, f"{NAME}-free-sample.pdf"))
    print("pages:", n1, n2, n3)
    build_images()
    print("zip:", build_zip())
    print("ok")


if __name__ == "__main__":
    main()
