#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
build_budget.py - בונה מודל תקציב שנתי ללקוח (שיטה: סגמנטציית ABC + משפחות + נרמול ליעד).

הקובץ שנוצר מכיל נוסחאות חיות בלבד, חוץ מנתוני הבסיס (מק"ט/שם/ITEM NO/יחידות/כסף)
וההנחות בגיליון "פרמטרים". אחרי היצירה יש להריץ recalc.py (הסקריפט מנסה להריץ אותו
אוטומטית אם הוא נמצא).

דוגמה (סופר פארם):
  python3 build_budget.py --source sp.xlsx --sheet "סופר פארם" --header-row 3 \
      --col-sku A --col-name B --col-item C --col-units D --col-money E \
      --exist-units 164384 --exist-money 5660200.7 --new-units 14694 --new-money 661230 \
      --n 10 --client "סופר פארם" --calc-date 04/12/26 --months 11 \
      --control-cells H2,I2 --out "2026-12-04-תקציב-2027-סופר-פארם.xlsx"
"""
import argparse
import csv
import datetime as dt
import json
import os
import re
import subprocess
import sys

import openpyxl
from openpyxl.comments import Comment
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import column_index_from_string
from openpyxl.worksheet.datavalidation import DataValidation

# ----------------------------------------------------------------------------
# סגנון
# ----------------------------------------------------------------------------
FONT = "Arial"
F_BASE = Font(name=FONT, size=10)
F_BOLD = Font(name=FONT, size=10, bold=True)
F_TITLE = Font(name=FONT, size=14, bold=True)
F_HDR = Font(name=FONT, size=10, bold=True, color="FFFFFF")
F_INPUT = Font(name=FONT, size=10, color="0000FF")
F_LINK = Font(name=FONT, size=10, color="008000")
F_HELPER = Font(name=FONT, size=8, color="808080")
F_NOTE = Font(name=FONT, size=9, italic=True, color="595959")

FILL_HDR = PatternFill("solid", fgColor="1F4E78")
FILL_INPUT = PatternFill("solid", fgColor="FFF2CC")
FILL_FAM = PatternFill("solid", fgColor="DDEBF7")
FILL_NEWSUM = PatternFill("solid", fgColor="E2EFDA")
FILL_TOT = PatternFill("solid", fgColor="D9D9D9")
FILL_GRAND = PatternFill("solid", fgColor="00B050")
FILL_SECTION = PatternFill("solid", fgColor="BDD7EE")
FILL_OK = PatternFill("solid", fgColor="C6EFCE")
FILL_BAD = PatternFill("solid", fgColor="FFC7CE")
FILL_GREY = PatternFill("solid", fgColor="F2F2F2")

THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(top=THIN, bottom=THIN, left=THIN, right=THIN)
TOPLINE = Border(top=Side(style="medium", color="000000"))

NF_UNITS = '#,##0;(#,##0);"-"'
NF_MONEY = '"₪"#,##0;("₪"#,##0);"-"'
NF_MONEY2 = '"₪"#,##0.00;("₪"#,##0.00);"-"'
NF_PCT = '0.0%;(0.0%);"-"'
NF_PCT_INPUT = '0.0%;-0.0%;0.0%'
NF_FACTOR = '0.000;(0.000);"-"'
NF_DATE = "dd/mm/yy"

S_PAR = "'פרמטרים'"
S_BASE = "'בסיס 2026'"
S_FAM = "'משפחות'"
S_BUD = "'תקציב 2027'"
S_CHK = "'בדיקות'"

NEW_ROWS = 50

# ----------------------------------------------------------------------------
# גזירת משפחה מ-ITEM NO
# ----------------------------------------------------------------------------
SIZE_TOKENS = {"XS", "S", "M", "L", "XL", "XXL", "XXXL", "R"}          # R = ימין (L-R)
COLOR_TOKENS = {"B", "BL", "BR", "C", "W", "GR", "G", "P", "PINK", "GREEN",
                "BLACK", "BLUE", "WHITE", "RED", "BEIGE", "GREY", "GRAY"}
NIQQUD_RE = re.compile(r"[֑-ׇ]")


def _is_suffix(tok):
    t = tok.strip().upper()
    return (t in SIZE_TOKENS or t in COLOR_TOKENS or t.isdigit())


def derive_family(item_no):
    """מחזיר (משפחה, הערה). הערה != None כשהגזירה לא טריוויאלית (לתיעוד)."""
    raw = "" if item_no is None else str(item_no).strip()
    note = []
    s = NIQQUD_RE.sub("", raw)
    if s != raw:
        note.append("הוסר ניקוד/תו עברי מ-ITEM NO")
    if not s:
        return "(ללא ITEM NO)", "ITEM NO ריק"
    if " " in s:
        tok = s.split()[0]
    else:
        tok = s
        if "-" not in s:
            note.append("ללא רווח וללא מקף - כל ה-ITEM NO הוא המשפחה")
    parts = tok.split("-")
    stripped = []
    while len(parts) > 1 and _is_suffix(parts[-1]):
        stripped.insert(0, parts.pop())
    fam = "-".join(parts)
    if stripped:
        note.append("הוסרה סיומת '-" + "-".join(stripped) + "'")
    if "-" in fam:
        note.append("נשאר מקף במשפחה - לבדוק")
    return fam, ("; ".join(note) if note else None)


# ----------------------------------------------------------------------------
# עזר
# ----------------------------------------------------------------------------
def style_cell(c, font=F_BASE, fill=None, nf=None, bold=None, align=None, border=None):
    c.font = font
    if fill is not None:
        c.fill = fill
    if nf is not None:
        c.number_format = nf
    if align is not None:
        c.alignment = align
    if border is not None:
        c.border = border


def input_cell(ws, ref, value, nf=None, comment=None):
    c = ws[ref]
    c.value = value
    style_cell(c, font=F_INPUT, fill=FILL_INPUT, nf=nf, border=BORDER)
    if comment:
        c.comment = Comment(comment, "קיריל")
    return c


def hdr_row(ws, row, headers, start_col=1, height=30):
    for i, h in enumerate(headers):
        if h is None:
            continue
        c = ws.cell(row=row, column=start_col + i, value=h)
        style_cell(c, font=F_HDR, fill=FILL_HDR,
                   align=Alignment(horizontal="center", vertical="center", wrap_text=True),
                   border=BORDER)
    ws.row_dimensions[row].height = height


def parse_date(s):
    return dt.datetime.strptime(s, "%d/%m/%y")


def read_source(path, sheet, header_row, cols, first_row=None, last_row=None):
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb[sheet]
    first = first_row or header_row + 1
    last = last_row or ws.max_row
    ci = {k: column_index_from_string(v) for k, v in cols.items()}
    out = []
    for r in range(first, last + 1):
        sku = ws.cell(r, ci["sku"]).value
        if sku is None or str(sku).strip() == "":
            continue
        u = ws.cell(r, ci["units"]).value or 0
        m = ws.cell(r, ci["money"]).value or 0
        out.append({
            "sku": sku,
            "name": ws.cell(r, ci["name"]).value,
            "item": ws.cell(r, ci["item"]).value,
            "units": float(u) if not isinstance(u, str) else 0.0,
            "money": float(m) if not isinstance(m, str) else 0.0,
            "src_row": r,
        })
    return wb, ws, out


# ----------------------------------------------------------------------------
# בנייה
# ----------------------------------------------------------------------------
def build(args):
    cols = dict(sku=args.col_sku, name=args.col_name, item=args.col_item,
                units=args.col_units, money=args.col_money)
    src_wb, src_ws, data = read_source(args.source, args.sheet, args.header_row, cols,
                                       args.first_row, args.last_row)
    if not data:
        sys.exit("לא נמצאו שורות נתונים")
    skus = [d["sku"] for d in data]
    if len(set(skus)) != len(skus):
        dups = sorted({s for s in skus if skus.count(s) > 1}, key=str)
        sys.exit("מק\"טים כפולים במקור: %s" % dups)

    overrides = {}
    if args.family_overrides:
        with open(args.family_overrides, encoding="utf-8-sig") as fh:
            for row in csv.DictReader(fh):
                overrides[str(row["sku"]).strip()] = row["family"].strip()

    fam_notes = []
    for d in data:
        fam, note = derive_family(d["item"])
        if str(d["sku"]) in overrides:
            note = "הוגדר ידנית (overrides) במקום '%s'" % fam
            fam = overrides[str(d["sku"])]
        d["family"] = fam
        d["active"] = d["units"] > 0 and d["money"] > 0
        d["base_m"] = d["money"] / args.months * 12 if d["active"] else 0.0
        d["base_u"] = d["units"] / args.months * 12 if d["active"] else 0.0
        if note:
            fam_notes.append((d["sku"], d["item"], fam, note))

    # control totals
    if args.control_cells:
        cu, cm = [x.strip() for x in args.control_cells.split(",")]
        ctrl_u, ctrl_m = src_ws[cu].value, src_ws[cm].value
        ctrl_note = ("ערך מקובץ המקור, גיליון '%s', תאים %s/%s (נרמול לדצמבר שהלקוח/המשתמש חישב)."
                     % (args.sheet, cu, cm))
        if ctrl_u is None or ctrl_m is None:
            sys.exit("תאי הבקרה ריקים (אין ערך מחושב שמור בקובץ המקור)")
    else:
        ctrl_u = sum(d["base_u"] for d in data)
        ctrl_m = sum(d["base_m"] for d in data)
        ctrl_note = ("אין בקרה בקובץ המקור - חושב ע\"י build_budget.py מהנתונים הגולמיים "
                     "(יחידות>0 וכסף>0, /חודשים*12).")

    # families ordered by base money desc, then name
    fam_tot = {}
    for d in data:
        fam_tot.setdefault(d["family"], 0.0)
        fam_tot[d["family"]] += d["base_m"]
    fam_order = sorted(fam_tot, key=lambda f: (-fam_tot[f], str(f)))
    fam_rows = {f: [d for d in data if d["family"] == f] for f in fam_order}

    wb = openpyxl.Workbook()
    ws_par = wb.active
    ws_par.title = "פרמטרים"
    ws_base = wb.create_sheet("בסיס 2026")
    ws_fam = wb.create_sheet("משפחות")
    ws_bud = wb.create_sheet("תקציב 2027")
    ws_chk = wb.create_sheet("בדיקות")
    ws_con = wb.create_sheet("מסקנות")
    for w in wb.worksheets:
        w.sheet_view.rightToLeft = True

    # ------------------------------------------------------------------ פרמטרים
    p = ws_par
    p["A1"] = "פרמטרים - מודל תקציב 2027"
    p["A1"].font = F_TITLE
    p.column_dimensions["A"].width = 34
    for col in "BCDEF":
        p.column_dimensions[col].width = 17
    p.column_dimensions["G"].width = 75
    NAMES = {}

    def name(nm, ref):
        NAMES[nm] = ref

    def sec(row, text):
        for col in "ABCDEFG":
            p[f"{col}{row}"].fill = FILL_SECTION
        p[f"A{row}"] = text
        p[f"A{row}"].font = F_BOLD

    def lab(row, text, note=None):
        p[f"A{row}"] = text
        p[f"A{row}"].font = F_BASE
        if note:
            p[f"G{row}"] = note
            p[f"G{row}"].font = F_NOTE

    def calc(ref, formula, nf):
        c = p[ref]
        c.value = formula
        style_cell(c, nf=nf, border=BORDER)

    sec(2, "כללי")
    lab(3, "שם לקוח"); input_cell(p, "B3", args.client); name("Client", "B3")
    lab(4, "תאריך חישוב", "DD/MM/YY")
    input_cell(p, "B4", parse_date(args.calc_date), NF_DATE); name("CalcDate", "B4")
    lab(5, "חודשי נתונים בבסיס", "בסיס שנתי = ערך עד סוף התקופה / חודשי נתונים * 12 (ללא עונתיות)")
    input_cell(p, "B5", args.months, "0"); name("Months", "B5")

    sec(7, "יעדי 2027 (מהמשתמש)")
    for r_, lbl, val, nf, nm in ((8, "יעד יחידות - מוצרים קיימים", args.exist_units, NF_UNITS, "Target_ExistUnits"),
                                 (9, "יעד ₪ - מוצרים קיימים", args.exist_money, NF_MONEY2, "Target_ExistMoney"),
                                 (10, "יעד יחידות - מוצרים חדשים", args.new_units, NF_UNITS, "Target_NewUnits"),
                                 (11, "יעד ₪ - מוצרים חדשים", args.new_money, NF_MONEY2, "Target_NewMoney")):
        lab(r_, lbl, "יעד מהמשתמש")
        input_cell(p, f"B{r_}", val, nf, "יעד מהמשתמש")
        name(nm, f"B{r_}")

    sec(13, "טבלת ABC - כל המשקלים/הפרמטרים לפי סיווג (לשינוי: להחליף ערך בתא הצהוב)")
    hdr_row(p, 14, ["סיווג", "מקדם גידול - מוצרים קיימים", "סף מצטבר לסיווג - קיימים (לפי ₪ בסיס)",
                    "% מכמות המוצרים החדשים", "נתח מסה\"כ החדשים (כסף ויחידות)",
                    "מספר מוצרים חדשים (מחושב)"], height=45)
    abc_in = {"A": (args.g_a, args.abc_a, args.new_pct_a, args.share_a),
              "B": (args.g_b, args.abc_b, args.new_pct_b, args.share_b),
              "C": (args.g_c, None, args.new_pct_c, args.share_c)}
    for i, k in enumerate("ABC"):
        r_ = 15 + i
        c = p[f"A{r_}"]; c.value = k
        style_cell(c, font=F_BOLD, align=Alignment(horizontal="center"), border=BORDER)
        g, thr, pct, sh = abc_in[k]
        input_cell(p, f"B{r_}", g, NF_PCT_INPUT); name(f"Growth_{k}", f"B{r_}")
        if thr is None:
            calc(f"C{r_}", "=1", NF_PCT_INPUT)
            p[f"C{r_}"].comment = Comment("C = כל השאר (100%) - לא קלט", "קיריל")
        else:
            input_cell(p, f"C{r_}", thr, NF_PCT_INPUT)
        name(f"Thr_{k}", f"C{r_}")
        input_cell(p, f"D{r_}", pct, NF_PCT_INPUT); name(f"NewPct_{k}", f"D{r_}")
        input_cell(p, f"E{r_}", sh, NF_PCT_INPUT); name(f"NewShare_{k}", f"E{r_}")
        name(f"NewCount_{k}", f"F{r_}")
    calc("F15", "=ROUND(N_New*NewPct_A,0)", "0")
    calc("F16", "=MAX(0,MIN(ROUND(N_New*NewPct_B,0),N_New-NewCount_A))", "0")
    calc("F17", "=MAX(0,N_New-NewCount_A-NewCount_B)", "0")
    p["G14"] = "הסבר"
    p["G14"].font = F_BOLD
    p["G15"] = "מקדם גידול: יחסי - אחרי נרמול ליעד הקיימים הסה\"כ תמיד = היעד."
    p["G16"] = "סף מצטבר: מק\"ט שהנתח המצטבר שלו (כולל עצמו, מהגדול לקטן) <= סף A = A; עד סף B = B; השאר C."
    p["G17"] = "חדשים: nA=ROUND(N*%A), nB=ROUND(N*%B), nC=N-nA-nB (השארית). משקל מוצר = נתח הסיווג / מספר המוצרים בו."
    for r_ in (15, 16, 17):
        p[f"G{r_}"].font = F_NOTE
        p[f"G{r_}"].alignment = Alignment(wrap_text=True, vertical="top")
    c = p["A18"]; c.value = "סה\"כ"
    style_cell(c, font=F_BOLD, fill=FILL_TOT, border=BORDER)
    for col in "BC":
        style_cell(p[f"{col}18"], fill=FILL_TOT, border=BORDER)
    calc("D18", "=SUM(D15:D17)", NF_PCT_INPUT); p["D18"].font = F_BOLD; p["D18"].fill = FILL_TOT
    calc("E18", "=SUM(E15:E17)", NF_PCT_INPUT); p["E18"].font = F_BOLD; p["E18"].fill = FILL_TOT
    calc("F18", "=SUM(F15:F17)", "0"); p["F18"].font = F_BOLD; p["F18"].fill = FILL_TOT
    c = p["A19"]; c.value = "תקין? (חייב 100% / ספים עולים)"
    style_cell(c, font=F_BOLD, border=BORDER)
    calc("C19", "=AND(Thr_A>0,Thr_A<Thr_B,Thr_B<=1)", "General")
    calc("D19", "=ABS(D18-1)<0.0001", "General")
    calc("E19", "=ABS(E18-1)<0.0001", "General")
    calc("F19", "=F18=N_New", "General")
    name("Chk_Thr", "C19"); name("Chk_NewPct", "D19"); name("Chk_NewShare", "E19")
    for col in "CDEF":
        p[f"{col}19"].alignment = Alignment(horizontal="center")
        p[f"{col}19"].font = F_BOLD
    for col in "DE":
        p.conditional_formatting.add(f"{col}18", FormulaRule(formula=[f"ABS(${col}$18-1)>=0.0001"],
                                     fill=FILL_BAD, font=Font(color="9C0006", bold=True)))
    p.conditional_formatting.add("C19:F19", FormulaRule(formula=["C19=FALSE"], fill=FILL_BAD,
                                 font=Font(color="9C0006", bold=True)))
    p.conditional_formatting.add("C19:F19", FormulaRule(formula=["C19=TRUE"], fill=FILL_OK,
                                 font=Font(color="006100", bold=True)))
    p["G18"] = "% כמות ונתח החדשים חייבים להסתכם ל-100% (אדום = לא). % C משמש לבדיקה; nC בפועל = השארית."
    p["G18"].font = F_NOTE

    sec(21, "פרמטרים נוספים")
    lab(22, "סף מינימום ₪ בסיס (0 = כבוי)", "מק\"ט שכסף הבסיס שלו מתחת לסף - תקציב 0 (הכסף מחולק מחדש בנרמול)")
    input_cell(p, "B22", args.min_threshold, NF_MONEY); name("MinThreshold", "B22")
    lab(23, "מספר מוצרים חדשים (N)", "0 עד %d" % NEW_ROWS)
    input_cell(p, "B23", args.n, "0"); name("N_New", "B23")

    sec(25, "בקרה מול המקור")
    lab(26, "בסיס מנורמל במקור - יחידות", ctrl_note)
    input_cell(p, "B26", ctrl_u, NF_UNITS, ctrl_note); name("Ctrl_Units", "B26")
    lab(27, "בסיס מנורמל במקור - ₪", ctrl_note)
    input_cell(p, "B27", ctrl_m, NF_MONEY2, ctrl_note); name("Ctrl_Money", "B27")

    sec(29, "מקרא")
    p["A30"] = "תא קלט / הנחה (ניתן לשינוי)"
    input_cell(p, "B30", "123")
    p["A31"] = "נוסחה (לא לערוך)"
    p["B31"] = "=B30"
    p["B31"].border = BORDER
    p["A32"] = ("קלט נוסף: דגל הוצאה (X) וחודש השקה בגיליון 'תקציב 2027', התאמת משפחה בגיליון 'משפחות', "
                "משפחה בגיליון 'בסיס 2026'. כל הפרמטרים מוגדרים כ-Named Ranges (Growth_A, NewShare_B וכו').")
    p["A32"].font = F_NOTE
    for r_ in (30, 31):
        p[f"A{r_}"].font = F_BASE

    dv_n = DataValidation(type="whole", operator="between", formula1="0",
                          formula2=str(NEW_ROWS), showErrorMessage=True,
                          error="N בין 0 ל-%d" % NEW_ROWS)
    p.add_data_validation(dv_n)
    dv_n.add("B23")
    for nm, ref in NAMES.items():
        col, row = re.match(r"([A-Z]+)(\d+)", ref).groups()
        wb.defined_names[nm] = DefinedName(nm, attr_text=f"{S_PAR}!${col}${row}")

    # ------------------------------------------------------------------ בסיס 2026
    b = ws_base
    n = len(data)
    B0, B1 = 5, 5 + n - 1
    b["A1"] = "בסיס 2026 - נתוני הלקוח"
    b["A1"].font = F_TITLE
    b["A2"] = "=\"לקוח: \"&Client&\"   |   תאריך חישוב: \"&TEXT(CalcDate,\"dd/mm/yy\")"
    b["A2"].font = F_BOLD
    b["C3"] = "סה\"כ"
    b["C3"].font = F_BOLD
    hdr_row(b, 4, ["מק\"ט", "שם פריט", "ITEM NO.", "יחידות עד סוף התקופה",
                   "₪ עד סוף התקופה", "משפחה (ניתן לעריכה)", "בסיס 2026 יח' (שנתי)",
                   "בסיס 2026 ₪ (שנתי)"])
    for i, d in enumerate(data):
        r = B0 + i
        b.cell(r, 1, d["sku"]).font = F_BASE
        b.cell(r, 2, d["name"]).font = F_BASE
        b.cell(r, 3, d["item"]).font = F_BASE
        c = b.cell(r, 4, d["units"]); style_cell(c, nf=NF_UNITS)
        c = b.cell(r, 5, d["money"]); style_cell(c, nf=NF_MONEY2)
        c = b.cell(r, 6, d["family"]); style_cell(c, font=F_INPUT, fill=FILL_INPUT)
        c = b.cell(r, 7, f"=IF(AND(D{r}>0,E{r}>0),D{r}/Months*12,0)")
        style_cell(c, nf=NF_UNITS)
        c = b.cell(r, 8, f"=IF(AND(D{r}>0,E{r}>0),E{r}/Months*12,0)")
        style_cell(c, nf=NF_MONEY)
    for col, nf in (("D", NF_UNITS), ("E", NF_MONEY), ("G", NF_UNITS), ("H", NF_MONEY)):
        c = b[f"{col}3"]
        c.value = f"=SUM({col}{B0}:{col}{B1})"
        style_cell(c, font=F_BOLD, nf=nf, fill=FILL_TOT)
    b["F3"] = "שורה פעילה = יח'>0 וגם ₪>0"
    b["F3"].font = F_NOTE
    for col, w in zip("ABCDEFGH", (11, 38, 15, 14, 16, 16, 15, 16)):
        b.column_dimensions[col].width = w
    b.freeze_panes = "D5"
    b["A4"].comment = Comment(
        "נתונים גולמיים מ: %s, גיליון '%s' (עמודות %s). מק\"ט/שם/ITEM NO/יח'/₪ הם ערכי מקור; "
        "בסיס שנתי בנוסחה." % (os.path.basename(args.source), args.sheet,
                              "/".join([args.col_sku, args.col_name, args.col_item,
                                        args.col_units, args.col_money])), "קיריל")
    rng = lambda col: f"{S_BASE}!${col}${B0}:${col}${B1}"
    BASE_A, BASE_B, BASE_C, BASE_F = rng("A"), rng("B"), rng("C"), rng("F")
    BASE_G, BASE_H = rng("G"), rng("H")

    # ------------------------------------------------------------------ תקציב 2027 (layout)
    t = ws_bud
    headers = ["מק\"ט", "שם פריט", "ITEM NO.", "משפחה", "סיווג ABC", "דגל הוצאה (X)",
               "בסיס 2026 יח'", "בסיס 2026 ₪", "מקדם", "גולמי יח'", "גולמי ₪",
               "תקציב 2027 יח' (קיים)", "תקציב 2027 ₪ (קיים)", "גידול יח' %", "גידול ₪ %",
               "מחיר ממוצע 2026", "מחיר ממוצע 2027", "סוג שורה (עזר)", "שורת מקור (עזר)"]
    T_HDR = 4
    r = T_HDR + 1
    plan = []  # (kind, payload, row)
    fam_sum_rows = {}
    for f in fam_order:
        sum_r = r
        r += 1
        first = r
        for d in fam_rows[f]:
            plan.append(("sku", d, r))
            r += 1
        last = r - 1
        fam_sum_rows[f] = (sum_r, first, last)
        plan.append(("famsum", f, sum_r))
    SKU_FIRST, SKU_LAST = T_HDR + 1, r - 1
    r += 1
    NEW_HDR = r
    NEW_SUM = r + 1
    NEW_FIRST = r + 2
    NEW_LAST = NEW_FIRST + NEW_ROWS - 1
    r = NEW_LAST + 2
    TOT_EX, TOT_NEW, TOT_ALL, TOT_G = r, r + 1, r + 2, r + 3

    tr = lambda col, a=SKU_FIRST, z=NEW_LAST: f"${col}${a}:${col}${z}"
    TYPE_R = tr("R")
    # denominators (row 2)
    t["I2"] = "Σ גולמי למנרמול:"
    t["I2"].font = F_BOLD
    t["J2"] = f'=SUMIF({TYPE_R},"SKU",{tr("J")})'
    t["K2"] = f'=SUMIF({TYPE_R},"SKU",{tr("K")})'
    style_cell(t["J2"], font=F_BOLD, nf=NF_UNITS)
    style_cell(t["K2"], font=F_BOLD, nf=NF_MONEY)
    t["A1"] = "=\"תקציב 2027 - \"&Client"
    t["A1"].font = F_TITLE
    t["A2"] = "תאריך חישוב:"
    t["A2"].font = F_BOLD
    t["B2"] = f"=CalcDate"
    style_cell(t["B2"], font=F_LINK, nf=NF_DATE, align=Alignment(horizontal="right"))
    t["A3"] = ("שורות כחולות = סיכום משפחה (SUBTOTAL); ניתן לקפל משפחות עם כפתורי ה-outline. "
               "קלט בגיליון זה: דגל הוצאה (X) וחודש השקה למוצרים חדשים.")
    t["A3"].font = F_NOTE
    hdr_row(t, T_HDR, headers, height=42)

    growth = (f"IF(E{{r}}=\"A\",Growth_A,IF(E{{r}}=\"B\",Growth_B,Growth_C))")
    famadj = f"IFERROR(INDEX({S_FAM}!$F:$F,MATCH(D{{r}},{S_FAM}!$A:$A,0)),0)"

    def fill_row(row, fill, font):
        for col in range(1, 18):
            c = t.cell(row, col)
            c.fill = fill
            c.font = font

    for kind, payload, row in plan:
        rr = row
        if kind == "sku":
            d = payload
            t.cell(rr, 1, d["sku"]).font = F_BASE
            t.cell(rr, 19, f"=MATCH(A{rr},{BASE_A},0)").font = F_HELPER
            t.cell(rr, 2, f"=INDEX({BASE_B},$S{rr})").font = F_LINK
            t.cell(rr, 3, f"=INDEX({BASE_C},$S{rr})").font = F_LINK
            t.cell(rr, 4, f"=INDEX({BASE_F},$S{rr})").font = F_LINK
            t.cell(rr, 5, (f"=IF(H{rr}<=0,\"—\",IF(SUMPRODUCT(({BASE_H}>=H{rr})*{BASE_H})/SUM({BASE_H})"
                           f"<=Thr_A,\"A\",IF(SUMPRODUCT(({BASE_H}>=H{rr})*{BASE_H})/SUM({BASE_H})"
                           f"<=Thr_B,\"B\",\"C\")))"))
            t.cell(rr, 5).font = F_BASE
            t.cell(rr, 5).alignment = Alignment(horizontal="center")
            c = t.cell(rr, 6)
            style_cell(c, font=F_INPUT, fill=FILL_INPUT, align=Alignment(horizontal="center"))
            c = t.cell(rr, 7, f"=INDEX({BASE_G},$S{rr})"); style_cell(c, font=F_LINK, nf=NF_UNITS)
            c = t.cell(rr, 8, f"=INDEX({BASE_H},$S{rr})"); style_cell(c, font=F_LINK, nf=NF_MONEY)
            c = t.cell(rr, 9, (f"=IF(H{rr}<=0,0,IF(OR(UPPER(TRIM(F{rr}))=\"X\",H{rr}<MinThreshold),0,"
                               f"(1+{growth.format(r=rr)})*(1+{famadj.format(r=rr)})))"))
            style_cell(c, nf=NF_FACTOR)
            c = t.cell(rr, 10, f"=G{rr}*I{rr}"); style_cell(c, nf=NF_UNITS)
            c = t.cell(rr, 11, f"=H{rr}*I{rr}"); style_cell(c, nf=NF_MONEY)
            c = t.cell(rr, 12, f"=IF($J$2=0,0,J{rr}/$J$2*Target_ExistUnits)"); style_cell(c, nf=NF_UNITS)
            c = t.cell(rr, 13, f"=IF($K$2=0,0,K{rr}/$K$2*Target_ExistMoney)"); style_cell(c, nf=NF_MONEY)
            t.cell(rr, 18, "SKU").font = F_HELPER
            t.row_dimensions[rr].outlineLevel = 1
        else:
            f = payload
            sr, a, z = fam_sum_rows[f]
            fill_row(rr, FILL_FAM, F_BOLD)
            t.cell(rr, 2, f"=\"משפחה \"&D{rr}&\" - סיכום\"")
            t.cell(rr, 3, f"=COUNTIF(H{a}:H{z},\">0\")&\" פעילים / {z - a + 1}\"")
            t.cell(rr, 4, f)
            for col, nf in ((7, NF_UNITS), (8, NF_MONEY), (10, NF_UNITS), (11, NF_MONEY),
                            (12, NF_UNITS), (13, NF_MONEY)):
                L = openpyxl.utils.get_column_letter(col)
                c = t.cell(rr, col, f"=SUBTOTAL(9,{L}{a}:{L}{z})")
                c.number_format = nf
            t.cell(rr, 18, "FAM").font = F_HELPER
            t.cell(rr, 18).fill = FILL_FAM
        # growth / price columns (both kinds)
        c = t.cell(rr, 14, f"=IF(G{rr}=0,\"\",L{rr}/G{rr}-1)"); c.number_format = NF_PCT
        c = t.cell(rr, 15, f"=IF(H{rr}=0,\"\",M{rr}/H{rr}-1)"); c.number_format = NF_PCT
        c = t.cell(rr, 16, f"=IF(G{rr}=0,\"\",H{rr}/G{rr})"); c.number_format = NF_MONEY2
        c = t.cell(rr, 17, f"=IF(L{rr}=0,\"\",M{rr}/L{rr})"); c.number_format = NF_MONEY2

    dv_x = DataValidation(type="list", formula1='"X"', allow_blank=True)
    t.add_data_validation(dv_x)
    dv_x.add(f"F{SKU_FIRST}:F{SKU_LAST}")

    # ---- new products block
    hdr_new = {1: "#", 2: "מוצר חדש", 5: "סיווג", 6: "חודש השקה (1-12)",
               8: "משקל סיווג", 9: "משקל אפקטיבי", 12: "תקציב 2027 יח' (חדש)",
               13: "תקציב 2027 ₪ (חדש)", 17: "N פעיל:"}
    for col in range(1, 20):
        c = t.cell(NEW_HDR, col, hdr_new.get(col))
        style_cell(c, font=F_HDR, fill=FILL_HDR,
                   align=Alignment(horizontal="center", vertical="center", wrap_text=True))
    t.row_dimensions[NEW_HDR].height = 30
    t.cell(NEW_HDR, 18, f"=N_New").number_format = "0"
    t.cell(NEW_HDR, 18).font = F_HDR
    NREF = f"$R${NEW_HDR}"
    fill_row(NEW_SUM, FILL_NEWSUM, F_BOLD)
    t.cell(NEW_SUM, 2, "מוצרים חדשים - סיכום")
    t.cell(NEW_SUM, 3, f"={NREF}&\" מוצרים\"")
    for col, nf in ((9, '0.000'), (12, NF_UNITS), (13, NF_MONEY)):
        L = openpyxl.utils.get_column_letter(col)
        c = t.cell(NEW_SUM, col, f"=SUBTOTAL(9,{L}{NEW_FIRST}:{L}{NEW_LAST})")
        c.number_format = nf
    c = t.cell(NEW_SUM, 17, f"=IF(L{NEW_SUM}=0,\"\",M{NEW_SUM}/L{NEW_SUM})"); c.number_format = NF_MONEY2
    t.cell(NEW_SUM, 18, "NEWSUM").font = F_HELPER
    SUM_W = f"SUM($I${NEW_FIRST}:$I${NEW_LAST})"
    for k in range(1, NEW_ROWS + 1):
        rr = NEW_FIRST + k - 1
        t.cell(rr, 1, k).font = F_BASE
        t.cell(rr, 2, f"=IF(A{rr}<={NREF},\"מוצר חדש #\"&A{rr},\"\")").font = F_BASE
        c = t.cell(rr, 5, (f"=IF(A{rr}>{NREF},\"\",IF(A{rr}<=NewCount_A,\"A\","
                           f"IF(A{rr}<=NewCount_A+NewCount_B,\"B\",\"C\")))"))
        style_cell(c, align=Alignment(horizontal="center"))
        c = t.cell(rr, 6, 1)
        style_cell(c, font=F_INPUT, fill=FILL_INPUT, nf="0", align=Alignment(horizontal="center"))
        c = t.cell(rr, 8, (f"=IF(E{rr}=\"\",\"\",IF(E{rr}=\"A\",NewShare_A/NewCount_A,"
                           f"IF(E{rr}=\"B\",NewShare_B/NewCount_B,NewShare_C/NewCount_C)))"))
        c.number_format = "0.0000"
        c = t.cell(rr, 9, f"=IF(E{rr}=\"\",\"\",H{rr}*(13-MIN(12,MAX(1,F{rr})))/12)")
        c.number_format = "0.0000"
        c = t.cell(rr, 12, f"=IF(E{rr}=\"\",\"\",IF({SUM_W}=0,0,I{rr}/{SUM_W}*Target_NewUnits))")
        c.number_format = NF_UNITS
        c = t.cell(rr, 13, f"=IF(E{rr}=\"\",\"\",IF({SUM_W}=0,0,I{rr}/{SUM_W}*Target_NewMoney))")
        c.number_format = NF_MONEY
        c = t.cell(rr, 17, f"=IF(OR(L{rr}=\"\",L{rr}=0),\"\",M{rr}/L{rr})"); c.number_format = NF_MONEY2
        t.cell(rr, 18, "NEW").font = F_HELPER
        t.row_dimensions[rr].outlineLevel = 1
    dv_m = DataValidation(type="whole", operator="between", formula1="1", formula2="12",
                          showErrorMessage=True, error="חודש השקה 1-12")
    t.add_data_validation(dv_m)
    dv_m.add(f"F{NEW_FIRST}:F{NEW_LAST}")
    t.conditional_formatting.add(
        f"A{NEW_FIRST}:Q{NEW_LAST}",
        FormulaRule(formula=[f"$A{NEW_FIRST}>{NREF}"], font=Font(color="BFBFBF"),
                    fill=PatternFill("solid", fgColor="F2F2F2", bgColor="F2F2F2")))

    # ---- totals
    def total_row(row, label, fill, font, kind):
        fill_row(row, fill, font)
        t.cell(row, 2, label)
        t.cell(row, 18, kind).font = F_HELPER

    total_row(TOT_EX, "סה\"כ מוצרים קיימים", FILL_TOT, F_BOLD, "TOT")
    for col, nf in ((7, NF_UNITS), (8, NF_MONEY), (10, NF_UNITS), (11, NF_MONEY),
                    (12, NF_UNITS), (13, NF_MONEY)):
        L = openpyxl.utils.get_column_letter(col)
        c = t.cell(TOT_EX, col, f"=SUBTOTAL(9,{L}{SKU_FIRST}:{L}{SKU_LAST})"); c.number_format = nf
    total_row(TOT_NEW, "סה\"כ מוצרים חדשים", FILL_TOT, F_BOLD, "TOT")
    for col, nf in ((12, NF_UNITS), (13, NF_MONEY)):
        L = openpyxl.utils.get_column_letter(col)
        c = t.cell(TOT_NEW, col, f"=SUBTOTAL(9,{L}{NEW_FIRST}:{L}{NEW_LAST})"); c.number_format = nf
    total_row(TOT_ALL, "סה\"כ 2027", FILL_GRAND, Font(name=FONT, size=11, bold=True), "TOT")
    for col, nf in ((7, NF_UNITS), (8, NF_MONEY), (12, NF_UNITS), (13, NF_MONEY)):
        L = openpyxl.utils.get_column_letter(col)
        # בסיס (G/H) = רק טווח הקיימים; תקציב (L/M) = קיימים + חדשים
        last = SKU_LAST if col in (7, 8) else NEW_LAST
        c = t.cell(TOT_ALL, col, f"=SUBTOTAL(9,{L}{SKU_FIRST}:{L}{last})"); c.number_format = nf
    for rr in (TOT_EX, TOT_ALL):
        c = t.cell(rr, 14, f"=IF(G{rr}=0,\"\",L{rr}/G{rr}-1)"); c.number_format = NF_PCT
        c = t.cell(rr, 15, f"=IF(H{rr}=0,\"\",M{rr}/H{rr}-1)"); c.number_format = NF_PCT
        c = t.cell(rr, 16, f"=IF(G{rr}=0,\"\",H{rr}/G{rr})"); c.number_format = NF_MONEY2
        c = t.cell(rr, 17, f"=IF(L{rr}=0,\"\",M{rr}/L{rr})"); c.number_format = NF_MONEY2
    c = t.cell(TOT_NEW, 17, f"=IF(L{TOT_NEW}=0,\"\",M{TOT_NEW}/L{TOT_NEW})"); c.number_format = NF_MONEY2
    total_row(TOT_G, "גידול 2027 מול בסיס 2026", FILL_TOT, F_BOLD, "TOT")
    c = t.cell(TOT_G, 12, f"=IF(G{TOT_ALL}=0,\"\",L{TOT_ALL}/G{TOT_ALL}-1)"); c.number_format = NF_PCT
    c = t.cell(TOT_G, 13, f"=IF(H{TOT_ALL}=0,\"\",M{TOT_ALL}/H{TOT_ALL}-1)"); c.number_format = NF_PCT
    for rr in (TOT_EX,):
        for col in range(1, 18):
            t.cell(rr, col).border = TOPLINE

    for col, w in zip("ABCDEFGHIJKLMNOPQRS",
                      (11, 36, 15, 11, 9, 10, 12, 13, 8, 12, 13, 13, 14, 10, 10, 11, 11, 9, 9)):
        t.column_dimensions[col].width = w
    t.freeze_panes = f"E{T_HDR + 1}"
    t.sheet_properties.outlinePr.summaryBelow = False

    # ------------------------------------------------------------------ משפחות
    fm = ws_fam
    fm["A1"] = "משפחות מוצר"
    fm["A1"].font = F_TITLE
    fm["A2"] = ("משפחה נגזרת מ-ITEM NO (טוקן ראשון / הסרת סיומות מידה-צבע). התאמת משפחה = קלט "
                "(ברירת מחדל 0%), מוכפלת במקדם הסיווג לפני הנרמול.")
    fm["A2"].font = F_NOTE
    F_HDR_ROW, F0 = 3, 4
    F1 = F0 + len(fam_order) - 1
    hdr_row(fm, F_HDR_ROW, ["משפחה", "מק\"טים", "מק\"טים פעילים", "בסיס 2026 יח'",
                            "בסיס 2026 ₪", "התאמת משפחה %", "תקציב 2027 יח' (קיים)",
                            "תקציב 2027 ₪ (קיים)", "גידול יח' %", "גידול ₪ %",
                            "נתח מתקציב קיים ₪"], height=42)
    BD = lambda col: f"{S_BUD}!${col}${SKU_FIRST}:${col}${SKU_LAST}"
    for i, f in enumerate(fam_order):
        rr = F0 + i
        fm.cell(rr, 1, f).font = F_BOLD
        c = fm.cell(rr, 2, f'=COUNTIFS({BD("D")},A{rr},{BD("R")},"SKU")'); c.number_format = "0"
        c = fm.cell(rr, 3, f'=COUNTIFS({BD("D")},A{rr},{BD("R")},"SKU",{BD("H")},">0")'); c.number_format = "0"
        c = fm.cell(rr, 4, f'=SUMIFS({BD("G")},{BD("D")},A{rr},{BD("R")},"SKU")'); c.number_format = NF_UNITS
        c = fm.cell(rr, 5, f'=SUMIFS({BD("H")},{BD("D")},A{rr},{BD("R")},"SKU")'); c.number_format = NF_MONEY
        input_cell(fm, f"F{rr}", 0, NF_PCT_INPUT)
        c = fm.cell(rr, 7, f'=SUMIFS({BD("L")},{BD("D")},A{rr},{BD("R")},"SKU")'); c.number_format = NF_UNITS
        c = fm.cell(rr, 8, f'=SUMIFS({BD("M")},{BD("D")},A{rr},{BD("R")},"SKU")'); c.number_format = NF_MONEY
        c = fm.cell(rr, 9, f'=IF(D{rr}=0,"",G{rr}/D{rr}-1)'); c.number_format = NF_PCT
        c = fm.cell(rr, 10, f'=IF(E{rr}=0,"",H{rr}/E{rr}-1)'); c.number_format = NF_PCT
        c = fm.cell(rr, 11, f'=IF($H${F1 + 1}=0,"",H{rr}/$H${F1 + 1})'); c.number_format = NF_PCT
        for col in (2, 3, 4, 5, 7, 8, 9, 10, 11):
            fm.cell(rr, col).font = F_BASE
    FT = F1 + 1
    for col in range(1, 12):
        fm.cell(FT, col).fill = FILL_GRAND
        fm.cell(FT, col).font = F_BOLD
    fm.cell(FT, 1, "סה\"כ")
    for col, nf in ((2, "0"), (3, "0"), (4, NF_UNITS), (5, NF_MONEY), (7, NF_UNITS), (8, NF_MONEY),
                    (11, NF_PCT)):
        L = openpyxl.utils.get_column_letter(col)
        c = fm.cell(FT, col, f"=SUM({L}{F0}:{L}{F1})"); c.number_format = nf
    c = fm.cell(FT, 9, f'=IF(D{FT}=0,"",G{FT}/D{FT}-1)'); c.number_format = NF_PCT
    c = fm.cell(FT, 10, f'=IF(E{FT}=0,"",H{FT}/E{FT}-1)'); c.number_format = NF_PCT
    for col, w in zip("ABCDEFGHIJK", (14, 9, 10, 13, 14, 11, 14, 15, 10, 10, 11)):
        fm.column_dimensions[col].width = w
    fm.freeze_panes = f"B{F0}"

    # ------------------------------------------------------------------ בדיקות
    ck = ws_chk
    ck["A1"] = "בדיקות תקינות"
    ck["A1"].font = F_TITLE
    hdr_row(ck, 3, ["בדיקה", "בפועל", "צפוי", "תקין?"])
    TOL = 0.01
    BT = lambda col: f"{S_BUD}!${col}${SKU_FIRST}:${col}${NEW_LAST}"
    checks = [
        ("Σ תקציב קיים יח' = יעד", f'=SUMIF({BT("R")},"SKU",{BT("L")})', f"=Target_ExistUnits", NF_UNITS, "eq"),
        ("Σ תקציב קיים ₪ = יעד", f'=SUMIF({BT("R")},"SKU",{BT("M")})', f"=Target_ExistMoney", NF_MONEY2, "eq"),
        ("Σ תקציב חדש יח' = יעד (אם N>0)", f'=SUMIF({BT("R")},"NEW",{BT("L")})',
         f"=IF(N_New>0,Target_NewUnits,0)", NF_UNITS, "eq"),
        ("Σ תקציב חדש ₪ = יעד (אם N>0)", f'=SUMIF({BT("R")},"NEW",{BT("M")})',
         f"=IF(N_New>0,Target_NewMoney,0)", NF_MONEY2, "eq"),
        ("שורת סה\"כ 2027 ₪ = יעד קיים + חדש", f"={S_BUD}!$M${TOT_ALL}", "=C5+C7", NF_MONEY2, "eq"),
        ("שורת סה\"כ 2027 יח' = יעד קיים + חדש", f"={S_BUD}!$L${TOT_ALL}", "=C4+C6", NF_UNITS, "eq"),
        ("שורת סה\"כ 2027 בסיס ₪ = Σ גיליון בסיס", f"={S_BUD}!$H${TOT_ALL}", f"=SUM({BASE_H})", NF_MONEY2, "eq"),
        ("Σ בסיס יח' בתקציב = Σ גיליון בסיס", f'=SUMIF({BT("R")},"SKU",{BT("G")})',
         f"=SUM({BASE_G})", NF_UNITS, "eq"),
        ("Σ בסיס ₪ בתקציב = Σ גיליון בסיס", f'=SUMIF({BT("R")},"SKU",{BT("H")})',
         f"=SUM({BASE_H})", NF_MONEY2, "eq"),
        ("Σ בסיס יח' = בקרת מקור", f"=SUM({BASE_G})", f"=Ctrl_Units", NF_UNITS, "eq"),
        ("Σ בסיס ₪ = בקרת מקור", f"=SUM({BASE_H})", f"=Ctrl_Money", NF_MONEY2, "eq"),
        ("מספר מק\"טים בתקציב = בגיליון בסיס", f'=COUNTIF({BT("R")},"SKU")', f"=COUNTA({BASE_A})", "0", "eq"),
        ("כל המק\"טים נמצאו בבסיס (MATCH)", f'=SUMPRODUCT(--ISNUMBER({BD("S")}))', f"=COUNTA({BASE_A})", "0", "eq"),
        ("אין ערכים שליליים בתקציב/בסיס",
         f'=COUNTIF({BT("L")},"<0")+COUNTIF({BT("M")},"<0")+COUNTIF({BT("G")},"<0")+COUNTIF({BT("H")},"<0")',
         "=0", "0", "eq"),
        ("מספר שורות חדשות פעילות = N", f'=SUMPRODUCT(--({S_BUD}!$B${NEW_FIRST}:$B${NEW_LAST}<>""))',
         f"=N_New", "0", "eq"),
        ("Σ גיליון משפחות ₪ = יעד קיים", f"={S_FAM}!$H${FT}", f"=Target_ExistMoney", NF_MONEY2, "eq"),
        ("Σ סיכומי משפחה ₪ = יעד קיים", f'=SUMIF({BT("R")},"FAM",{BT("M")})', f"=Target_ExistMoney", NF_MONEY2, "eq"),
        ("N בטווח 0-%d" % NEW_ROWS, f"=N_New", "%d" % NEW_ROWS, "0", "le"),
        ("Σ % כמות המוצרים החדשים (A+B+C) = 100%", "=NewPct_A+NewPct_B+NewPct_C", "1", NF_PCT_INPUT, "eq"),
        ("Σ נתח החדשים (A+B+C) = 100%", "=NewShare_A+NewShare_B+NewShare_C", "1", NF_PCT_INPUT, "eq"),
        ("ספי ABC תקינים (0 < סף A < סף B <= 100%)", "=Chk_Thr", "TRUE", "General", "bool"),
        ("Σ מוצרים חדשים לפי סיווג (nA+nB+nC) = N", "=NewCount_A+NewCount_B+NewCount_C", "=N_New", "0", "eq"),
    ]
    CK0 = 4
    for i, (lbl, act, exp, nf, op) in enumerate(checks):
        rr = CK0 + i
        ck.cell(rr, 1, lbl).font = F_BASE
        c = ck.cell(rr, 2, act); style_cell(c, nf=nf)
        c = ck.cell(rr, 3, exp if exp.startswith("=") else (True if exp == "TRUE" else float(exp)))
        style_cell(c, nf=nf)
        if op == "bool":
            c = ck.cell(rr, 4, f"=B{rr}=TRUE")
        elif op == "eq" and nf == NF_PCT_INPUT:
            c = ck.cell(rr, 4, f"=ABS(B{rr}-C{rr})<0.0001")
        elif op == "eq":
            c = ck.cell(rr, 4, f"=ABS(B{rr}-C{rr})<{TOL}")
        else:
            c = ck.cell(rr, 4, f"=AND(B{rr}>=0,B{rr}<=C{rr})")
        style_cell(c, font=F_BOLD, align=Alignment(horizontal="center"))
    CK1 = CK0 + len(checks) - 1
    ALL = CK1 + 2
    ck.cell(ALL, 1, "כל הבדיקות תקינות").font = F_BOLD
    c = ck.cell(ALL, 4, f"=AND(D{CK0}:D{CK1})")
    style_cell(c, font=F_BOLD, align=Alignment(horizontal="center"))
    rng_ck = f"D{CK0}:D{ALL}"
    ck.conditional_formatting.add(rng_ck, FormulaRule(formula=[f"D{CK0}=TRUE"], fill=FILL_OK,
                                                      font=Font(color="006100", bold=True)))
    ck.conditional_formatting.add(rng_ck, FormulaRule(formula=[f"D{CK0}=FALSE"], fill=FILL_BAD,
                                                      font=Font(color="9C0006", bold=True)))
    ck.cell(ALL + 1, 1, "סבולת השוואה: %.2f (יח' / ₪)" % TOL).font = F_NOTE
    for col, w in zip("ABCD", (42, 18, 18, 10)):
        ck.column_dimensions[col].width = w

    # ------------------------------------------------------------------ מסקנות
    cn = ws_con
    cn.column_dimensions["A"].width = 6
    cn.column_dimensions["B"].width = 120
    for col in "CDEFG":
        cn.column_dimensions[col].width = 15
    cn["A1"] = "מסקנות - תקציב 2027"
    cn["A1"].font = F_TITLE
    cn["A2"] = f"=\"לקוח: \"&Client&\"   |   תאריך חישוב: \"&TEXT(CalcDate,\"dd/mm/yy\")"
    cn["A2"].font = F_BOLD
    T = lambda x, fmt="#,##0": f'TEXT({x},"{fmt}")'
    P = lambda x: f'TEXT({x},"0.0%")'
    BUD_E, BUD_H, BUD_M, BUD_L, BUD_G, BUD_R = BD("E"), BD("H"), BD("M"), BD("L"), BD("G"), BD("R")
    TA = f"{S_BUD}!$M${TOT_ALL}"
    TAU = f"{S_BUD}!$L${TOT_ALL}"
    BH = f"{S_BUD}!$H${TOT_ALL}"
    BG = f"{S_BUD}!$G${TOT_ALL}"
    lines = [
        ("ממצאים עיקריים", None),
        ("1", f'="תקציב 2027: "&{T(TA)}&" ₪ ו-"&{T(TAU)}&" יחידות - גידול של "&{P(f"{TA}/{BH}-1")}'
              f'&" בכסף ו-"&{P(f"{TAU}/{BG}-1")}&" ביחידות מול בסיס 2026 המנורמל ("&{T(BH)}&" ₪, "&{T(BG)}&" יח\')."'),
        ("2", f'="מוצרים קיימים: "&{T(f"Target_ExistMoney")}&" ₪ ("&{P(f"Target_ExistMoney/{BH}-1")}&" מול הבסיס) | '
              f'מוצרים חדשים: "&{T(f"Target_NewMoney")}&" ₪ = "&{P(f"Target_NewMoney/{TA}")}&" מהתקציב, על פני "&N_New&" מוצרים."'),
        ("3", f'="פעילים: "&COUNTIFS({BUD_R},"SKU",{BUD_H},">0")&" מתוך "&COUNTIF({BUD_R},"SKU")&" מק""טים; "'
              f'&COUNTIFS({BUD_R},"SKU",{BUD_H},0)&" מק""טים עם מכר 0/שלילי עד סוף התקופה ולכן ללא תקציב (בסיס 0)."'),
        ("4", f'="מק""טים פעילים שירדו לתקציב 0 (דגל הוצאה / סף מינימום): "&COUNTIFS({BUD_R},"SKU",{BUD_H},">0",{BUD_M},0)'
              f'&". מק""טים פעילים שהתקציב שלהם נמוך מהבסיס: "&SUMPRODUCT(({BUD_R}="SKU")*({BUD_H}>0)*({BUD_M}<{BUD_H}))&"."'),
        ("5", f'="פילוח ABC: A="&COUNTIF({BUD_E},"A")&" מק""טים ("&{T(f"SUMIF({BUD_E},\"A\",{BUD_H})")}&" ₪ בסיס, '
              f'גידול בפועל "&{P(f"SUMIF({BUD_E},\"A\",{BUD_M})/SUMIF({BUD_E},\"A\",{BUD_H})-1")}&"); B="&COUNTIF({BUD_E},"B")'
              f'&" ("&{T(f"SUMIF({BUD_E},\"B\",{BUD_H})")}&" ₪, "&{P(f"SUMIF({BUD_E},\"B\",{BUD_M})/SUMIF({BUD_E},\"B\",{BUD_H})-1")}'
              f'&"); C="&COUNTIF({BUD_E},"C")&" ("&{T(f"SUMIF({BUD_E},\"C\",{BUD_H})")}&" ₪, "'
              f'&{P(f"IF(SUMIF({BUD_E},\"C\",{BUD_H})=0,0,SUMIF({BUD_E},\"C\",{BUD_M})/SUMIF({BUD_E},\"C\",{BUD_H})-1)")}&")."'),
        ("6", '="שימו לב: מקדמי הגידול (A "&TEXT(Growth_A,"0%")&", B "&TEXT(Growth_B,"0%")&", C "&TEXT(Growth_C,"0%")'
              '&") הם יחסיים - אחרי הנרמול ליעד הקיימים הגידול בפועל לכל סיווג הוא כמפורט בסעיף 5."'),
        ("7", f'="משפחות: "&COUNTA({S_FAM}!$A${F0}:$A${F1})&" משפחות, מתוכן "&COUNTIF({S_FAM}!$C${F0}:$C${F1},">0")&" עם מק""ט פעיל."'),
    ]
    rr = 4
    for k, v in lines:
        if v is None:
            cn.cell(rr, 1, k).font = F_BOLD
            cn.cell(rr, 1).fill = FILL_SECTION
            cn.cell(rr, 2).fill = FILL_SECTION
        else:
            cn.cell(rr, 1, k).font = F_BASE
            c = cn.cell(rr, 2, v)
            c.font = F_BASE
            c.alignment = Alignment(wrap_text=True, vertical="top")
        rr += 1
    rr += 1
    # top 10 families
    cn.cell(rr, 1, "10 המשפחות הגדולות (לפי בסיס ₪)").font = F_BOLD
    cn.cell(rr, 1).fill = FILL_SECTION
    cn.cell(rr, 2).fill = FILL_SECTION
    rr += 1
    hdr_row(cn, rr, ["#", "משפחה", "בסיס 2026 ₪", "תקציב 2027 ₪", "גידול ₪ %", "נתח מתקציב קיים"])
    rr += 1
    FE = f"{S_FAM}!$E${F0}:$E${F1}"
    FA = f"{S_FAM}!$A${F0}:$A${F1}"
    for k in range(1, 11):
        cn.cell(rr, 1, k).font = F_BASE
        cn.cell(rr, 7, f"=MATCH(LARGE({FE},A{rr}),{FE},0)").font = F_HELPER
        cn.cell(rr, 2, f"=INDEX({FA},G{rr})").font = F_BASE
        c = cn.cell(rr, 3, f"=INDEX({FE},G{rr})"); c.number_format = NF_MONEY
        c = cn.cell(rr, 4, f"=INDEX({S_FAM}!$H${F0}:$H${F1},G{rr})"); c.number_format = NF_MONEY
        c = cn.cell(rr, 5, f'=IF(C{rr}=0,"",D{rr}/C{rr}-1)'); c.number_format = NF_PCT
        c = cn.cell(rr, 6, f"=INDEX({S_FAM}!$K${F0}:$K${F1},G{rr})"); c.number_format = NF_PCT
        rr += 1
    cn.cell(rr, 2, "עמודה G = עזר (מיקום המשפחה בגיליון משפחות)").font = F_NOTE
    rr += 2
    # threshold sensitivity
    cn.cell(rr, 1, "רגישות לסף מינימום (מה היה נופל)").font = F_BOLD
    cn.cell(rr, 1).fill = FILL_SECTION
    cn.cell(rr, 2).fill = FILL_SECTION
    rr += 1
    hdr_row(cn, rr, [None, "סף ₪ בסיס", "מק\"טים מתחת לסף", "₪ בסיס שנופל", "נתח מהבסיס"])
    rr += 1
    for thr in (1000, 2000):
        input_cell(cn, f"B{rr}", thr, NF_MONEY)
        cn[f"B{rr}"].alignment = Alignment(horizontal="right")
        c = cn.cell(rr, 3, f'=COUNTIFS({BASE_H},">0",{BASE_H},"<"&B{rr})'); c.number_format = "0"
        c = cn.cell(rr, 4, f'=SUMIFS({BASE_H},{BASE_H},">0",{BASE_H},"<"&B{rr})'); c.number_format = NF_MONEY
        c = cn.cell(rr, 5, f"=D{rr}/SUM({BASE_H})"); c.number_format = NF_PCT
        rr += 1
    cn.cell(rr, 2, "הסף בפועל נקבע בגיליון פרמטרים (MinThreshold, תא B22). הכסף שנופל מחולק מחדש בנרמול בין שאר המק\"טים.").font = F_NOTE
    rr += 2
    # assumptions
    cn.cell(rr, 1, "הנחות ברירת מחדל - דורשות אישור").font = F_BOLD
    cn.cell(rr, 1).fill = FILL_SECTION
    cn.cell(rr, 2).fill = FILL_SECTION
    rr += 1
    assumptions = [
        f'="בסיס שנתי = ערך עד סוף התקופה / "&Months&" * 12 - הנחה של מכר חודשי אחיד (ללא עונתיות דצמבר)."',
        "מק\"ט שהיחידות או הכסף שלו <=0 בתקופה מקבל בסיס 0 ולא מתוקצב (כולל מק\"טים עם 0 יחידות וכסף חיובי - כנראה זיכויים/תיקוני מחיר).",
        f'="ספי ABC: A עד "&TEXT(Thr_A,"0%")&" מצטבר, B עד "&TEXT(Thr_B,"0%")&", לפי ₪ בסיס ברמת מק""ט."',
        f'="מקדמי גידול: A "&TEXT(Growth_A,"0%")&", B "&TEXT(Growth_B,"0%")&", C "&TEXT(Growth_C,"0%")&"; התאמת משפחה 0% לכולן; אין דגלי הוצאה; סף מינימום "&TEXT(MinThreshold,"#,##0")&" ₪."',
        f'="מוצרים חדשים: N="&N_New&", חלוקת מוצרים "&TEXT(NewPct_A,"0%")&"/"&TEXT(NewPct_B,"0%")&"/שארית, נתחי כסף "&TEXT(NewShare_A,"0%")&"/"&TEXT(NewShare_B,"0%")&"/"&TEXT(NewShare_C,"0%")&", חודש השקה ברירת מחדל 1 (שנה מלאה)."',
        "יחידות וכסף מנורמלים בנפרד לכל יעד - לכן המחיר הממוצע למק\"ט ב-2027 יכול לזוז מעט מול 2026 (היעדים יוצאים ביחס מחיר שונה מהבסיס).",
        "משפחות נגזרו אוטומטית מ-ITEM NO; וריאנטים כמו 45/45B/45C/45E נשארו משפחות נפרדות - לאשר או לאחד ידנית (עמודה F בגיליון בסיס 2026).",
    ]
    for i, a in enumerate(assumptions, 1):
        cn.cell(rr, 1, str(i)).font = F_BASE
        c = cn.cell(rr, 2, a)
        c.font = F_BASE
        c.alignment = Alignment(wrap_text=True, vertical="top")
        rr += 1

    # family exceptions sheet note (documented in base sheet comments)
    for sku, item, fam, note in fam_notes:
        rb = B0 + skus.index(sku)
        b.cell(rb, 6).comment = Comment("גזירת משפחה: %s (ITEM NO: %s)" % (note, item), "קיריל")

    wb.active = wb.sheetnames.index("תקציב 2027")
    wb.save(args.out)

    info = dict(out=args.out, skus=n, families=len(fam_order),
                active=sum(1 for d in data if d["active"]),
                base_units=sum(d["base_u"] for d in data), base_money=sum(d["base_m"] for d in data),
                rows=dict(sku_first=SKU_FIRST, sku_last=SKU_LAST, new_first=NEW_FIRST,
                          new_last=NEW_LAST, tot_ex=TOT_EX, tot_new=TOT_NEW, tot_all=TOT_ALL),
                family_notes=[[str(a), str(b_), c, d_] for a, b_, c, d_ in fam_notes])
    return info


def main():
    ap = argparse.ArgumentParser(description="בונה מודל תקציב 2027 ללקוח")
    ap.add_argument("--source", required=True)
    ap.add_argument("--sheet", required=True)
    ap.add_argument("--header-row", type=int, required=True)
    ap.add_argument("--first-row", type=int)
    ap.add_argument("--last-row", type=int)
    ap.add_argument("--col-sku", default="A")
    ap.add_argument("--col-name", default="B")
    ap.add_argument("--col-item", default="C")
    ap.add_argument("--col-units", required=True)
    ap.add_argument("--col-money", required=True)
    ap.add_argument("--exist-units", type=float, required=True)
    ap.add_argument("--exist-money", type=float, required=True)
    ap.add_argument("--new-units", type=float, required=True)
    ap.add_argument("--new-money", type=float, required=True)
    ap.add_argument("--n", type=int, default=10)
    ap.add_argument("--client", required=True)
    ap.add_argument("--calc-date", required=True, help="DD/MM/YY")
    ap.add_argument("--months", type=float, default=11)
    ap.add_argument("--control-cells", help="למשל H2,I2 - סכומי בסיס מנורמל בקובץ המקור")
    ap.add_argument("--family-overrides", help="CSV עם עמודות sku,family")
    ap.add_argument("--abc-a", type=float, default=0.80)
    ap.add_argument("--abc-b", type=float, default=0.95)
    ap.add_argument("--g-a", type=float, default=0.05)
    ap.add_argument("--g-b", type=float, default=0.0)
    ap.add_argument("--g-c", type=float, default=-0.25)
    ap.add_argument("--min-threshold", type=float, default=0)
    ap.add_argument("--new-pct-a", type=float, default=0.30)
    ap.add_argument("--new-pct-b", type=float, default=0.50)
    ap.add_argument("--new-pct-c", type=float, default=0.20)
    ap.add_argument("--share-a", type=float, default=0.60)
    ap.add_argument("--share-b", type=float, default=0.30)
    ap.add_argument("--share-c", type=float, default=0.10)
    ap.add_argument("--out", required=True)
    ap.add_argument("--recalc", default="/mnt/skills/public/xlsx/scripts/recalc.py")
    ap.add_argument("--no-recalc", action="store_true")
    args = ap.parse_args()
    if not 0 <= args.n <= NEW_ROWS:
        sys.exit("N חייב להיות בין 0 ל-%d" % NEW_ROWS)
    info = build(args)
    if not args.no_recalc and os.path.exists(args.recalc):
        res = subprocess.run([sys.executable, args.recalc, args.out, "120"],
                             capture_output=True, text=True)
        info["recalc"] = res.stdout.strip()
    print(json.dumps(info, ensure_ascii=False, indent=1))


if __name__ == "__main__":
    main()
