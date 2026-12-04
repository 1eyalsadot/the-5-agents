#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
build_budget_f1.py - מודל תקציב שנתי ללקוח, גרסה F1 (יעד קיים + יעד חדש -> Spread + Shift).

מבוסס על build_budget.py (v2: משפחה A/B/C + דירוג מידה 1/2/3 + SizeAdj). ההבדל:
  * במקום FamGrowth_A/B/C כקלט - FamSpread_A/B/C (פער יחסי בנק' % בין הסיווגים).
  * Shift_Units / Shift_Money מחושבים בנוסחה סגורה כך שהקיימים סוגרים ליעד בדיוק:
      Shift = (Target_Exist - Σ nb·(1+s)·(1+m)) / Σ nb·(1+m)        (בנפרד ליח' ול-₪)
      גידול משפחה = (1+s+Shift)·(1+m) - 1 ; תקציב משפחה = nb × (1+גידול משפחה)
  * אין מתג Normalize_ToTarget (הסגירה תמיד מדויקת).
  * --sheet-suffix מוסיף סיומת לכל שמות הגיליונות (למשל " SP").

דוגמה (סופר פארם, ברירת מחדל = חלוקת ניתוח B):
  python3 build_budget_f1.py --source sp.xlsx --sheet "סופר פארם" --header-row 3 \
      --col-units D --col-money E \
      --exist-units 168972 --exist-money 5898862.39 --new-units 10106 --new-money 422568.31 \
      --n 10 --client "סופר פארם" --calc-date 04/12/26 --months 11 --sheet-suffix " SP" \
      --control-cells H2,I2 --out "2026-12-04-תקציב-2027-סופר-פארם-F1.xlsx"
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

# שמות גיליונות - נקבעים ב-set_sheet_names() לפי --sheet-suffix
SN = {}
S_PAR = S_BASE = S_FAM = S_BUD = S_CHK = None


def set_sheet_names(suffix=""):
    global S_PAR, S_BASE, S_FAM, S_BUD, S_CHK
    SN.clear()
    for k, v in (("par", "פרמטרים"), ("base", "בסיס 2026"), ("fam", "משפחות"), ("bud", "תקציב 2027"),
                 ("chk", "בדיקות"), ("con", "מסקנות")):
        SN[k] = v + suffix
    S_PAR, S_BASE, S_FAM, S_BUD, S_CHK = ("'%s'" % SN[k] for k in ("par", "base", "fam", "bud", "chk"))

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
NAME_TOKEN_RE = re.compile(r'"(?:[^"]|"")*"|[A-Za-z_][A-Za-z0-9_.]*')


def suffix_names_in_formula(fx, names, suffix):
    """מוסיף סיומת לכל Named Range בנוסחה (מחוץ למחרוזות טקסט ומחוץ להפניות גיליון/תא)."""
    if not suffix or not isinstance(fx, str) or not fx.startswith("="):
        return fx
    out, pos = [], 0
    for m in NAME_TOKEN_RE.finditer(fx):
        tok = m.group(0)
        out.append(fx[pos:m.start()])
        pos = m.end()
        if tok.startswith('"'):
            out.append(tok)
            continue
        prev = fx[m.start() - 1] if m.start() > 0 else " "
        nxt = fx[m.end()] if m.end() < len(fx) else " "
        if tok in names and prev not in ("!", "$", "'") and nxt not in ("(", "!"):
            out.append(tok + suffix)
        else:
            out.append(tok)
    out.append(fx[pos:])
    return "".join(out)


def build(args, wb=None):
    """wb=None: יוצר חוברת חדשה ושומר ל-args.out (התנהגות מקורית).
    wb נתון: מוסיף את 6 הגיליונות לחוברת הקיימת ולא שומר (לשימוש build_budget_multi.py)."""
    name_suffix = getattr(args, "name_suffix", "") or ""
    discount = getattr(args, "discount", None)
    user_tot_u = getattr(args, "user_total_units", None)
    user_tot_m = getattr(args, "user_total_money", None)
    show_bounds = getattr(args, "show_class_bounds", False)
    link_source = getattr(args, "link_source", False)
    extra_checks = getattr(args, "extra_checks", None) or []
    # מספר השורות המוכנות למוצרים חדשים (ותקרת N). ברירת מחדל 50 - בלי הדגל הפלט זהה לגרסה הקודמת.
    NEW_ROWS = int(getattr(args, "new_rows", None) or globals()["NEW_ROWS"])
    cols =dict(sku=args.col_sku, name=args.col_name, item=args.col_item,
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
        net = 1 - (discount or 0.0)
        d["base_m"] = d["money"] * net / args.months * 12 if d["active"] else 0.0
        d["base_u"] = d["units"] / args.months * 12 if d["active"] else 0.0
        if note:
            fam_notes.append((d["sku"], d["item"], fam, note))

    if args.control_cells:
        cu, cm = [x.strip() for x in args.control_cells.split(",")]
        ctrl_u, ctrl_m = src_ws[cu].value, src_ws[cm].value
        ctrl_note = ("ערך מקובץ המקור, גיליון '%s', תאים %s/%s (נרמול לדצמבר שהלקוח/המשתמש חישב)."
                     % (args.sheet, cu, cm))
        if ctrl_u is None or ctrl_m is None:
            sys.exit("תאי הבקרה ריקים (אין ערך מחושב שמור בקובץ המקור)")
    elif discount is not None:
        # סכום ישיר מהמקור (פעילים, עד סוף התקופה, ברוטו); הבקרה המנורמלת מחושבת בנוסחה (Months/Discount)
        ctrl_u = sum(d["units"] for d in data if d["active"])
        ctrl_m = sum(d["money"] for d in data if d["active"])
        ctrl_note = ("סכום ישיר מקובץ המקור (%s, גיליון '%s', עמודות %s/%s, שורות %s-%s): Σ יח'/₪ של שורות פעילות "
                     "(יח'>0 וגם ₪>0), עד סוף התקופה, ₪ ברוטו לפני הנחה. חושב ע\"י ה-builder ישירות מהמקור."
                     % (os.path.basename(args.source), args.sheet, args.col_units, args.col_money,
                        data[0]["src_row"], data[-1]["src_row"]))
    else:
        ctrl_u = sum(d["base_u"] for d in data)
        ctrl_m = sum(d["base_m"] for d in data)
        ctrl_note = ("אין בקרה בקובץ המקור - חושב ע\"י build_budget.py מהנתונים הגולמיים "
                     "(יחידות>0 וכסף>0, /חודשים*12).")

    # משפחות לפי בסיס ₪ יורד; בתוך משפחה - מק"טים לפי בסיס ₪ יורד (לקריאות בלבד; הנוסחאות לא תלויות בסדר)
    fam_tot = {}
    for d in data:
        fam_tot.setdefault(d["family"], 0.0)
        fam_tot[d["family"]] += d["base_m"]
    fam_order = sorted(fam_tot, key=lambda f: (-fam_tot[f], str(f)))
    fam_rows = {f: sorted([d for d in data if d["family"] == f], key=lambda d: -d["base_m"])
                for f in fam_order}


    set_sheet_names(args.sheet_suffix or "")
    own_wb = wb is None
    if own_wb:
        wb = openpyxl.Workbook()
        ws_par = wb.active
        ws_par.title = SN["par"]
    else:
        ws_par = wb.create_sheet(SN["par"])
    ws_base = wb.create_sheet(SN["base"])
    ws_fam = wb.create_sheet(SN["fam"])
    ws_bud = wb.create_sheet(SN["bud"])
    ws_chk = wb.create_sheet(SN["chk"])
    ws_con = wb.create_sheet(SN["con"])
    my_sheets = [ws_par, ws_base, ws_fam, ws_bud, ws_chk, ws_con]
    for w in my_sheets:
        w.sheet_view.rightToLeft = True

    # מיקומים שנדרשים מראש (בסיס + משפחות)
    n = len(data)
    B0, B1 = 5, 5 + n - 1
    rng = lambda col: f"{S_BASE}!${col}${B0}:${col}${B1}"
    BASE_A, BASE_B, BASE_C, BASE_F = rng("A"), rng("B"), rng("C"), rng("F")
    BASE_G, BASE_H = rng("G"), rng("H")
    F_HDR_ROW, F0 = 3, 4
    F1 = F0 + len(fam_order) - 1
    FT = F1 + 1
    fam_idx = {f: F0 + i for i, f in enumerate(fam_order)}
    FCOL = dict(fam="A", skus="B", act="C", bu="D", bm="E", sh="F", cum="G", cls="H", adj="I", spr="J",
                gu="K", gm="L", nbu="M", nbm="N", tu="O", tm="P", agu="Q", agm="R", dvu="S", dvm="T",
                bsh="U", shu="V", shm="W")
    FR = lambda k: f"{S_FAM}!${FCOL[k]}${F0}:${FCOL[k]}${F1}"
    FH, FI, FJ, FK, FL = FR("cls"), FR("adj"), FR("spr"), FR("gu"), FR("gm")
    FM_, FN, FO, FP = FR("nbu"), FR("nbm"), FR("tu"), FR("tm")
    FEe, FD, FC, FA = FR("bm"), FR("bu"), FR("act"), FR("fam")

    # ------------------------------------------------------------------ פרמטרים
    p = ws_par
    p["A1"] = "פרמטרים - מודל תקציב 2027 F1 (יעד קיים + חדש; Spread לפי סיווג + Shift מחושב שסוגר ליעד)"
    p["A1"].font = F_TITLE
    p.column_dimensions["A"].width = 40
    for col in "BCDEF":
        p.column_dimensions[col].width = 17
    p.column_dimensions["G"].width = 80
    NAMES = {}

    def name(nm, ref):
        NAMES[nm] = ref

    def sec(row, text):
        for col in "ABCDEFG":
            p[f"{col}{row}"].fill = FILL_SECTION
        p[f"A{row}"] = text
        p[f"A{row}"].font = F_BOLD

    def note(ref, text, height=None):
        p[ref] = text
        p[ref].font = F_NOTE
        p[ref].alignment = Alignment(wrap_text=True, vertical="top")
        if height:
            p.row_dimensions[int(re.sub(r"[A-Z]", "", ref))].height = height

    def lab(row, text, nt=None):
        p[f"A{row}"] = text
        p[f"A{row}"].font = F_BASE
        if nt:
            note(f"G{row}", nt)

    def calc(ref, formula, nf, font=F_BASE):
        c = p[ref]
        c.value = formula
        style_cell(c, font=font, nf=nf, border=BORDER)
        return c

    def okbad(rng_, first):
        p.conditional_formatting.add(rng_, FormulaRule(formula=[f"{first}=FALSE"], fill=FILL_BAD,
                                     font=Font(color="9C0006", bold=True)))
        p.conditional_formatting.add(rng_, FormulaRule(formula=[f"{first}=TRUE"], fill=FILL_OK,
                                     font=Font(color="006100", bold=True)))

    sec(2, "כללי")
    lab(3, "שם לקוח"); input_cell(p, "B3", args.client); name("Client", "B3")
    lab(4, "תאריך חישוב", "DD/MM/YY")
    input_cell(p, "B4", parse_date(args.calc_date), NF_DATE); name("CalcDate", "B4")
    lab(5, "חודשי נתונים בבסיס", "בסיס שנתי = ערך עד סוף התקופה / חודשי נתונים * 12 (ללא עונתיות)")
    input_cell(p, "B5", args.months, "0"); name("Months", "B5")
    if discount is not None:
        lab(6, "הנחה (ברוטו→נטו)",
            "נתוני המקור לפני הנחה. בסיס ₪ = ₪ × (1-הנחה) / חודשים × 12; יחידות ללא הנחה. 0% = הנתונים כבר נטו.")
        input_cell(p, "B6", discount, NF_PCT_INPUT,
                   "הנחה של %s מהמשתמש: נתוני הגיליון '%s' הם לפני הנחה." % (format(discount, ".0%"), args.sheet))
        name("Discount", "B6")

    # ---- יעדים: 4 תאי קלט + תצוגה
    sec(7, "יעדי 2027 - 4 תאי קלט (יעד קיים + יעד חדש); הקיימים נסגרים ליעד בדיוק")
    hdr_row(p, 8, ["מדד", "יעד 2027 (קלט)", "בסיס 2026 (מגיליון הבסיס)", "גידול % מול בסיס"], height=32)
    tgt_note = args.target_note or "יעד מהמשתמש"
    for r_, lbl, val, nf, nm in ((9, "יעד יחידות - מוצרים קיימים", args.exist_units, NF_UNITS, "Target_ExistUnits"),
                                 (10, "יעד ₪ - מוצרים קיימים", args.exist_money, NF_MONEY2, "Target_ExistMoney"),
                                 (11, "יעד יחידות - מוצרים חדשים", args.new_units, NF_UNITS, "Target_NewUnits"),
                                 (12, "יעד ₪ - מוצרים חדשים", args.new_money, NF_MONEY2, "Target_NewMoney")):
        lab(r_, lbl)
        input_cell(p, f"B{r_}", val, nf, tgt_note)
        name(nm, f"B{r_}")
    calc("C9", f"=SUM({BASE_G})", NF_UNITS, F_LINK); name("Base_Units", "C9")
    calc("C10", f"=SUM({BASE_H})", NF_MONEY2, F_LINK); name("Base_Money", "C10")
    calc("D9", '=IF(Base_Units=0,"",ROUND(Target_ExistUnits/Base_Units-1,8))', NF_PCT)
    calc("D10", '=IF(Base_Money=0,"",ROUND(Target_ExistMoney/Base_Money-1,8))', NF_PCT)
    calc("D11", '=IF(Base_Units=0,"",Target_NewUnits/Base_Units)', NF_PCT)
    calc("D12", '=IF(Base_Money=0,"",Target_NewMoney/Base_Money)', NF_PCT)
    lab(13, "סה\"כ 2027 - יחידות (מחושב)")
    lab(14, "סה\"כ 2027 - ₪ (מחושב)")
    calc("B13", "=Target_ExistUnits+Target_NewUnits", NF_UNITS, F_BOLD); name("Target_TotalUnits", "B13")
    calc("B14", "=Target_ExistMoney+Target_NewMoney", NF_MONEY2, F_BOLD); name("Target_TotalMoney", "B14")
    calc("C13", "=Base_Units", NF_UNITS, F_LINK)
    calc("C14", "=Base_Money", NF_MONEY2, F_LINK)
    calc("D13", '=IF(Base_Units=0,"",Target_TotalUnits/Base_Units-1)', NF_PCT, F_BOLD)
    calc("D14", '=IF(Base_Money=0,"",Target_TotalMoney/Base_Money-1)', NF_PCT, F_BOLD)
    for r_ in (13, 14):
        for col in "ABCD":
            p[f"{col}{r_}"].fill = FILL_TOT
    note("G9", "קיים: גידול היעד מול בסיס 2026 המנורמל (Σ עמודות G/H בגיליון הבסיס).")
    note("G11", "חדש: אין בסיס 2026 - העמודה D מציגה את התוספת של החדשים כאחוז מבסיס הקיימים (נק' % מתוך הגידול הכולל).")
    note("G13", "סה\"כ 2027 = יעד קיים + יעד חדש; גידול מול בסיס 2026.")
    if user_tot_u is not None and user_tot_m is not None:
        hdr_row(p, 8, [None, None, None, None, "סה\"כ 2027 מהמשתמש (תצוגה)", "קיים + חדש = סה\"כ המשתמש?"],
                height=32)
        input_cell(p, "E13", user_tot_u, NF_UNITS, "סה\"כ 2027 יחידות כפי שנמסר מהמשתמש (מקור היעדים).")
        input_cell(p, "E14", user_tot_m, NF_MONEY2, "סה\"כ 2027 ₪ כפי שנמסר מהמשתמש (מקור היעדים).")
        name("User_TotalUnits", "E13"); name("User_TotalMoney", "E14")
        calc("F13", "=ABS(Target_TotalUnits-User_TotalUnits)<0.01", "General", F_BOLD)
        calc("F14", "=ABS(Target_TotalMoney-User_TotalMoney)<0.01", "General", F_BOLD)
        name("Chk_UserTot_U", "F13"); name("Chk_UserTot_M", "F14")
        for r_ in (13, 14):
            p[f"F{r_}"].alignment = Alignment(horizontal="center")
        okbad("F13:F14", "F13")
        note("G14", "יעד קיים = בסיס 2026 המדויק (בזמן הבנייה); יעד חדש = סה\"כ המשתמש - יעד קיים. "
                    "שינוי ידני של אחד מתאי הקלט ישבור את הבדיקה בעמודה F עד שהשני יעודכן.", 26)

    # ---- שכבה 1: משפחה
    sec(16, "שכבה 1 - סיווג משפחה A/B/C (לפי ₪ בסיס של כל המשפחה) + פער יחסי (FamSpread) + מוצרים חדשים")
    hdr_row(p, 17, ["סיווג משפחה", "פער יחסי FamSpread (נק' %)", "סף מצטבר משפחה (Fam_Thr)",
                    "% מכמות המוצרים החדשים", "נתח מסה\"כ החדשים (כסף ויחידות)",
                    "מספר מוצרים חדשים (מחושב)"], height=45)
    fam_in = {"A": (args.spread_a, args.fam_thr_a, args.new_pct_a, args.share_a),
              "B": (args.spread_b, args.fam_thr_b, args.new_pct_b, args.share_b),
              "C": (args.spread_c, None, args.new_pct_c, args.share_c)}
    for i, k in enumerate("ABC"):
        r_ = 18 + i
        c = p[f"A{r_}"]; c.value = k
        style_cell(c, font=F_BOLD, align=Alignment(horizontal="center"), border=BORDER)
        g, thr, pct, sh = fam_in[k]
        input_cell(p, f"B{r_}", g, NF_PCT_INPUT); name(f"FamSpread_{k}", f"B{r_}")
        if thr is None:
            calc(f"C{r_}", "=1", NF_PCT_INPUT)
            p[f"C{r_}"].comment = Comment("C = כל השאר (100%) - לא קלט", "קיריל")
        else:
            input_cell(p, f"C{r_}", thr, NF_PCT_INPUT)
        name(f"Fam_Thr_{k}", f"C{r_}")
        input_cell(p, f"D{r_}", pct, NF_PCT_INPUT); name(f"NewPct_{k}", f"D{r_}")
        input_cell(p, f"E{r_}", sh, NF_PCT_INPUT); name(f"NewShare_{k}", f"E{r_}")
        name(f"NewCount_{k}", f"F{r_}")
    calc("F18", "=ROUND(N_New*NewPct_A,0)", "0")
    calc("F19", "=MAX(0,MIN(ROUND(N_New*NewPct_B,0),N_New-NewCount_A))", "0")
    calc("F20", "=MAX(0,N_New-NewCount_A-NewCount_B)", "0")
    p["G17"] = "הסבר"
    p["G17"].font = F_BOLD
    note("G18", "FamSpread: הפער היחסי בין הסיווגים (רק ההפרשים ביניהם קובעים; הרמה המוחלטת נקבעת ע\"י ה-Shift). "
                "גידול משפחה = (1+Spread+Shift)×(1+התאמה ידנית)-1, בנפרד ליח' ול-₪.", 38)
    note("G19", "סף: משפחות ממוינות מהגדולה לקטנה; משפחה היא A אם הנתח המצטבר *לפניה* < סף A "
                "(הגדולה תמיד A), B אם < סף B, אחרת C. משפחה עם בסיס 0 = 'X'.", 26)
    note("G20", "חדשים: nA=ROUND(N*%A), nB=ROUND(N*%B), nC=השארית. משקל מוצר = נתח הסיווג / מספר המוצרים בו.", 26)
    c = p["A21"]; c.value = "סה\"כ"
    style_cell(c, font=F_BOLD, fill=FILL_TOT, border=BORDER)
    for col in "BC":
        style_cell(p[f"{col}21"], fill=FILL_TOT, border=BORDER)
    for col, nf in (("D", NF_PCT_INPUT), ("E", NF_PCT_INPUT), ("F", "0")):
        calc(f"{col}21", f"=SUM({col}18:{col}20)", nf, F_BOLD).fill = FILL_TOT
    c = p["A22"]; c.value = "תקין? (100% / ספים עולים)"
    style_cell(c, font=F_BOLD, border=BORDER)
    calc("C22", "=AND(Fam_Thr_A>0,Fam_Thr_A<Fam_Thr_B,Fam_Thr_B<=1)", "General", F_BOLD)
    calc("D22", "=ABS(D21-1)<0.0001", "General", F_BOLD)
    calc("E22", "=ABS(E21-1)<0.0001", "General", F_BOLD)
    calc("F22", "=F21=N_New", "General", F_BOLD)
    name("Chk_FamThr", "C22"); name("Chk_NewPct", "D22"); name("Chk_NewShare", "E22")
    for col in "CDEF":
        p[f"{col}22"].alignment = Alignment(horizontal="center")
    okbad("C22:F22", "C22")

    # ---- Shift
    sec(24, "הזזה שווה (Shift) - מחושב בנוסחה סגורה; סוגר את הקיימים ליעד בדיוק (בנפרד ליח' ול-₪)")
    hdr_row(p, 25, ["רכיב", "יחידות", "₪"], height=24)
    lab(26, "Σ בסיס משפחה לתקציב × (1+התאמה ידנית)", "מכנה: Σ nb·(1+m) על כל המשפחות (nb = בסיס המשפחה לתקציב, בלי מק\"טים מוצאים)")
    lab(27, "Σ בסיס משפחה לתקציב × (1+Spread) × (1+התאמה ידנית)", "Σ nb·(1+s)·(1+m) - התקציב אילו Shift = 0")
    lab(28, "יעד קיים", "מתאי הקלט למעלה")
    lab(29, "Shift (נק' %) = (יעד - שורה 27) / שורה 26",
        "Shift_Units / Shift_Money: אותה תוספת בנק' % לכל המשפחות, כך ש-Σ תקציב קיים = יעד. לא קלט.")
    calc("B26", f"=SUMPRODUCT({FM_}*(1+{FI}))", NF_UNITS); name("Den_Units", "B26")
    calc("C26", f"=SUMPRODUCT({FN}*(1+{FI}))", NF_MONEY2); name("Den_Money", "C26")
    calc("B27", f"=SUMPRODUCT({FM_}*(1+{FJ})*(1+{FI}))", NF_UNITS); name("Num_Units", "B27")
    calc("C27", f"=SUMPRODUCT({FN}*(1+{FJ})*(1+{FI}))", NF_MONEY2); name("Num_Money", "C27")
    calc("B28", "=Target_ExistUnits", NF_UNITS, F_LINK)
    calc("C28", "=Target_ExistMoney", NF_MONEY2, F_LINK)
    NF_SHIFT = "+0.00%;-0.00%;0.00%"
    calc("B29", "=IF(Den_Units=0,0,(Target_ExistUnits-Num_Units)/Den_Units)", NF_SHIFT, F_BOLD); name("Shift_Units", "B29")
    calc("C29", "=IF(Den_Money=0,0,(Target_ExistMoney-Num_Money)/Den_Money)", NF_SHIFT, F_BOLD); name("Shift_Money", "C29")
    for col in "ABC":
        p[f"{col}29"].fill = FILL_NEWSUM

    hdr_row(p, 31, ["סיווג משפחה", "גידול בפועל יח' (Spread+Shift)", "גידול בפועל ₪ (Spread+Shift)",
                    "ממומש יח' (משפחות ללא התאמה ידנית)", "ממומש ₪ (משפחות ללא התאמה ידנית)"], height=45)
    for i, k in enumerate("ABC"):
        r_ = 32 + i
        c = p[f"A{r_}"]; c.value = k
        style_cell(c, font=F_BOLD, align=Alignment(horizontal="center"), border=BORDER)
        calc(f"B{r_}", f"=FamSpread_{k}+Shift_Units", NF_SHIFT, F_BOLD); name(f"ActG_U_{k}", f"B{r_}")
        calc(f"C{r_}", f"=FamSpread_{k}+Shift_Money", NF_SHIFT, F_BOLD); name(f"ActG_M_{k}", f"C{r_}")
        calc(f"D{r_}", (f'=IF(SUMIFS({FM_},{FH},"{k}",{FI},0)=0,"",SUMIFS({FO},{FH},"{k}",{FI},0)'
                        f'/SUMIFS({FM_},{FH},"{k}",{FI},0)-1)'), NF_SHIFT); name(f"Real_U_{k}", f"D{r_}")
        calc(f"E{r_}", (f'=IF(SUMIFS({FN},{FH},"{k}",{FI},0)=0,"",SUMIFS({FP},{FH},"{k}",{FI},0)'
                        f'/SUMIFS({FN},{FH},"{k}",{FI},0)-1)'), NF_SHIFT); name(f"Real_M_{k}", f"E{r_}")
    note("G32", "גידול בפועל של כל סיווג = FamSpread + Shift (לפני התאמה ידנית). 'ממומש' = תקציב/בסיס לתקציב-1 "
                "בפועל מגיליון המשפחות, רק למשפחות עם התאמה ידנית 0 - צריך להיות זהה לעמודות B/C.", 38)
    c = p["A35"]; c.value = "משפחות עם גידול < -100% (תקציב שלילי)"
    style_cell(c, font=F_BOLD, border=BORDER)
    calc("B35", f'=SUMPRODUCT(--((({FK}<-1)+({FL}<-1))>0))', "0", F_BOLD); name("Neg_Fam_Count", "B35")
    calc("C35", "=Neg_Fam_Count=0", "General", F_BOLD); name("Chk_NoNegGrowth", "C35")
    p["C35"].alignment = Alignment(horizontal="center")
    okbad("C35", "C35")
    p["G35"] = ('=IF(Neg_Fam_Count>0,"אזהרה: "&Neg_Fam_Count&" משפחות קיבלו גידול (יח\' ו/או ₪) נמוך מ-100%- '
                '(תקציב שלילי) - יש להקטין את הפער (FamSpread) או את ההתאמה הידנית, או להעלות את היעד.",'
                '"תקין: אין משפחה עם גידול נמוך מ-100%-.")')
    p["G35"].font = Font(name=FONT, size=9, bold=True, color="C00000")
    p["G35"].alignment = Alignment(wrap_text=True, vertical="top")
    p.row_dimensions[35].height = 26

    # ---- שכבה 2: דירוג מידה
    sec(37, "שכבה 2 - דירוג מידה 1/2/3 בתוך המשפחה (לפי ₪ בסיס של המק\"ט בתוך המשפחה)")
    hdr_row(p, 38, ["דירוג מידה", "סף מצטבר מידה (Size_Thr)"], height=32)
    for i, (k, thr) in enumerate(((1, args.size_thr_1), (2, args.size_thr_2), (3, None))):
        r_ = 39 + i
        c = p[f"A{r_}"]; c.value = k
        style_cell(c, font=F_BOLD, align=Alignment(horizontal="center"), border=BORDER)
        if thr is None:
            calc(f"B{r_}", "=1", NF_PCT_INPUT)
            p[f"B{r_}"].comment = Comment("3 = כל השאר (100%) - לא קלט", "קיריל")
        else:
            input_cell(p, f"B{r_}", thr, NF_PCT_INPUT)
        name(f"Size_Thr_{k}", f"B{r_}")
    note("G39", "דירוג 1 אם הנתח המצטבר *לפני* המק\"ט בתוך המשפחה < סף 1 (המידה המובילה תמיד 1; "
                "משפחה עם מידה אחת = 1), 2 אם < סף 2, אחרת 3. מק\"ט בבסיס 0 = 'X'.", 26)
    note("G40", "תווית = אות המשפחה + דירוג המידה (A1 ... C3).")
    c = p["A42"]; c.value = "תקין? (0 < סף 1 < סף 2 <= 100%)"
    style_cell(c, font=F_BOLD, border=BORDER)
    calc("B42", "=AND(Size_Thr_1>0,Size_Thr_1<Size_Thr_2,Size_Thr_2<=1)", "General", F_BOLD)
    p["B42"].alignment = Alignment(horizontal="center")
    name("Chk_SizeThr", "B42")
    okbad("B42", "B42")

    # ---- מטריצת מקדמי מידה
    sec(44, "מטריצת מקדמי מידה (SizeAdj) - משקל מק\"ט = בסיס × (1+מקדם); מחלק את תקציב המשפחה בלבד")
    hdr_row(p, 45, ["סיווג משפחה \\ דירוג מידה", 1, 2, 3], height=30)
    adj = [float(x) for x in args.size_adj.split(",")]
    for i, k in enumerate("ABC"):
        r_ = 46 + i
        c = p[f"A{r_}"]; c.value = k
        style_cell(c, font=F_BOLD, align=Alignment(horizontal="center"), border=BORDER)
        for j, col in enumerate("BCD"):
            input_cell(p, f"{col}{r_}", adj[j], NF_PCT_INPUT)
            name(f"SizeAdj_{k}{j + 1}", f"{col}{r_}")
    name("SizeAdj_Tbl", "B46:D48")
    name("SizeAdj_Keys", "A46:A48")
    note("G46", "המקדמים לא משנים את תקציב המשפחה (הגידול שלה נקבע ב-Spread+Shift) - רק את החלוקה בין המידות: "
                "מידה עם מקדם גבוה מקבלת נתח גדול יותר מהתקציב מאשר הנתח שלה בבסיס.", 38)

    sec(50, "פרמטרים נוספים")
    lab(51, "סף מינימום ₪ בסיס (0 = כבוי)",
        "מק\"ט שכסף הבסיס שלו מתחת לסף - מוצא (משקל 0, ולא נכלל בבסיס המשפחה לתקציב); ה-Shift מפצה כך שהסה\"כ עדיין = יעד")
    input_cell(p, "B51", args.min_threshold, NF_MONEY); name("MinThreshold", "B51")
    lab(52, "מספר מוצרים חדשים (N)", "0 עד %d" % NEW_ROWS)
    input_cell(p, "B52", args.n, "0"); name("N_New", "B52")

    sec(54, "בקרה מול המקור")
    if discount is not None and not args.control_cells:
        p["C54"] = "סכום ישיר מהמקור (פעילים, ברוטו, עד סוף התקופה)"
        p["C54"].font = F_BOLD
        lab(55, "בסיס מנורמל מהמקור - יחידות (= C55 / חודשים × 12)")
        input_cell(p, "C55", ctrl_u, NF_UNITS, ctrl_note); name("Ctrl_RawUnits", "C55")
        calc("B55", "=Ctrl_RawUnits/Months*12", NF_UNITS); name("Ctrl_Units", "B55")
        lab(56, "בסיס מנורמל מהמקור - ₪ (= C56 × (1-הנחה) / חודשים × 12)")
        input_cell(p, "C56", ctrl_m, NF_MONEY2, ctrl_note); name("Ctrl_RawMoney", "C56")
        calc("B56", "=Ctrl_RawMoney*(1-Discount)/Months*12", NF_MONEY2); name("Ctrl_Money", "B56")
        note("G55", "בקרה: Σ עמודות G/H בגיליון הבסיס (נוסחה שורה-שורה) מול סכום ישיר מהמקור (עמודה C) "
                    "שנורמל באותם פרמטרים. נבדק בגיליון הבדיקות.", 26)
    else:
        lab(55, "בסיס מנורמל במקור - יחידות", ctrl_note)
        input_cell(p, "B55", ctrl_u, NF_UNITS, ctrl_note); name("Ctrl_Units", "B55")
        lab(56, "בסיס מנורמל במקור - ₪", ctrl_note)
        input_cell(p, "B56", ctrl_m, NF_MONEY2, ctrl_note); name("Ctrl_Money", "B56")

    sec(58, "מקרא")
    p["A59"] = "תא קלט / הנחה (ניתן לשינוי)"
    input_cell(p, "B59", "123")
    p["A60"] = "נוסחה (לא לערוך)"
    p["B60"] = "=B59"
    p["B60"].border = BORDER
    p["A61"] = ("קלט נוסף: דגל הוצאה (X) וחודש השקה + שם משפחה למוצרים חדשים בגיליון '%s', "
                "התאמת משפחה ידנית בגיליון '%s', משפחה בגיליון '%s'. כל הפרמטרים הם Named Ranges "
                "(Target_ExistMoney, FamSpread_A, Shift_Money, SizeAdj_B2 וכו')." % (SN["bud"], SN["fam"], SN["base"]))
    p["A61"].font = F_NOTE
    for r_ in (59, 60):
        p[f"A{r_}"].font = F_BASE
    if name_suffix:
        p["A61"] = p["A61"].value.replace("(Target_ExistMoney", "עם הסיומת '%s' (Target_ExistMoney%s" % (
            name_suffix, name_suffix))

    if show_bounds:
        sec(63, "גבולות הסיווג בש\"ח (מחושב מגיליון המשפחות - ₪ בסיס 2026 של המשפחה)")
        hdr_row(p, 64, ["סיווג משפחה", "₪ המשפחה הגדולה בסיווג", "₪ המשפחה הקטנה בסיווג", "מספר משפחות",
                        "Σ ₪ בסיס הסיווג"], height=32)
        for i, k in enumerate("ABC"):
            r_ = 65 + i
            c = p[f"A{r_}"]; c.value = k
            style_cell(c, font=F_BOLD, align=Alignment(horizontal="center"), border=BORDER)
            calc(f"B{r_}", f'=IF(D{r_}=0,"",_xlfn.MAXIFS({FEe},{FH},"{k}"))', NF_MONEY)
            calc(f"C{r_}", f'=IF(D{r_}=0,"",_xlfn.MINIFS({FEe},{FH},"{k}"))', NF_MONEY)
            calc(f"D{r_}", f'=COUNTIF({FH},"{k}")', "0")
            calc(f"E{r_}", f'=SUMIF({FH},"{k}",{FEe})', NF_MONEY)
            name(f"Bound_Max_{k}", f"B{r_}"); name(f"Bound_Min_{k}", f"C{r_}")
        p["G65"] = ('="A: משפחה מ-"&TEXT(Bound_Min_A,"₪#,##0")&" ומעלה | B: "&TEXT(Bound_Min_B,"₪#,##0")'
                    '&" עד "&TEXT(Bound_Max_B,"₪#,##0")&" | C: עד "&TEXT(Bound_Max_C,"₪#,##0")')
        p["G65"].font = F_BOLD
        note("G66", "הסיווג נקבע לפי נתח מצטבר (Fam_Thr), לא לפי סכום קבוע - הגבולות בש\"ח הם תוצאה ומשתנים עם הבסיס/הספים.", 26)

    dv_n = DataValidation(type="whole", operator="between", formula1="0",
                          formula2=str(NEW_ROWS), showErrorMessage=True,
                          error="N בין 0 ל-%d" % NEW_ROWS)
    p.add_data_validation(dv_n)
    dv_n.add("B52")
    for nm, ref in NAMES.items():
        parts = ref.split(":")
        absref = ":".join("$%s$%s" % re.match(r"([A-Z]+)(\d+)", x).groups() for x in parts)
        if nm + name_suffix in wb.defined_names:
            sys.exit("התנגשות Named Range: %s כבר קיים בחוברת" % (nm + name_suffix))
        wb.defined_names[nm + name_suffix] = DefinedName(nm + name_suffix, attr_text=f"{S_PAR}!{absref}")

    # ------------------------------------------------------------------ בסיס 2026
    b = ws_base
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
        if link_source:
            # הפניה חיה לגיליון המקור שבאותה חוברת (opt-in, --link-source)
            c = b.cell(r, 4, f"='{args.sheet}'!{args.col_units}{d['src_row']}"); style_cell(c, font=F_LINK, nf=NF_UNITS)
            c = b.cell(r, 5, f"='{args.sheet}'!{args.col_money}{d['src_row']}"); style_cell(c, font=F_LINK, nf=NF_MONEY2)
        else:
            c = b.cell(r, 4, d["units"]); style_cell(c, nf=NF_UNITS)
            c = b.cell(r, 5, d["money"]); style_cell(c, nf=NF_MONEY2)
        c = b.cell(r, 6, d["family"]); style_cell(c, font=F_INPUT, fill=FILL_INPUT)
        c = b.cell(r, 7, f"=IF(AND(D{r}>0,E{r}>0),D{r}/Months*12,0)")
        style_cell(c, nf=NF_UNITS)
        if discount is not None:
            c = b.cell(r, 8, f"=IF(AND(D{r}>0,E{r}>0),E{r}*(1-Discount)/Months*12,0)")
        else:
            c = b.cell(r, 8, f"=IF(AND(D{r}>0,E{r}>0),E{r}/Months*12,0)")
        style_cell(c, nf=NF_MONEY)
    for col, nf in (("D", NF_UNITS), ("E", NF_MONEY), ("G", NF_UNITS), ("H", NF_MONEY)):
        c = b[f"{col}3"]
        c.value = f"=SUM({col}{B0}:{col}{B1})"
        style_cell(c, font=F_BOLD, nf=nf, fill=FILL_TOT)
    b["F3"] = "שורה פעילה = יח'>0 וגם ₪>0"
    b["F3"].font = F_NOTE
    if discount is not None:
        b["E4"] = "₪ עד סוף התקופה (ברוטו, לפני הנחה)"
        b["H4"] = "בסיס 2026 ₪ (שנתי, נטו אחרי הנחה)"
    for col, w in zip("ABCDEFGH", (11, 38, 15, 14, 16, 16, 15, 16)):
        b.column_dimensions[col].width = w
    b.freeze_panes = "D5"
    b["A4"].comment = Comment(
        "נתונים גולמיים מ: %s, גיליון '%s' (עמודות %s). מק\"ט/שם/ITEM NO/יח'/₪ הם ערכי מקור; "
        "בסיס שנתי בנוסחה." % (os.path.basename(args.source), args.sheet,
                              "/".join([args.col_sku, args.col_name, args.col_item,
                                        args.col_units, args.col_money])), "קיריל")

    # ------------------------------------------------------------------ תקציב 2027
    t = ws_bud
    C_ = dict(sku=1, name=2, item=3, fam=4, fcls=5, fgu=6, fgm=7, rank=8, lbl=9, cum=10, x=11,
              bu=12, bm=13, adj=14, nbu=15, nbm=16, wu=17, wm=18, tu=19, tm=20,
              gu=21, gm=22, p26=23, p27=24, typ=25, src=26, fbu=27, fbm=28)
    L_ = {k: openpyxl.utils.get_column_letter(v) for k, v in C_.items()}
    LASTVIS = C_["typ"] - 1
    headers = ["מק\"ט", "שם פריט", "ITEM NO.", "משפחה", "סיווג משפחה", "גידול משפחה יח' %",
               "גידול משפחה ₪ %", "דירוג מידה", "תווית", "נתח מצטבר לפני (במשפחה)", "דגל הוצאה (X)",
               "בסיס 2026 יח'", "בסיס 2026 ₪", "מקדם מידה", "בסיס לתקציב יח'", "בסיס לתקציב ₪",
               "משקל יח'", "משקל ₪", "תקציב 2027 יח' (קיים)", "תקציב 2027 ₪ (קיים)",
               "גידול יח' %", "גידול ₪ %", "מחיר ממוצע 2026", "מחיר ממוצע 2027",
               "סוג שורה (עזר)", "שורת מקור (עזר)", "תקציב משפחה יח' (עזר)", "תקציב משפחה ₪ (עזר)"]
    T_HDR = 4
    r = T_HDR + 1
    plan = []
    fam_sum_rows = {}
    for f in fam_order:
        sum_r = r
        r += 1
        first = r
        for d in fam_rows[f]:
            plan.append(("sku", d, r, sum_r))
            r += 1
        last = r - 1
        fam_sum_rows[f] = (sum_r, first, last)
        plan.append(("famsum", f, sum_r, sum_r))
    SKU_FIRST, SKU_LAST = T_HDR + 1, r - 1
    r += 1
    NEW_HDR = r
    NEW_SUM = r + 1
    NEW_FIRST = r + 2
    NEW_LAST = NEW_FIRST + NEW_ROWS - 1
    r = NEW_LAST + 2
    TOT_EX = r
    GAP_SUM, GAP_TGT, GAP_ABS, GAP_PCT = r + 1, r + 2, r + 3, r + 4
    TOT_NEW, TOT_ALL, TOT_G = r + 5, r + 6, r + 7

    t["A1"] = "=\"תקציב 2027 - \"&Client&\" (F1: סיווג משפחה A/B/C + Spread + Shift שסוגר ליעד; דירוג מידה 1/2/3)\""
    t["A1"].font = F_TITLE
    t["A2"] = "תאריך חישוב:"
    t["A2"].font = F_BOLD
    t["B2"] = "=CalcDate"
    style_cell(t["B2"], font=F_LINK, nf=NF_DATE, align=Alignment(horizontal="right"))
    t["C2"] = ('="Shift: יח\' "&TEXT(Shift_Units,"+0.00%;-0.00%;0.00%")&"  |  ₪ "'
               '&TEXT(Shift_Money,"+0.00%;-0.00%;0.00%")')
    t["C2"].font = F_BOLD
    t["A3"] = ("שורות כחולות = סיכום משפחה (סיווג, גידול משפחה יח'/₪ = (1+Spread+Shift)×(1+התאמה)-1, בסיס ותקציב); "
               "מתחתיהן המידות - ניתן לקפל עם כפתורי ה-outline. תקציב מק\"ט = תקציב משפחה × משקל / Σ משקלים במשפחה. "
               "קלט בגיליון זה: דגל הוצאה (X), ולמוצרים חדשים - שם משפחה וחודש השקה.")
    t["A3"].font = F_NOTE
    hdr_row(t, T_HDR, headers, height=54)

    def fill_row(row, fill, font):
        for col in range(1, LASTVIS + 1):
            c = t.cell(row, col)
            c.fill = fill
            c.font = font

    def put(row, key, value, nf=None, font=None, center=False):
        c = t.cell(row, C_[key], value)
        if nf:
            c.number_format = nf
        if font is not None:
            c.font = font
        if center:
            c.alignment = Alignment(horizontal="center")
        return c

    Lc = L_
    for kind, payload, rr, fr in plan:
        if kind == "sku":
            d = payload
            _, a, z = fam_sum_rows[d["family"]]
            put(rr, "sku", d["sku"], font=F_BASE)
            put(rr, "src", f"=MATCH(A{rr},{BASE_A},0)", font=F_HELPER)
            put(rr, "name", f"=INDEX({BASE_B},${Lc['src']}{rr})", font=F_LINK)
            put(rr, "item", f"=INDEX({BASE_C},${Lc['src']}{rr})", font=F_LINK)
            put(rr, "fam", f"=INDEX({BASE_F},${Lc['src']}{rr})", font=F_LINK)
            put(rr, "fcls", f"=${Lc['fcls']}${fr}", font=F_BASE, center=True)
            bm = f"{Lc['bm']}{rr}"
            col_bm = f"${Lc['bm']}${a}:${Lc['bm']}${z}"
            put(rr, "cum", (f"=IF(OR({bm}<=0,${Lc['bm']}${fr}<=0),\"\",(SUMPRODUCT(({col_bm}>{bm})*{col_bm})"
                            f"+SUMPRODUCT(({col_bm}={bm})*(ROW({col_bm})<{rr})*{col_bm}))/${Lc['bm']}${fr})"),
                NF_PCT, F_BASE)
            put(rr, "rank", (f"=IF(OR({bm}<=0,{Lc['cum']}{rr}=\"\"),\"X\",IF({Lc['cum']}{rr}<Size_Thr_1,1,"
                             f"IF({Lc['cum']}{rr}<Size_Thr_2,2,3)))"), "0", F_BASE, True)
            put(rr, "lbl", (f"=IF(OR({Lc['fcls']}{rr}=\"X\",{Lc['rank']}{rr}=\"X\"),\"X\","
                            f"{Lc['fcls']}{rr}&{Lc['rank']}{rr})"), font=F_BOLD, center=True)
            c = put(rr, "x", None)
            style_cell(c, font=F_INPUT, fill=FILL_INPUT, align=Alignment(horizontal="center"))
            put(rr, "bu", f"=INDEX({BASE_G},${Lc['src']}{rr})", NF_UNITS, F_LINK)
            put(rr, "bm", f"=INDEX({BASE_H},${Lc['src']}{rr})", NF_MONEY, F_LINK)
            put(rr, "adj", (f"=IF({Lc['lbl']}{rr}=\"X\",0,INDEX(SizeAdj_Tbl,MATCH({Lc['fcls']}{rr},"
                            f"SizeAdj_Keys,0),{Lc['rank']}{rr}))"), NF_PCT, F_BASE)
            excl = f"OR({bm}<=0,UPPER(TRIM({Lc['x']}{rr}))=\"X\",{bm}<MinThreshold)"
            put(rr, "nbu", f"=IF({excl},0,{Lc['bu']}{rr})", NF_UNITS, F_BASE)
            put(rr, "nbm", f"=IF({excl},0,{bm})", NF_MONEY, F_BASE)
            put(rr, "wu", f"={Lc['nbu']}{rr}*(1+{Lc['adj']}{rr})", NF_UNITS, F_BASE)
            put(rr, "wm", f"={Lc['nbm']}{rr}*(1+{Lc['adj']}{rr})", NF_MONEY, F_BASE)
            put(rr, "tu", f"=IF(${Lc['wu']}${fr}=0,0,${Lc['fbu']}${fr}*{Lc['wu']}{rr}/${Lc['wu']}${fr})",
                NF_UNITS, F_BASE)
            put(rr, "tm", f"=IF(${Lc['wm']}${fr}=0,0,${Lc['fbm']}${fr}*{Lc['wm']}{rr}/${Lc['wm']}${fr})",
                NF_MONEY, F_BASE)
            put(rr, "typ", "SKU", font=F_HELPER)
            t.row_dimensions[rr].outlineLevel = 1
        else:
            f = payload
            sr, a, z = fam_sum_rows[f]
            fi = fam_idx[f]
            fill_row(rr, FILL_FAM, F_BOLD)
            put(rr, "name", f"=\"משפחה \"&D{rr}&\" - סיכום\"")
            put(rr, "item", f"=COUNTIF({Lc['bm']}{a}:{Lc['bm']}{z},\">0\")&\" פעילים / {z - a + 1}\"")
            put(rr, "fam", f)
            put(rr, "fcls", f"={S_FAM}!${FCOL['cls']}${fi}", center=True)
            put(rr, "fgu", f"={S_FAM}!${FCOL['gu']}${fi}", NF_PCT)
            put(rr, "fgm", f"={S_FAM}!${FCOL['gm']}${fi}", NF_PCT)
            put(rr, "lbl", f"=IF({Lc['fcls']}{rr}=\"X\",\"X\",\"משפחה \"&{Lc['fcls']}{rr})", center=True)
            for key, nf in (("bu", NF_UNITS), ("bm", NF_MONEY), ("nbu", NF_UNITS), ("nbm", NF_MONEY),
                            ("wu", NF_UNITS), ("wm", NF_MONEY), ("tu", NF_UNITS), ("tm", NF_MONEY)):
                put(rr, key, f"=SUBTOTAL(9,{Lc[key]}{a}:{Lc[key]}{z})", nf)
            put(rr, "fbu", f"=IF({Lc['fcls']}{rr}=\"X\",0,{Lc['nbu']}{rr}*(1+{Lc['fgu']}{rr}))", NF_UNITS, F_HELPER)
            put(rr, "fbm", f"=IF({Lc['fcls']}{rr}=\"X\",0,{Lc['nbm']}{rr}*(1+{Lc['fgm']}{rr}))", NF_MONEY, F_HELPER)
            put(rr, "typ", "FAM", font=F_HELPER)
            t.cell(rr, C_["typ"]).fill = FILL_FAM
        put(rr, "gu", f"=IF({Lc['bu']}{rr}=0,\"\",{Lc['tu']}{rr}/{Lc['bu']}{rr}-1)", NF_PCT)
        put(rr, "gm", f"=IF({Lc['bm']}{rr}=0,\"\",{Lc['tm']}{rr}/{Lc['bm']}{rr}-1)", NF_PCT)
        put(rr, "p26", f"=IF({Lc['bu']}{rr}=0,\"\",{Lc['bm']}{rr}/{Lc['bu']}{rr})", NF_MONEY2)
        put(rr, "p27", f"=IF({Lc['tu']}{rr}=0,\"\",{Lc['tm']}{rr}/{Lc['tu']}{rr})", NF_MONEY2)

    dv_x = DataValidation(type="list", formula1='"X"', allow_blank=True)
    t.add_data_validation(dv_x)
    dv_x.add(f"{L_['x']}{SKU_FIRST}:{L_['x']}{SKU_LAST}")

    # ---- מוצרים חדשים: שורה אחת לכל מוצר ברמת משפחה, ללא מידות
    hdr_new = {"sku": "#", "name": "מוצר חדש", "fam": "שם משפחה (להשלמה)", "fcls": "סיווג",
               "x": "חודש השקה (1-12)", "wu": "משקל סיווג", "wm": "משקל אפקטיבי",
               "tu": "תקציב 2027 יח' (חדש)", "tm": "תקציב 2027 ₪ (חדש)", "p27": "מחיר ממוצע 2027",
               "typ": "N פעיל:"}
    hdr_new = {C_[k]: v for k, v in hdr_new.items()}
    for col in range(1, C_["src"] + 1):
        c = t.cell(NEW_HDR, col, hdr_new.get(col))
        style_cell(c, font=F_HDR, fill=FILL_HDR,
                   align=Alignment(horizontal="center", vertical="center", wrap_text=True))
    t.row_dimensions[NEW_HDR].height = 30
    t.cell(NEW_HDR, C_["src"], "=N_New").number_format = "0"
    NREF = f"${L_['src']}${NEW_HDR}"
    fill_row(NEW_SUM, FILL_NEWSUM, F_BOLD)
    put(NEW_SUM, "name", "מוצרים חדשים - סיכום")
    put(NEW_SUM, "item", f"={NREF}&\" מוצרים\"")
    for key, nf in (("wm", "0.000"), ("tu", NF_UNITS), ("tm", NF_MONEY)):
        put(NEW_SUM, key, f"=SUBTOTAL(9,{L_[key]}{NEW_FIRST}:{L_[key]}{NEW_LAST})", nf)
    put(NEW_SUM, "p27", f"=IF({L_['tu']}{NEW_SUM}=0,\"\",{L_['tm']}{NEW_SUM}/{L_['tu']}{NEW_SUM})", NF_MONEY2)
    put(NEW_SUM, "typ", "NEWSUM", font=F_HELPER)
    WM = L_["wm"]
    SUM_W = f"SUM(${WM}${NEW_FIRST}:${WM}${NEW_LAST})"
    for k in range(1, NEW_ROWS + 1):
        rr = NEW_FIRST + k - 1
        put(rr, "sku", k, font=F_BASE)
        put(rr, "name", f"=IF(A{rr}<={NREF},\"מוצר חדש #\"&A{rr},\"\")", font=F_BASE)
        c = put(rr, "fam", None)
        style_cell(c, font=F_INPUT, fill=FILL_INPUT)
        E = f"{L_['fcls']}{rr}"
        put(rr, "fcls", (f"=IF(A{rr}>{NREF},\"\",IF(A{rr}<=NewCount_A,\"A\","
                         f"IF(A{rr}<=NewCount_A+NewCount_B,\"B\",\"C\")))"), font=F_BASE, center=True)
        c = put(rr, "x", 1)
        style_cell(c, font=F_INPUT, fill=FILL_INPUT, nf="0", align=Alignment(horizontal="center"))
        put(rr, "wu", (f"=IF({E}=\"\",\"\",IF({E}=\"A\",NewShare_A/NewCount_A,"
                       f"IF({E}=\"B\",NewShare_B/NewCount_B,NewShare_C/NewCount_C)))"), "0.0000", F_BASE)
        put(rr, "wm", f"=IF({E}=\"\",\"\",{L_['wu']}{rr}*(13-MIN(12,MAX(1,{L_['x']}{rr})))/12)", "0.0000", F_BASE)
        put(rr, "tu", f"=IF({E}=\"\",\"\",IF({SUM_W}=0,0,{WM}{rr}/{SUM_W}*Target_NewUnits))", NF_UNITS, F_BASE)
        put(rr, "tm", f"=IF({E}=\"\",\"\",IF({SUM_W}=0,0,{WM}{rr}/{SUM_W}*Target_NewMoney))", NF_MONEY, F_BASE)
        put(rr, "p27", (f"=IF(OR({L_['tu']}{rr}=\"\",{L_['tu']}{rr}=0),\"\","
                        f"{L_['tm']}{rr}/{L_['tu']}{rr})"), NF_MONEY2, F_BASE)
        put(rr, "typ", "NEW", font=F_HELPER)
        t.row_dimensions[rr].outlineLevel = 1
    dv_m = DataValidation(type="whole", operator="between", formula1="1", formula2="12",
                          showErrorMessage=True, error="חודש השקה 1-12")
    t.add_data_validation(dv_m)
    dv_m.add(f"{L_['x']}{NEW_FIRST}:{L_['x']}{NEW_LAST}")
    t.conditional_formatting.add(
        f"A{NEW_FIRST}:{openpyxl.utils.get_column_letter(LASTVIS)}{NEW_LAST}",
        FormulaRule(formula=[f"$A{NEW_FIRST}>{NREF}"], font=Font(color="BFBFBF"),
                    fill=PatternFill("solid", fgColor="F2F2F2", bgColor="F2F2F2")))
    t.cell(NEW_HDR, C_["fam"]).comment = Comment(
        "קלט: שם המשפחה של המוצר החדש (אופציונלי, לתיעוד). מוצר חדש = שורה אחת ברמת משפחה, ללא מידות.", "קיריל")

    # ---- סה"כים + פער מול יעד
    def total_row(row, label, fill, font, kind):
        fill_row(row, fill, font)
        put(row, "name", label)
        put(row, "typ", kind, font=F_HELPER)

    total_row(TOT_EX, "סה\"כ מוצרים קיימים", FILL_TOT, F_BOLD, "TOT")
    for key, nf in (("bu", NF_UNITS), ("bm", NF_MONEY), ("nbu", NF_UNITS), ("nbm", NF_MONEY),
                    ("wu", NF_UNITS), ("wm", NF_MONEY), ("tu", NF_UNITS), ("tm", NF_MONEY)):
        put(TOT_EX, key, f"=SUBTOTAL(9,{L_[key]}{SKU_FIRST}:{L_[key]}{SKU_LAST})", nf)
    TU, TM = L_["tu"], L_["tm"]
    for row, label, fu, fmn, nfu, nfm in (
            (GAP_SUM, "פער מול יעד: Σ תקציב קיים", f"={TU}{TOT_EX}", f"={TM}{TOT_EX}", NF_UNITS, NF_MONEY),
            (GAP_TGT, "פער מול יעד: יעד קיימים", "=Target_ExistUnits", "=Target_ExistMoney", NF_UNITS, NF_MONEY),
            (GAP_ABS, "פער מול יעד: פער (Σ - יעד)", f"={TU}{GAP_SUM}-{TU}{GAP_TGT}", f"={TM}{GAP_SUM}-{TM}{GAP_TGT}",
             '#,##0;-#,##0;0', '"₪"#,##0;-"₪"#,##0;"₪"0'),
            (GAP_PCT, "פער מול יעד: פער %", f"=IF({TU}{GAP_TGT}=0,\"\",{TU}{GAP_ABS}/{TU}{GAP_TGT})",
             f"=IF({TM}{GAP_TGT}=0,\"\",{TM}{GAP_ABS}/{TM}{GAP_TGT})", "0.00%;-0.00%;0.00%", "0.00%;-0.00%;0.00%")):
        total_row(row, label, FILL_GREY, F_BOLD, "GAP")
        put(row, "tu", fu, nfu)
        put(row, "tm", fmn, nfm)
    put(GAP_PCT, "fam", "ירוק = |פער| < 0.5% (צפוי 0: ה-Shift סוגר ליעד)", font=F_NOTE)
    for col in (TU, TM):
        rng_g = f"{col}{GAP_ABS}:{col}{GAP_PCT}"
        t.conditional_formatting.add(rng_g, FormulaRule(formula=[f"ABS(N({col}${GAP_PCT}))<0.005"],
                                     fill=FILL_OK, font=Font(color="006100", bold=True)))
        t.conditional_formatting.add(rng_g, FormulaRule(formula=[f"ABS(N({col}${GAP_PCT}))>=0.005"],
                                     fill=FILL_BAD, font=Font(color="9C0006", bold=True)))
    total_row(TOT_NEW, "סה\"כ מוצרים חדשים", FILL_TOT, F_BOLD, "TOT")
    for key, nf in (("tu", NF_UNITS), ("tm", NF_MONEY)):
        put(TOT_NEW, key, f"=SUBTOTAL(9,{L_[key]}{NEW_FIRST}:{L_[key]}{NEW_LAST})", nf)
    total_row(TOT_ALL, "סה\"כ 2027", FILL_GRAND, Font(name=FONT, size=11, bold=True), "TOT")
    for key, nf in (("bu", NF_UNITS), ("bm", NF_MONEY), ("tu", NF_UNITS), ("tm", NF_MONEY)):
        last = SKU_LAST if key in ("bu", "bm") else NEW_LAST
        put(TOT_ALL, key, f"=SUBTOTAL(9,{L_[key]}{SKU_FIRST}:{L_[key]}{last})", nf)
    BU, BM = L_["bu"], L_["bm"]
    for rr in (TOT_EX, TOT_ALL):
        put(rr, "gu", f"=IF({BU}{rr}=0,\"\",{TU}{rr}/{BU}{rr}-1)", NF_PCT)
        put(rr, "gm", f"=IF({BM}{rr}=0,\"\",{TM}{rr}/{BM}{rr}-1)", NF_PCT)
        put(rr, "p26", f"=IF({BU}{rr}=0,\"\",{BM}{rr}/{BU}{rr})", NF_MONEY2)
        put(rr, "p27", f"=IF({TU}{rr}=0,\"\",{TM}{rr}/{TU}{rr})", NF_MONEY2)
    put(TOT_NEW, "p27", f"=IF({TU}{TOT_NEW}=0,\"\",{TM}{TOT_NEW}/{TU}{TOT_NEW})", NF_MONEY2)
    total_row(TOT_G, "גידול 2027 מול בסיס 2026", FILL_TOT, F_BOLD, "TOT")
    put(TOT_G, "tu", f"=IF({BU}{TOT_ALL}=0,\"\",{TU}{TOT_ALL}/{BU}{TOT_ALL}-1)", NF_PCT)
    put(TOT_G, "tm", f"=IF({BM}{TOT_ALL}=0,\"\",{TM}{TOT_ALL}/{BM}{TOT_ALL}-1)", NF_PCT)
    for col in range(1, LASTVIS + 1):
        t.cell(TOT_EX, col).border = TOPLINE

    widths = (11, 34, 15, 11, 8, 9, 9, 8, 9, 10, 8, 11, 12, 8, 11, 12, 11, 12, 12, 13, 9, 9, 10, 10, 8, 8, 12, 13)
    for i, w in enumerate(widths):
        t.column_dimensions[openpyxl.utils.get_column_letter(i + 1)].width = w
    t.freeze_panes = f"E{T_HDR + 1}"
    t.sheet_properties.outlinePr.summaryBelow = False

    # ------------------------------------------------------------------ משפחות
    fm = ws_fam
    fm["A1"] = "משפחות מוצר - סיווג A/B/C, Spread + Shift ותקציב"
    fm["A1"].font = F_TITLE
    fm["A2"] = ("סיווג לפי ₪ בסיס של כל המשפחה, מצטבר מהגדולה לקטנה (נתח מצטבר לפני = נתח מצטבר - נתח). "
                "גידול משפחה = (1+FamSpread[סיווג]+Shift)×(1+התאמה ידנית)-1, בנפרד ליח' (Shift_Units) ול-₪ (Shift_Money). "
                "התאמה ידנית = קלט (ברירת מחדל 0%). סטייה = תקציב/בסיס לתקציב-1-גידול משפחה (צפוי 0). "
                "Shift מובלע = (תקציב/בסיס לתקציב)/(1+התאמה)-1-Spread (צפוי = Shift, זהה לכל המשפחות).")
    fm["A2"].font = F_NOTE
    hdr_row(fm, F_HDR_ROW, ["משפחה", "מק\"טים", "מידות פעילות", "בסיס 2026 יח'", "בסיס 2026 ₪",
                            "נתח ₪", "נתח מצטבר ₪", "סיווג משפחה", "התאמת משפחה ידנית %",
                            "FamSpread (לפי סיווג)", "גידול משפחה יח' % (מחושב)", "גידול משפחה ₪ % (מחושב)",
                            "בסיס לתקציב יח'", "בסיס לתקציב ₪", "תקציב 2027 יח'", "תקציב 2027 ₪",
                            "גידול בפועל יח' % (מול בסיס 2026)", "גידול בפועל ₪ % (מול בסיס 2026)",
                            "סטייה מהגידול - יח'", "סטייה מהגידול - ₪", "נתח מתקציב קיים ₪",
                            "Shift מובלע יח' (בדיקה)", "Shift מובלע ₪ (בדיקה)"], height=58)
    BD = lambda col: f"{S_BUD}!${L_[col]}${SKU_FIRST}:${L_[col]}${SKU_LAST}"
    FE = f"$E${F0}:$E${F1}"
    for f in fam_order:
        rr = fam_idx[f]
        sr = fam_sum_rows[f][0]
        fm.cell(rr, 1, f).font = F_BOLD
        cells = {
            "skus": (f'=COUNTIFS({BD("fam")},A{rr},{BD("typ")},"SKU")', "0"),
            "act": (f'=COUNTIFS({BD("fam")},A{rr},{BD("typ")},"SKU",{BD("bm")},">0")', "0"),
            "bu": (f"={S_BUD}!${BU}${sr}", NF_UNITS),
            "bm": (f"={S_BUD}!${BM}${sr}", NF_MONEY),
            "sh": (f"=IF($E${FT}=0,0,E{rr}/$E${FT})", NF_PCT),
            "cum": (f'=IF(E{rr}<=0,"",(SUMPRODUCT(({FE}>E{rr})*{FE})+SUMPRODUCT(({FE}=E{rr})*(ROW({FE})<={rr})*{FE}))'
                    f'/$E${FT})', NF_PCT),
            "cls": (f'=IF(E{rr}<=0,"X",IF(G{rr}-F{rr}<Fam_Thr_A,"A",IF(G{rr}-F{rr}<Fam_Thr_B,"B","C")))', None),
            "spr": (f'=IF(H{rr}="X",0,IF(H{rr}="A",FamSpread_A,IF(H{rr}="B",FamSpread_B,FamSpread_C)))', NF_PCT),
            "gu": (f'=IF(H{rr}="X","",(1+J{rr}+Shift_Units)*(1+I{rr})-1)', NF_PCT),
            "gm": (f'=IF(H{rr}="X","",(1+J{rr}+Shift_Money)*(1+I{rr})-1)', NF_PCT),
            "nbu": (f"={S_BUD}!${L_['nbu']}${sr}", NF_UNITS),
            "nbm": (f"={S_BUD}!${L_['nbm']}${sr}", NF_MONEY),
            "tu": (f"={S_BUD}!${TU}${sr}", NF_UNITS),
            "tm": (f"={S_BUD}!${TM}${sr}", NF_MONEY),
            "agu": (f'=IF(D{rr}=0,"",O{rr}/D{rr}-1)', NF_PCT),
            "agm": (f'=IF(E{rr}=0,"",P{rr}/E{rr}-1)', NF_PCT),
            "dvu": (f'=IF(OR(M{rr}=0,K{rr}=""),0,O{rr}/M{rr}-1-K{rr})', "0.0000%"),
            "dvm": (f'=IF(OR(N{rr}=0,L{rr}=""),0,P{rr}/N{rr}-1-L{rr})', "0.0000%"),
            "bsh": (f'=IF($P${FT}=0,"",P{rr}/$P${FT})', NF_PCT),
            "shu": (f'=IF(OR(M{rr}=0,H{rr}="X"),0,(O{rr}/M{rr})/(1+I{rr})-1-J{rr})', "0.0000%"),
            "shm": (f'=IF(OR(N{rr}=0,H{rr}="X"),0,(P{rr}/N{rr})/(1+I{rr})-1-J{rr})', "0.0000%"),
        }
        for key, (fx, nf) in cells.items():
            c = fm[f"{FCOL[key]}{rr}"]
            c.value = fx
            c.font = F_LINK if key in ("bu", "bm", "nbu", "nbm", "tu", "tm") else F_BASE
            if nf:
                c.number_format = nf
        fm[f"H{rr}"].font = F_BOLD
        fm[f"H{rr}"].alignment = Alignment(horizontal="center")
        input_cell(fm, f"I{rr}", 0, NF_PCT_INPUT)
    NCOLF = len(FCOL)
    for col in range(1, NCOLF + 1):
        fm.cell(FT, col).fill = FILL_GRAND
        fm.cell(FT, col).font = F_BOLD
    fm.cell(FT, 1, "סה\"כ")
    for key, nf in (("skus", "0"), ("act", "0"), ("bu", NF_UNITS), ("bm", NF_MONEY), ("sh", NF_PCT),
                    ("nbu", NF_UNITS), ("nbm", NF_MONEY), ("tu", NF_UNITS), ("tm", NF_MONEY), ("bsh", NF_PCT)):
        Lt = FCOL[key]
        c = fm[f"{Lt}{FT}"]; c.value = f"=SUM({Lt}{F0}:{Lt}{F1})"; c.number_format = nf
    c = fm[f"Q{FT}"]; c.value = f'=IF(D{FT}=0,"",O{FT}/D{FT}-1)'; c.number_format = NF_PCT
    c = fm[f"R{FT}"]; c.value = f'=IF(E{FT}=0,"",P{FT}/E{FT}-1)'; c.number_format = NF_PCT
    c = fm[f"K{FT}"]; c.value = f'=IF(M{FT}=0,"",O{FT}/M{FT}-1)'; c.number_format = NF_PCT
    c = fm[f"L{FT}"]; c.value = f'=IF(N{FT}=0,"",P{FT}/N{FT}-1)'; c.number_format = NF_PCT
    for col, w in zip("ABCDEFGHIJKLMNOPQRSTUVW",
                      (14, 8, 9, 12, 13, 8, 9, 9, 10, 9, 10, 10, 12, 13, 12, 13, 10, 10, 10, 10, 10, 10, 10)):
        fm.column_dimensions[col].width = w
    fm.freeze_panes = f"B{F0}"
    fm.conditional_formatting.add(f"H{F0}:H{F1}", FormulaRule(formula=[f'H{F0}="A"'], fill=FILL_OK))
    fm.conditional_formatting.add(f"H{F0}:H{F1}", FormulaRule(formula=[f'H{F0}="C"'], fill=FILL_BAD))
    fm.conditional_formatting.add(f"K{F0}:L{F1}", FormulaRule(formula=[f'AND(ISNUMBER(K{F0}),K{F0}<-1)'],
                                                              fill=FILL_BAD))
    FQ, FRr = FR("dvu"), FR("dvm")
    FV, FW = FR("shu"), FR("shm")

    # ------------------------------------------------------------------ בדיקות
    ck = ws_chk
    ck["A1"] = "בדיקות תקינות"
    ck["A1"].font = F_TITLE
    hdr_row(ck, 3, ["בדיקה", "בפועל", "צפוי", "תקין?"])
    TOL = 0.01
    BT = lambda col: f"{S_BUD}!${L_[col]}${SKU_FIRST}:${L_[col]}${NEW_LAST}"

    def spread_chk(kind, k):
        real = "Real_U_" if kind == "U" else "Real_M_"
        return (f'=IF(OR({real}A="",{real}{k}=""),FamSpread_{k}-FamSpread_A,{real}{k}-{real}A)',
                f"=FamSpread_{k}-FamSpread_A")

    checks = [
        ("Σ תקציב קיים יח' = יעד קיים (תמיד - Shift סוגר ליעד)", f'=SUMIF({BT("typ")},"SKU",{BT("tu")})',
         "=Target_ExistUnits", NF_UNITS, "eq"),
        ("Σ תקציב קיים ₪ = יעד קיים (תמיד - Shift סוגר ליעד)", f'=SUMIF({BT("typ")},"SKU",{BT("tm")})',
         "=Target_ExistMoney", NF_MONEY2, "eq"),
        ("משפחות שתקציב/בסיס לתקציב-1 ≠ הגידול המחושב - יח'",
         f'=SUMPRODUCT(({FM_}>0)*(ABS({FQ})>0.000001))', "=0", "0", "eq"),
        ("משפחות שתקציב/בסיס לתקציב-1 ≠ הגידול המחושב - ₪",
         f'=SUMPRODUCT(({FN}>0)*(ABS({FRr})>0.000001))', "=0", "0", "eq"),
        ("משפחות שה-Shift המובלע שלהן ≠ Shift_Units (הזזה שווה בנק' %)",
         f'=SUMPRODUCT(({FM_}>0)*(ABS({FV}-Shift_Units)>0.000001))', "=0", "0", "eq"),
        ("משפחות שה-Shift המובלע שלהן ≠ Shift_Money (הזזה שווה בנק' %)",
         f'=SUMPRODUCT(({FN}>0)*(ABS({FW}-Shift_Money)>0.000001))', "=0", "0", "eq"),
        ("הפרש גידול ממומש B-A = FamSpread_B-FamSpread_A (יח')", *spread_chk("U", "B"), NF_PCT_INPUT, "eq"),
        ("הפרש גידול ממומש C-A = FamSpread_C-FamSpread_A (יח')", *spread_chk("U", "C"), NF_PCT_INPUT, "eq"),
        ("הפרש גידול ממומש B-A = FamSpread_B-FamSpread_A (₪)", *spread_chk("M", "B"), NF_PCT_INPUT, "eq"),
        ("הפרש גידול ממומש C-A = FamSpread_C-FamSpread_A (₪)", *spread_chk("M", "C"), NF_PCT_INPUT, "eq"),
        ("אין משפחה עם גידול < -100% (יח' או ₪)", "=Neg_Fam_Count", "=0", "0", "eq"),
        ("Σ תקציב חדש יח' = יעד (אם N>0)", f'=SUMIF({BT("typ")},"NEW",{BT("tu")})',
         "=IF(N_New>0,Target_NewUnits,0)", NF_UNITS, "eq"),
        ("Σ תקציב חדש ₪ = יעד (אם N>0)", f'=SUMIF({BT("typ")},"NEW",{BT("tm")})',
         "=IF(N_New>0,Target_NewMoney,0)", NF_MONEY2, "eq"),
        ("שורת סה\"כ 2027 ₪ = Σ קיים + Σ חדש", f"={S_BUD}!${TM}${TOT_ALL}", "=B5+B16", NF_MONEY2, "eq"),
        ("שורת סה\"כ 2027 יח' = Σ קיים + Σ חדש", f"={S_BUD}!${TU}${TOT_ALL}", "=B4+B15", NF_UNITS, "eq"),
        ("כל מק\"ט פעיל קיבל תווית (A1..C3)",
         f'=SUMPRODUCT(({BD("typ")}="SKU")*({BD("bm")}>0)*(LEN({BD("lbl")})=2))',
         f'=COUNTIFS({BD("typ")},"SKU",{BD("bm")},">0")', "0", "eq"),
        ("כל משפחה עם בסיס > 0 קיבלה סיווג A/B/C",
         f'=COUNTIF({FH},"A")+COUNTIF({FH},"B")+COUNTIF({FH},"C")',
         f'=COUNTIF({FEe},">0")', "0", "eq"),
        ("Σ גיליון משפחות ₪ = Σ תקציב קיים", f"={S_FAM}!$P${FT}", "=B5", NF_MONEY2, "eq"),
        ("Σ סיכומי משפחה ₪ (תקציב 2027) = Σ תקציב קיים", f'=SUMIF({BT("typ")},"FAM",{BT("tm")})', "=B5",
         NF_MONEY2, "eq"),
        ("שורת סה\"כ 2027 בסיס ₪ = Σ גיליון בסיס", f"={S_BUD}!${BM}${TOT_ALL}", f"=SUM({BASE_H})", NF_MONEY2, "eq"),
        ("Σ בסיס יח' בתקציב = Σ גיליון בסיס", f'=SUMIF({BT("typ")},"SKU",{BT("bu")})',
         f"=SUM({BASE_G})", NF_UNITS, "eq"),
        ("Σ בסיס ₪ בתקציב = Σ גיליון בסיס", f'=SUMIF({BT("typ")},"SKU",{BT("bm")})',
         f"=SUM({BASE_H})", NF_MONEY2, "eq"),
        ("Σ בסיס יח' = בקרת מקור", f"=SUM({BASE_G})", "=Ctrl_Units", NF_UNITS, "eq"),
        ("Σ בסיס ₪ = בקרת מקור", f"=SUM({BASE_H})", "=Ctrl_Money", NF_MONEY2, "eq"),
        ("מספר מק\"טים בתקציב = בגיליון בסיס", f'=COUNTIF({BT("typ")},"SKU")', f"=COUNTA({BASE_A})", "0", "eq"),
        ("כל המק\"טים נמצאו בבסיס (MATCH)", f'=SUMPRODUCT(--ISNUMBER({BD("src")}))', f"=COUNTA({BASE_A})", "0", "eq"),
        ("אין ערכים שליליים בתקציב/בסיס",
         f'=COUNTIF({BT("tu")},"<0")+COUNTIF({BT("tm")},"<0")+COUNTIF({BT("bu")},"<0")+COUNTIF({BT("bm")},"<0")',
         "=0", "0", "eq"),
        ("מספר שורות חדשות פעילות = N", f'=SUMPRODUCT(--({S_BUD}!$B${NEW_FIRST}:$B${NEW_LAST}<>""))',
         "=N_New", "0", "eq"),
        ("N בטווח 0-%d" % NEW_ROWS, "=N_New", "%d" % NEW_ROWS, "0", "le"),
        ("Σ % כמות המוצרים החדשים (A+B+C) = 100%", "=NewPct_A+NewPct_B+NewPct_C", "1", NF_PCT_INPUT, "eq"),
        ("Σ נתח החדשים (A+B+C) = 100%", "=NewShare_A+NewShare_B+NewShare_C", "1", NF_PCT_INPUT, "eq"),
        ("Σ מוצרים חדשים לפי סיווג (nA+nB+nC) = N", "=NewCount_A+NewCount_B+NewCount_C", "=N_New", "0", "eq"),
        ("ספי משפחה עולים (0 < Fam_Thr_A < Fam_Thr_B <= 100%)", "=Chk_FamThr", "TRUE", "General", "bool"),
        ("ספי מידה עולים (0 < Size_Thr_1 < Size_Thr_2 <= 100%)", "=Chk_SizeThr", "TRUE", "General", "bool"),
    ]
    if user_tot_u is not None and user_tot_m is not None:
        checks += [
            ("יעד קיים + יעד חדש = סה\"כ 2027 מהמשתמש - יח'", "=Target_TotalUnits", "=User_TotalUnits", NF_UNITS, "eq"),
            ("יעד קיים + יעד חדש = סה\"כ 2027 מהמשתמש - ₪", "=Target_TotalMoney", "=User_TotalMoney", NF_MONEY2, "eq"),
        ]
    if discount is not None:
        checks.append(("הנחה (ברוטו→נטו) בטווח 0% עד 100%", "=AND(Discount>=0,Discount<1)", "TRUE", "General", "bool"))
    # בדיקות נוספות מהקורא (opt-in, רק דרך args.extra_checks; אותו פורמט: תווית, בפועל, צפוי, nf, op)
    checks += list(extra_checks)
    CK0 = 4
    # שורות ההפניה B4/B5 (Σ קיים) ו-B15/B16 (Σ חדש) בבדיקת הסה"כ - לוודא שהמיקום תואם
    assert checks[0][0].startswith("Σ תקציב קיים יח'") and checks[11][0].startswith("Σ תקציב חדש יח'")
    for i, (lbl, act, exp, nf, op) in enumerate(checks):
        rr = CK0 + i
        ck.cell(rr, 1, lbl).font = F_BASE
        ck.cell(rr, 1).alignment = Alignment(wrap_text=True, vertical="top")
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
    ck.cell(ALL + 1, 1, "סבולת השוואה: %.2f (יח' / ₪), 0.01%% לאחוזים. 'ממומש' = משפחות עם התאמה ידנית 0 בלבד; "
            "סיווג בלי משפחות כאלה - הבדיקה מדולגת (צפוי = בפועל)." % TOL).font = F_NOTE
    for col, w in zip("ABCD", (62, 18, 18, 10)):
        ck.column_dimensions[col].width = w

    # ------------------------------------------------------------------ מסקנות
    cn = ws_con
    cn.column_dimensions["A"].width = 6
    cn.column_dimensions["B"].width = 100
    for col in "CDEFGHIJ":
        cn.column_dimensions[col].width = 14
    cn["A1"] = "מסקנות - תקציב 2027 F1 (יעד קיים + חדש; Spread לפי סיווג + Shift שסוגר ליעד)"
    cn["A1"].font = F_TITLE
    cn["A2"] = "=\"לקוח: \"&Client&\"   |   תאריך חישוב: \"&TEXT(CalcDate,\"dd/mm/yy\")"
    cn["A2"].font = F_BOLD
    T = lambda x, fmt="#,##0": f'TEXT({x},"{fmt}")'
    P = lambda x: f'TEXT({x},"0.0%")'
    SP = lambda x: f'TEXT({x},"+0.0%;-0.0%;0.0%")'
    BUD_H, BUD_M, BUD_R, BUD_L = BD("bm"), BD("tm"), BD("typ"), BD("lbl")
    TA = f"{S_BUD}!${TM}${TOT_ALL}"
    TAU = f"{S_BUD}!${TU}${TOT_ALL}"
    BH = f"{S_BUD}!${BM}${TOT_ALL}"
    BG = f"{S_BUD}!${BU}${TOT_ALL}"
    EXM = f"{S_BUD}!${TM}${TOT_EX}"
    EXU = f"{S_BUD}!${TU}${TOT_EX}"

    def section(row, text):
        cn.cell(row, 1, text).font = F_BOLD
        for col in range(1, 10):
            cn.cell(row, col).fill = FILL_SECTION

    lines = [
        ("1", f'="תקציב 2027: "&{T(TA)}&" ₪ ו-"&{T(TAU)}&" יחידות - גידול של "&{P(f"{TA}/{BH}-1")}'
              f'&" בכסף ו-"&{P(f"{TAU}/{BG}-1")}&" ביחידות מול בסיס 2026 המנורמל ("&{T(BH)}&" ₪, "&{T(BG)}&" יח\')."'),
        ("2", f'="מוצרים קיימים: "&{T(EXM)}&" ₪ / "&{T(EXU)}&" יח\' = היעד בדיוק ("&{SP(f"ROUND({EXM}/{BH}-1,6)")}&" ₪, "'
              f'&{SP(f"ROUND({EXU}/{BG}-1,6)")}&" יח\' מול הבסיס). מוצרים חדשים: "&{T("Target_NewMoney")}&" ₪ / "'
              f'&{T("Target_NewUnits")}&" יח\' על פני "&N_New&" מוצרים."'),
        ("3", '="השיטה (Spread + Shift): FamSpread קובע את הפער היחסי בין הסיווגים (A "&TEXT(FamSpread_A,"+0%;-0%;0%")'
              '&", B "&TEXT(FamSpread_B,"+0%;-0%;0%")&", C "&TEXT(FamSpread_C,"+0%;-0%;0%")&"), וה-Shift מזיז את כולם '
              'באותן נק\' % כך שהקיימים סוגרים ליעד בדיוק: Shift יח\' "&TEXT(Shift_Units,"+0.00%;-0.00%;0.00%")'
              '&", Shift ₪ "&TEXT(Shift_Money,"+0.00%;-0.00%;0.00%")&". מקדמי המידה רק מחלקים את תקציב המשפחה בין המידות."'),
        ("4", '="גידול בפועל לכל סיווג (₪ / יח\'): A "&TEXT(ActG_M_A,"+0.0%;-0.0%;0.0%")&" / "'
              '&TEXT(ActG_U_A,"+0.0%;-0.0%;0.0%")&", B "&TEXT(ActG_M_B,"+0.0%;-0.0%;0.0%")&" / "'
              '&TEXT(ActG_U_B,"+0.0%;-0.0%;0.0%")&", C "&TEXT(ActG_M_C,"+0.0%;-0.0%;0.0%")&" / "'
              '&TEXT(ActG_U_C,"+0.0%;-0.0%;0.0%")&". Shift = גידול יעד הקיימים מול הבסיס לתקציב פחות ה-Spread הממוצע '
              'המשוקלל; הוא שונה ביחידות וב-₪ כי תמהיל הסיווגים ביחידות שונה מתמהילם ב-₪ (וכשיעד היחידות ויעד ה-₪ '
              'מגלמים גידול שונה)."'),
        ("5", f'="פעילים: "&COUNTIFS({BUD_R},"SKU",{BUD_H},">0")&" מתוך "&COUNTIF({BUD_R},"SKU")&" מק""טים; "'
              f'&COUNTIFS({BUD_R},"SKU",{BUD_H},0)&" מק""טים עם מכר 0/שלילי בתקופה ולכן ללא תקציב. מוצאו (X / סף מינימום): "'
              f'&COUNTIFS({BUD_R},"SKU",{BUD_H},">0",{BUD_M},0)&". משפחות: "&COUNTA({FA})&" - A="&COUNTIF({FH},"A")'
              f'&", B="&COUNTIF({FH},"B")&", C="&COUNTIF({FH},"C")&", ללא מכר (X)="&COUNTIF({FH},"X")&"."'),
        ("6", '=IF(Neg_Fam_Count>0,"אזהרה: "&Neg_Fam_Count&" משפחות עם גידול נמוך מ-100%- (תקציב שלילי) - לתקן פרמטרים.",'
              '"אין משפחה עם גידול נמוך מ-100%- ; כל הבדיקות בגיליון הבדיקות צריכות להיות TRUE.")'),
    ]
    rr = 4
    section(rr, "ממצאים עיקריים")
    rr += 1
    for k, v in lines:
        cn.cell(rr, 1, k).font = F_BASE
        c = cn.cell(rr, 2, v)
        c.font = F_BASE
        c.alignment = Alignment(wrap_text=True, vertical="top")
        cn.row_dimensions[rr].height = 30
        rr += 1
    rr += 1

    # גידול בפועל לכל סיווג
    section(rr, "גידול בפועל לכל סיווג = FamSpread + Shift (לפני התאמה ידנית)")
    rr += 1
    hdr_row(cn, rr, [None, "סיווג משפחה", "FamSpread", "Shift יח'", "Shift ₪", "גידול בפועל יח'", "גידול בפועל ₪",
                     "ממומש יח'", "ממומש ₪"], height=32)
    rr += 1
    for k in "ABC":
        cn.cell(rr, 2, k).font = F_BOLD
        for col, fx in ((3, f"=FamSpread_{k}"), (4, "=Shift_Units"), (5, "=Shift_Money"), (6, f"=ActG_U_{k}"),
                        (7, f"=ActG_M_{k}"), (8, f"=Real_U_{k}"), (9, f"=Real_M_{k}")):
            c = cn.cell(rr, col, fx); c.number_format = "+0.00%;-0.00%;0.00%"; c.font = F_LINK
        rr += 1
    cn.cell(rr, 2, ("'ממומש' = תקציב/בסיס לתקציב-1 בפועל של משפחות הסיווג שאין להן התאמה ידנית. ההפרש בין הסיווגים "
                    "שווה בדיוק להפרש ה-FamSpread, גם ביחידות וגם ב-₪.")).font = F_NOTE
    rr += 2

    # סגירה מול יעד
    section(rr, "סגירה מול יעד הקיימים (צפוי פער 0)")
    rr += 1
    hdr_row(cn, rr, [None, "מדד", "יחידות", "₪"])
    rr += 1
    G0 = rr
    for lbl, fu, fmn, nfu, nfm in (
            ("Σ תקציב קיים", f"={EXU}", f"={EXM}", NF_UNITS, NF_MONEY2),
            ("יעד קיימים", "=Target_ExistUnits", "=Target_ExistMoney", NF_UNITS, NF_MONEY2),
            ("פער (Σ - יעד)", f"=C{G0}-C{G0 + 1}", f"=D{G0}-D{G0 + 1}", '#,##0.00;-#,##0.00;0', '"₪"#,##0.00;-"₪"#,##0.00;"₪"0'),
            ("פער %", f'=IF(C{G0 + 1}=0,"",C{G0 + 2}/C{G0 + 1})', f'=IF(D{G0 + 1}=0,"",D{G0 + 2}/D{G0 + 1})',
             "0.0000%;-0.0000%;0.0000%", "0.0000%;-0.0000%;0.0000%")):
        cn.cell(rr, 2, lbl).font = F_BASE
        c = cn.cell(rr, 3, fu); c.number_format = nfu; c.font = F_BASE
        c = cn.cell(rr, 4, fmn); c.number_format = nfm; c.font = F_BASE
        rr += 1
    for col in "CD":
        cn.conditional_formatting.add(f"{col}{G0 + 2}:{col}{G0 + 3}",
                                      FormulaRule(formula=[f"ABS(N({col}${G0 + 3}))<0.0001"], fill=FILL_OK))
        cn.conditional_formatting.add(f"{col}{G0 + 2}:{col}{G0 + 3}",
                                      FormulaRule(formula=[f"ABS(N({col}${G0 + 3}))>=0.0001"], fill=FILL_BAD))
    rr += 1

    # פילוח משפחות A/B/C
    section(rr, "פילוח לפי סיווג משפחה")
    rr += 1
    hdr_row(cn, rr, [None, "סיווג משפחה", "משפחות", "מק\"טים פעילים", "בסיס 2026 ₪", "נתח מהבסיס",
                     "תקציב 2027 ₪", "גידול ₪ %", "גידול יח' %"], height=32)
    rr += 1
    S0 = rr
    for k in ("A", "B", "C", "X"):
        cn.cell(rr, 2, k if k != "X" else "X (ללא מכר)").font = F_BOLD
        key = f'"{k}"'
        cells = [(3, f"=COUNTIF({FH},{key})", "0"),
                 (4, f"=SUMIF({FH},{key},{FC})", "0"),
                 (5, f"=SUMIF({FH},{key},{FEe})", NF_MONEY),
                 (6, f"=IF(SUM({FEe})=0,0,E{rr}/SUM({FEe}))", NF_PCT),
                 (7, f"=SUMIF({FH},{key},{FP})", NF_MONEY),
                 (8, f'=IF(E{rr}=0,"",G{rr}/E{rr}-1)', NF_PCT),
                 (9, f'=IF(SUMIF({FH},{key},{FD})=0,"",SUMIF({FH},{key},{FO})/SUMIF({FH},{key},{FD})-1)', NF_PCT)]
        for col, fx, nf in cells:
            c = cn.cell(rr, col, fx); c.number_format = nf; c.font = F_BASE
        rr += 1
    cn.cell(rr, 2, "סה\"כ").font = F_BOLD
    for col, nf in ((3, "0"), (4, "0"), (5, NF_MONEY), (6, NF_PCT), (7, NF_MONEY)):
        Lt = openpyxl.utils.get_column_letter(col)
        c = cn.cell(rr, col, f"=SUM({Lt}{S0}:{Lt}{rr - 1})"); c.number_format = nf; c.font = F_BOLD
    c = cn.cell(rr, 8, f'=IF(E{rr}=0,"",G{rr}/E{rr}-1)'); c.number_format = NF_PCT; c.font = F_BOLD
    c = cn.cell(rr, 9, f'=IF(SUM({FD})=0,"",SUM({FO})/SUM({FD})-1)'); c.number_format = NF_PCT; c.font = F_BOLD
    for col in range(2, 10):
        cn.cell(rr, col).fill = FILL_TOT
    rr += 1
    cn.cell(rr, 2, ("גידול הסיווג כאן מחושב מול בסיס 2026 המלא (כולל מק\"טים מוצאים, אם יש), ולכן עשוי להיות שונה "
                    "מעט מ'גידול בפועל' שמחושב מול הבסיס לתקציב.")).font = F_NOTE
    rr += 2

    # פילוח 9 התוויות
    section(rr, "פילוח לפי 9 התוויות (אות משפחה + דירוג מידה)")
    rr += 1
    hdr_row(cn, rr, [None, "תווית", "מק\"טים", "בסיס 2026 ₪", "נתח מהבסיס", "תקציב 2027 ₪", "גידול ₪ %",
                     "מקדם מידה", "גידול יח' %"], height=32)
    rr += 1
    BU_ = BD("bu"); TU_ = BD("tu")
    L0 = rr
    for k in "ABC":
        for j in (1, 2, 3):
            lb = f'"{k}{j}"'
            cn.cell(rr, 2, f"{k}{j}").font = F_BOLD
            cells = [(3, f'=COUNTIFS({BUD_L},{lb},{BUD_R},"SKU")', "0"),
                     (4, f'=SUMIFS({BUD_H},{BUD_L},{lb},{BUD_R},"SKU")', NF_MONEY),
                     (5, f"=IF(SUM({BASE_H})=0,0,D{rr}/SUM({BASE_H}))", NF_PCT),
                     (6, f'=SUMIFS({BUD_M},{BUD_L},{lb},{BUD_R},"SKU")', NF_MONEY),
                     (7, f'=IF(D{rr}=0,"",F{rr}/D{rr}-1)', NF_PCT),
                     (8, f"=SizeAdj_{k}{j}", NF_PCT),
                     (9, (f'=IF(SUMIFS({BU_},{BUD_L},{lb},{BUD_R},"SKU")=0,"",SUMIFS({TU_},{BUD_L},{lb},{BUD_R},"SKU")'
                          f'/SUMIFS({BU_},{BUD_L},{lb},{BUD_R},"SKU")-1)'), NF_PCT)]
            for col, fx, nf in cells:
                c = cn.cell(rr, col, fx); c.number_format = nf
                c.font = F_LINK if col == 8 else F_BASE
            rr += 1
    cn.cell(rr, 2, "סה\"כ (פעילים)").font = F_BOLD
    for col, nf in ((3, "0"), (4, NF_MONEY), (5, NF_PCT), (6, NF_MONEY)):
        Lt = openpyxl.utils.get_column_letter(col)
        c = cn.cell(rr, col, f"=SUM({Lt}{L0}:{Lt}{rr - 1})"); c.number_format = nf; c.font = F_BOLD
    c = cn.cell(rr, 7, f'=IF(D{rr}=0,"",F{rr}/D{rr}-1)'); c.number_format = NF_PCT; c.font = F_BOLD
    for col in range(2, 10):
        cn.cell(rr, col).fill = FILL_TOT
    rr += 1
    cn.cell(rr, 2, ("גידול התווית = גידול המשפחה (Spread+Shift) מותאם במקדם המידה ובמבנה המשפחה (במשפחה עם מידה אחת "
                    "המקדם לא משנה דבר - כל תקציב המשפחה הולך אליה).")).font = F_NOTE
    rr += 2

    # מוצרים חדשים
    n_show = max(10, args.n)
    section(rr, "המוצרים החדשים (שורה לכל מוצר; סה\"כ = יעד החדשים)")
    rr += 1
    hdr_row(cn, rr, [None, "מוצר", "שם משפחה (להשלמה)", "סיווג", "חודש השקה", "תקציב 2027 יח'", "תקציב 2027 ₪",
                     "מחיר ממוצע", "נתח ₪"], height=32)
    rr += 1
    NP0 = rr
    for k in range(1, min(n_show, NEW_ROWS) + 1):
        br = NEW_FIRST + k - 1
        ref = lambda key: f"{S_BUD}!${L_[key]}${br}"
        cn.cell(rr, 1, k).font = F_BASE
        cn.cell(rr, 2, f"={ref('name')}").font = F_LINK
        cn.cell(rr, 3, f'=IF({ref("name")}="","",IF({ref("fam")}="","(להשלמה)",{ref("fam")}))').font = F_LINK
        cn.cell(rr, 4, f"={ref('fcls')}").font = F_LINK
        cn.cell(rr, 5, f'=IF({ref("name")}="","",{ref("x")})').font = F_LINK
        c = cn.cell(rr, 6, f"=IF({ref('tu')}=\"\",\"\",{ref('tu')})"); c.number_format = NF_UNITS; c.font = F_LINK
        c = cn.cell(rr, 7, f"=IF({ref('tm')}=\"\",\"\",{ref('tm')})"); c.number_format = NF_MONEY; c.font = F_LINK
        c = cn.cell(rr, 8, f'=IF(N(F{rr})=0,"",G{rr}/F{rr})'); c.number_format = NF_MONEY2
        c = cn.cell(rr, 9, f'=IF(OR(G{rr}="",Target_NewMoney=0),"",G{rr}/Target_NewMoney)'); c.number_format = NF_PCT
        rr += 1
    cn.cell(rr, 2, "סה\"כ מוצרים חדשים").font = F_BOLD
    c = cn.cell(rr, 6, f"={S_BUD}!${TU}${TOT_NEW}"); c.number_format = NF_UNITS; c.font = F_BOLD
    c = cn.cell(rr, 7, f"={S_BUD}!${TM}${TOT_NEW}"); c.number_format = NF_MONEY; c.font = F_BOLD
    c = cn.cell(rr, 8, f'=IF(N(F{rr})=0,"",G{rr}/F{rr})'); c.number_format = NF_MONEY2; c.font = F_BOLD
    for col in range(2, 10):
        cn.cell(rr, col).fill = FILL_TOT
    rr += 1
    cn.cell(rr, 2, ('="מוצגים עד "&%d&" מוצרים (N="&N_New&"). הסה""כ נלקח משורת סה""כ החדשים בגיליון התקציב '
                    '(כל N השורות), והוא = יעד החדשים."' % min(n_show, NEW_ROWS))).font = F_NOTE
    rr += 2

    # 10 המשפחות הגדולות
    section(rr, "10 המשפחות הגדולות (לפי בסיס ₪)")
    rr += 1
    hdr_row(cn, rr, [None, "משפחה", "סיווג", "בסיס 2026 ₪", "תקציב 2027 ₪", "גידול ₪ %", "נתח מתקציב קיים",
                     "עזר"])
    rr += 1
    for k in range(1, 11):
        cn.cell(rr, 1, k).font = F_BASE
        cn.cell(rr, 9, f"=MATCH(LARGE({FEe},A{rr}),{FEe},0)").font = F_HELPER
        cn.cell(rr, 2, f"=INDEX({FA},I{rr})").font = F_BASE
        cn.cell(rr, 3, f"=INDEX({FH},I{rr})").font = F_BASE
        c = cn.cell(rr, 4, f"=INDEX({FEe},I{rr})"); c.number_format = NF_MONEY
        c = cn.cell(rr, 5, f"=INDEX({FP},I{rr})"); c.number_format = NF_MONEY
        c = cn.cell(rr, 6, f'=IF(D{rr}=0,"",E{rr}/D{rr}-1)'); c.number_format = NF_PCT
        c = cn.cell(rr, 7, f"=INDEX({FR('bsh')},I{rr})"); c.number_format = NF_PCT
        rr += 1
    rr += 1

    # רגישות לסף מינימום
    section(rr, "רגישות לסף מינימום (מה היה מוצא)")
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
    cn.cell(rr, 2, ("הסף בפועל: MinThreshold (גיליון '%s', B51). מק\"ט מוצא יורד מבסיס המשפחה לתקציב; ה-Shift "
                    "מתעדכן כך שהקיימים עדיין סוגרים ליעד (התקציב עובר לשאר המק\"טים)." % SN["par"])).font = F_NOTE
    rr += 2

    section(rr, "הנחות ברירת מחדל - דורשות אישור")
    rr += 1
    assumptions = [
        f'="בסיס שנתי = ערך עד סוף התקופה / "&Months&" * 12 - הנחה של מכר חודשי אחיד (ללא עונתיות דצמבר)."',
        "מק\"ט שהיחידות או הכסף שלו <=0 בתקופה מקבל בסיס 0 ולא מתוקצב.",
        '="יעדים (קלט): קיים "&TEXT(Target_ExistUnits,"#,##0")&" יח\' / "&TEXT(Target_ExistMoney,"#,##0.00")'
        '&" ₪; חדש "&TEXT(Target_NewUnits,"#,##0")&" יח\' / "&TEXT(Target_NewMoney,"#,##0.00")&" ₪. %s"' % (
            args.target_note.replace('"', '""') if args.target_note else ""),
        '="ספי משפחה: A כשהנתח המצטבר לפני המשפחה < "&TEXT(Fam_Thr_A,"0%")&", B < "&TEXT(Fam_Thr_B,"0%")'
        '&". ספי מידה: 1 < "&TEXT(Size_Thr_1,"0%")&", 2 < "&TEXT(Size_Thr_2,"0%")&" (נתח מצטבר לפני המק""ט בתוך המשפחה)."',
        '="FamSpread: A "&TEXT(FamSpread_A,"+0%;-0%;0%")&", B "&TEXT(FamSpread_B,"+0%;-0%;0%")&", C "'
        '&TEXT(FamSpread_C,"+0%;-0%;0%")&" - רק ההפרשים בין הסיווגים משנים; ה-Shift מחושב (לא קלט)."',
        '="מקדמי מידה (ברירת מחדל זהה לכל הסיווגים): 1 = "&TEXT(SizeAdj_A1,"+0%;-0%;0%")&", 2 = "'
        '&TEXT(SizeAdj_A2,"+0%;-0%;0%")&", 3 = "&TEXT(SizeAdj_A3,"+0%;-0%;0%")&"; התאמת משפחה ידנית 0%; אין דגלי '
        'הוצאה; סף מינימום "&TEXT(MinThreshold,"#,##0")&" ₪."',
        '="מוצרים חדשים: N="&N_New&", כל מוצר = שורה אחת ברמת משפחה (ללא מידות); חלוקת מוצרים "&TEXT(NewPct_A,"0%")'
        '&"/"&TEXT(NewPct_B,"0%")&"/שארית, נתחי כסף "&TEXT(NewShare_A,"0%")&"/"&TEXT(NewShare_B,"0%")&"/"'
        '&TEXT(NewShare_C,"0%")&", חודש השקה ברירת מחדל 1."',
        "יחידות ו-₪ מחושבים בנפרד: Shift_Units סוגר את יעד היחידות ו-Shift_Money את יעד ה-₪. גידול המשפחה ביחידות "
        "שונה מגידולה ב-₪ כי תמהיל הסיווגים שונה בין יחידות לכסף (ומשקף גם הפרש בין גידול יעד היחידות לגידול יעד ה-₪). "
        "ההפרש בין הסיווגים (Spread) זהה בשני המדדים.",
        "משפחות נגזרו אוטומטית מ-ITEM NO; וריאנטים כמו 45/45B/45C נשארו משפחות נפרדות - לאשר או לאחד (עמודה F "
        "בגיליון '%s' + הרצת ה-builder מחדש)." % SN["base"],
    ]
    if discount is not None:
        assumptions.append('="נתוני המקור לפני הנחה: בסיס ₪ = ₪ ברוטו × (1-"&TEXT(Discount,"0%")&") / "&Months&'
                           '" × 12. היחידות ללא הנחה."')
    for i, a in enumerate(assumptions, 1):
        cn.cell(rr, 1, str(i)).font = F_BASE
        c = cn.cell(rr, 2, a)
        c.font = F_BASE
        c.alignment = Alignment(wrap_text=True, vertical="top")
        rr += 1

    for sku, item, fam, nt in fam_notes:
        rb = B0 + skus.index(sku)
        b.cell(rb, 6).comment = Comment("גזירת משפחה: %s (ITEM NO: %s)" % (nt, item), "קיריל")

    if name_suffix:
        nameset = set(NAMES)
        for w in my_sheets:
            for row in w.iter_rows():
                for c in row:
                    if isinstance(c.value, str) and c.value.startswith("="):
                        c.value = suffix_names_in_formula(c.value, nameset, name_suffix)

    if own_wb:
        wb.active = wb.sheetnames.index(SN["bud"])
        wb.save(args.out)

    info = dict(out=args.out, sheets=[w.title for w in my_sheets], names=sorted(n + name_suffix for n in NAMES), skus=n, families=len(fam_order),
                active=sum(1 for d in data if d["active"]),
                base_units=sum(d["base_u"] for d in data), base_money=sum(d["base_m"] for d in data),
                rows=dict(sku_first=SKU_FIRST, sku_last=SKU_LAST, new_first=NEW_FIRST,
                          new_last=NEW_LAST, tot_ex=TOT_EX, gap=[GAP_SUM, GAP_PCT], tot_new=TOT_NEW,
                          tot_all=TOT_ALL, fam_first=F0, fam_last=F1, fam_total=FT, checks_all=ALL,
                          con_gap=G0, con_fam_cls=S0, con_labels=L0, con_new=NP0),
                cols=L_)
    return info


def make_parser():
    ap = argparse.ArgumentParser(description="בונה מודל תקציב 2027 ללקוח (F1: יעד קיים+חדש, Spread+Shift)")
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
    ap.add_argument("--target-note", help="הערת מקור ליעדים (הערת תא + הנחות)")
    ap.add_argument("--n", type=int, default=10)
    ap.add_argument("--client", required=True)
    ap.add_argument("--calc-date", required=True, help="DD/MM/YY")
    ap.add_argument("--months", type=float, default=11)
    ap.add_argument("--control-cells", help="למשל H2,I2 - סכומי בסיס מנורמל בקובץ המקור")
    ap.add_argument("--family-overrides", help="CSV עם עמודות sku,family")
    ap.add_argument("--fam-thr-a", type=float, default=0.80)
    ap.add_argument("--fam-thr-b", type=float, default=0.95)
    ap.add_argument("--size-thr-1", type=float, default=0.50)
    ap.add_argument("--size-thr-2", type=float, default=0.85)
    ap.add_argument("--spread-a", type=float, default=0.0)
    ap.add_argument("--spread-b", type=float, default=-0.08)
    ap.add_argument("--spread-c", type=float, default=-0.18)
    ap.add_argument("--size-adj", default="0.05,0,-0.10", help="מקדמי מידה 1,2,3 (זהים לכל הסיווגים)")
    ap.add_argument("--min-threshold", type=float, default=0)
    ap.add_argument("--new-pct-a", type=float, default=0.30)
    ap.add_argument("--new-pct-b", type=float, default=0.50)
    ap.add_argument("--new-pct-c", type=float, default=0.20)
    ap.add_argument("--share-a", type=float, default=0.60)
    ap.add_argument("--share-b", type=float, default=0.30)
    ap.add_argument("--share-c", type=float, default=0.10)
    ap.add_argument("--sheet-suffix", default="", help='סיומת לשמות כל הגיליונות, למשל " SP"')
    ap.add_argument("--out", required=True)
    ap.add_argument("--recalc", default="/mnt/skills/public/xlsx/scripts/recalc.py")
    ap.add_argument("--no-recalc", action="store_true")
    # הרחבות (opt-in; בלי הדגלים הפלט זהה לגרסה הקודמת)
    ap.add_argument("--name-suffix", default="", help='סיומת לכל Named Range, למשל "_BE" (לחוברת מרובת לקוחות)')
    ap.add_argument("--discount", type=float, default=None,
                    help="הנחה ברוטו→נטו (למשל 0.09). מוסיף תא Discount; בסיס ₪ = ₪×(1-הנחה)/חודשים×12")
    ap.add_argument("--user-total-units", type=float, default=None, help="סה\"כ 2027 יח' מהמשתמש (תצוגה + בדיקה)")
    ap.add_argument("--user-total-money", type=float, default=None, help="סה\"כ 2027 ₪ מהמשתמש (תצוגה + בדיקה)")
    ap.add_argument("--show-class-bounds", action="store_true", help="טבלת גבולות הסיווג בש\"ח בגיליון הפרמטרים")
    ap.add_argument("--new-rows", type=int, default=None,
                    help="מספר השורות המוכנות למוצרים חדשים = תקרת N (ברירת מחדל %d)" % NEW_ROWS)
    ap.add_argument("--link-source", action="store_true",
                    help="עמודות D/E בגיליון הבסיס = הפניה לגיליון המקור (רק כשהמקור הוא גיליון באותה חוברת, build(wb=...))")
    return ap


def main():
    ap = make_parser()
    args = ap.parse_args()
    nr = args.new_rows or NEW_ROWS
    if not 0 <= args.n <= nr:
        sys.exit("N חייב להיות בין 0 ל-%d" % nr)
    info = build(args)
    if not args.no_recalc and os.path.exists(args.recalc):
        res = subprocess.run([sys.executable, args.recalc, args.out, "180"],
                             capture_output=True, text=True)
        info["recalc"] = res.stdout.strip()
    print(json.dumps(info, ensure_ascii=False, indent=1))


if __name__ == "__main__":
    main()
