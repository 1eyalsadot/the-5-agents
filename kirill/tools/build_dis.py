#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
build_dis.py - תקציב 2027 למפיצים (DIS), גיליון תקציב לכל מפיץ, שיטת F1.

קלט: חוברת עם גיליון "Dis" (דוח NetSuite: Sale Type = מפיץ, 11 חודשים x 5 עמודות) וגיליון "תקציב DIS"
(A מפיץ, B יחידות 2027, C תקציב 2027 ₪).

החלטות (מהמשתמש, 04/12/26):
  * "301 - Amazon" ו-"115-SuperPharm Online" מושמטים (לא מפיצים).
  * בסיס 2026 = Σ ינואר-נובמבר בפועל (Amount (Net), Quantity), בלי נרמול ובלי x0.91.
  * חדש 2027 = NewPct (5%) מיעד המפיץ (₪ ויח'); קיים = יעד - חדש.
  * N=5 מוצרים חדשים לכל מפיץ, כולם A, חלקים שווים.
  * חלוקת הקיים לפי F1 (build_budget_f1.py): משפחה A/B/C לפי ₪ 2026 של אותו מפיץ (80%/95%), דירוג מידה
    1/2/3 (50%/85%), X למכר <=0, Spread 0/-8%/-18% + Shift בנוסחה סגורה (יח' ו-₪ בנפרד), SizeAdj +5%/0/-10%.

הרצה:
  python3 -I kirill/tools/build_dis.py --source dis.xlsx --out kirill/outputs/DIS.xlsx --calc-date 04/12/26
"""
import argparse
import collections
import datetime as dt
import json
import os
import re
import subprocess
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from build_budget_f1 import (derive_family, style_cell, input_cell, hdr_row, parse_date,  # noqa: E402
                             FONT, F_BASE, F_BOLD, F_TITLE, F_HDR, F_INPUT, F_LINK, F_HELPER, F_NOTE,
                             FILL_HDR, FILL_INPUT, FILL_FAM, FILL_NEWSUM, FILL_TOT, FILL_GRAND, FILL_SECTION,
                             FILL_OK, FILL_BAD, FILL_GREY, BORDER, TOPLINE,
                             NF_UNITS, NF_MONEY, NF_MONEY2, NF_PCT, NF_PCT_INPUT, NF_DATE)

import openpyxl  # noqa: E402
from openpyxl.chart import BarChart, Reference  # noqa: E402
from openpyxl.comments import Comment  # noqa: E402
from openpyxl.formatting.rule import FormulaRule  # noqa: E402
from openpyxl.styles import Alignment, Font, PatternFill  # noqa: E402
from openpyxl.utils import get_column_letter as CL  # noqa: E402
from openpyxl.workbook.defined_name import DefinedName  # noqa: E402
from openpyxl.worksheet.datavalidation import DataValidation  # noqa: E402

RECALC = "/mnt/skills/public/xlsx/scripts/recalc.py"
NF_SHIFT = "+0.00%;-0.00%;0.00%"
NF_U1 = '#,##0.0;(#,##0.0);"-"'
MONTHS = ["ינו'", "פבר'", "מרץ", "אפר'", "מאי", "יוני", "יולי", "אוג'", "ספט'", "אוק'", "נוב'"]
NEW_ROWS = 20

# מיפוי מפורש: שם בגיליון "תקציב DIS" -> Sale Type בדוח "Dis" -> שם גיליון
MAPPING = [
    ("SUPER PHARM POLAND", "202 - Super-Pharm POLAND", "SP POLAND"),
    ("ORTHO- PARTNER AG.", "203 - Ortho- Partner ag SWITZERLAND", "ORTHO PARTNER"),
    ("SANAFLEX ANATOMIC", "204 - Sanaflex Anatomic GREECE", "SANAFLEX"),
    ("HEALTH CARE PROD. GMBH", "205 - Health Care Prod. Gmbh GERMANY", "HEALTH CARE"),
    ("SALUS", "207 - Salus HUNGARY", "SALUS"),
    ("MAX KONNARIS LTD", "216 - Max Konnaris CYPRUS", "MAX KONNARIS"),
    ("ORTOPROFIL PROD. ROMANIA", "209 - Ortoprofil Prod ROMANIA", "ORTOPROFIL"),
    ("OY. EA. AB.", "210 - Oy. Ea. Ab. FINLAND", "OY EA AB"),
    ("SEVEN GEAR", "201- Seven Gear FINLAND oy", "SEVEN GEAR"),
    ("PHARMAG LACHMAIR GES. MBH", "211 - Pharmag Lachmair Ges. Mbh AUSTRIA", "PHARMAG"),
    ("E.F.M.O.", "213 - E.f.m.o. SPAIN", "EFMO"),
    ("ALFRED GERA", "214 - Alfred Gera& Sons Ltd. MALTA", "ALFRED GERA"),
]
EXCLUDED = ["301 - Amazon", "115-SuperPharm Online"]

S_PAR_N, S_IMP_N, S_CHK_N, S_SUM_N = "פרמטרים DIS", "מכירות 2026 DIS", "בדיקות DIS", "סיכום DIS"
S_PAR, S_IMP, S_CHK = "'%s'" % S_PAR_N, "'%s'" % S_IMP_N, "'%s'" % S_CHK_N


def q(sheet):
    return "'%s'" % sheet


# ----------------------------------------------------------------------------- קריאת מקור
def read_source(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb["Dis"]
    hdr = [ws.cell(1, 9 + 5 * m).value for m in range(11)]
    exp = [dt.date(2026, m + 1, 1).strftime("%B %Y") for m in range(11)]
    if hdr != exp or ws.cell(1, 64).value != "Total":
        sys.exit("מבנה גיליון Dis שונה מהצפוי: %s" % hdr)
    for m in range(11):
        sub = [ws.cell(2, 9 + 5 * m + k).value for k in range(3)]
        if sub != ["Sales", "Quantity", "Amount (Net)"]:
            sys.exit("עמודות חודש %d שונות מהצפוי: %s" % (m + 1, sub))
    groups = collections.OrderedDict()
    cur = None
    for r in range(3, ws.max_row + 1):
        a, b = ws.cell(r, 1).value, ws.cell(r, 2).value
        if a is None:
            continue
        if b is None:                      # שורת כותרת קבוצה או שורת SUM
            if a != cur:
                cur = a
                groups[a] = {"hdr": r, "rows": [], "sum_row": None}
            else:
                groups[a]["sum_row"] = r
                groups[a]["ctrl_sales"] = ws.cell(r, 64).value   # BL = Total Sales של הקבוצה
            continue
        if a != cur:
            sys.exit("שורה %d: Sale Type '%s' מחוץ לקבוצה" % (r, a))
        groups[a]["rows"].append(r)
    out = {}
    for g, d in groups.items():
        items = collections.OrderedDict()
        months = [0.0] * 11
        sales = 0.0
        for r in d["rows"]:
            it = ws.cell(r, 6).value
            it = "" if it is None else str(it).strip()
            rec = items.setdefault(it, {"item": it, "name": ws.cell(r, 7).value, "u": 0.0, "m": 0.0})
            for m in range(11):
                s = ws.cell(r, 9 + 5 * m).value or 0
                qn = ws.cell(r, 10 + 5 * m).value or 0
                n = ws.cell(r, 11 + 5 * m).value or 0
                rec["u"] += qn
                rec["m"] += n
                months[m] += n
                sales += s
        out[g] = {"items": list(items.values()), "months": months, "sales": sales,
                  "ctrl_sales": d.get("ctrl_sales"), "sum_row": d["sum_row"], "hdr": d["hdr"],
                  "first": d["rows"][0], "last": d["rows"][-1]}
    tb = wb["תקציב DIS"]
    targets = []
    for r in range(2, tb.max_row + 1):
        nm = tb.cell(r, 1).value
        if nm is None or str(nm).strip() == "":
            continue
        targets.append((str(nm).strip(), float(tb.cell(r, 2).value), float(tb.cell(r, 3).value), r))
    return out, targets


# ----------------------------------------------------------------------------- מודל Python (לאימות בלבד)
def py_model(items, tu, tm, pct, spread, fthr, sthr, sadj):
    ex_u, ex_m = tu * (1 - pct), tm * (1 - pct)
    act = [d for d in items if d["u"] > 0 and d["m"] > 0]
    fam = collections.OrderedDict()
    for d in sorted(act, key=lambda d: -d["m"]):
        fam.setdefault(d["family"], []).append(d)
    tot = sum(d["m"] for d in act)
    order = sorted(fam, key=lambda f: -sum(x["m"] for x in fam[f]))
    cum, cls = 0.0, {}
    for f in order:
        fb = sum(x["m"] for x in fam[f])
        cls[f] = "A" if cum / tot < fthr[0] else ("B" if cum / tot < fthr[1] else "C")
        cum += fb
    nbu = {f: sum(x["u"] for x in fam[f]) for f in fam}
    nbm = {f: sum(x["m"] for x in fam[f]) for f in fam}
    sh_u = (ex_u - sum(nbu[f] * (1 + spread[cls[f]]) for f in fam)) / sum(nbu.values())
    sh_m = (ex_m - sum(nbm[f] * (1 + spread[cls[f]]) for f in fam)) / sum(nbm.values())
    res = {}
    for f in fam:
        rows = fam[f]
        ft = nbm[f]
        c = 0.0
        w = []
        for d in rows:
            rk = 1 if c / ft < sthr[0] else (2 if c / ft < sthr[1] else 3)
            c += d["m"]
            a = sadj["ABC".index(cls[f])][rk - 1]
            w.append((d, d["u"] * (1 + a), d["m"] * (1 + a), cls[f] + str(rk)))
        bu = nbu[f] * (1 + spread[cls[f]] + sh_u)
        bm = nbm[f] * (1 + spread[cls[f]] + sh_m)
        swu, swm = sum(x[1] for x in w), sum(x[2] for x in w)
        for d, wu, wm, lb in w:
            res[d["item"]] = (bu * wu / swu, bm * wm / swm, lb)
    return {"shift_u": sh_u, "shift_m": sh_m, "cls": cls, "sku": res,
            "base_u": sum(d["u"] for d in act), "base_m": tot}


# ----------------------------------------------------------------------------- בנייה
def build(args):
    src, targets = read_source(args.source)
    # ---- מיפוי ובדיקות שלמות
    map_by_budget = {b: (r, s) for b, r, s in MAPPING}
    for nm, *_ in targets:
        if nm not in map_by_budget:
            sys.exit("מפיץ בגיליון 'תקציב DIS' לא ממופה: '%s'" % nm)
    mapped_reports = {r for _, r, _ in MAPPING}
    for g in src:
        if g not in mapped_reports and g not in EXCLUDED:
            sys.exit("Sale Type בדוח לא ממופה ולא מושמט: '%s'" % g)
    for _, r, _ in MAPPING:
        if r not in src:
            sys.exit("Sale Type ממופה לא נמצא בדוח: '%s'" % r)
    for g, d in src.items():
        if d["ctrl_sales"] is None or abs(d["ctrl_sales"] - d["sales"]) > 0.005:
            sys.exit("Σ Sales של '%s' (%s) לא תואם לשורת SUM בדוח (%s)" % (g, d["sales"], d["ctrl_sales"]))
    if len(targets) != len(MAPPING):
        sys.exit("מספר המפיצים בתקציב (%d) שונה מהמיפוי (%d)" % (len(targets), len(MAPPING)))

    D = []   # מפיצים בסדר גיליון התקציב
    for nm, tu, tm, trow in targets:
        rep, sheet = map_by_budget[nm]
        g = src[rep]
        for it in g["items"]:
            it["family"], it["fam_note"] = derive_family(it["item"])
        D.append(dict(name=nm, rep=rep, sheet=sheet, tu=tu, tm=tm, trow=trow, **g))
    user_tot_m = sum(d["tm"] for d in D)
    user_tot_u = sum(d["tu"] for d in D)

    wb = openpyxl.Workbook()
    p = wb.active
    p.title = S_PAR_N
    imp = wb.create_sheet(S_IMP_N)
    dsheets = [wb.create_sheet(d["sheet"]) for d in D]
    ck = wb.create_sheet(S_CHK_N)
    sm = wb.create_sheet(S_SUM_N)
    for w in wb.worksheets:
        w.sheet_view.rightToLeft = True

    NAMES = {}

    # ================================================================ מכירות 2026 DIS (ייבוא רזה)
    rows_imp = []
    for d in D:
        act_m = collections.defaultdict(float)
        for it in d["items"]:
            if it["u"] > 0 and it["m"] > 0:
                act_m[it["family"]] += it["m"]
        d["fam_order"] = sorted({it["family"] for it in d["items"]},
                                key=lambda f: (-act_m.get(f, 0.0), str(f)))
        d["fam_items"] = {f: sorted([it for it in d["items"] if it["family"] == f],
                                    key=lambda it: (-(it["m"] if it["u"] > 0 and it["m"] > 0 else -1e12 + it["m"]),
                                                    it["item"]))
                          for f in d["fam_order"]}
        for f in d["fam_order"]:
            for it in d["fam_items"][f]:
                rows_imp.append((d, it))
    I0 = 5
    I1 = I0 + len(rows_imp) - 1
    imp["A1"] = "מכירות 2026 DIS - ייבוא רזה מדוח NetSuite (גיליון 'Dis'): שורה לכל מפיץ x פריט, Σ ינואר-נובמבר 2026"
    imp["A1"].font = F_TITLE
    imp["A2"] = ("בלי נרמול לשנה ובלי x0.91: ₪ = Σ Amount (Net) של 11 החודשים, יח' = Σ Quantity. "
                 "'301 - Amazon' ו-'115-SuperPharm Online' הושמטו (לא מפיצים - החלטת המשתמש). "
                 "שורות כפולות של אותו פריט (מחירים שונים) סוכמו לשורה אחת. שורות כותרת/SUM של הקבוצות דולגו.")
    imp["A2"].font = F_NOTE
    imp["A3"] = ("פריט עם Σ יח' <= 0 או Σ ₪ <= 0 (החזרות, שורת 'הנחות לקוחות', ₪ זניח בלי כמות) = לא פעיל (0 בעמודה G): "
                 "נשאר כאן לבקרה, ובגיליון המפיץ מקבל X ובסיס 0. משפחה (D) נגזרה מ-ITEM NO כמו ב-F1 - שינוי משפחה "
                 "מחייב הרצה מחדש של build_dis.py (הקיבוץ נבנה בזמן היצירה).")
    imp["A3"].font = F_NOTE
    hdr_row(imp, 4, ["מפיץ (שם בתקציב)", "ITEM NO.", "שם פריט", "משפחה", "יח' ינו'-נוב' 2026",
                     "₪ נטו ינו'-נוב' 2026", "פעיל (יח'>0 וגם ₪>0)", "מפתח (מפיץ|פריט)"], height=42)
    for i, (d, it) in enumerate(rows_imp):
        r = I0 + i
        imp.cell(r, 1, d["name"]).font = F_BASE
        imp.cell(r, 2, it["item"]).font = F_BASE
        imp.cell(r, 3, it["name"]).font = F_BASE
        c = imp.cell(r, 4, it["family"]); c.font = F_BASE
        if it["fam_note"]:
            c.comment = Comment("גזירת משפחה: " + it["fam_note"], "קיריל")
        style_cell(imp.cell(r, 5, round(it["u"], 6)), nf=NF_UNITS)
        style_cell(imp.cell(r, 6, round(it["m"], 6)), nf=NF_MONEY2)
        style_cell(imp.cell(r, 7, f"=IF(AND(E{r}>0,F{r}>0),1,0)"), nf="0",
                   align=Alignment(horizontal="center"))
        style_cell(imp.cell(r, 8, f'=A{r}&"|"&B{r}'), font=F_HELPER)
    imp["A4"].comment = Comment(
        "מקור: %s, גיליון 'Dis'. עמודה A בדוח = Sale Type (ממופה לשם בגיליון 'תקציב DIS' לפי טבלת המפיצים "
        "בגיליון הפרמטרים), F = Item: Name (ITEM NO.), G = Display Name; Quantity/Amount (Net) של ינואר-נובמבר 2026."
        % os.path.basename(args.source), "קיריל")
    for col, w in zip("ABCDEFGH", (24, 16, 34, 12, 13, 15, 10, 30)):
        imp.column_dimensions[col].width = w
    imp.freeze_panes = "C5"
    IMP = lambda col: f"{S_IMP}!${col}${I0}:${col}${I1}"
    IMP_A, IMP_B, IMP_C, IMP_D, IMP_E, IMP_F, IMP_G, IMP_H = (IMP(c) for c in "ABCDEFGH")

    # בלוק חודשי (₪ לכל מפיץ לפי חודש) - לזיהוי מפיצים שהזמינו בחודש-חודשיים
    MC = 10   # J
    imp.cell(3, MC, "₪ נטו לפי חודש (Σ כל שורות המפיץ בדוח, כולל החזרות/הנחות)").font = F_BOLD
    hdr_row(imp, 4, ["מפיץ"] + MONTHS + ["סה\"כ ינו'-נוב'", "חודשים עם מכר > 0", "בקרת שורת SUM בדוח (Sales)"],
            start_col=MC, height=42)
    M0 = I0
    for i, d in enumerate(D):
        r = M0 + i
        imp.cell(r, MC, d["name"]).font = F_BASE
        for m in range(11):
            style_cell(imp.cell(r, MC + 1 + m, round(d["months"][m], 6)), nf=NF_MONEY)
        a, z = CL(MC + 1), CL(MC + 11)
        style_cell(imp.cell(r, MC + 12, f"=SUM({a}{r}:{z}{r})"), font=F_BOLD, nf=NF_MONEY2)
        style_cell(imp.cell(r, MC + 13, f'=COUNTIF({a}{r}:{z}{r},">0")'), nf="0",
                   align=Alignment(horizontal="center"))
        c = imp.cell(r, MC + 14, d["ctrl_sales"])
        style_cell(c, font=F_INPUT, fill=FILL_INPUT, nf=NF_MONEY2)
        c.comment = Comment("ערך שורת ה-SUM של הקבוצה בדוח: גיליון 'Dis', שורה %d, עמודה BL (Total Sales). "
                            "Sales = Amount (Net) בכל שורות הדוח." % d["sum_row"], "קיריל")
        d["mrow"] = r
    M1 = M0 + len(D) - 1
    for i in range(MC, MC + 15):
        imp.column_dimensions[CL(i)].width = 11 if i > MC else 24
    MTOT, MCNT, MCTL = CL(MC + 12), CL(MC + 13), CL(MC + 14)
    MON = lambda col: f"{S_IMP}!${col}${M0}:${col}${M1}"

    # ================================================================ פרמטרים DIS
    p["A1"] = "פרמטרים - תקציב 2027 מפיצים (DIS), שיטת F1: משפחה A/B/C + דירוג מידה + Spread + Shift; חדש = % מהיעד"
    p["A1"].font = F_TITLE
    p["A2"] = ("תאים כחולים על צהוב = קלט. כל השאר נוסחאות. הפרמטרים הגלובליים (Named Ranges) חלים על כל המפיצים; "
               "בטבלת המפיצים אפשר לדרוס % חדש ו-Spread למפיץ בודד (ריק = גלובלי).")
    p["A2"].font = F_NOTE
    p.column_dimensions["A"].width = 30

    def name(nm, ref, sheet=S_PAR):
        a = ":".join("$%s$%s" % re.match(r"([A-Z]+)(\d+)", x).groups() for x in ref.split(":"))
        NAMES[nm] = f"{sheet}!{a}"

    def sec(ws, row, text, ncol=12):
        for col in range(1, ncol + 1):
            ws.cell(row, col).fill = FILL_SECTION
        ws.cell(row, 1, text).font = F_BOLD

    def note(ws, ref, text):
        ws[ref] = text
        ws[ref].font = F_NOTE
        ws[ref].alignment = Alignment(wrap_text=False, vertical="top")

    def calc(ws, ref, fx, nf=None, font=F_BASE, fill=None):
        c = ws[ref]
        c.value = fx
        style_cell(c, font=font, nf=nf, border=BORDER, fill=fill)
        return c

    def okbad(ws, rng, first):
        ws.conditional_formatting.add(rng, FormulaRule(formula=[f"{first}=FALSE"], fill=FILL_BAD,
                                                       font=Font(color="9C0006", bold=True)))
        ws.conditional_formatting.add(rng, FormulaRule(formula=[f"{first}=TRUE"], fill=FILL_OK,
                                                       font=Font(color="006100", bold=True)))

    sec(p, 3, "כללי")
    p["A4"] = "תאריך חישוב"
    input_cell(p, "B4", parse_date(args.calc_date), NF_DATE); name("CalcDate", "B4")
    note(p, "D4", "DD/MM/YY")
    p["A5"] = "% מוצרים חדשים מיעד 2027"
    input_cell(p, "B5", args.new_pct, NF_PCT_INPUT, "מהמשתמש: חדש 2027 = 5% מיעד 2027 של המפיץ (₪ ויח'), קיים = 95%.")
    name("NewPct", "B5")
    note(p, "D5", "חדש = % x יעד המפיץ (₪ ויח'); קיים = יעד - חדש. דריסה למפיץ: עמודה G בטבלת המפיצים.")
    p["A6"] = "סף מינימום ₪ בסיס (0 = כבוי)"
    input_cell(p, "B6", 0, NF_MONEY); name("MinThreshold", "B6")
    note(p, "D6", "פריט שה-₪ שלו מתחת לסף מוצא מהבסיס לתקציב (כמו X); ה-Shift מפצה.")
    p["A7"] = "תקציב DIS מהמשתמש - ₪"
    input_cell(p, "B7", user_tot_m, NF_MONEY, "סה\"כ עמודה C בגיליון 'תקציב DIS' (שורות 2-13) - מהמשתמש.")
    name("User_TotalMoney", "B7")
    p["A8"] = "תקציב DIS מהמשתמש - יח'"
    input_cell(p, "B8", user_tot_u, NF_U1, "סה\"כ עמודה B בגיליון 'תקציב DIS' (שורות 2-13) - מהמשתמש.")
    name("User_TotalUnits", "B8")

    sec(p, 10, "שכבה 1 - סיווג משפחה A/B/C (לפי ₪ 2026 של המשפחה אצל אותו מפיץ) + פער יחסי FamSpread")
    hdr_row(p, 11, ["סיווג משפחה", "FamSpread (נק' %)", "סף מצטבר (Fam_Thr)"], height=32)
    for i, (k, spr, thr) in enumerate((("A", args.spread_a, args.fam_thr_a), ("B", args.spread_b, args.fam_thr_b),
                                       ("C", args.spread_c, None))):
        r = 12 + i
        style_cell(p.cell(r, 1, k), font=F_BOLD, align=Alignment(horizontal="center"), border=BORDER)
        input_cell(p, f"B{r}", spr, NF_PCT_INPUT); name(f"FamSpread_{k}", f"B{r}")
        if thr is None:
            calc(p, f"C{r}", "=1", NF_PCT_INPUT)
        else:
            input_cell(p, f"C{r}", thr, NF_PCT_INPUT)
        name(f"Fam_Thr_{k}", f"C{r}")
    p["A15"] = "ספים תקינים?"
    calc(p, "C15", "=AND(Fam_Thr_A>0,Fam_Thr_A<Fam_Thr_B,Fam_Thr_B<=1)", font=F_BOLD); name("Chk_FamThr", "C15")
    okbad(p, "C15", "C15")
    note(p, "D12", "Spread: רק הפער בין הסיווגים קובע; הרמה נקבעת ע\"י Shift שמחושב לכל מפיץ כך שהקיים = יעד קיים.")
    note(p, "D13", "גידול משפחה = (1+Spread+Shift) x (1+התאמה ידנית) - 1, בנפרד ליח' ול-₪.")
    note(p, "D14", "משפחה A אם הנתח המצטבר *לפניה* < סף A (הגדולה תמיד A), B אם < סף B, אחרת C; בסיס 0 = X.")

    sec(p, 17, "שכבה 2 - דירוג מידה 1/2/3 בתוך המשפחה (לפי ₪ 2026 של הפריט)")
    hdr_row(p, 18, ["דירוג מידה", "סף מצטבר (Size_Thr)"], height=32)
    for i, (k, thr) in enumerate(((1, args.size_thr_1), (2, args.size_thr_2), (3, None))):
        r = 19 + i
        style_cell(p.cell(r, 1, k), font=F_BOLD, align=Alignment(horizontal="center"), border=BORDER)
        if thr is None:
            calc(p, f"B{r}", "=1", NF_PCT_INPUT)
        else:
            input_cell(p, f"B{r}", thr, NF_PCT_INPUT)
        name(f"Size_Thr_{k}", f"B{r}")
    p["A22"] = "ספים תקינים?"
    calc(p, "B22", "=AND(Size_Thr_1>0,Size_Thr_1<Size_Thr_2,Size_Thr_2<=1)", font=F_BOLD); name("Chk_SizeThr", "B22")
    okbad(p, "B22", "B22")
    note(p, "D19", "תווית = אות המשפחה + דירוג (A1..C3). פריט בבסיס 0 = X.")

    sec(p, 24, "מטריצת מקדמי מידה (SizeAdj) - משקל פריט = בסיס x (1+מקדם); מחלק את תקציב המשפחה בלבד")
    hdr_row(p, 25, ["סיווג \\ דירוג", 1, 2, 3], height=24)
    adj = [float(x) for x in args.size_adj.split(",")]
    for i, k in enumerate("ABC"):
        r = 26 + i
        style_cell(p.cell(r, 1, k), font=F_BOLD, align=Alignment(horizontal="center"), border=BORDER)
        for j, col in enumerate("BCD"):
            input_cell(p, f"{col}{r}", adj[j], NF_PCT_INPUT)
    name("SizeAdj_Tbl", "B26:D28"); name("SizeAdj_Keys", "A26:A28")

    # ---- טבלת מפיצים + מיפוי
    sec(p, 30, "טבלת מפיצים (כולל מיפוי שמות: תקציב DIS <-> Sale Type בדוח NetSuite <-> גיליון)", 28)
    PH = 31
    P0 = 32
    P1 = P0 + len(D) - 1
    PT = P1 + 1
    pcols = ["#", "מפיץ (גיליון 'תקציב DIS')", "Sale Type בדוח 'Dis'", "גיליון תקציב",
             "יעד 2027 יח' (קלט)", "יעד 2027 ₪ (קלט)", "% חדש - דריסה (ריק = גלובלי)", "% חדש אפקטיבי",
             "בסיס 2026 יח' (פריטים פעילים)", "בסיס 2026 ₪ (פריטים פעילים)", "חדש 2027 יח'", "חדש 2027 ₪",
             "קיים 2027 יח'", "קיים 2027 ₪", "גידול קיים יח' %", "גידול קיים ₪ %", "N מוצרים חדשים (קלט)",
             "Shift יח'", "Shift ₪", "משפחות A", "משפחות B", "משפחות C",
             "Spread A - דריסה", "Spread B - דריסה", "Spread C - דריסה",
             "מכירות בפועל ₪ (כל השורות, כולל X)", "מכירות בפועל יח' (כל השורות)", "הוצא מהבסיס ₪ (X)"]
    hdr_row(p, PH, pcols, height=58)
    for i, d in enumerate(D):
        r = P0 + i
        d["prow"] = r
        sh = q(d["sheet"])
        style_cell(p.cell(r, 1, i + 1), border=BORDER)
        style_cell(p.cell(r, 2, d["name"]), font=F_BOLD, border=BORDER)
        style_cell(p.cell(r, 3, d["rep"]), border=BORDER)
        c = p.cell(r, 4, d["sheet"]); style_cell(c, border=BORDER)
        c.hyperlink = f"#{sh}!A1"
        input_cell(p, f"E{r}", d["tu"], NF_U1,
                   "מהמשתמש: גיליון 'תקציב DIS', שורה %d, עמודה B (יחידות 2027, שברי - כמו במקור)." % d["trow"])
        input_cell(p, f"F{r}", d["tm"], NF_MONEY,
                   "מהמשתמש: גיליון 'תקציב DIS', שורה %d, עמודה C (תקציב 2027 ₪)." % d["trow"])
        input_cell(p, f"G{r}", None, NF_PCT_INPUT)
        calc(p, f"H{r}", f'=IF(G{r}="",NewPct,G{r})', NF_PCT)
        calc(p, f"I{r}", f"=SUMIFS({IMP_E},{IMP_A},$B{r},{IMP_G},1)", NF_UNITS, F_LINK)
        calc(p, f"J{r}", f"=SUMIFS({IMP_F},{IMP_A},$B{r},{IMP_G},1)", NF_MONEY, F_LINK)
        calc(p, f"K{r}", f"=H{r}*E{r}", NF_U1)
        calc(p, f"L{r}", f"=H{r}*F{r}", NF_MONEY)
        calc(p, f"M{r}", f"=E{r}-K{r}", NF_U1)
        calc(p, f"N{r}", f"=F{r}-L{r}", NF_MONEY)
        calc(p, f"O{r}", f'=IF(I{r}=0,"",M{r}/I{r}-1)', NF_PCT, F_BOLD)
        calc(p, f"P{r}", f'=IF(J{r}=0,"",N{r}/J{r}-1)', NF_PCT, F_BOLD)
        input_cell(p, f"Q{r}", args.n, "0", "מהמשתמש: 5 מוצרים חדשים לכל מפיץ, כולם A, חלקים שווים (1 עד %d)." % NEW_ROWS)
        calc(p, f"R{r}", f"={sh}!$B$14", NF_SHIFT, F_LINK)
        calc(p, f"S{r}", f"={sh}!$C$14", NF_SHIFT, F_LINK)
        calc(p, f"T{r}", f"={sh}!$J$6", "0", F_LINK)
        calc(p, f"U{r}", f"={sh}!$J$7", "0", F_LINK)
        calc(p, f"V{r}", f"={sh}!$J$8", "0", F_LINK)
        for col in "WXY":
            input_cell(p, f"{col}{r}", None, NF_PCT_INPUT)
        calc(p, f"Z{r}", f"=SUMIFS({IMP_F},{IMP_A},$B{r})", NF_MONEY2, F_LINK)
        calc(p, f"AA{r}", f"=SUMIFS({IMP_E},{IMP_A},$B{r})", NF_UNITS, F_LINK)
        calc(p, f"AB{r}", f"=Z{r}-J{r}", NF_MONEY2)
    for col in range(1, len(pcols) + 1):
        c = p.cell(PT, col)
        c.fill = FILL_GRAND
        c.font = F_BOLD
        c.border = BORDER
    p.cell(PT, 2, "סה\"כ 12 מפיצים")
    for col, nf in (("E", NF_U1), ("F", NF_MONEY), ("I", NF_UNITS), ("J", NF_MONEY), ("K", NF_U1), ("L", NF_MONEY),
                    ("M", NF_U1), ("N", NF_MONEY), ("Q", "0"), ("T", "0"), ("U", "0"), ("V", "0"),
                    ("Z", NF_MONEY2), ("AA", NF_UNITS), ("AB", NF_MONEY2)):
        p[f"{col}{PT}"] = f"=SUM({col}{P0}:{col}{P1})"
        p[f"{col}{PT}"].number_format = nf
    p[f"H{PT}"] = f'=IF(F{PT}=0,"",L{PT}/F{PT})'; p[f"H{PT}"].number_format = NF_PCT
    p[f"O{PT}"] = f'=IF(I{PT}=0,"",M{PT}/I{PT}-1)'; p[f"O{PT}"].number_format = NF_PCT
    p[f"P{PT}"] = f'=IF(J{PT}=0,"",N{PT}/J{PT}-1)'; p[f"P{PT}"].number_format = NF_PCT
    dv_n = DataValidation(type="whole", operator="between", formula1="1", formula2=str(NEW_ROWS),
                          showErrorMessage=True, error="N בין 1 ל-%d" % NEW_ROWS)
    p.add_data_validation(dv_n); dv_n.add(f"Q{P0}:Q{P1}")
    for col, w in zip(range(2, len(pcols) + 1),
                      (26, 34, 15, 12, 13, 11, 10, 13, 14, 11, 12, 12, 13, 10, 10, 10, 10, 10, 9, 9, 9,
                       10, 10, 10, 15, 13, 13)):
        p.column_dimensions[CL(col)].width = w
    p.conditional_formatting.add(f"O{P0}:P{P1}", FormulaRule(formula=[f"AND(ISNUMBER(O{P0}),O{P0}<0)"],
                                                             font=Font(color="C00000", bold=True)))
    p.conditional_formatting.add(f"O{P0}:P{P1}", FormulaRule(formula=[f"AND(ISNUMBER(O{P0}),O{P0}>=1)"],
                                                             fill=PatternFill("solid", fgColor="FCE4D6",
                                                                              bgColor="FCE4D6")))
    nr = PT + 2
    for txt in (
        "בסיס 2026 = Σ ינואר-נובמבר 2026 בפועל של פריטים פעילים (יח'>0 וגם ₪>0) - בלי נרמול ל-12 חודשים ובלי x0.91. "
        "לכן הגידול מול הבסיס כולל גם את חודש דצמבר שאין לו נתונים.",
        "'הוצא מהבסיס' = שורות לא פעילות (החזרות נטו, שורת 'הנחות לקוחות' אצל SALUS, ₪ זניח בלי כמות). הן נשארות "
        "במכירות בפועל ובבקרה מול הדוח, אבל לא נכנסות לבסיס החלוקה (כמו X ב-F1).",
        "Shift / ספירת משפחות - מחושבים בגיליון של כל מפיץ (B14/C14, J6:J8) ומוצגים כאן. "
        "שינוי N, % חדש או Spread בשורת מפיץ משפיע רק על הגיליון שלו.",
        "מיפוי: כל 12 השמות בגיליון 'תקציב DIS' מופו ידנית ל-Sale Type בדוח (עמודות B/C). build_dis.py עוצר אם "
        "מפיץ לא ממופה, או אם בדוח יש Sale Type שלא ממופה ולא ברשימת המושמטים (Amazon, SuperPharm Online).",
    ):
        note(p, f"A{nr}", txt); nr += 1
    nr += 1
    p[f"A{nr}"] = "מקרא:"; p[f"A{nr}"].font = F_BOLD
    input_cell(p, f"B{nr}", "קלט")
    style_cell(p.cell(nr, 3, "נוסחה"), border=BORDER)
    style_cell(p.cell(nr, 4, "קישור לגיליון אחר"), font=F_LINK, border=BORDER)
    p.freeze_panes = "C32"

    # ================================================================ גיליונות מפיצים
    COLS = dict(item=1, name=2, fam=3, cls=4, fgu=5, fgm=6, rank=7, lbl=8, cum=9, x=10, madj=11, spr=12,
                bu=13, bm=14, adj=15, nbu=16, nbm=17, wu=18, wm=19, tu=20, tm=21, gu=22, gm=23, p26=24, p27=25,
                typ=26, src=27, fbu=28, fbm=29, ru=30, rm=31)
    L = {k: CL(v) for k, v in COLS.items()}
    LASTVIS = COLS["p27"]
    HEAD = ["ITEM NO.", "שם פריט", "משפחה", "סיווג משפחה", "גידול משפחה יח' %", "גידול משפחה ₪ %",
            "דירוג מידה", "תווית", "נתח מצטבר לפני", "דגל הוצאה (X)", "התאמת משפחה ידנית %", "Spread",
            "בסיס 2026 יח'", "בסיס 2026 ₪", "מקדם מידה", "בסיס לתקציב יח'", "בסיס לתקציב ₪", "משקל יח'",
            "משקל ₪", "תקציב 2027 יח' (קיים)", "תקציב 2027 ₪ (קיים)", "גידול יח' %", "גידול ₪ %",
            "מחיר ממוצע 2026", "מחיר ממוצע 2027", "סוג שורה (עזר)", "שורת מקור (עזר)",
            "תקציב משפחה יח' (עזר)", "תקציב משפחה ₪ (עזר)", "מכירות בפועל יח' (כולל X)",
            "מכירות בפועל ₪ (כולל X)"]
    T_HDR = 18
    for d, t in zip(D, dsheets):
        pr = d["prow"]
        PP = lambda col: f"{S_PAR}!${col}${pr}"
        r = T_HDR + 1
        plan = []
        fam_rows = {}
        for f in d["fam_order"]:
            fr = r; r += 1
            a = r
            for it in d["fam_items"][f]:
                plan.append(("sku", it, r, fr)); r += 1
            z = r - 1
            fam_rows[f] = (fr, a, z)
            plan.append(("fam", f, fr, fr))
        SK0, SK1 = T_HDR + 1, r - 1
        NEW_HDR = r + 1
        NEW0 = NEW_HDR + 1
        NEW1 = NEW0 + NEW_ROWS - 1
        TOT_EX, TOT_NEW, TOT_ALL, TOT_G = NEW1 + 2, NEW1 + 3, NEW1 + 4, NEW1 + 5
        d.update(SK0=SK0, SK1=SK1, NEW0=NEW0, NEW1=NEW1, TOT_EX=TOT_EX, TOT_NEW=TOT_NEW, TOT_ALL=TOT_ALL)
        R = lambda k: f"${L[k]}${SK0}:${L[k]}${SK1}"
        TYP, NBM, NBU, MADJ, SPR = R("typ"), R("nbm"), R("nbu"), R("madj"), R("spr")

        t["A1"] = f'="תקציב 2027 - "&$B$4&" (F1: משפחה A/B/C + Spread + Shift; חדש = "&TEXT($B$7,"0%")&" מהיעד)"'
        t["A1"].font = F_TITLE
        t["A2"] = "תאריך חישוב:"; t["A2"].font = F_BOLD
        t["B2"] = "=CalcDate"; style_cell(t["B2"], font=F_LINK, nf=NF_DATE, align=Alignment(horizontal="right"))
        t["D2"] = ('="Shift: יח\' "&TEXT($B$14,"+0.00%;-0.00%;0.00%")&"  |  ₪ "&TEXT($C$14,"+0.00%;-0.00%;0.00%")'
                   '&"   |   בסיס 2026 = Σ ינו\'-נוב\' בפועל, בלי נרמול"')
        t["D2"].font = F_BOLD
        t["A3"] = ("שורות כחולות = משפחה (סיווג, גידול יח'/₪, בסיס, תקציב); מתחתיהן המידות (קיפול עם כפתורי ה-outline). "
                   "תקציב פריט = תקציב משפחה x משקל / Σ משקלים. קלט כאן: X להוצאת פריט, התאמת משפחה ידנית %%, "
                   "שם משפחה למוצרים חדשים. יעדים, N ודריסות - בשורה %d בגיליון '%s'." % (pr, S_PAR_N))
        t["A3"].font = F_NOTE
        t["A4"] = "מפיץ:"; t["A4"].font = F_BOLD
        t["B4"] = f"={PP('B')}"; t["B4"].font = Font(name=FONT, size=12, bold=True, color="008000")
        t["D4"] = f'="Sale Type בדוח: "&{PP("C")}'; t["D4"].font = F_NOTE

        hdr_row(t, 5, ["מדד", "יח'", "₪"], height=30)
        blk = [
            (6, "יעד 2027", f"={PP('E')}", f"={PP('F')}", NF_U1, NF_MONEY, F_LINK),
            (7, "% חדש (אפקטיבי)", f"={PP('H')}", f"={PP('H')}", NF_PCT, NF_PCT, F_LINK),
            (8, "יעד חדש 2027", f"={PP('K')}", f"={PP('L')}", NF_U1, NF_MONEY, F_LINK),
            (9, "יעד קיים 2027", f"={PP('M')}", f"={PP('N')}", NF_U1, NF_MONEY, F_LINK),
            (10, "בסיס 2026 (פריטים פעילים)", f'=SUMIF({TYP},"SKU",{R("bu")})', f'=SUMIF({TYP},"SKU",{R("bm")})',
             NF_UNITS, NF_MONEY, F_BASE),
            (11, "גידול קיים % מול 2026", '=IF(B10=0,"",B9/B10-1)', '=IF(C10=0,"",C9/C10-1)', NF_PCT, NF_PCT, F_BOLD),
            (12, "Σ בסיס לתקציב x (1+התאמה)", f'=SUMPRODUCT(({TYP}="FAM")*{NBU}*(1+{MADJ}))',
             f'=SUMPRODUCT(({TYP}="FAM")*{NBM}*(1+{MADJ}))', NF_UNITS, NF_MONEY, F_BASE),
            (13, "Σ בסיס לתקציב x (1+Spread) x (1+התאמה)", f'=SUMPRODUCT(({TYP}="FAM")*{NBU}*(1+{SPR})*(1+{MADJ}))',
             f'=SUMPRODUCT(({TYP}="FAM")*{NBM}*(1+{SPR})*(1+{MADJ}))', NF_UNITS, NF_MONEY, F_BASE),
            (14, "Shift = (יעד קיים - שורה 13) / שורה 12", "=IF(B12=0,0,(B9-B13)/B12)", "=IF(C12=0,0,(C9-C13)/C12)",
             NF_SHIFT, NF_SHIFT, F_BOLD),
            (15, "N מוצרים חדשים", f"={PP('Q')}", None, "0", None, F_LINK),
            (16, "תקציב למוצר חדש (A, חלקים שווים)", '=IF(B15=0,"",B8/B15)', '=IF(B15=0,"",C8/B15)',
             NF_U1, NF_MONEY, F_BOLD),
        ]
        for rr, lbl, fu, fmn, nfu, nfm, fnt in blk:
            style_cell(t.cell(rr, 1, lbl), font=F_BASE, border=BORDER)
            style_cell(t.cell(rr, 2, fu), font=fnt, nf=nfu, border=BORDER)
            if fmn is not None:
                style_cell(t.cell(rr, 3, fmn), font=fnt, nf=nfm, border=BORDER)
        for col in "ABC":
            t[f"{col}14"].fill = FILL_NEWSUM
            t[f"{col}11"].fill = FILL_TOT
        # טבלת סיווגים
        hdr_row(t, 5, ["סיווג", "Spread (אפקטיבי)", "גידול יח' (Spread+Shift)", "גידול ₪ (Spread+Shift)", "",
                       "משפחות", "בסיס 2026 ₪", "תקציב קיים ₪", "גידול ממומש ₪ (התאמה 0)"], start_col=5, height=42)
        for i, k in enumerate("ABC"):
            rr = 6 + i
            ov = {"A": "W", "B": "X", "C": "Y"}[k]
            style_cell(t.cell(rr, 5, k), font=F_BOLD, align=Alignment(horizontal="center"), border=BORDER)
            style_cell(t.cell(rr, 6, f'=IF({PP(ov)}="",FamSpread_{k},{PP(ov)})'), font=F_LINK, nf=NF_PCT_INPUT,
                       border=BORDER)
            style_cell(t.cell(rr, 7, f"=F{rr}+$B$14"), font=F_BOLD, nf=NF_SHIFT, border=BORDER)
            style_cell(t.cell(rr, 8, f"=F{rr}+$C$14"), font=F_BOLD, nf=NF_SHIFT, border=BORDER)
            style_cell(t.cell(rr, 10, f'=COUNTIFS({TYP},"FAM",{R("cls")},"{k}")'), nf="0", border=BORDER)
            style_cell(t.cell(rr, 11, f'=SUMIFS({R("bm")},{TYP},"FAM",{R("cls")},"{k}")'), nf=NF_MONEY, border=BORDER)
            style_cell(t.cell(rr, 12, f'=SUMIFS({R("tm")},{TYP},"FAM",{R("cls")},"{k}")'), nf=NF_MONEY, border=BORDER)
            style_cell(t.cell(rr, 13, (f'=IF(SUMIFS({NBM},{TYP},"FAM",{R("cls")},"{k}",{MADJ},0)=0,"",'
                                       f'SUMIFS({R("tm")},{TYP},"FAM",{R("cls")},"{k}",{MADJ},0)/'
                                       f'SUMIFS({NBM},{TYP},"FAM",{R("cls")},"{k}",{MADJ},0)-1)')),
                       nf=NF_SHIFT, border=BORDER)
            style_cell(t.cell(rr, 9, None), border=BORDER)
        style_cell(t.cell(9, 5, "X"), font=F_BOLD, align=Alignment(horizontal="center"), border=BORDER)
        style_cell(t.cell(9, 6, "בלי מכר 2026"), font=F_NOTE, border=BORDER)
        style_cell(t.cell(9, 10, f'=COUNTIFS({TYP},"FAM",{R("cls")},"X")'), nf="0", border=BORDER)
        style_cell(t.cell(10, 5, "סה\"כ"), font=F_BOLD, fill=FILL_TOT, border=BORDER)
        for col, fx, nf in ((10, "=SUM(J6:J9)", "0"), (11, "=SUM(K6:K8)", NF_MONEY), (12, "=SUM(L6:L8)", NF_MONEY)):
            style_cell(t.cell(10, col, fx), font=F_BOLD, nf=nf, fill=FILL_TOT, border=BORDER)
        style_cell(t.cell(10, 13, '=IF(K10=0,"",L10/K10-1)'), font=F_BOLD, nf=NF_SHIFT, fill=FILL_TOT, border=BORDER)
        t["E11"] = "משפחות עם גידול < -100% (תקציב שלילי):"; t["E11"].font = F_BOLD
        style_cell(t["J11"], border=BORDER, font=F_BOLD, nf="0")
        t["J11"] = f'=COUNTIFS({TYP},"FAM",{R("fgu")},"<-1")+COUNTIFS({TYP},"FAM",{R("fgm")},"<-1")'
        t["E12"] = ("ספי סיווג ומקדמי מידה - גלובליים בגיליון הפרמטרים. Spread למפיץ: דריסה בטבלת המפיצים (ריק = גלובלי).")
        t["E12"].font = F_NOTE
        t.conditional_formatting.add("J11", FormulaRule(formula=["J11>0"], fill=FILL_BAD))
        t.conditional_formatting.add("J11", FormulaRule(formula=["J11=0"], fill=FILL_OK))

        hdr_row(t, T_HDR, HEAD, height=54)

        def put(rr, key, value, nf=None, font=F_BASE, center=False):
            c = t.cell(rr, COLS[key], value)
            c.font = font
            if nf:
                c.number_format = nf
            if center:
                c.alignment = Alignment(horizontal="center")
            return c

        for kind, payload, rr, fr in plan:
            if kind == "sku":
                it = payload
                _, a, z = fam_rows[it["family"]]
                put(rr, "item", it["item"])
                put(rr, "src", f'=MATCH($B$4&"|"&A{rr},{IMP_H},0)', font=F_HELPER)
                src = f"${L['src']}{rr}"
                put(rr, "name", f"=INDEX({IMP_C},{src})", font=F_LINK)
                put(rr, "fam", f"=INDEX({IMP_D},{src})", font=F_LINK)
                put(rr, "ru", f"=INDEX({IMP_E},{src})", NF_UNITS, F_LINK)
                put(rr, "rm", f"=INDEX({IMP_F},{src})", NF_MONEY2, F_LINK)
                ru, rm = f"{L['ru']}{rr}", f"{L['rm']}{rr}"
                put(rr, "bu", f"=IF(AND({ru}>0,{rm}>0),{ru},0)", NF_UNITS)
                put(rr, "bm", f"=IF(AND({ru}>0,{rm}>0),{rm},0)", NF_MONEY)
                put(rr, "cls", f"=${L['cls']}${fr}", center=True)
                bm = f"{L['bm']}{rr}"
                cb = f"${L['bm']}${a}:${L['bm']}${z}"
                put(rr, "cum", (f'=IF(OR({bm}<=0,${L["bm"]}${fr}<=0),"",(SUMPRODUCT(({cb}>{bm})*{cb})'
                                f'+SUMPRODUCT(({cb}={bm})*(ROW({cb})<{rr})*{cb}))/${L["bm"]}${fr})'), NF_PCT)
                cum = f"{L['cum']}{rr}"
                put(rr, "rank", f'=IF(OR({bm}<=0,{cum}=""),"X",IF({cum}<Size_Thr_1,1,IF({cum}<Size_Thr_2,2,3)))',
                    "0", center=True)
                cls, rank, lbl = f"{L['cls']}{rr}", f"{L['rank']}{rr}", f"{L['lbl']}{rr}"
                put(rr, "lbl", f'=IF(OR({cls}="X",{rank}="X"),"X",{cls}&{rank})', font=F_BOLD, center=True)
                c = put(rr, "x", None)
                style_cell(c, font=F_INPUT, fill=FILL_INPUT, align=Alignment(horizontal="center"))
                put(rr, "adj", f'=IF({lbl}="X",0,INDEX(SizeAdj_Tbl,MATCH({cls},SizeAdj_Keys,0),{rank}))', NF_PCT)
                excl = f'OR({bm}<=0,UPPER(TRIM({L["x"]}{rr}))="X",{bm}<MinThreshold)'
                put(rr, "nbu", f"=IF({excl},0,{L['bu']}{rr})", NF_UNITS)
                put(rr, "nbm", f"=IF({excl},0,{bm})", NF_MONEY)
                put(rr, "wu", f"={L['nbu']}{rr}*(1+{L['adj']}{rr})", NF_UNITS)
                put(rr, "wm", f"={L['nbm']}{rr}*(1+{L['adj']}{rr})", NF_MONEY)
                put(rr, "tu", f"=IF(${L['wu']}${fr}=0,0,${L['fbu']}${fr}*{L['wu']}{rr}/${L['wu']}${fr})", NF_UNITS)
                put(rr, "tm", f"=IF(${L['wm']}${fr}=0,0,${L['fbm']}${fr}*{L['wm']}{rr}/${L['wm']}${fr})", NF_MONEY)
                put(rr, "typ", "SKU", font=F_HELPER)
                t.row_dimensions[rr].outlineLevel = 1
            else:
                f = payload
                _, a, z = fam_rows[f]
                for col in range(1, LASTVIS + 1):
                    t.cell(rr, col).fill = FILL_FAM
                    t.cell(rr, col).font = F_BOLD
                put(rr, "item", f, font=F_BOLD)
                put(rr, "name", f'="משפחה "&C{rr}&" - "&COUNTIF({L["bm"]}{a}:{L["bm"]}{z},">0")&" פעילים / {z - a + 1}"',
                    font=F_BOLD)
                put(rr, "fam", f, font=F_BOLD)
                bm = f"{L['bm']}{rr}"
                put(rr, "cum", (f'=IF(OR({bm}<=0,$C$10<=0),"",SUMPRODUCT(({TYP}="FAM")*((({R("bm")}>{bm})'
                                f'+({R("bm")}={bm})*(ROW({R("bm")})<{rr}))>0)*{R("bm")})/$C$10)'), NF_PCT, F_BOLD)
                cum = f"{L['cum']}{rr}"
                put(rr, "cls", f'=IF(OR({bm}<=0,{cum}=""),"X",IF({cum}<Fam_Thr_A,"A",IF({cum}<Fam_Thr_B,"B","C")))',
                    font=F_BOLD, center=True)
                cls = f"{L['cls']}{rr}"
                put(rr, "lbl", f'=IF({cls}="X","X","משפחה "&{cls})', font=F_BOLD, center=True)
                c = put(rr, "madj", 0, NF_PCT_INPUT)
                style_cell(c, font=F_INPUT, fill=FILL_INPUT)
                put(rr, "spr", f'=IF({cls}="X",0,IF({cls}="A",$F$6,IF({cls}="B",$F$7,$F$8)))', NF_PCT, F_BOLD)
                spr, madj = f"{L['spr']}{rr}", f"{L['madj']}{rr}"
                put(rr, "fgu", f'=IF({cls}="X","",(1+{spr}+$B$14)*(1+{madj})-1)', NF_PCT, F_BOLD)
                put(rr, "fgm", f'=IF({cls}="X","",(1+{spr}+$C$14)*(1+{madj})-1)', NF_PCT, F_BOLD)
                for key, nf in (("bu", NF_UNITS), ("bm", NF_MONEY), ("nbu", NF_UNITS), ("nbm", NF_MONEY),
                                ("wu", NF_UNITS), ("wm", NF_MONEY), ("tu", NF_UNITS), ("tm", NF_MONEY),
                                ("ru", NF_UNITS), ("rm", NF_MONEY2)):
                    put(rr, key, f"=SUBTOTAL(9,{L[key]}{a}:{L[key]}{z})", nf, F_BOLD)
                put(rr, "fbu", f'=IF({cls}="X",0,{L["nbu"]}{rr}*(1+{L["fgu"]}{rr}))', NF_UNITS, F_HELPER)
                put(rr, "fbm", f'=IF({cls}="X",0,{L["nbm"]}{rr}*(1+{L["fgm"]}{rr}))', NF_MONEY, F_HELPER)
                put(rr, "typ", "FAM", font=F_HELPER)
            put(rr, "gu", f'=IF({L["bu"]}{rr}=0,"",{L["tu"]}{rr}/{L["bu"]}{rr}-1)', NF_PCT)
            put(rr, "gm", f'=IF({L["bm"]}{rr}=0,"",{L["tm"]}{rr}/{L["bm"]}{rr}-1)', NF_PCT)
            put(rr, "p26", f'=IF({L["bu"]}{rr}=0,"",{L["bm"]}{rr}/{L["bu"]}{rr})', NF_MONEY2)
            put(rr, "p27", f'=IF({L["tu"]}{rr}=0,"",{L["tm"]}{rr}/{L["tu"]}{rr})', NF_MONEY2)
            if kind == "fam":
                for key in ("gu", "gm", "p26", "p27"):
                    t.cell(rr, COLS[key]).font = F_BOLD
        dv_x = DataValidation(type="list", formula1='"X"', allow_blank=True)
        t.add_data_validation(dv_x); dv_x.add(f"{L['x']}{SK0}:{L['x']}{SK1}")
        t.conditional_formatting.add(f"{L['cls']}{SK0}:{L['cls']}{SK1}",
                                     FormulaRule(formula=[f'AND(${L["typ"]}{SK0}="FAM",{L["cls"]}{SK0}="A")'],
                                                 fill=FILL_OK))
        t.conditional_formatting.add(f"{L['cls']}{SK0}:{L['cls']}{SK1}",
                                     FormulaRule(formula=[f'AND(${L["typ"]}{SK0}="FAM",{L["cls"]}{SK0}="C")'],
                                                 fill=FILL_BAD))
        t.conditional_formatting.add(f"{L['lbl']}{SK0}:{L['lbl']}{SK1}",
                                     FormulaRule(formula=[f'{L["lbl"]}{SK0}="X"'], font=Font(color="C00000", bold=True)))

        # ---- מוצרים חדשים
        hdr_new = {"item": "#", "name": "מוצר חדש", "fam": "שם משפחה (להשלמה)", "cls": "סיווג",
                   "tu": "תקציב 2027 יח' (חדש)", "tm": "תקציב 2027 ₪ (חדש)", "p27": "מחיר ממוצע 2027"}
        for col in range(1, LASTVIS + 1):
            c = t.cell(NEW_HDR, col, None)
            style_cell(c, font=F_HDR, fill=FILL_HDR, align=Alignment(horizontal="center", vertical="center",
                                                                     wrap_text=True))
        for k, v in hdr_new.items():
            t.cell(NEW_HDR, COLS[k], v)
        t.cell(NEW_HDR, COLS["lbl"], '="N = "&$B$15&" | כולם A | חלקים שווים"')
        t.row_dimensions[NEW_HDR].height = 30
        for k in range(1, NEW_ROWS + 1):
            rr = NEW0 + k - 1
            put(rr, "item", k)
            put(rr, "name", f'=IF(A{rr}<=$B$15,"מוצר חדש #"&A{rr},"")')
            c = put(rr, "fam", f'=IF(A{rr}<=$B$15,"שם משפחה (להשלמה)","")')
            style_cell(c, font=F_INPUT, fill=FILL_INPUT)
            put(rr, "cls", f'=IF(A{rr}<=$B$15,"A","")', center=True)
            put(rr, "tu", f'=IF(A{rr}<=$B$15,$B$8/$B$15,"")', NF_U1)
            put(rr, "tm", f'=IF(A{rr}<=$B$15,$C$8/$B$15,"")', NF_MONEY)
            put(rr, "p27", f'=IF(N({L["tu"]}{rr})=0,"",{L["tm"]}{rr}/{L["tu"]}{rr})', NF_MONEY2)
            put(rr, "typ", "NEW", font=F_HELPER)
            t.row_dimensions[rr].outlineLevel = 1
        t.conditional_formatting.add(f"A{NEW0}:{CL(LASTVIS)}{NEW1}",
                                     FormulaRule(formula=[f"$A{NEW0}>$B$15"], font=Font(color="BFBFBF"),
                                                 fill=PatternFill("solid", fgColor="F2F2F2", bgColor="F2F2F2")))
        t.cell(NEW_HDR, COLS["fam"]).comment = Comment(
            "קלט: שם המשפחה של המוצר החדש (להשלמה). כל מוצר חדש = שורה אחת ברמת משפחה, סיווג A, "
            "חלק שווה (1/N) מיעד החדש של המפיץ.", "קיריל")

        # ---- סה"כים
        def trow(rr, label, fill, font):
            for col in range(1, LASTVIS + 1):
                t.cell(rr, col).fill = fill
                t.cell(rr, col).font = font
            put(rr, "name", label, font=font)

        trow(TOT_EX, "סה\"כ מוצרים קיימים", FILL_TOT, F_BOLD)
        for key, nf in (("bu", NF_UNITS), ("bm", NF_MONEY), ("nbu", NF_UNITS), ("nbm", NF_MONEY),
                        ("tu", NF_UNITS), ("tm", NF_MONEY)):
            put(TOT_EX, key, f"=SUBTOTAL(9,{L[key]}{SK0}:{L[key]}{SK1})", nf, F_BOLD)
        trow(TOT_NEW, "סה\"כ מוצרים חדשים", FILL_TOT, F_BOLD)
        for key, nf in (("tu", NF_U1), ("tm", NF_MONEY)):
            put(TOT_NEW, key, f"=SUM({L[key]}{NEW0}:{L[key]}{NEW1})", nf, F_BOLD)
        F11 = Font(name=FONT, size=11, bold=True)
        trow(TOT_ALL, "סה\"כ 2027", FILL_GRAND, F11)
        for key, nf in (("bu", NF_UNITS), ("bm", NF_MONEY)):
            put(TOT_ALL, key, f"={L[key]}{TOT_EX}", nf, F11)
        for key, nf in (("tu", NF_UNITS), ("tm", NF_MONEY)):
            put(TOT_ALL, key, f"={L[key]}{TOT_EX}+{L[key]}{TOT_NEW}", nf, F11)
        for rr in (TOT_EX, TOT_ALL):
            fnt = F11 if rr == TOT_ALL else F_BOLD
            put(rr, "gu", f'=IF({L["bu"]}{rr}=0,"",{L["tu"]}{rr}/{L["bu"]}{rr}-1)', NF_PCT, fnt)
            put(rr, "gm", f'=IF({L["bm"]}{rr}=0,"",{L["tm"]}{rr}/{L["bm"]}{rr}-1)', NF_PCT, fnt)
            put(rr, "p26", f'=IF({L["bu"]}{rr}=0,"",{L["bm"]}{rr}/{L["bu"]}{rr})', NF_MONEY2, fnt)
            put(rr, "p27", f'=IF({L["tu"]}{rr}=0,"",{L["tm"]}{rr}/{L["tu"]}{rr})', NF_MONEY2, fnt)
        put(TOT_NEW, "p27", f'=IF({L["tu"]}{TOT_NEW}=0,"",{L["tm"]}{TOT_NEW}/{L["tu"]}{TOT_NEW})', NF_MONEY2, F_BOLD)
        trow(TOT_G, "גידול 2027 מול בסיס 2026", FILL_TOT, F_BOLD)
        put(TOT_G, "tu", f'=IF({L["bu"]}{TOT_ALL}=0,"",{L["tu"]}{TOT_ALL}/{L["bu"]}{TOT_ALL}-1)', NF_PCT, F_BOLD)
        put(TOT_G, "tm", f'=IF({L["bm"]}{TOT_ALL}=0,"",{L["tm"]}{TOT_ALL}/{L["bm"]}{TOT_ALL}-1)', NF_PCT, F_BOLD)
        for col in range(1, LASTVIS + 1):
            t.cell(TOT_EX, col).border = TOPLINE
        widths = (13, 30, 11, 9, 10, 10, 8, 9, 10, 8, 10, 9, 11, 12, 8, 11, 12, 11, 12, 12, 13, 9, 9, 10, 10,
                  8, 8, 12, 13, 12, 13)
        for i, w in enumerate(widths):
            t.column_dimensions[CL(i + 1)].width = w
        t.column_dimensions["A"].width = 30   # עמודה A מכילה גם את תוויות בלוק הפרמטרים
        t.freeze_panes = f"D{T_HDR + 1}"
        t.sheet_properties.outlinePr.summaryBelow = False

    # ================================================================ בדיקות DIS
    ck["A1"] = "בדיקות DIS - לכל מפיץ ולכלל המפיצים (סבולת 0.01 יח' / ₪)"
    ck["A1"].font = F_TITLE
    ck["A2"] = "כל התאים בעמודות 'תקין?' צריכים להיות TRUE. ירוק = TRUE, אדום = FALSE."
    ck["A2"].font = F_NOTE
    chead = ["מפיץ", "Σ קיים יח'", "יעד קיים יח'", "תקין?", "Σ קיים ₪", "יעד קיים ₪", "תקין?",
             "Σ חדש יח'", "% x יעד יח'", "תקין?", "Σ חדש ₪", "% x יעד ₪", "תקין?",
             "Σ בסיס ₪ בגיליון", "Σ מכירות פעילות ₪ (ייבוא)", "תקין?", "Σ בסיס יח' בגיליון",
             "Σ מכירות פעילות יח' (ייבוא)", "תקין?", "Σ מכירות ₪ כל השורות (ייבוא)", "שורת SUM בדוח (Sales)",
             "תקין?", "גידול משפחה < -100%", "תקין?", "סה\"כ 2027 ₪ בגיליון", "יעד 2027 ₪", "תקין?",
             "Σ חודשי = Σ פריטים?", "כל הבדיקות"]
    hdr_row(ck, 4, chead, height=58)
    C0 = 5
    TOL = 0.01
    okcols = []
    for i, d in enumerate(D):
        rr = C0 + i
        sh = q(d["sheet"])
        pr = d["prow"]
        TY = f"{sh}!${L['typ']}${d['SK0']}:${L['typ']}${d['NEW1']}"
        RG = lambda k: f"{sh}!${L[k]}${d['SK0']}:${L[k]}${d['NEW1']}"
        ck.cell(rr, 1, f"={S_PAR}!$B${pr}").font = F_LINK
        vals = [
            (2, f'=SUMIF({TY},"SKU",{RG("tu")})', NF_UNITS), (3, f"={S_PAR}!$M${pr}", NF_UNITS),
            (5, f'=SUMIF({TY},"SKU",{RG("tm")})', NF_MONEY2), (6, f"={S_PAR}!$N${pr}", NF_MONEY2),
            (8, f'=SUMIF({TY},"NEW",{RG("tu")})', NF_U1), (9, f"={S_PAR}!$H${pr}*{S_PAR}!$E${pr}", NF_U1),
            (11, f'=SUMIF({TY},"NEW",{RG("tm")})', NF_MONEY2), (12, f"={S_PAR}!$H${pr}*{S_PAR}!$F${pr}", NF_MONEY2),
            (14, f'=SUMIF({TY},"SKU",{RG("bm")})', NF_MONEY2), (15, f"=SUMIFS({IMP_F},{IMP_A},A{rr},{IMP_G},1)", NF_MONEY2),
            (17, f'=SUMIF({TY},"SKU",{RG("bu")})', NF_UNITS), (18, f"=SUMIFS({IMP_E},{IMP_A},A{rr},{IMP_G},1)", NF_UNITS),
            (20, f"=SUMIFS({IMP_F},{IMP_A},A{rr})", NF_MONEY2), (21, f"={S_IMP}!${MCTL}${d['mrow']}", NF_MONEY2),
            (23, f"={sh}!$J$11", "0"),
            (25, f"={sh}!${L['tm']}${d['TOT_ALL']}", NF_MONEY2), (26, f"={S_PAR}!$F${pr}", NF_MONEY2),
        ]
        for col, fx, nf in vals:
            style_cell(ck.cell(rr, col, fx), nf=nf)
        for okc, a_, b_ in ((4, "B", "C"), (7, "E", "F"), (10, "H", "I"), (13, "K", "L"), (16, "N", "O"),
                            (19, "Q", "R"), (22, "T", "U"), (27, "Y", "Z")):
            ck.cell(rr, okc, f"=ABS({a_}{rr}-{b_}{rr})<{TOL}")
        ck.cell(rr, 24, f"=W{rr}=0")
        ck.cell(rr, 28, f"=ABS({S_IMP}!${MTOT}${d['mrow']}-T{rr})<{TOL}")
        ck.cell(rr, 29, f"=AND(D{rr},G{rr},J{rr},M{rr},P{rr},S{rr},V{rr},X{rr},AA{rr},AB{rr})")
        for okc in (4, 7, 10, 13, 16, 19, 22, 24, 27, 28, 29):
            ck.cell(rr, okc).font = F_BOLD
            ck.cell(rr, okc).alignment = Alignment(horizontal="center")
    C1 = C0 + len(D) - 1
    for col in ("D", "G", "J", "M", "P", "S", "V", "X", "AA", "AB", "AC"):
        okbad(ck, f"{col}{C0}:{col}{C1}", f"{col}{C0}")
    ck.column_dimensions["A"].width = 28
    for col in range(2, len(chead) + 1):
        ck.column_dimensions[CL(col)].width = 8 if chead[col - 1] == "תקין?" else 13
    ck.freeze_panes = "B5"

    G0 = C1 + 3
    hdr_row(ck, G0 - 1, ["בדיקה כללית", "בפועל", "צפוי", "תקין?"], height=24)
    gchecks = [
        ("Σ יעד 2027 ₪ על כל המפיצים = תקציב DIS מהמשתמש (3,444,000)", f"={S_PAR}!$F${PT}", "=User_TotalMoney",
         NF_MONEY2, "eq"),
        ("Σ סה\"כ 2027 ₪ בגיליונות המפיצים = תקציב DIS מהמשתמש", f"=SUM(Y{C0}:Y{C1})", "=User_TotalMoney",
         NF_MONEY2, "eq"),
        ("Σ יעד 2027 יח' על כל המפיצים = יח' DIS מהמשתמש", f"={S_PAR}!$E${PT}", "=User_TotalUnits", NF_U1, "eq"),
        ("Σ קיים + Σ חדש ₪ (כל הגיליונות) = תקציב DIS", f"=SUM(E{C0}:E{C1})+SUM(K{C0}:K{C1})", "=User_TotalMoney",
         NF_MONEY2, "eq"),
        ("Σ חדש ₪ = % חדש x תקציב DIS (כשאין דריסות)", f"=SUM(K{C0}:K{C1})",
         f"=SUMPRODUCT({S_PAR}!$H${P0}:$H${P1},{S_PAR}!$F${P0}:$F${P1})", NF_MONEY2, "eq"),
        ("מספר מפיצים בטבלה = 12 (כולם ממופים)", f"=COUNTA({S_PAR}!$C${P0}:$C${P1})", "12", "0", "eq"),
        ("Amazon / SuperPharm Online לא בייבוא",
         f'=COUNTIF({IMP_A},"*Amazon*")+COUNTIF({IMP_A},"*SuperPharm*Online*")', "0", "0", "eq"),
        ("כל שורות הייבוא שייכות למפיץ בטבלה", f"=SUMPRODUCT(--(COUNTIF({S_PAR}!$B${P0}:$B${P1},{IMP_A})>0))",
         f"=ROWS({IMP_A})", "0", "eq"),
        ("Σ ייבוא ₪ = Σ שורות SUM בדוח (12 מפיצים)", f"=SUM({IMP_F})", f"=SUM({MON(MCTL)})", NF_MONEY2, "eq"),
        ("ספי משפחה עולים", "=Chk_FamThr", "TRUE", "General", "bool"),
        ("ספי מידה עולים", "=Chk_SizeThr", "TRUE", "General", "bool"),
        ("כל הבדיקות לכל המפיצים", f"=AND(AC{C0}:AC{C1})", "TRUE", "General", "bool"),
    ]
    for i, (lbl, act, exp, nf, op) in enumerate(gchecks):
        rr = G0 + i
        ck.cell(rr, 1, lbl).font = F_BASE
        style_cell(ck.cell(rr, 2, act), nf=nf)
        style_cell(ck.cell(rr, 3, exp if exp.startswith("=") else (True if exp == "TRUE" else float(exp))), nf=nf)
        fx = f"=B{rr}=TRUE" if op == "bool" else f"=ABS(B{rr}-C{rr})<{TOL}"
        style_cell(ck.cell(rr, 4, fx), font=F_BOLD, align=Alignment(horizontal="center"))
    G1 = G0 + len(gchecks) - 1
    ALL = G1 + 2
    ck.cell(ALL, 1, "כל הבדיקות תקינות").font = Font(name=FONT, size=11, bold=True)
    style_cell(ck.cell(ALL, 4, f"=AND(D{G0}:D{G1})"), font=F_BOLD, align=Alignment(horizontal="center"))
    okbad(ck, f"D{G0}:D{ALL}", f"D{G0}")
    NAMES["Chk_All_DIS"] = f"{S_CHK}!$D${ALL}"
    for rr in range(G0, G1 + 1):
        ck.row_dimensions[rr].height = 15

    # ================================================================ סיכום DIS
    sm["A1"] = "סיכום DIS - תקציב 2027 למפיצים"
    sm["A1"].font = F_TITLE
    sm["A2"] = '="תאריך חישוב: "&TEXT(CalcDate,"dd/mm/yy")&"   |   % חדש גלובלי: "&TEXT(NewPct,"0%")&"   |   בסיס 2026 = Σ ינו\'-נוב\' בפועל, בלי נרמול"'
    sm["A2"].font = F_BOLD
    shead = ["מפיץ", "בסיס 2026 יח'", "בסיס 2026 ₪", "יעד 2027 יח'", "יעד 2027 ₪", "קיים 2027 ₪", "חדש 2027 ₪",
             "גידול סה\"כ ₪ % (יעד/בסיס)", "גידול קיים ₪ %", "גידול קיים יח' %", "גידול בפועל A ₪",
             "גידול בפועל B ₪", "גידול בפועל C ₪", "משפחות A/B/C", "₪ למוצר חדש", "יח' למוצר חדש",
             "חודשים עם מכר (מתוך 11)", "הוצא מהבסיס ₪ (X)", "הערה"]
    hdr_row(sm, 4, shead, height=48)
    S0 = 5
    for i, d in enumerate(D):
        rr = S0 + i
        pr, sh = d["prow"], q(d["sheet"])
        P_ = lambda col: f"{S_PAR}!${col}${pr}"
        c = sm.cell(rr, 1, f"={P_('B')}"); c.font = F_LINK; c.hyperlink = f"#{sh}!A1"
        cells = [
            (2, f"={P_('I')}", NF_UNITS), (3, f"={P_('J')}", NF_MONEY), (4, f"={P_('E')}", NF_U1),
            (5, f"={P_('F')}", NF_MONEY), (6, f"={P_('N')}", NF_MONEY), (7, f"={P_('L')}", NF_MONEY),
            (8, f'=IF(C{rr}=0,"",E{rr}/C{rr}-1)', NF_PCT), (9, f"={P_('P')}", NF_PCT), (10, f"={P_('O')}", NF_PCT),
            (11, f'=IF({sh}!$J$6=0,"",{sh}!$H$6)', NF_SHIFT), (12, f'=IF({sh}!$J$7=0,"",{sh}!$H$7)', NF_SHIFT),
            (13, f'=IF({sh}!$J$8=0,"",{sh}!$H$8)', NF_SHIFT),
            (14, f'={P_("T")}&" / "&{P_("U")}&" / "&{P_("V")}', None),
            (15, f"={sh}!$C$16", NF_MONEY), (16, f"={sh}!$B$16", NF_U1),
            (17, f"={S_IMP}!${MCNT}${d['mrow']}", "0"), (18, f"={P_('AB')}", NF_MONEY),
        ]
        for col, fx, nf in cells:
            style_cell(sm.cell(rr, col, fx), nf=nf, border=BORDER,
                       align=Alignment(horizontal="center") if col in (14, 17) else None)
        sm.cell(rr, 19, (f'=TRIM(IF(Q{rr}<=2,"הזמנות רק ב-"&Q{rr}&" חודשים - בסיס 2026 לא מייצג; ","")'
                         f'&IF(N(I{rr})<0,"ירידה בקיים; ","")&IF(N(I{rr})>=1,"גידול קיים חריג (100%+); ",'
                         f'IF(N(I{rr})>=0.5,"גידול קיים גבוה (50%+); ",""))'
                         f'&IF(R{rr}<>0,"שורות X (החזרות/הנחות) "&TEXT(R{rr},"₪#,##0.00;-₪#,##0.00")&"; ",""))')).font = F_BASE
        sm.cell(rr, 19).border = BORDER
    S1 = S0 + len(D) - 1
    ST = S1 + 1
    for col in range(1, len(shead) + 1):
        c = sm.cell(ST, col); c.fill = FILL_GRAND; c.font = F_BOLD; c.border = BORDER
    sm.cell(ST, 1, "סה\"כ DIS")
    for col, nf in ((2, NF_UNITS), (3, NF_MONEY), (4, NF_U1), (5, NF_MONEY), (6, NF_MONEY), (7, NF_MONEY),
                    (18, NF_MONEY)):
        c = sm.cell(ST, col, f"=SUM({CL(col)}{S0}:{CL(col)}{S1})"); c.number_format = nf
    sm.cell(ST, 8, f'=IF(C{ST}=0,"",E{ST}/C{ST}-1)').number_format = NF_PCT
    sm.cell(ST, 9, f'=IF(C{ST}=0,"",F{ST}/C{ST}-1)').number_format = NF_PCT
    sm.cell(ST, 10, f'=IF(B{ST}=0,"",{S_PAR}!$M${PT}/B{ST}-1)').number_format = NF_PCT
    sm.conditional_formatting.add(f"H{S0}:J{S1}", FormulaRule(formula=[f"AND(ISNUMBER(H{S0}),H{S0}<0)"],
                                                              font=Font(color="C00000", bold=True)))
    sm.conditional_formatting.add(f"H{S0}:J{S1}", FormulaRule(formula=[f"AND(ISNUMBER(H{S0}),H{S0}>=1)"],
                                                              fill=PatternFill("solid", fgColor="FCE4D6",
                                                                               bgColor="FCE4D6")))
    sm.conditional_formatting.add(f"Q{S0}:Q{S1}", FormulaRule(formula=[f"Q{S0}<=2"], fill=FILL_BAD))
    for col, w in zip(range(1, len(shead) + 1),
                      (28, 12, 13, 12, 13, 13, 12, 12, 11, 11, 11, 11, 11, 11, 12, 11, 11, 13, 70)):
        sm.column_dimensions[CL(col)].width = w
    sm.freeze_panes = "B5"

    # מסקנות
    cr = ST + 2
    sec(sm, cr, "מסקנות", 19)
    cr += 1
    concl_fx = [
        f'="סה""כ: יעד 2027 "&TEXT(E{ST},"₪#,##0")&" מול בסיס 2026 (ינו\'-נוב\' בפועל) "&TEXT(C{ST},"₪#,##0")'
        f'&" = גידול "&TEXT(H{ST},"0.0%")&". הקיים ("&TEXT(F{ST},"₪#,##0")&") גדל "&TEXT(I{ST},"0.0%")'
        f'&" והחדש ("&TEXT(G{ST},"₪#,##0")&") הוא "&TEXT(NewPct,"0%")&" מהיעד."',
        f'="מפיצים עם ירידה בקיים: "&COUNTIF(I{S0}:I{S1},"<0")&" | גידול קיים 100% ומעלה: "&COUNTIF(I{S0}:I{S1},">=1")'
        f'&" | הזמינו ב-2 חודשים או פחות: "&COUNTIF(Q{S0}:Q{S1},"<=2")&" (פירוט בעמודת ההערה)."',
    ]
    for fx in concl_fx:
        sm.cell(cr, 1, fx).font = F_BOLD
        cr += 1
    # טקסט עובדתי מהדאטה (לא תלוי בפרמטרים)
    facts = []
    few = [(d["name"], [MONTHS[m] for m in range(11) if d["months"][m] > 0]) for d in D]
    few = [(n, ms) for n, ms in few if len(ms) <= 2]
    if few:
        facts.append("הזמנות בודדות ב-2026: " + "; ".join("%s - רק %s" % (n, ", ".join(ms)) for n, ms in few) +
                     ". אצלם הבסיס הוא הזמנה אחת או שתיים, ולכן הגידול מול 2026 משקף בעיקר תזמון הזמנות "
                     "ולא מגמה. כדאי לבדוק את היעד מול היסטוריה ארוכה יותר.")
    for d in D:
        neg = [it for it in d["items"] if not (it["u"] > 0 and it["m"] > 0)]
        if neg:
            facts.append("%s: %d שורות X הוצאו מהבסיס (%s), סה\"כ ₪%s. הבסיס לחלוקה הוא הפריטים הפעילים בלבד (החלטת המשתמש: לא לכלול את ההנחות)."
                         % (d["name"], len(neg), ", ".join("%s ₪%s" % (it["item"], format(it["m"], ",.2f"))
                                                          for it in neg),
                            format(sum(it["m"] for it in neg), ",.2f")))
    facts.append("שיטה: חדש = % חדש x יעד המפיץ; קיים = יתרת היעד, מחולקת לפי F1 (משפחה A/B/C לפי ₪ 2026 של "
                 "אותו מפיץ, Spread בין הסיווגים + Shift שסוגר ליעד הקיים בדיוק, SizeAdj בין המידות). "
                 "5 מוצרים חדשים לכל מפיץ, כולם A, בחלקים שווים.")
    facts.append("הבסיס הוא 11 חודשים והיעד הוא 12 חודשים, כך שגם מפיץ שמוכר באותו קצב יראה גידול של כ-9% "
                 "(12/11). גידול קיים נמוך מזה פירושו ירידה בקצב החודשי.")
    for tx in facts:
        sm.cell(cr, 1, tx).font = F_BASE
        cr += 1

    # גרף: בסיס 2026 מול יעד 2027 (₪)
    ch = BarChart()
    ch.type = "bar"
    ch.title = "בסיס 2026 (ינו'-נוב') מול יעד 2027 - ₪"
    ch.y_axis.title = "₪"
    ch.y_axis.numFmt = '#,##0'
    data = Reference(sm, min_col=3, min_row=4, max_row=S1)
    ch.add_data(data, titles_from_data=True)
    ch.add_data(Reference(sm, min_col=5, min_row=4, max_row=S1), titles_from_data=True)
    ch.set_categories(Reference(sm, min_col=1, min_row=S0, max_row=S1))
    ch.height, ch.width = 10, 22
    ch.roundedCorners = False
    ch.legend.position = "b"
    ch.legend.overlay = False
    ch.title.overlay = False
    ch.y_axis.title.overlay = False
    ch.x_axis.delete = False
    ch.y_axis.delete = False
    sm.add_chart(ch, f"A{cr + 2}")

    # ---- Named Ranges
    for nm, ref in NAMES.items():
        wb.defined_names[nm] = DefinedName(nm, attr_text=ref)

    os.makedirs(os.path.dirname(os.path.abspath(args.out)), exist_ok=True)
    wb.save(args.out)
    return D


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--source", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--calc-date", default=dt.date.today().strftime("%d/%m/%y"))
    ap.add_argument("--new-pct", type=float, default=0.05)
    ap.add_argument("--n", type=int, default=5)
    ap.add_argument("--fam-thr-a", type=float, default=0.80)
    ap.add_argument("--fam-thr-b", type=float, default=0.95)
    ap.add_argument("--size-thr-1", type=float, default=0.50)
    ap.add_argument("--size-thr-2", type=float, default=0.85)
    ap.add_argument("--spread-a", type=float, default=0.0)
    ap.add_argument("--spread-b", type=float, default=-0.08)
    ap.add_argument("--spread-c", type=float, default=-0.18)
    ap.add_argument("--size-adj", default="0.05,0,-0.10")
    ap.add_argument("--no-recalc", action="store_true")
    args = ap.parse_args()
    D = build(args)
    if not args.no_recalc:
        res = subprocess.run([sys.executable, RECALC, args.out, "180"], capture_output=True, text=True)
        print(res.stdout.strip() or res.stderr.strip())
    print(json.dumps({"out": args.out, "distributors": [d["sheet"] for d in D]}, ensure_ascii=False))


if __name__ == "__main__":
    main()
