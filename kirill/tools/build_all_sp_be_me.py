#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
build_all_sp_be_me.py - חוברת תקציב 2027 אחת: SP + BE (שיטת F1, build_budget_multi) + ME ("מאוחדת מאוחד").

שלבים:
  1. טוען את קובץ "מאוחדת מאוחד" (9 גיליונות ME, נבנה ע"י build_me_unified.py).
  2. מוסיף לאותה חוברת את גיליונות SP ו-BE דרך build_budget_f1.build() (אותן הגדרות כמו build_budget_multi).
  3. מחיל את החלטות המשתמש:
     BE - יעדים: קיים 26,552 / ₪823,106 ; חדש 4,000 / ₪240,000 ; כל המוצרים החדשים בסיווג A,
          גודל מוצר = 80% ממשפחת A קיימת ממוצעת (N מחושב).
     ME - יעדים: קיים 24,209 / ₪696,934 ; חדש ₪250,000, יחידות בהתאמה (7,000 × 250,000/457,909) ;
          כלל ה-80% כבר קיים בקובץ "מאוחדת מאוחד".
  4. סדר גיליונות: SP, BE, ME; recalc.

דוגמה:
  python3 tools/build_all_sp_be_me.py --source sp.xlsx --me "outputs/מאוחדת מאוחד.xlsx" \
      --calc-date 04/12/26 --out "outputs/2026-12-04-תקציב-2027-SP-BE-ME.xlsx"
"""
import argparse
import copy
import json
import os
import subprocess
import sys

import openpyxl
from openpyxl.workbook.defined_name import DefinedName

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import build_budget_f1 as f1  # noqa: E402
import build_budget_multi as multi  # noqa: E402

RECALC = "/mnt/skills/public/xlsx/scripts/recalc.py"


def style_like(dst, src, nf=None):
    for a in ("font", "fill", "border", "alignment"):
        setattr(dst, a, copy.copy(getattr(src, a)))
    if nf:
        dst.number_format = nf


def all_new_a_80(wb, code, fam_last_row, cap=50):
    """כל המוצרים החדשים בסיווג A; N = יעד חדש ₪ / (80% × ממוצע ₪ 2027 של משפחת A קיימת).
    cap = תקרת N (= מספר השורות המוכנות למוצרים חדשים בגיליון התקציב, ברירת מחדל 50)."""
    p = wb["פרמטרים " + code]
    for c, v in (("D18", 1), ("D19", 0), ("D20", 0), ("E18", 1), ("E19", 0), ("E20", 0)):
        p[c] = v
    p["A53"] = "גודל מוצר חדש (% ממשפחה A קיימת ממוצעת, ₪ 2027)"
    style_like(p["A53"], p["A51"])
    p["B53"] = 0.8
    style_like(p["B53"], p["B51"], "0%")
    nm = "NewSize_PctA_" + code
    if nm not in wb.defined_names:
        wb.defined_names[nm] = DefinedName(nm, attr_text="'פרמטרים %s'!$B$53" % code)
    fam = "'משפחות %s'" % code
    avg = ('(SUMIF({f}!$H$4:$H${r},"A",{f}!$P$4:$P${r})/COUNTIF({f}!$H$4:$H${r},"A"))'
           .format(f=fam, r=fam_last_row))
    p["B52"] = "=MIN(%d,MAX(1,ROUND(Target_NewMoney_%s/(%s*%s),0)))" % (cap, code, nm, avg)
    p["B52"].font = copy.copy(p["B55"].font)
    p["B52"].fill = copy.copy(p["B55"].fill)
    p.data_validations.dataValidation = [d for d in p.data_validations.dataValidation if str(d.sqref) != "B52"]
    p["G52"] = ("מחושב: N = יעד חדש ₪ / (B53 × ממוצע ₪ 2027 של משפחת A קיימת), מעוגל (1 עד %d). "
                "כל המוצרים החדשים בסיווג A." % cap)
    p["G53"] = ('="משפחה A ממוצעת: "&TEXT(%s,"₪#,##0")&" | יעד למוצר: "&TEXT(%s*%s,"₪#,##0")'
                '&" | בפועל למוצר: "&TEXT(Target_NewMoney_%s/N_New_%s,"₪#,##0")' % (avg[1:-1], nm, avg, code, code))
    p["G20"] = "%s: כל המוצרים החדשים בסיווג A (D18=E18=100%%); מספרם נקבע אוטומטית בתא B52 לפי B53." % code


def set_targets(wb, code, eu, em, nu, nm, tu, tmo, note):
    p = wb["פרמטרים " + code]
    st = p["B11"]
    for c, v in (("B9", eu), ("B10", em), ("B11", nu), ("B12", nm)):
        p[c] = v
        style_like(p[c], st, p["B11"].number_format if c in ("B9", "B11") else p["B12"].number_format)
    if p["E8"].value is None:
        p["E8"] = 'סה"כ 2027 בטבלת המשתמש'
        p["F8"] = 'קיים + חדש = סה"כ הטבלה?'
        style_like(p["E8"], p["D8"]); style_like(p["F8"], p["D8"])
        p["F13"] = "=ABS(B13-E13)<0.01"
        p["F14"] = "=ABS(B14-E14)<0.01"
    p["E13"] = tu
    p["E14"] = tmo
    style_like(p["E13"], st, p["B11"].number_format)
    style_like(p["E14"], st, p["B12"].number_format)
    p["G14"] = note


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--source", required=True, help="קובץ המקור של SP/BE (גיליונות 'סופר פארם' ו'כללי')")
    ap.add_argument("--me", required=True, help='קובץ "מאוחדת מאוחד"')
    ap.add_argument("--calc-date", required=True)
    ap.add_argument("--out", required=True)
    a = ap.parse_args()

    wb = openpyxl.load_workbook(a.me)
    me_sheets = list(wb.sheetnames)

    ma = argparse.Namespace(source=a.source, calc_date=a.calc_date, months=11, n=10, out=a.out)
    parser = f1.make_parser()
    infos = {}
    for code in ("SP", "BE"):
        args = parser.parse_args(multi.client_argv(code, multi.CLIENTS[code], ma))
        infos[code] = f1.build(args, wb=wb)

    # סדר: SP, BE, ME
    order = [s for s in wb.sheetnames if s.endswith(" SP")] + [s for s in wb.sheetnames if s.endswith(" BE")] + me_sheets
    wb._sheets = [wb[s] for s in order]

    # BE - החלטות המשתמש
    fam_be = wb["משפחות BE"]
    be_last = next(r for r in range(4, fam_be.max_row + 1) if fam_be.cell(r, 1).value == 'סה"כ') - 1
    set_targets(wb, "BE", 26552, 823106, 4000, 240000, 30552, 1063106,
                "יעדים: קיים 26,552 / ₪823,106 (טבלת המשתמש); חדש 4,000 יח' / ₪240,000 (עודכן מ-6,000 / ₪360,000).")
    all_new_a_80(wb, "BE", be_last)

    # ME - חדש ₪250,000, יחידות בהתאמה
    me_new_u = round(7000 * 250000 / 457909)
    set_targets(wb, "ME", 24209, 696934, me_new_u, 250000, 24209 + me_new_u, 696934 + 250000,
                "יעדים: קיים 24,209 / ₪696,934 (טבלת המשתמש); חדש %s יח' / ₪250,000 "
                "(עודכן מ-7,000 / ₪457,909, יחידות בהתאמה)." % format(me_new_u, ","))

    wb.active = wb.sheetnames.index("תקציב 2027 SP")
    wb.save(a.out)
    out = {"out": a.out, "sheets": wb.sheetnames, "be_fam_last_row": be_last, "me_new_units": me_new_u}
    if os.path.exists(RECALC):
        out["recalc"] = subprocess.run([sys.executable, RECALC, a.out, "300"], capture_output=True, text=True).stdout
    print(json.dumps(out, ensure_ascii=False, indent=1))


if __name__ == "__main__":
    main()
