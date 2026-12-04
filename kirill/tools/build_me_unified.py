#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
build_me_unified.py - "מאוחדת מאוחד": מכירות מאוחדת 2026 משני מקורות + 6 גיליונות F1 (סיומת " ME").

מקורות (קובץ המשתמש, שני גיליונות):
  1. "113 - Kupat Holim Meuhedet" - דוח NetSuite (סניף × פריט, 11 חודשים × 5 עמודות). מסוכם לרמת פריט
     (ייבוא רזה), בלי שורת "בונוסים ללקוחות", נטו, בלי נרמול.
  2. "Chmi" - גיליון המשתמש, מועתק כמו שהוא; Chemi לשנה = עמודות H/I (×0.91, ×12/11).

גיליונות: "מכירות 2026 ME" (איחוד לפי ITEM NO., נוסחאות SUMIF), "113 ME", "Chmi ME",
ו-6 גיליונות build_budget_f1 (פרמטרים/בסיס/משפחות/תקציב/בדיקות/מסקנות ME) עם Months=12, Discount=0,
יעד קיים = בסיס 2026 (מקושר), יעד חדש = 0, בסיס מקושר לגיליון המאוחד (--link-source).

  python3 tools/build_me_unified.py --source me.xlsx --calc-date 04/12/26 --out "outputs/מאוחדת מאוחד.xlsx"
"""
import argparse
import copy
import json
import os
import re
import subprocess
import sys
import tempfile

import openpyxl
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Font
from openpyxl.utils import column_index_from_string as CI, get_column_letter as GL

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import build_budget_f1 as f1  # noqa: E402

RECALC = "/mnt/skills/public/xlsx/scripts/recalc.py"
SRC_113 = "113 - Kupat Holim Meuhedet"
SRC_CH = "Chmi"
S113, SCH, SMG = "113 ME", "Chmi ME", "מכירות 2026 ME"
BONUS = "בונוסים ללקוחות"
MONTHS = ["ינואר", "פברואר", "מרץ", "אפריל", "מאי", "יוני", "יולי", "אוגוסט", "ספטמבר", "אוקטובר", "נובמבר"]
TARGET_NOTE = "יעדי 2027 טרם נקבעו — הוזנו כ-2026 / 0 (יעד קיים = בסיס 2026, יעד חדש = 0)."


def norm(x):
    return re.sub(r"\s+", " ", str(x).strip()) if x is not None else ""


def loose(x):
    """מפתח להתאמה לא טריוויאלית: בלי רווחים/מקפים/לוכסנים, אותיות גדולות."""
    return re.sub(r"[\s\-/]", "", norm(x)).upper()


def cm(text):
    return Comment(text, "קיריל")


def read_113(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb[SRC_113]
    last = ws.max_row
    while last > 4 and not str(ws.cell(last, 1).value or "").startswith("Total"):
        last -= 1
    total_row = last
    q0 = CI("J")                    # Quantity של ינואר; Amount (Net) = +1; כל חודש 5 עמודות
    for k, m in enumerate(("January", "February", "March", "April", "May", "June", "July", "August",
                           "September", "October", "November")):
        h = ws.cell(1, CI("I") + 5 * k).value
        if not (h and h.startswith(m)):
            sys.exit("מבנה 113 השתנה: עמודה %s = %r" % (GL(CI("I") + 5 * k), h))
        if ws.cell(2, q0 + 5 * k).value != "Quantity" or ws.cell(2, q0 + 5 * k + 1).value != "Amount (Net)":
            sys.exit("מבנה 113 השתנה בתתי-הכותרות של %s" % m)
    items, bonus, raw_u, raw_m = {}, None, 0.0, 0.0
    for r in range(4, total_row):
        key = norm(ws.cell(r, 6).value)
        if not key:
            continue
        u = [ws.cell(r, q0 + 5 * k).value or 0 for k in range(11)]
        m = [ws.cell(r, q0 + 5 * k + 1).value or 0 for k in range(11)]
        raw_u += sum(u); raw_m += sum(m)
        if key == BONUS:
            bonus = (bonus or [[0] * 11, [0] * 11])
            bonus = [[a + b for a, b in zip(bonus[0], u)], [a + b for a, b in zip(bonus[1], m)]]
            continue
        it = items.setdefault(key, dict(name=ws.cell(r, 7).value, u=[0] * 11, m=[0] * 11, rows=0))
        it["u"] = [a + b for a, b in zip(it["u"], u)]
        it["m"] = [a + b for a, b in zip(it["m"], m)]
        it["rows"] += 1
    return items, bonus, raw_u, raw_m, total_row


def copy_sheet(src, dst):
    for row in src.iter_rows():
        for c in row:
            d = dst.cell(c.row, c.column, c.value)
            if c.has_style:
                d.font = copy.copy(c.font); d.fill = copy.copy(c.fill); d.border = copy.copy(c.border)
                d.alignment = copy.copy(c.alignment); d.number_format = c.number_format
                d.protection = copy.copy(c.protection)
    for k, v in src.column_dimensions.items():
        dst.column_dimensions[k].width = v.width
    for k, v in src.row_dimensions.items():
        if v.height:
            dst.row_dimensions[k].height = v.height
    for mr in src.merged_cells.ranges:
        dst.merge_cells(str(mr))
    dst.freeze_panes = src.freeze_panes
    dst.sheet_view.rightToLeft = src.sheet_view.rightToLeft


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--source", required=True)
    ap.add_argument("--calc-date", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--n", type=int, default=10)
    ap.add_argument("--tmpdir", default=None, help="תיקייה לקובץ הביניים (ברירת מחדל: tempfile)")
    a = ap.parse_args()
    calc_dt = f1.parse_date(a.calc_date)

    # ------------------------------------------------------------ קריאת המקורות
    items113, bonus, raw_u, raw_m, tot_row = read_113(a.source)
    src_f = openpyxl.load_workbook(a.source)            # נוסחאות (להעתקת Chmi)
    src_v = openpyxl.load_workbook(a.source, data_only=True)
    chf, chv = src_f[SRC_CH], src_v[SRC_CH]
    if chv["C5"].value != "ITEM NO." or chv["H5"].value != "סה\"כ יחידות" or chv["I5"].value != "סה\"כ כספי":
        sys.exit("מבנה Chmi השתנה (כותרות שורה 5)")
    CH0 = 6
    CH1 = max(r for r in range(CH0, chv.max_row + 1) if chv.cell(r, 3).value not in (None, ""))
    chrows = []
    for r in range(CH0, CH1 + 1):
        chrows.append(dict(r=r, sku=chv.cell(r, 1).value, name=chv.cell(r, 2).value, item=norm(chv.cell(r, 3).value),
                           raw_item=chv.cell(r, 3).value, h=chv.cell(r, 8).value or 0, i=chv.cell(r, 9).value or 0))
    for d in chrows:
        if d["raw_item"] != d["item"]:
            sys.exit("ITEM NO. ב-Chmi עם רווחים חריגים (SUMIF לא יתאים): שורה %d %r" % (d["r"], d["raw_item"]))

    # ------------------------------------------------------------ איחוד מפתחות
    ch_items = {}
    for d in chrows:
        ch_items.setdefault(d["item"], []).append(d)
    ch_loose = {}
    for k in ch_items:
        ch_loose.setdefault(loose(k), []).append(k)
    canon = {}            # מפתח 113 -> ITEM NO. במאוחד
    matches = []
    for k in items113:
        if k in ch_items:
            canon[k] = k
        elif len(ch_loose.get(loose(k), [])) == 1 and loose(k) not in {loose(x) for x in items113 if x != k}:
            canon[k] = ch_loose[loose(k)][0]
            matches.append((k, canon[k]))
        else:
            canon[k] = k
    rows = []             # שורות הגיליון המאוחד
    seen = set()
    for d in chrows:
        if d["item"] in seen:
            continue
        seen.add(d["item"])
        grp = ch_items[d["item"]]
        main_d = max(grp, key=lambda x: (x["i"], x["h"]))
        rows.append(dict(sku=main_d["sku"], name=main_d["name"], item=d["item"], grp=grp))
    only113 = sorted([k for k in items113 if canon[k] not in seen], key=lambda k: -sum(items113[k]["m"]))
    for k in only113:
        rows.append(dict(sku=None, name=items113[k]["name"], item=k, grp=[]))
    m_by_item = {}
    for k in items113:
        m_by_item.setdefault(canon[k], []).append(k)

    # ------------------------------------------------------------ חוברת
    wb = openpyxl.Workbook()
    wsM = wb.active; wsM.title = SMG
    ws1 = wb.create_sheet(S113)
    wsC = wb.create_sheet(SCH)
    for w in (wsM, ws1):
        w.sheet_view.rightToLeft = True

    # ---- Chmi ME: העתק כמו שהוא
    copy_sheet(chf, wsC)
    wsC["H3"].comment = cm("הערת קיריל: נוסחאות הסיכום בשורה 3 (SUM(D7:D583) וכו') מתחילות בשורה 7 ולכן לא כוללות את "
                           "שורה 6 ('40 0'). הגיליון המאוחד שולף שורה-שורה (שורות %d-%d), לא משורה 3. הגיליון הועתק "
                           "מקובץ המשתמש כמו שהוא." % (CH0, CH1))
    wsC["H5"].comment = cm("עמודות H/I = הנתון של Chemi לשנה (אחרי ×0.91 ו-×12/11). הגיליון 'מכירות 2026 ME' מפנה לכאן.")

    # ---- 113 ME
    F = f1
    ws1["A1"] = "113 - קופת חולים מאוחדת: מכירות ישירות 2026 לפי פריט (NetSuite, ינואר-נובמבר)"
    ws1["A1"].font = F.F_TITLE
    ws1["A2"] = "תאריך חישוב:"; ws1["A2"].font = F.F_BOLD
    ws1["B2"] = calc_dt; F.style_cell(ws1["B2"], font=F.F_BOLD, nf=F.NF_DATE, align=Alignment(horizontal="right"))
    ws1["A3"] = ("הושמטה שורת 'בונוסים ללקוחות' (%s יח' / ₪%s, מאי). הנתונים: Quantity ו-Amount (Net) - נטו, "
                 "ללא ×0.91 וללא נרמול ×12/11 (המכירות הישירות היו ינואר-אפריל, ואחר כך רק החזרות ביולי - זה כבר סה\"כ שנה)."
                 % (format(sum(bonus[0]), ",.0f"), format(sum(bonus[1]), ",.0f")))
    ws1["A3"].font = Font(name=F.FONT, size=10, bold=True, color="C00000")
    ws1["A4"] = ("ייבוא רזה: סכום כל הסניפים לכל פריט (Item: Name, אחרי strip וכיווץ רווחים); הפירוט לפי סניף לא יובא. "
                 "ערכי החודשים מחושבים מהדוח הגולמי; הסה\"כ בנוסחה. עמודה A = מפתח האיחוד בגיליון '%s'." % SMG)
    ws1["A4"].font = F.F_NOTE
    H5, H6, T7, D0 = 5, 6, 7, 8
    for c, h in ((1, "מפתח איחוד (ITEM NO. במאוחד)"), (2, "ITEM NO. (113)"), (3, "שם פריט")):
        ws1.cell(H5, c, h); ws1.merge_cells(start_row=H5, start_column=c, end_row=H6, end_column=c)
    for k, mname in enumerate(MONTHS):
        c = 4 + 2 * k
        ws1.cell(H5, c, mname + " 2026")
        ws1.merge_cells(start_row=H5, start_column=c, end_row=H5, end_column=c + 1)
        ws1.cell(H6, c, "יח'"); ws1.cell(H6, c + 1, "₪")
    CZ, CA = 4 + 22, 5 + 22
    ws1.cell(H5, CZ, "סה\"כ 2026"); ws1.merge_cells(start_row=H5, start_column=CZ, end_row=H5, end_column=CA)
    ws1.cell(H6, CZ, "יח'"); ws1.cell(H6, CA, "₪")
    for rr in (H5, H6):
        for c in range(1, CA + 1):
            F.style_cell(ws1.cell(rr, c), font=F.F_HDR, fill=F.FILL_HDR,
                         align=Alignment(horizontal="center", vertical="center", wrap_text=True), border=F.BORDER)
    ws1.row_dimensions[H5].height = 30
    order113 = sorted(items113, key=lambda k: (-sum(items113[k]["m"]), k))
    L1 = D0 + len(order113) - 1
    LU, LM = GL(CZ), GL(CA)
    for i, k in enumerate(order113):
        r = D0 + i
        it = items113[k]
        c = ws1.cell(r, 1, canon[k]); c.font = F.F_BASE
        if canon[k] != k:
            c.comment = cm("התאמה לא טריוויאלית: ב-113 '%s', ב-Chmi '%s' (אותו פריט, הפרש בפורמט מפרידים)." % (k, canon[k]))
        ws1.cell(r, 2, k).font = F.F_BASE
        ws1.cell(r, 3, it["name"]).font = F.F_BASE
        for j in range(11):
            F.style_cell(ws1.cell(r, 4 + 2 * j, it["u"][j]), nf=F.NF_UNITS)
            F.style_cell(ws1.cell(r, 5 + 2 * j, round(it["m"][j], 2)), nf=F.NF_MONEY2)
        F.style_cell(ws1.cell(r, CZ, f"=SUMIF($D${H6}:$Y${H6},\"יח'\",D{r}:Y{r})"), font=F.F_BOLD, nf=F.NF_UNITS)
        F.style_cell(ws1.cell(r, CA, f"=SUMIF($D${H6}:$Y${H6},\"₪\",D{r}:Y{r})"), font=F.F_BOLD, nf=F.NF_MONEY2)
    ws1.cell(T7, 3, "סה\"כ (%d פריטים)" % len(order113))
    for c in range(1, CA + 1):
        cell = ws1.cell(T7, c)
        if c >= 4:
            L = GL(c)
            cell.value = f"=SUM({L}{D0}:{L}{L1})"
            cell.number_format = F.NF_UNITS if (c - 4) % 2 == 0 else F.NF_MONEY2
        F.style_cell(cell, font=F.F_BOLD, fill=F.FILL_GRAND, nf=cell.number_format, border=F.BORDER)
    ws1["B7"].comment = cm("בקרה מול הדוח הגולמי: שורת Total של הדוח (שורה %d) = %s יח' / ₪%s כולל הבונוס; "
                           "בלי הבונוס = %s יח' / ₪%s." % (tot_row, format(raw_u, ",.0f"), format(raw_m, ",.2f"),
                                                          format(raw_u - sum(bonus[0]), ",.0f"),
                                                          format(raw_m - sum(bonus[1]), ",.2f")))
    ws1["A5"].comment = cm("מקור: %s, גיליון '%s', שורות 4-%d (עמודות F/G + Quantity/Amount (Net) של כל חודש)."
                           % (os.path.basename(a.source), SRC_113, tot_row - 1))
    ws1.column_dimensions["A"].width = 16; ws1.column_dimensions["B"].width = 16; ws1.column_dimensions["C"].width = 32
    for c in range(4, CA + 1):
        ws1.column_dimensions[GL(c)].width = 9 if (c - 4) % 2 == 0 else 11
    ws1.column_dimensions[LU].width = 10; ws1.column_dimensions[LM].width = 13
    ws1.freeze_panes = f"D{D0}"

    # ---- מכירות 2026 ME
    M0 = 5
    M1 = M0 + len(rows) - 1
    R113 = lambda col: f"'{S113}'!${col}${D0}:${col}${L1}"
    RCH = lambda col: f"'{SCH}'!${col}${CH0}:${col}${CH1}"
    wsM["A1"] = "מכירות מאוחדת 2026 - מאוחד (113 ישיר + Chemi), נטו, שנתי"
    wsM["A1"].font = F.F_TITLE
    wsM["A2"] = "תאריך חישוב:"; wsM["A2"].font = F.F_BOLD
    wsM["B2"] = calc_dt; F.style_cell(wsM["B2"], font=F.F_BOLD, nf=F.NF_DATE, align=Alignment(horizontal="right"))
    wsM["C2"] = ("113 = גיליון '%s' (נטו, בלי בונוס, בלי נרמול); Chemi = עמודות H/I בגיליון '%s' (×0.91, ×12/11). "
                 "שורה לכל ITEM NO. (איחוד; מפתח = strip + כיווץ רווחים). סה\"כ 2026 = 113 + Chemi." % (S113, SCH))
    wsM["C2"].font = F.F_NOTE
    hdrs = ["מק\"ט", "שם פריט", "ITEM NO.", "יח' 113", "₪ 113", "יח' Chemi", "₪ Chemi",
            "סה\"כ יח' 2026", "סה\"כ ₪ 2026", "מקור", "מפתח (עזר לבסיס)"]
    F.hdr_row(wsM, 4, hdrs, height=32)
    for i, d in enumerate(rows):
        r = M0 + i
        c = wsM.cell(r, 1, d["sku"]); c.font = F.F_BASE
        if len(d["grp"]) > 1:
            c.comment = cm("ב-Chmi %d מק\"טים עם ITEM NO. '%s': %s. Chemi = סכום כולם (SUMIF); המק\"ט המוצג = בעל המכר."
                           % (len(d["grp"]), d["item"], ", ".join("%s (%s יח')" % (g["sku"], format(g["h"], ",.0f"))
                                                                  for g in d["grp"])))
        wsM.cell(r, 2, d["name"]).font = F.F_BASE
        c = wsM.cell(r, 3, d["item"]); c.font = F.F_BASE
        src113 = m_by_item.get(d["item"], [])
        if any(k != d["item"] for k in src113):
            c.comment = cm("התאמה לא טריוויאלית: ב-113 מופיע כ-%s. משויך דרך עמודת 'מפתח איחוד' בגיליון '%s'."
                           % (", ".join("'%s'" % k for k in src113 if k != d["item"]), S113))
        fx = {4: f"=SUMIF({R113('A')},$C{r},{R113(LU)})", 5: f"=SUMIF({R113('A')},$C{r},{R113(LM)})",
              6: f"=SUMIF({RCH('C')},$C{r},{RCH('H')})", 7: f"=SUMIF({RCH('C')},$C{r},{RCH('I')})",
              8: f"=D{r}+F{r}", 9: f"=E{r}+G{r}"}
        for col, f_ in fx.items():
            F.style_cell(wsM.cell(r, col, f_), font=F.F_BOLD if col >= 8 else F.F_LINK,
                         nf=F.NF_UNITS if col % 2 == 0 else F.NF_MONEY2)
        wsM.cell(r, 10, (f'=IF(COUNTIF({R113("A")},$C{r})>0,IF(COUNTIF({RCH("C")},$C{r})>0,"שניהם","113 בלבד"),'
                         f'IF(COUNTIF({RCH("C")},$C{r})>0,"Chemi בלבד","-"))')).font = F.F_BASE
        wsM.cell(r, 11, f'=IF(A{r}<>"",A{r},C{r})').font = F.F_HELPER
    wsM["B3"] = "סה\"כ (%d פריטים)" % len(rows)
    for col in range(1, 12):
        cell = wsM.cell(3, col)
        if 4 <= col <= 9:
            L = GL(col)
            cell.value = f"=SUM({L}{M0}:{L}{M1})"
            cell.number_format = F.NF_UNITS if col % 2 == 0 else F.NF_MONEY2
        F.style_cell(cell, font=F.F_BOLD, fill=F.FILL_GRAND, nf=cell.number_format, border=F.BORDER)
    wsM["J3"] = f'=COUNTIF(J{M0}:J{M1},"שניהם")&" שניהם / "&COUNTIF(J{M0}:J{M1},"113 בלבד")&" 113 / "&COUNTIF(J{M0}:J{M1},"Chemi בלבד")&" Chemi"'
    wsM["J3"].font = F.F_BOLD
    wsM["A4"].comment = cm("מק\"ט מגיליון Chmi; פריט שקיים רק ב-113 - ריק (אין מק\"ט במקור).")
    wsM["K4"].comment = cm("עזר לגיליונות ה-F1: מק\"ט, ואם אין - ITEM NO. (מזהה ייחודי לכל שורה).")
    if matches:
        wsM["C4"].comment = cm("התאמות לא טריוויאליות 113 -> Chmi (הפרש בפורמט מפרידים בלבד): "
                               + "; ".join("'%s' -> '%s'" % m for m in matches))
    for col, w in zip("ABCDEFGHIJK", (11, 36, 15, 10, 12, 10, 12, 12, 13, 11, 12)):
        wsM.column_dimensions[col].width = w
    wsM.freeze_panes = f"D{M0}"

    # ------------------------------------------------------------ recalc זמני (ה-builder קורא ערכים)
    tmpdir = tempfile.mkdtemp(dir=a.tmpdir)
    tmp = os.path.join(tmpdir, "me_stage1.xlsx")
    wb.save(tmp)
    res = json.loads(subprocess.run([sys.executable, RECALC, tmp, "180"], capture_output=True, text=True).stdout)
    if res.get("status") != "success":
        sys.exit("recalc שלב 1 נכשל: %s" % res)
    wb = openpyxl.load_workbook(tmp)

    # ------------------------------------------------------------ 6 גיליונות F1
    vb = openpyxl.load_workbook(tmp, data_only=True)[SMG]
    act = [(vb.cell(r, 8).value or 0, vb.cell(r, 9).value or 0) for r in range(M0, M1 + 1)]
    eu = sum(u for u, m in act if u > 0 and m > 0)
    em = sum(m for u, m in act if u > 0 and m > 0)
    NFU, NFM = F.NF_UNITS, F.NF_MONEY2
    BASE = lambda col: f"'בסיס 2026 ME'!${col}$5:${col}${5 + len(rows) - 1}"
    MG = lambda col: f"'{SMG}'!${col}${M0}:${col}${M1}"
    act_u = f"SUMPRODUCT(({MG('H')}>0)*({MG('I')}>0)*{MG('H')})"
    act_m = f"SUMPRODUCT(({MG('H')}>0)*({MG('I')}>0)*{MG('I')})"
    extra = [
        ("[ME] Σ מכירות 2026 ME יח' = Σ 113 ME + Σ Chemi (Chmi ME, עמודה H)", f"='{SMG}'!$H$3",
         f"=SUM({R113(LU)})+SUM({RCH('H')})", NFU, "eq"),
        ("[ME] Σ מכירות 2026 ME ₪ = Σ 113 ME + Σ Chemi (Chmi ME, עמודה I)", f"='{SMG}'!$I$3",
         f"=SUM({R113(LM)})+SUM({RCH('I')})", NFM, "eq"),
        ("[ME] עמודת יח' 113 במאוחד = Σ 113 ME (כל פריטי 113 שויכו)", f"='{SMG}'!$D$3", f"=SUM({R113(LU)})", NFU, "eq"),
        ("[ME] עמודת ₪ 113 במאוחד = Σ 113 ME", f"='{SMG}'!$E$3", f"=SUM({R113(LM)})", NFM, "eq"),
        ("[ME] עמודת יח' Chemi במאוחד = Σ Chmi ME!H", f"='{SMG}'!$F$3", f"=SUM({RCH('H')})", NFU, "eq"),
        ("[ME] עמודת ₪ Chemi במאוחד = Σ Chmi ME!I", f"='{SMG}'!$G$3", f"=SUM({RCH('I')})", NFM, "eq"),
        ("[ME] Σ 113 ME יח' = Total בדוח NetSuite פחות הבונוס (%s - (%s))" % (format(raw_u, ",.0f"), format(sum(bonus[0]), ",.0f")),
         f"=SUM({R113(LU)})", "=%r-(%r)" % (raw_u, float(sum(bonus[0]))), NFU, "eq"),
        ("[ME] Σ 113 ME ₪ = Total בדוח NetSuite פחות הבונוס (%s - (%s))" % (format(raw_m, ",.2f"), format(sum(bonus[1]), ",.0f")),
         f"=SUM({R113(LM)})", "=%r-(%r)" % (round(raw_m, 2), float(sum(bonus[1]))), NFM, "eq"),
        ("[ME] שורת הבונוס לא נכללה (113 ME + מאוחד)",
         f'=COUNTIF({R113("B")},"בונוס*")+COUNTIF({MG("C")},"בונוס*")', "=0", "0", "eq"),
        ("[ME] כל מפתחות 113 ME נמצאים במאוחד", f"=SUMPRODUCT(--ISNUMBER(MATCH({R113('A')},{MG('C')},0)))",
         f"=COUNTA({R113('A')})", "0", "eq"),
        ("[ME] כל ITEM NO. של Chmi ME נמצאים במאוחד", f"=SUMPRODUCT(--ISNUMBER(MATCH({RCH('C')},{MG('C')},0)))",
         f"=COUNTA({RCH('C')})", "0", "eq"),
        ("[ME] ITEM NO. ייחודי במאוחד", f"=SUMPRODUCT(1/COUNTIF({MG('C')},{MG('C')}))", f"=COUNTA({MG('C')})", "0", "eq"),
        ("[ME] Σ בסיס (עמודה D, לפני כלל פעיל) יח' = Σ מכירות 2026 ME", f"=SUM({BASE('D')})", f"='{SMG}'!$H$3", NFU, "eq"),
        ("[ME] Σ בסיס (עמודה E, לפני כלל פעיל) ₪ = Σ מכירות 2026 ME", f"=SUM({BASE('E')})", f"='{SMG}'!$I$3", NFM, "eq"),
        ("[ME] Σ בסיס 2026 יח' = Σ מכירות 2026 ME בשורות פעילות (יח'>0 וגם ₪>0)", f"=SUM({BASE('G')})", "=" + act_u, NFU, "eq"),
        ("[ME] Σ בסיס 2026 ₪ = Σ מכירות 2026 ME בשורות פעילות (יח'>0 וגם ₪>0)", f"=SUM({BASE('H')})", "=" + act_m, NFM, "eq"),
        ("[ME] חודשים = 12 והנחה = 0% (בסיס = הסה\"כ כמו שהוא)", "=AND(Months=12,Discount=0)", "TRUE", "General", "bool"),
    ]
    parser = f1.make_parser()
    argv = ["--source", tmp, "--sheet", SMG, "--header-row", "4", "--first-row", str(M0), "--last-row", str(M1),
            "--col-sku", "K", "--col-name", "B", "--col-item", "C", "--col-units", "H", "--col-money", "I",
            "--exist-units", repr(eu), "--exist-money", repr(em), "--new-units", "0", "--new-money", "0",
            "--target-note", TARGET_NOTE, "--n", str(a.n), "--client", "מאוחדת", "--calc-date", a.calc_date,
            "--months", "12", "--discount", "0", "--sheet-suffix", " ME", "--name-suffix", "_ME",
            "--show-class-bounds", "--link-source", "--out", a.out, "--no-recalc"]
    args = parser.parse_args(argv)
    args.extra_checks = extra
    info = f1.build(args, wb=wb)

    # ------------------------------------------------------------ התאמות ME (טקסטים + יעד מקושר)
    p = wb["פרמטרים ME"]
    red = Font(name=F.FONT, size=10, bold=True, color="C00000")
    p["A7"] = "יעדי 2027 - 4 תאי קלט (יעד קיים + יעד חדש). " + TARGET_NOTE
    p["B9"] = "=Base_Units_ME"; p["B10"] = "=Base_Money_ME"
    for ref in ("B9", "B10", "B11", "B12"):
        p[ref].comment = cm(TARGET_NOTE + " B9/B10 מקושרים לבסיס 2026 (C9/C10); להחליף במספר כשהיעד ייקבע.")
    p["G10"] = TARGET_NOTE + " לכן סה\"כ 2027 = בסיס 2026, וה-Spread רק מעביר תקציב בין הסיווגים - אין לקרוא את מספרי 2027 כתחזית."
    p["G10"].font = red; p["G10"].alignment = Alignment(wrap_text=True, vertical="top"); p.row_dimensions[10].height = 30
    p["G5"] = ("הנתונים כבר שנתיים: 113 = ינואר-נובמבר בפועל (מכירות ישירות ינו'-אפר', החזרות ביולי - ללא נרמול); "
               "Chemi = H/I בגיליון Chmi (כבר ×12/11). לכן 12 = ללא נרמול נוסף.")
    p["B5"].comment = cm("12 = בסיס = סה\"כ 2026 כמו שהוא בגיליון '%s' (כבר שנתי)." % SMG)
    p["B6"].comment = cm("0% - הנתונים כבר נטו: 113 = Amount (Net); Chemi H/I כבר אחרי ×0.91 בגיליון המשתמש.")
    p["C54"] = "סכום ישיר מהמקור (פעילים, נטו, שנתי)"
    ctrl = ("סכום ישיר מגיליון '%s' (עמודות H/I, שורות %d-%d) בזמן הבנייה: Σ יח'/₪ של שורות פעילות (יח'>0 וגם ₪>0), "
            "נטו ושנתי. ערך קבוע לבקרה מול הנוסחאות." % (SMG, M0, M1))
    p["C55"].comment = cm(ctrl); p["C56"].comment = cm(ctrl)
    p["A55"] = "בסיס מהמקור - יחידות (= C55 / חודשים × 12)"
    p["A56"] = "בסיס מהמקור - ₪ (= C56 × (1-הנחה) / חודשים × 12)"

    b = wb["בסיס 2026 ME"]
    b["A1"] = "בסיס 2026 - מאוחדת (מגיליון '%s': 113 + Chemi, נטו, שנתי)" % SMG
    b["D4"] = "יחידות 2026 (מקושר למאוחד)"; b["E4"] = "₪ 2026 נטו (מקושר למאוחד)"; b["H4"] = "בסיס 2026 ₪ (שנתי, נטו)"
    b["A4"].comment = cm("עמודה A = מק\"ט מ-Chmi, ולפריט שקיים רק ב-113 - ה-ITEM NO. (אין מק\"ט). D/E = הפניה חיה "
                         "לעמודות H/I בגיליון '%s' (אותה שורה). Months=12, Discount=0 -> G/H = D/E בשורות פעילות." % SMG)

    cn = wb["מסקנות ME"]
    cn["A1"] = "מסקנות - מאוחדת 2026 (113 + Chemi) ומסגרת תקציב 2027 F1"
    orig = {r: cn.cell(r, 2).value for r in range(5, 11)}
    T = lambda x, fm_="#,##0": f'TEXT({x},"{fm_}")'
    U113, M113 = f"SUM({R113(LU)})", f"SUM({R113(LM)})"
    UCH, MCH = f"SUM({RCH('H')})", f"SUM({RCH('I')})"
    UT, MT = f"'{SMG}'!$H$3", f"'{SMG}'!$I$3"
    J = MG("J")
    new_lines = [
        (f'="מאוחדת 2026 (נטו, שנתי): ₪"&{T(MT)}&" / "&{T(UT)}&" יח\'. 113 (NetSuite, ישיר, בלי הבונוס ₪-35,055, '
         f'בלי נרמול): ₪"&{T(M113)}&" / "&{T(U113)}&" יח\'; Chemi (גיליון Chmi, H/I): ₪"&{T(MCH)}&" / "&{T(UCH)}&" יח\'."'),
        (f'="נתח 113 מול Chemi: ₪ "&TEXT({M113}/{MT},"0.0%")&" / "&TEXT({MCH}/{MT},"0.0%")&"; יחידות "'
         f'&TEXT({U113}/{UT},"0.0%")&" / "&TEXT({UCH}/{UT},"0.0%")&". מחיר ממוצע: 113 ₪"&TEXT({M113}/{U113},"0.00")'
         f'&", Chemi ₪"&TEXT({MCH}/{UCH},"0.00")&"."'),
        (f'="פריטים במאוחד: "&COUNTA({MG("C")})&" (שניהם "&COUNTIF({J},"שניהם")&", רק 113 "&COUNTIF({J},"113 בלבד")'
         f'&", רק Chemi "&COUNTIF({J},"Chemi בלבד")&"); פעילים (יח\'>0 וגם ₪>0): "'
         f'&SUMPRODUCT(({MG("H")}>0)*({MG("I")}>0))&"."'),
        orig[9],
        ('="תקציב 2027: ' + TARGET_NOTE + ' לכן סה""כ 2027 = בסיס 2026 (Shift ₪ "&TEXT(Shift_Money_ME,"+0.00%;-0.00%;0.00%")'
         '&"); ה-Spread רק מעביר תקציב בין הסיווגים - אין לקרוא את מספרי 2027 כתחזית."'),
        orig[10],
    ]
    for i, v in enumerate(new_lines):
        cn.cell(5 + i, 2, v)
    for r in range(1, cn.max_row + 1):
        v = cn.cell(r, 2).value
        if isinstance(v, str) and "נתוני המקור לפני הנחה" in v:
            cn.cell(r, 2, "הנחה 0%% ו-12 חודשים: הנתונים כבר נטו ושנתיים (113 = Amount (Net) בפועל; Chemi = H/I אחרי ×0.91 "
                          "ו-×12/11 בגיליון המשתמש), ולכן בסיס 2026 = סה\"כ גיליון '%s' בשורות הפעילות." % SMG)
        elif isinstance(v, str) and v.startswith('="בסיס שנתי = ערך עד סוף התקופה'):
            cn.cell(r, 2, "בסיס שנתי = סה\"כ 2026 מהגיליון המאוחד כמו שהוא (Months=12): 113 = ינו'-נוב' בפועל (אין "
                          "מכירות ישירות אחרי אפריל מלבד החזרות ביולי); Chemi כבר מנורמל ×12/11 ע\"י המשתמש.")

    order = [SMG, S113, SCH] + [s for s in wb.sheetnames if s not in (SMG, S113, SCH)]
    wb._sheets = [wb[s] for s in order]
    wb.active = 0
    wb.save(a.out)
    res = subprocess.run([sys.executable, RECALC, a.out, "300"], capture_output=True, text=True).stdout.strip()
    print(json.dumps(dict(out=a.out, rows=len(rows), m_rows=(M0, M1), rows113=(D0, L1), ch_rows=(CH0, CH1),
                          items113=len(items113), ch_lines=len(chrows), ch_items=len(ch_items),
                          only113=only113, matches=matches, exist=(eu, em), bonus=bonus,
                          families=info["families"], skus=info["skus"], active=info["active"],
                          checks_all=info["rows"]["checks_all"], recalc=res), ensure_ascii=False, indent=1))


if __name__ == "__main__":
    main()
