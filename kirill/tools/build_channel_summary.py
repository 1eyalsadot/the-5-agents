#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
build_channel_summary.py - טבלת סיכום תקציב 2027 לכל הערוצים: מבנה (משפחות A / B / C קיימות, מוצרים חדשים,
שורות נוספות) ביח' וב-₪, מול יעד ה-₪ של כל לקוח, עם פער ובדיקת סגירה.

קורא ערכים מחושבים (אחרי recalc) מקובצי התקציב ב-outputs:
  F1 (SP/BE/ME/PH/ORT/PHS/CLA/OTH/ONIL): 'משפחות X' עמודות H (סיווג), O/P (תקציב 2027 יח'/₪); חדש = פרמטרים B11/B12.
  DIS: לכל מפיץ - שורות המידות בגיליון המפיץ (עמודה D סיווג, T/U תקציב קיים), 'סה"כ מוצרים חדשים'.
יעדי ה-₪ = טבלאות היעד של המשתמש (קבועים בסקריפט, מתועדים בעמודת המקור).

python3 tools/build_channel_summary.py --dir outputs --out "outputs/2026-12-05-סיכום-תקציב-2027-ערוצים.xlsx"
"""
import argparse, os, subprocess, sys
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.formatting.rule import FormulaRule
from openpyxl.utils import get_column_letter as GL

RECALC = "/mnt/skills/public/xlsx/scripts/recalc.py"
F1_FILES = [
    ("2026-12-04-תקציב-2027-SP-BE-ME DEC26.xlsx", [
        ("SP", "סופר פארם", 6321430.70, "יעד SP = חלוקת ניתוח B (קיים = בסיס 2026, חדש = יעד סה\"כ פחות בסיס)"),
        ("BE", "BE", 1063106, "טבלת המשתמש: קיים 823,106 + חדש 240,000"),
        ("ME", "מאוחדת", 946934, "טבלת המשתמש: קיים 696,934 + חדש 250,000")]),
    ("תקציב PAR-PHS-ORT DEC26.xlsx", [
        ("PH", "בתי מרקחת", 3880000, "טבלת המשתמש: סה\"כ 3,880,000 (קיים 1,789,993 + רשימת חדשים 2,087,482 = 3,877,475; פער עיגול שאושר)"),
        ("ORT", "אורטופדיה", 2130000, "טבלת המשתמש: סה\"כ 2,130,000"),
        ("PHS", "פיזיותרפיה", 430000, "טבלת המשתמש: סה\"כ 430,000")]),
    ("CLA-OTH תקציב DEC26.xlsx", [
        ("CLA", "כללית", 3900000, "טבלת המשתמש: סה\"כ 3,900,000"),
        ("OTH", "Other", 350000, "טבלת המשתמש: סה\"כ 350,000 (לא יותר)")]),
    ("ONIL תקציב DEC26.xlsx", [
        ("ONIL", "אתר אונליין", 8000000, "יעד המשתמש: 8,000,000 כולל הכנסות ממשלוחים")]),
]


def f1_channel(wb, code):
    fam, p = wb["משפחות " + code], wb["פרמטרים " + code]
    cls = {k: [0.0, 0.0] for k in "ABCX"}
    r = 4
    while fam.cell(r, 1).value != 'סה"כ':
        k = fam.cell(r, 8).value
        if k in cls:
            cls[k][0] += fam.cell(r, 15).value or 0
            cls[k][1] += fam.cell(r, 16).value or 0
        r += 1
    extra = (None, 0, 0)
    if code == "OTH":
        extra = ("לקוחות חדשים (לא מזוהים)", p["B15"].value, p["C15"].value)
    if "Ship_2027_" + code in wb.defined_names:
        ref = wb.defined_names["Ship_2027_" + code].attr_text.split("!")[1].replace("$", "")
        extra = ("הכנסות ממשלוחים", 0, p[ref].value)
    ck = wb["בדיקות " + code]   # DEC26: Σ תקציב קיים בפועל (לא בהכרח = יעד)
    chk = dict(exist=(ck["B4"].value, ck["B5"].value), base=(p["C9"].value, p["C10"].value))
    return cls, (p["B11"].value, p["B12"].value), extra, chk


def dis_channels(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    s = wb["סיכום DIS"]
    out = []
    for i, r in enumerate(range(5, 17)):
        sh = wb.sheetnames[2 + i]
        d = wb[sh]
        cls = {k: [0.0, 0.0] for k in "ABCX"}
        rr = 19
        while d.cell(rr, 2).value != 'סה"כ מוצרים קיימים':
            if d.cell(rr, 7).value not in (None, "") and d.cell(rr, 4).value in cls and isinstance(d.cell(rr, 20).value, (int, float)):
                cls[d.cell(rr, 4).value][0] += d.cell(rr, 20).value
                cls[d.cell(rr, 4).value][1] += d.cell(rr, 21).value or 0
            rr += 1
        assert d.cell(rr + 1, 2).value == 'סה"כ מוצרים חדשים'
        out.append((sh, s.cell(r, 1).value, cls, (d.cell(rr + 1, 20).value, d.cell(rr + 1, 21).value),
                    s.cell(r, 5).value, dict(exist=(d.cell(rr, 20).value, d.cell(rr, 21).value))))
    return out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--dir", required=True)
    ap.add_argument("--out", required=True)
    a = ap.parse_args()
    rows = []  # (level, code, name, cls, new, extra, target, note, file)
    for fn, chans in F1_FILES:
        wb = openpyxl.load_workbook(os.path.join(a.dir, fn), data_only=True)
        for code, name, tgt, note in chans:
            cls, new, extra, chk = f1_channel(wb, code)
            for i in (0, 1):
                assert abs(sum(cls[k][i] for k in "ABCX") - chk["exist"][i]) < 2, (code, i)
            rows.append(dict(lvl=0, code=code, name=name, cls=cls, new=new, extra=extra, tgt=tgt, note=note, file=fn))
        if fn.startswith("תקציב PAR"):
            # DIS אחרי בתי מרקחת
            pass
    dis = dis_channels(os.path.join(a.dir, "DIS DEC26.xlsx"))
    for sh, nm, cls, new, tgt, chk in dis:
        for i in (0, 1):
            assert abs(sum(cls[k][i] for k in "ABCX") - chk["exist"][i]) < 2, (sh, i)
    idx = next(i for i, r in enumerate(rows) if r["code"] == "CLA")
    dis_rows = [dict(lvl=0, code="DIS", name="מפיצים (12)", dis_head=True, tgt=None, file="DIS DEC26.xlsx",
                     note="סכום 12 המפיצים; יעד לכל מפיץ מטבלת המשתמש (חדש = 5% מהיעד)")]
    for sh, nm, cls, new, tgt, chk in dis:
        dis_rows.append(dict(lvl=1, code="DIS", name=sh, cls=cls, new=new, extra=(None, 0, 0), tgt=tgt,
                             note="טבלת המשתמש: " + format(tgt, ",.0f"), file="DIS DEC26.xlsx"))
    rows[idx:idx] = dis_rows

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "סיכום ערוצים 2027"
    ws.sheet_view.rightToLeft = True
    FONT = "Arial"
    F = lambda **k: Font(name=FONT, size=k.pop("size", 10), **k)
    thin = Side(style="thin", color="BFBFBF")
    BD = Border(left=thin, right=thin, top=thin, bottom=thin)
    HDR = PatternFill("solid", fgColor="1F4E78")
    SUB = PatternFill("solid", fgColor="DDEBF7")
    GR = PatternFill("solid", fgColor="FFF2CC")
    INP = Font(name=FONT, size=10, color="0000FF")
    NU, NM, NP = "#,##0;(#,##0);\"-\"", "#,##0;(#,##0);\"-\"", "0.0%;(0.0%);\"-\""

    ws["A1"] = "תקציב 2027 - מבנה כל ערוץ (A / B / C קיימים, מוצרים חדשים) ובדיקת סגירה מול יעד הלקוח"
    ws["A1"].font = F(size=14, bold=True)
    ws["A2"] = ("A/B/C = סיווג המשפחה של כל ערוץ (לפי ₪ 2026 של הלקוח עצמו). יח'/₪ = תקציב 2027 מהקבצים הסופיים (אחרי חישוב). "
                "שורה נוספת = OTH: לקוחות חדשים (לא מזוהים); ONIL: הכנסות ממשלוחים. יעד ₪ = טבלאות המשתמש (תאים כחולים).")
    ws["A2"].font = F(italic=True, color="595959")
    groups = [("A", "פריטי A (קיים)"), ("B", "פריטי B (קיים)"), ("C", "פריטי C (קיים)"), ("N", "מוצרים חדשים"),
              ("E", "שורה נוספת (לא מוצר)"), ("T", "סה\"כ 2027")]
    ws.cell(4, 1, "ערוץ"); ws.cell(4, 2, "קוד"); ws.merge_cells("A4:A5"); ws.merge_cells("B4:B5")
    col = 3
    gcol = {}
    for g, lbl in groups:
        ws.cell(4, col, lbl); ws.merge_cells(start_row=4, start_column=col, end_row=4, end_column=col + 1)
        ws.cell(5, col, "יח'"); ws.cell(5, col + 1, "₪")
        gcol[g] = col
        col += 2
    tail = ["יעד ₪ (לקוח)", "פער ₪ (סה\"כ - יעד)", "סוגר?", "% A", "% B", "% C", "% חדש", "% נוסף", "מקור יעד", "קובץ"]
    TC = col
    for j, h in enumerate(tail):
        ws.cell(4, TC + j, h); ws.merge_cells(start_row=4, start_column=TC + j, end_row=5, end_column=TC + j)
    LAST = TC + len(tail) - 1
    for r in (4, 5):
        for c in range(1, LAST + 1):
            x = ws.cell(r, c)
            x.font = F(bold=True, color="FFFFFF"); x.fill = HDR; x.border = BD
            x.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[4].height = 30
    cT, cG, cOK = TC, TC + 1, TC + 2
    L = lambda c: GL(c)
    r = 6
    top_rows, dis_head, dis_kids = [], None, []
    for d in rows:
        ws.cell(r, 1, d["name"]); ws.cell(r, 2, d["code"])
        if d.get("dis_head"):
            dis_head = r
            top_rows.append(r)
        else:
            vals = {"A": d["cls"]["A"], "B": d["cls"]["B"], "C": d["cls"]["C"], "N": list(d["new"]),
                    "E": [d["extra"][1] or 0, d["extra"][2] or 0]}
            vals["A"] = [vals["A"][0] + d["cls"]["X"][0], vals["A"][1] + d["cls"]["X"][1]]  # X = 0 תמיד
            for g in "ABCNE":
                for i in (0, 1):
                    ws.cell(r, gcol[g] + i, round(vals[g][i], 2))
            if d["extra"][0]:
                ws.cell(r, gcol["E"] + 1).comment = openpyxl.comments.Comment(d["extra"][0], "קיריל")
            ws.cell(r, cT, d["tgt"]).font = INP
            if d["lvl"] == 1:
                dis_kids.append(r)
                ws.row_dimensions[r].outlineLevel = 1
            else:
                top_rows.append(r)
        ws.cell(r, LAST - 1, d["note"]); ws.cell(r, LAST, d["file"])
        r += 1
    last_data = r - 1
    # שורת DIS = סכום המפיצים
    if dis_head:
        k0, k1 = dis_kids[0], dis_kids[-1]
        for c in list(range(3, gcol["T"])) + [cT]:
            ws.cell(dis_head, c, "=SUM(%s%d:%s%d)" % (L(c), k0, L(c), k1))
    # סה"כ לכל שורה + פער + סוגר + אחוזים
    for rr in range(6, last_data + 1):
        for i in (0, 1):
            cs = [L(gcol[g] + i) for g in "ABCNE"]
            ws.cell(rr, gcol["T"] + i, "=" + "+".join("%s%d" % (c, rr) for c in cs))
        tm = "%s%d" % (L(gcol["T"] + 1), rr)
        ws.cell(rr, cG, "=%s-%s%d" % (tm, L(cT), rr))
        ws.cell(rr, cOK, '=IF(ABS(%s%d)<1,"כן",IF(ABS(%s%d)/%s%d<0.001,"כן (עיגול)","לא"))' % (L(cG), rr, L(cG), rr, L(cT), rr))
        for j, g in enumerate("ABCNE"):
            ws.cell(rr, cOK + 1 + j, '=IF(%s=0,"",%s%d/%s)' % (tm, L(gcol[g] + 1), rr, tm))
    GT = last_data + 2
    ws.cell(GT, 1, "סה\"כ כל הערוצים"); ws.cell(GT, 2, "%d ערוצים" % len(top_rows))
    for c in list(range(3, gcol["T"] + 2)) + [cT, cG]:
        ws.cell(GT, c, "=" + "+".join("%s%d" % (L(c), x) for x in top_rows))
    ws.cell(GT, cOK, '=IF(COUNTIF(%s6:%s%d,"לא")=0,"כל הערוצים סוגרים","יש ערוץ שלא סוגר")' % (L(cOK), L(cOK), last_data))
    for j, g in enumerate("ABCNE"):
        ws.cell(GT, cOK + 1 + j, "=%s%d/%s%d" % (L(gcol[g] + 1), GT, L(gcol["T"] + 1), GT))
    # עיצוב
    for rr in range(6, GT + 1):
        for c in range(1, LAST + 1):
            x = ws.cell(rr, c)
            x.border = BD
            if x.font.color is None or x.font.color.rgb != "000000FF":
                x.font = F(bold=(rr == GT or rr in top_rows and rr == dis_head))
            if 3 <= c < cT + 2:
                x.number_format = NU
            if cOK + 1 <= c <= cOK + 5:
                x.number_format = NP
            if c in (gcol["T"], gcol["T"] + 1, cT, cG, cOK):
                x.font = F(bold=True, color="0000FF" if c == cT and rr != GT and rr != dis_head else None)
        if rr == GT:
            for c in range(1, LAST + 1):
                ws.cell(rr, c).fill = GR; ws.cell(rr, c).font = F(bold=True)
        elif rr == dis_head:
            for c in range(1, LAST + 1):
                ws.cell(rr, c).fill = SUB
        elif rr in dis_kids:
            ws.cell(rr, 1).alignment = Alignment(indent=2)
    green = PatternFill("solid", fgColor="C6EFCE"); red = PatternFill("solid", fgColor="FFC7CE"); yel = PatternFill("solid", fgColor="FFEB9C")
    rng = "%s6:%s%d" % (L(cOK), L(cOK), GT)
    ws.conditional_formatting.add(rng, FormulaRule(formula=['%s6="כן"' % L(cOK)], fill=green))
    ws.conditional_formatting.add(rng, FormulaRule(formula=['%s6="כן (עיגול)"' % L(cOK)], fill=yel))
    ws.conditional_formatting.add(rng, FormulaRule(formula=['OR(%s6="לא",%s6="יש ערוץ שלא סוגר")' % (L(cOK), L(cOK))], fill=red))
    ws.cell(GT + 2, 1, "הערות").font = F(bold=True)
    notes = [
        "פער PH (₪-2,525): קיים 1,789,993 + רשימת החדשים 2,087,482 = 3,877,475 מול 3,880,000 בטבלה - עיגול בטבלת המשתמש, אושר כלא משמעותי.",
        "OTH: מוצרים קיימים = רמת 2026; הגידול מלקוחות שלא קיימים היום בשורה נפרדת 'לקוחות חדשים (לא מזוהים)'.",
        "ONIL: משלוחים (₪464,139 עד נובמבר, ×12/11 = 9.4% מסה\"כ 2026) יורדים מהמוצרים ומוצגים כשורה נפרדת; יח' לפי מחיר 2026.",
        "DIS: 12 מפיצים (שורות מקופלות מתחת ל'מפיצים'); ללא נרמול; חדש = 5% מהיעד, 5 מוצרים לכל מפיץ.",
        "יח' - אין יעד יח' אחיד ללקוחות: בכמה ערוצים היח' נגזרות מהמחיר (PH/ORT/PHS/CLA/OTH/ONIL - מחיר 2026). הבדיקה כאן היא על ₪.",
    ]
    for i, t in enumerate(notes):
        ws.cell(GT + 3 + i, 1, "• " + t).font = F(color="595959")
    widths = {1: 26, 2: 7}
    for c in range(3, cT): widths[c] = 11 if (c - 3) % 2 == 0 else 13
    widths.update({cT: 13, cG: 12, cOK: 13, LAST - 1: 60, LAST: 30})
    for c in range(cOK + 1, cOK + 6): widths[c] = 8
    for c, w in widths.items():
        ws.column_dimensions[L(c)].width = w
    ws.freeze_panes = "C6"
    ws.sheet_properties.outlinePr.summaryBelow = False
    wb.save(a.out)
    print(subprocess.run([sys.executable, RECALC, a.out, "120"], capture_output=True, text=True).stdout)


if __name__ == "__main__":
    main()
