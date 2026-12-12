#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
build_units_summary.py - "סיכום כמויות 2026-2027": יחידות בלבד, כל הערוצים מאוחדים.
  שורת משפחה (סיכום) ומתחתיה המק"טים (ITEM NO.) עם תווית מאוחדת, יח' 2026 (בסיס מנורמל, כמו בתקציב),
  יח' 2027 (תקציב), שינוי וגידול %. מיון: משפחות לפי יח' 2027 מהגדולה לקטנה, ובתוך המשפחה המק"טים לפי יח' 2027.
  תווית מאוחדת: סיווג משפחה לפי נתח מצטבר של יח' 2027 בכל הערוצים (A < 80%, B < 95%, אחרת C - כמו בגיליון
  'A B C חדשים - יחידות'), דירוג מידה בתוך המשפחה לפי יח' 2027 (1 < 50%, 2 < 85%, אחרת 3); X = 0 יח' 2027.
  עמודות מקופלות: יח' 2027 ו-2026 לכל ערוץ. בסוף: מוצרים חדשים לפי ערוץ (יח' 2027 בלבד).

מקורות: גיליונות 'תקציב 2027 XX' (עמודה Y = SKU: C ITEM NO., D משפחה, L בסיס 2026 יח', S תקציב 2027 יח')
ובגיליונות המפיצים ב-DIS (שורות מידה: A ITEM NO., C משפחה, M בסיס יח', T תקציב יח').

python3 tools/build_units_summary.py --dir outputs --out "outputs/סיכום כמויות 2026-2027 DEC26.xlsx"
"""
import argparse, os, re, subprocess, sys
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as GL

RECALC = "/mnt/skills/public/xlsx/scripts/recalc.py"
F1 = [("2026-12-04-תקציב-2027-SP-BE-ME DEC26.xlsx", ["SP", "BE", "ME"]), ("תקציב PAR-PHS-ORT DEC26.xlsx", ["PH", "ORT", "PHS"]),
      ("CLA-OTH תקציב DEC26.xlsx", ["CLA", "OTH"]), ("ONIL תקציב DEC26.xlsx", ["ONIL"])]
THA, THB, TS1, TS2 = 0.8, 0.95, 0.5, 0.85


def k_(v):
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return re.sub(r"\s+", " ", str(v).strip())


def canon(item, name, fam):
    """מוצר שמופיע בקבצים תחת ITEM NO./משפחה שגויים -> המק"ט והמשפחה הנכונים בסיכומים.
    364XL+ (מפריד בוהן עם רצועה) הוא מוצר נפרד מ-364 XL, במידה אחת בלבד: '364XL+ 0- לא פעיל', '364 XL+ 0'
    ושורות '364 XL' ששמן מתחיל ב-'364XL+' (SP/BE) -> '364XL+ 0' במשפחה '364XL+'."""
    n = (name or "").replace(" ", "")
    if item.startswith("364XL+") or item.startswith("364 XL+") or (item == "364 XL" and n.startswith("364XL+")):
        return "364XL+ 0", "364XL+"
    return item, fam


def read(d):
    ch, chk = {}, {}
    for fn, codes in F1:
        wb = openpyxl.load_workbook(os.path.join(d, fn), data_only=True)
        for c in codes:
            b, p = wb["תקציב 2027 " + c], wb["פרמטרים " + c]
            skus, new = [], []
            for r in range(5, b.max_row + 1):
                if b.cell(r, 25).value == "SKU":
                    skus.append((*canon(k_(b.cell(r, 3).value), b.cell(r, 2).value, k_(b.cell(r, 4).value))[:1], b.cell(r, 2).value,
                                 canon(k_(b.cell(r, 3).value), b.cell(r, 2).value, k_(b.cell(r, 4).value))[1],
                                 b.cell(r, 12).value or 0, b.cell(r, 19).value or 0,
                                 b.cell(r, 13).value or 0, b.cell(r, 20).value or 0))
                nm = b.cell(r, 2).value
                if isinstance(nm, str) and nm.startswith("מוצר חדש #") and isinstance(b.cell(r, 19).value, (int, float)):
                    dn = b.cell(r, 4).value
                    new.append((dn if dn and dn != "שם משפחה (להשלמה)" else nm, b.cell(r, 19).value,
                                b.cell(r, 20).value or 0, bool(dn and dn != "שם משפחה (להשלמה)")))
            ch[c] = dict(label=c, skus=skus, new=new)
            ck = wb["בדיקות " + c]   # B4 = Σ תקציב קיים יח' בפועל (DEC26: לא בהכרח = יעד)
            chk[c] = (p["C9"].value, ck["B4"].value)
    wb = openpyxl.load_workbook(os.path.join(d, "DIS DEC26.xlsx"), data_only=True)
    for sh in wb.sheetnames[2:14]:
        ws = wb[sh]
        skus, new = [], []
        r = 19
        while ws.cell(r, 2).value != 'סה"כ מוצרים קיימים':
            if ws.cell(r, 7).value not in (None, "") and isinstance(ws.cell(r, 20).value, (int, float)):
                skus.append((*canon(k_(ws.cell(r, 1).value), ws.cell(r, 2).value, k_(ws.cell(r, 3).value))[:1], ws.cell(r, 2).value,
                             canon(k_(ws.cell(r, 1).value), ws.cell(r, 2).value, k_(ws.cell(r, 3).value))[1],
                             ws.cell(r, 13).value or 0, ws.cell(r, 20).value or 0,
                             ws.cell(r, 14).value or 0, ws.cell(r, 21).value or 0))
            nm = ws.cell(r, 2).value
            if isinstance(nm, str) and nm.startswith("מוצר חדש #") and isinstance(ws.cell(r, 20).value, (int, float)):
                new.append((nm, ws.cell(r, 20).value, ws.cell(r, 21).value or 0, False))
            r += 1
        ch["DIS " + sh] = dict(label="DIS " + sh, skus=skus, new=new)
        chk["DIS " + sh] = (ws.cell(r, 13).value, ws.cell(r, 20).value)
    return ch, chk


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--dir", required=True)
    ap.add_argument("--out", required=True)
    a = ap.parse_args()
    ch, chk = read(a.dir)
    codes = ["SP", "BE", "ME", "PH", "ORT", "PHS"] + [c for c in ch if c.startswith("DIS ")] + ["CLA", "OTH", "ONIL"]
    # בקרה: סכומי המק"טים = הבסיס והיעד בכל ערוץ
    for c in codes:
        u26 = sum(s[3] for s in ch[c]["skus"]); u27 = sum(s[4] for s in ch[c]["skus"])
        assert abs(u26 - chk[c][0]) < 1 and abs(u27 - chk[c][1]) < 1, (c, u26, chk[c], u27)
    # איחוד לפי ITEM NO.
    sku = {}   # item -> dict(name, fam, u26{code}, u27{code})
    for c in codes:
        for item, name, fam, u26, u27, *_ in ch[c]["skus"]:
            s = sku.setdefault(item, dict(name=name, fam={}, u26={}, u27={}))
            s["fam"][fam] = s["fam"].get(fam, 0) + u27 + 1e-9
            s["u26"][c] = s["u26"].get(c, 0) + u26
            s["u27"][c] = s["u27"].get(c, 0) + u27
            if not s["name"] and name:
                s["name"] = name
    fams = {}
    multi_fam = []
    for item, s in sku.items():
        f = max(s["fam"], key=s["fam"].get)
        if len(s["fam"]) > 1:
            multi_fam.append((item, list(s["fam"])))
        s["f"] = f
        s["t26"], s["t27"] = sum(s["u26"].values()), sum(s["u27"].values())
        fams.setdefault(f, []).append(item)
    ftot = {f: sum(sku[i]["t27"] for i in its) for f, its in fams.items()}
    forder = sorted(fams, key=lambda f: (-ftot[f], f))
    T = sum(ftot.values())
    cum, fcls = 0.0, {}
    for f in forder:
        fcls[f] = "X" if ftot[f] <= 0 else ("A" if cum / T < THA else ("B" if cum / T < THB else "C"))
        cum += ftot[f]
    for f in forder:
        its = sorted(fams[f], key=lambda i: (-sku[i]["t27"], i))
        fams[f] = its
        c2 = 0.0
        for i in its:
            s = sku[i]
            if s["t27"] <= 0 or fcls[f] == "X":
                s["lab"] = "X"
            else:
                sh = c2 / ftot[f]
                s["lab"] = fcls[f] + ("1" if sh < TS1 else ("2" if sh < TS2 else "3"))
            c2 += s["t27"]

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "כמויות 2026-2027"
    ws.sheet_view.rightToLeft = True
    FN = "Arial"
    F = lambda **k: Font(name=FN, size=k.pop("size", 10), **k)
    thin = Side(style="thin", color="BFBFBF"); BD = Border(left=thin, right=thin, top=thin, bottom=thin)
    HDR = PatternFill("solid", fgColor="1F4E78"); FAM = PatternFill("solid", fgColor="DDEBF7")
    GR = PatternFill("solid", fgColor="FFF2CC"); NEWF = PatternFill("solid", fgColor="E2EFDA")
    NU, NP = "#,##0;(#,##0);\"-\"", "+0.0%;-0.0%;0.0%"
    CLS_F = {"A": "C6EFCE", "B": "FFEB9C", "C": "F8CBAD", "X": "D9D9D9"}
    ws["A1"] = "סיכום כמויות: מכירות 2026 מול תקציב 2027, כל הערוצים מאוחדים, לפי משפחה ומק\"ט (יחידות בלבד)"
    ws["A1"].font = F(size=14, bold=True)
    ws["A2"] = ("יח' 2026 = הבסיס המנורמל ששימש לתקציב (×12/11 בערוצים שנורמלו; ללא נרמול ב-DIS ו-OTH; ONIL בלי שורות משלוח). "
                "יח' 2027 = תקציב המוצרים הקיימים. מיון: משפחות ומק\"טים לפי יח' 2027 מהגדול לקטן. "
                "תווית מאוחדת לפי יח' 2027 בכל הערוצים: משפחה A עד 80% מצטבר, B עד 95%, C השאר; מידה 1 עד 50% מהמשפחה, 2 עד 85%, 3 השאר; "
                "X = אין תקציב 2027. שורות המק\"טים מקובצות מתחת למשפחה (כפתורי 1/2 בצד). יח' לפי ערוץ - עמודות מקופלות (+).")
    ws["A2"].font = F(italic=True, color="595959")
    ws["A2"].alignment = Alignment(wrap_text=True, vertical="top")
    ws.merge_cells("A2:I2"); ws.row_dimensions[2].height = 58
    H = 8
    hdr = ["משפחה / ITEM NO.", "שם פריט", "תווית מאוחדת", "יח' 2026 (בסיס)", "יח' 2027 (תקציב)", "שינוי יח'",
           "גידול %", "נתח מיח' 2027", "מק\"טים / ערוצים"]
    for j, h in enumerate(hdr):
        ws.cell(H, 1 + j, h); ws.merge_cells(start_row=H, start_column=1 + j, end_row=H + 1, end_column=1 + j)
    C27 = len(hdr) + 1
    C26 = C27 + len(codes)
    LAST = C26 + len(codes) - 1
    ws.cell(H, C27, "יח' 2027 לפי ערוץ"); ws.merge_cells(start_row=H, start_column=C27, end_row=H, end_column=C26 - 1)
    ws.cell(H, C26, "יח' 2026 לפי ערוץ"); ws.merge_cells(start_row=H, start_column=C26, end_row=H, end_column=LAST)
    for i, c in enumerate(codes):
        ws.cell(H + 1, C27 + i, ch[c]["label"]); ws.cell(H + 1, C26 + i, ch[c]["label"])
    for r in (H, H + 1):
        for c in range(1, LAST + 1):
            x = ws.cell(r, c); x.font = F(bold=True, color="FFFFFF"); x.fill = HDR; x.border = BD
            x.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[H + 1].height = 40
    L = GL
    GT = H + 2           # שורת סה"כ קיים - מעל הרשימה
    r = GT + 1
    fam_rows = []
    for f in forder:
        its = fams[f]
        fr = r
        fam_rows.append(fr)
        k0, k1 = fr + 1, fr + len(its)
        ws.cell(fr, 1, f); ws.cell(fr, 2, "משפחה %s - סיכום" % f); ws.cell(fr, 3, "משפחה " + fcls[f] if fcls[f] != "X" else "X")
        for c in [4, 5] + list(range(C27, LAST + 1)):
            ws.cell(fr, c, "=SUBTOTAL(9,%s%d:%s%d)" % (L(c), k0, L(c), k1))
        ws.cell(fr, 9, '="%d מק""טים"' % len(its))
        for i, it in enumerate(its):
            rr = k0 + i
            s = sku[it]
            ws.cell(rr, 1, it); ws.cell(rr, 2, s["name"]); ws.cell(rr, 3, s["lab"])
            for j, c in enumerate(codes):
                if c in s["u27"]:
                    ws.cell(rr, C27 + j, s["u27"][c])
                    ws.cell(rr, C26 + j, s["u26"][c])
            ws.cell(rr, 4, "=SUM(%s%d:%s%d)" % (L(C26), rr, L(LAST), rr))
            ws.cell(rr, 5, "=SUM(%s%d:%s%d)" % (L(C27), rr, L(C26 - 1), rr))
            ws.cell(rr, 9, "=COUNT(%s%d:%s%d)" % (L(C27), rr, L(C26 - 1), rr))
            ws.row_dimensions[rr].outlineLevel = 1
        for rr in range(fr, k1 + 1):
            ws.cell(rr, 6, "=E%d-D%d" % (rr, rr))
            ws.cell(rr, 7, '=IF(D%d=0,"",E%d/D%d-1)' % (rr, rr, rr))
            ws.cell(rr, 8, "=IF($E$%d=0,0,E%d/$E$%d)" % (GT, rr, GT))
            for c in range(1, LAST + 1):
                x = ws.cell(rr, c); x.border = BD
                x.font = F(bold=(rr == fr))
                if rr == fr:
                    x.fill = FAM
                if c in (4, 5, 6) or c >= C27:
                    x.number_format = NU
                elif c == 7:
                    x.number_format = NP
                elif c == 8:
                    x.number_format = "0.0%"
            lab = ws.cell(rr, 3).value or ""
            key = "X" if lab == "X" else lab.replace("משפחה ", "")[:1]
            if key in CLS_F:
                ws.cell(rr, 3).fill = PatternFill("solid", fgColor=CLS_F[key])
            ws.cell(rr, 3).alignment = Alignment(horizontal="center")
        r = k1 + 1
    last_exist = r - 1
    # סה"כ קיים (מעל)
    ws.cell(GT, 1, 'סה"כ מוצרים קיימים'); ws.cell(GT, 2, "%d משפחות, %d מק\"טים" % (len(forder), len(sku)))
    for c in [4, 5] + list(range(C27, LAST + 1)):
        ws.cell(GT, c, "=SUBTOTAL(9,%s%d:%s%d)" % (L(c), GT + 1, L(c), last_exist))
    ws.cell(GT, 6, "=E%d-D%d" % (GT, GT)); ws.cell(GT, 7, '=IF(D%d=0,"",E%d/D%d-1)' % (GT, GT, GT)); ws.cell(GT, 8, "=1")
    for c in range(1, LAST + 1):
        x = ws.cell(GT, c); x.fill = GR; x.font = F(bold=True); x.border = BD
        x.number_format = NP if c == 7 else ("0.0%" if c == 8 else NU)
    # מוצרים חדשים
    r = last_exist + 2
    ws.cell(r, 1, "מוצרים חדשים (אין 2026; יח' 2027 בלבד)").font = F(bold=True, size=11)
    r += 1
    nfirst = r
    for c in codes:
        lst = ch[c]["new"]
        if not lst:
            continue
        hr = r
        ws.cell(hr, 1, ch[c]["label"]); ws.cell(hr, 2, "%d מוצרים חדשים" % len(lst))
        ws.cell(hr, 5, "=SUBTOTAL(9,E%d:E%d)" % (hr + 1, hr + len(lst)))
        for cc in range(1, 10):
            x = ws.cell(hr, cc); x.fill = NEWF; x.font = F(bold=True); x.border = BD; x.number_format = NU
        for i, (nm, u, *_) in enumerate(lst):
            rr = hr + 1 + i
            ws.cell(rr, 1, ch[c]["label"]); ws.cell(rr, 2, nm); ws.cell(rr, 3, "חדש"); ws.cell(rr, 5, u)
            for cc in range(1, 10):
                x = ws.cell(rr, cc); x.font = F(); x.border = BD; x.number_format = NU
            ws.row_dimensions[rr].outlineLevel = 1
        r = hr + len(lst) + 1
    NT = r
    ws.cell(NT, 1, 'סה"כ מוצרים חדשים'); ws.cell(NT, 5, "=SUBTOTAL(9,E%d:E%d)" % (nfirst, NT - 1))
    ws.cell(NT + 1, 1, 'סה"כ יח\' 2027 (קיים + חדש)'); ws.cell(NT + 1, 5, "=E%d+E%d" % (GT, NT))
    ws.cell(NT + 1, 4, "=D%d" % GT); ws.cell(NT + 1, 6, "=E%d-D%d" % (NT + 1, NT + 1))
    ws.cell(NT + 1, 7, '=IF(D%d=0,"",E%d/D%d-1)' % (NT + 1, NT + 1, NT + 1))
    for rr in (NT, NT + 1):
        for cc in range(1, 10):
            x = ws.cell(rr, cc); x.fill = GR; x.font = F(bold=True); x.border = BD
            x.number_format = NP if cc == 7 else NU
    # סיכום עליון (שורות 4-6)
    ws["A4"] = "סיכום"; ws["A4"].font = F(bold=True, size=11)
    tops = [("יח' 2026 (בסיס, קיים)", "=D%d" % GT), ("יח' 2027 קיים", "=E%d" % GT), ("יח' 2027 חדשים", "=E%d" % NT),
            ("יח' 2027 סה\"כ", "=E%d" % (NT + 1)), ("גידול כולל %", "=G%d" % (NT + 1))]
    for j, (lb, fx) in enumerate(tops):
        ws.cell(5, 1 + j * 2 if False else 2 + j, lb)
        ws.cell(6, 2 + j, fx)
        for rr in (5, 6):
            x = ws.cell(rr, 2 + j); x.border = BD; x.font = F(bold=True)
            x.alignment = Alignment(horizontal="center", wrap_text=True)
        ws.cell(5, 2 + j).fill = HDR; ws.cell(5, 2 + j).font = F(bold=True, color="FFFFFF")
        ws.cell(6, 2 + j).number_format = NP if "%" in lb else NU
        ws.cell(6, 2 + j).fill = GR
    ws.row_dimensions[5].height = 30
    exp26 = sum(chk[c][0] for c in codes); exp27 = sum(chk[c][1] for c in codes)
    ws["H4"] = "בקרה מול קבצי התקציב"; ws["H4"].font = F(bold=True)
    ws["H5"] = "Σ יח' 2026 = Σ בסיס כל הערוצים (%s)" % format(round(exp26), ","); ws["I5"] = "=ABS(D%d-%r)<1" % (GT, round(exp26, 4))
    ws["H6"] = "Σ יח' 2027 קיים = Σ תקציב קיים בקבצים (%s)" % format(round(exp27), ","); ws["I6"] = "=ABS(E%d-%r)<1" % (GT, round(exp27, 4))
    for c in ("H5", "H6"):
        ws[c].font = F()
    for c in ("I5", "I6"):
        ws[c].font = F(bold=True)
    widths = {1: 16, 2: 34, 3: 11, 4: 13, 5: 13, 6: 11, 7: 9, 8: 9, 9: 12}
    for c, w in widths.items():
        ws.column_dimensions[L(c)].width = w
    for c in range(C27, LAST + 1):
        ws.column_dimensions[L(c)].width = 9
    ws.column_dimensions.group(L(C27), L(LAST), outline_level=1, hidden=True)
    ws.freeze_panes = ws.cell(GT + 1, 3)
    ws.sheet_properties.outlinePr.summaryBelow = False
    ws.sheet_properties.outlinePr.summaryRight = False
    ws.auto_filter.ref = None
    wb.save(a.out)
    print("families", len(forder), "skus", len(sku), "multi-family items", multi_fam[:10], len(multi_fam))
    print(subprocess.run([sys.executable, RECALC, a.out, "180"], capture_output=True, text=True).stdout)


if __name__ == "__main__":
    main()
