#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
build_dec26_summary.py - "סיכום תקציב DEC26": הגיליונות של build_budget_summary (טבלת ערוצים, ABC כסף, ABC יחידות) ועוד:
  * 'איחוד משפחות ומידות' - כל המשפחות מכל הערוצים על בסיס הכמויות החדשות (DEC26). לכל דגם: שורת משפחה ומתחתיה
    פריסת המידות המאוחדת מכל הערוצים (ITEM NO.), יח' 2026/2027 ו-₪ 2026/2027 (₪ 2027 = הכמויות כפול המחיר של כל ערוץ,
    כפי שמחושב בקבצי התקציב). מיון: משפחות ומידות לפי יח' 2027 מהגדול לקטן.
  * 'מוצרים חדשים - איחוד' - המוצרים החדשים מאוחדים לפי שם מכל הערוצים, ומפורקים למידות לפי פריסת המידות של אותה משפחה
    בגיליון 'איחוד משפחות ומידות' (נתח המידה מיח' 2027 של המשפחה). '213 CTS' = חצי 213CTSR וחצי 213CTSL, כל חצי לפי
    המידות שלו. מוצר חדש בלי שם / בלי משפחה קיימת = שורה בלי פירוק.

python3 tools/build_dec26_summary.py --dir outputs --out "outputs/סיכום תקציב DEC26.xlsx"
"""
import argparse, os, subprocess, sys, tempfile
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as L

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import build_units_summary as bus  # noqa: E402

RECALC = "/mnt/skills/public/xlsx/scripts/recalc.py"
SPLIT_HALF = {"213 CTS": [("213CTSR", 0.5), ("213CTSL", 0.5)]}
NEW_ALIAS = {"364 XL+": "364XL+ 0"}   # 364XL+ = מוצר נפרד מ-364 XL, במידה אחת בלבד
FN = "Arial"
F = lambda **k: Font(name=FN, size=k.pop("size", 10), **k)
thin = Side(style="thin", color="BFBFBF"); BD = Border(left=thin, right=thin, top=thin, bottom=thin)
HDR = PatternFill("solid", fgColor="1F4E78"); FAM = PatternFill("solid", fgColor="DDEBF7")
GR = PatternFill("solid", fgColor="FFF2CC"); NEWF = PatternFill("solid", fgColor="E2EFDA")
NU, NM, NP = "#,##0;(#,##0);\"-\"", "₪#,##0;(₪#,##0);\"-\"", "+0.0%;-0.0%;0.0%"
CLS_F = {"A": "C6EFCE", "B": "FFEB9C", "C": "F8CBAD", "X": "D9D9D9"}


def consolidate(ch, codes):
    sku = {}
    for c in codes:
        for item, name, fam, u26, u27, m26, m27 in ch[c]["skus"]:
            s = sku.setdefault(item, dict(name=name, fam={}, u26={}, u27={}, m26={}, m27={}))
            s["fam"][fam] = s["fam"].get(fam, 0) + u27 + 1e-9
            for k, v in (("u26", u26), ("u27", u27), ("m26", m26), ("m27", m27)):
                s[k][c] = s[k].get(c, 0) + v
            if not s["name"] and name:
                s["name"] = name
    fams = {}
    for item, s in sku.items():
        s["f"] = max(s["fam"], key=s["fam"].get)
        for k in ("u26", "u27", "m26", "m27"):
            s["t" + k] = sum(s[k].values())
        fams.setdefault(s["f"], []).append(item)
    ftot = {f: sum(sku[i]["tu27"] for i in its) for f, its in fams.items()}
    forder = sorted(fams, key=lambda f: (-ftot[f], f))
    T = sum(ftot.values())
    cum, fcls = 0.0, {}
    for f in forder:
        fcls[f] = "X" if ftot[f] <= 0 else ("A" if cum / T < bus.THA else ("B" if cum / T < bus.THB else "C"))
        cum += ftot[f]
        its = sorted(fams[f], key=lambda i: (-sku[i]["tu27"], i))
        fams[f] = its
    for f in forder:
        c2 = 0.0
        for i in fams[f]:
            s = sku[i]
            if s["tu27"] <= 0 or fcls[f] == "X":
                s["lab"] = "X"
            else:
                sh = c2 / ftot[f]
                s["lab"] = fcls[f] + ("1" if sh < bus.TS1 else ("2" if sh < bus.TS2 else "3"))
            s["share"] = s["tu27"] / ftot[f] if ftot[f] else 0
            c2 += s["tu27"]
    return sku, fams, forder, fcls, ftot


def hdr_rows(ws, H, cols, groups, LAST):
    for j, h in enumerate(cols):
        ws.cell(H, 1 + j, h); ws.merge_cells(start_row=H, start_column=1 + j, end_row=H + 1, end_column=1 + j)
    for c0, c1, title, labels in groups:
        ws.cell(H, c0, title); ws.merge_cells(start_row=H, start_column=c0, end_row=H, end_column=c1)
        for i, lb in enumerate(labels):
            ws.cell(H + 1, c0 + i, lb)
    for r in (H, H + 1):
        for c in range(1, LAST + 1):
            x = ws.cell(r, c); x.font = F(bold=True, color="FFFFFF"); x.fill = HDR; x.border = BD
            x.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[H + 1].height = 40


def sheet_families(wb, ch, codes, sku, fams, forder, fcls, file_tot):
    ws = wb.create_sheet("איחוד משפחות ומידות")
    ws.sheet_view.rightToLeft = True
    labels = [ch[c]["label"] for c in codes]
    ws["A1"] = "איחוד משפחות ומידות - כל הערוצים, על בסיס הכמויות החדשות (DEC26): יחידות וכסף 2027"
    ws["A1"].font = F(size=14, bold=True)
    ws["A2"] = ("לכל דגם: שורת משפחה (כחולה) ומתחתיה פריסת המידות המאוחדת מכל הערוצים (ITEM NO.). יח' 2027 = הכמויות החדשות בקבצי "
                "התקציב DEC26 (כולל ההתאמות הידניות; משפחות שסומנו X = 0). ₪ 2027 = תרגום הכמויות לכסף לפי המחיר של כל ערוץ, "
                "כפי שמחושב בקבצי התקציב. יח'/₪ 2026 = הבסיס המנורמל. מיון: משפחות ומידות לפי יח' 2027 מהגדול לקטן. "
                "'נתח מידה' = חלק המידה מיח' 2027 של המשפחה - לפיו מפורקים המוצרים החדשים. תווית מאוחדת לפי יח' 2027 "
                "(A עד 80% מצטבר, B עד 95%; מידה 1 עד 50%, 2 עד 85%). פירוט לפי ערוץ - עמודות מקופלות (+).")
    ws["A2"].font = F(italic=True, color="595959"); ws["A2"].alignment = Alignment(wrap_text=True, vertical="top")
    ws.merge_cells("A2:L2"); ws.row_dimensions[2].height = 62
    H = 8
    cols = ["משפחה / ITEM NO.", "שם פריט", "תווית מאוחדת", "יח' 2026 (בסיס)", "יח' 2027", "גידול יח' %",
            "₪ 2026 (בסיס)", "₪ 2027", "גידול ₪ %", "מחיר ממוצע 2027 ₪/יח'", "נתח מיח' 2027 (כולל)", "נתח מידה במשפחה"]
    n = len(codes)
    CU = len(cols) + 1; CM = CU + n; LAST = CM + n - 1
    hdr_rows(ws, H, cols, [(CU, CM - 1, "יח' 2027 לפי ערוץ", labels), (CM, LAST, "₪ 2027 לפי ערוץ", labels)], LAST)
    GT = H + 2
    r = GT + 1
    for f in forder:
        its = fams[f]
        fr, k0, k1 = r, r + 1, r + len(its)
        ws.cell(fr, 1, f); ws.cell(fr, 2, "משפחה %s - %d מידות" % (f, len(its)))
        ws.cell(fr, 3, "משפחה " + fcls[f] if fcls[f] != "X" else "X")
        for c in [4, 5, 7, 8] + list(range(CU, LAST + 1)):
            ws.cell(fr, c, "=SUBTOTAL(9,%s%d:%s%d)" % (L(c), k0, L(c), k1))
        ws.cell(fr, 12, "=IF(E%d=0,0,1)" % fr)
        for i, it in enumerate(its):
            rr = k0 + i
            s = sku[it]
            ws.cell(rr, 1, it); ws.cell(rr, 2, s["name"]); ws.cell(rr, 3, s["lab"])
            ws.cell(rr, 4, s["tu26"]); ws.cell(rr, 7, s["tm26"])
            for j, c in enumerate(codes):
                if c in s["u27"]:
                    ws.cell(rr, CU + j, s["u27"][c]); ws.cell(rr, CM + j, s["m27"][c])
            ws.cell(rr, 5, "=SUM(%s%d:%s%d)" % (L(CU), rr, L(CM - 1), rr))
            ws.cell(rr, 8, "=SUM(%s%d:%s%d)" % (L(CM), rr, L(LAST), rr))
            ws.cell(rr, 12, "=IF($E$%d=0,0,E%d/$E$%d)" % (fr, rr, fr))
            ws.row_dimensions[rr].outlineLevel = 1
        for rr in range(fr, k1 + 1):
            ws.cell(rr, 6, '=IF(D%d=0,"",E%d/D%d-1)' % (rr, rr, rr))
            ws.cell(rr, 9, '=IF(G%d=0,"",H%d/G%d-1)' % (rr, rr, rr))
            ws.cell(rr, 10, '=IF(E%d=0,"",H%d/E%d)' % (rr, rr, rr))
            ws.cell(rr, 11, "=IF($E$%d=0,0,E%d/$E$%d)" % (GT, rr, GT))
            for c in range(1, LAST + 1):
                x = ws.cell(rr, c); x.border = BD; x.font = F(bold=(rr == fr))
                if rr == fr:
                    x.fill = FAM
                x.number_format = (NU if c in (4, 5) or CU <= c < CM else NM if c in (7, 8, 10) or c >= CM
                                   else NP if c in (6, 9) else "0.0%" if c in (11, 12) else "General")
            lab = ws.cell(rr, 3).value or ""
            key = "X" if lab == "X" else lab.replace("משפחה ", "")[:1]
            if key in CLS_F:
                ws.cell(rr, 3).fill = PatternFill("solid", fgColor=CLS_F[key])
            ws.cell(rr, 3).alignment = Alignment(horizontal="center")
        r = k1 + 1
    last = r - 1
    ws.cell(GT, 1, 'סה"כ מוצרים קיימים'); ws.cell(GT, 2, "%d משפחות, %d מידות (מק\"טים)" % (len(forder), len(sku)))
    for c in [4, 5, 7, 8] + list(range(CU, LAST + 1)):
        ws.cell(GT, c, "=SUBTOTAL(9,%s%d:%s%d)" % (L(c), GT + 1, L(c), last))
    ws.cell(GT, 6, '=IF(D%d=0,"",E%d/D%d-1)' % (GT, GT, GT)); ws.cell(GT, 9, '=IF(G%d=0,"",H%d/G%d-1)' % (GT, GT, GT))
    ws.cell(GT, 10, '=IF(E%d=0,"",H%d/E%d)' % (GT, GT, GT)); ws.cell(GT, 11, "=1")
    for c in range(1, LAST + 1):
        x = ws.cell(GT, c); x.fill = GR; x.font = F(bold=True); x.border = BD
        x.number_format = (NU if c in (4, 5) or CU <= c < CM else NM if c in (7, 8, 10) or c >= CM
                           else NP if c in (6, 9) else "0.0%")
    # סיכום ובקרה
    ws["A4"] = "סיכום"; ws["A4"].font = F(bold=True, size=11)
    tops = [("יח' 2026", "=D%d" % GT), ("יח' 2027", "=E%d" % GT), ("גידול יח'", "=F%d" % GT),
            ("₪ 2026", "=G%d" % GT), ("₪ 2027", "=H%d" % GT), ("גידול ₪", "=I%d" % GT)]
    for j, (lb, fx) in enumerate(tops):
        a, b = ws.cell(5, 2 + j, lb), ws.cell(6, 2 + j, fx)
        a.fill = HDR; a.font = F(bold=True, color="FFFFFF"); b.fill = GR; b.font = F(bold=True)
        for x in (a, b):
            x.border = BD; x.alignment = Alignment(horizontal="center")
        b.number_format = NP if "גידול" in lb else (NM if "₪" in lb else NU)
    ws["I4"] = "בקרה מול קבצי התקציב DEC26"; ws["I4"].font = F(bold=True)
    for rr, lb, col, v in ((5, "Σ יח' 2027 = Σ תקציב קיים בקבצים", "E", file_tot[0]), (6, "Σ ₪ 2027 = Σ תקציב קיים בקבצים", "H", file_tot[1])):
        ws.cell(rr, 9, "%s (%s)" % (lb, format(round(v), ","))).font = F()
        ws.cell(rr, 12, "=ABS(%s%d-%r)<1" % (col, GT, round(v, 4))).font = F(bold=True)
    for c, w in {1: 16, 2: 34, 3: 11, 4: 12, 5: 12, 6: 9, 7: 13, 8: 13, 9: 9, 10: 11, 11: 9, 12: 10}.items():
        ws.column_dimensions[L(c)].width = w
    for c in range(CU, LAST + 1):
        ws.column_dimensions[L(c)].width = 10
    ws.column_dimensions.group(L(CU), L(LAST), outline_level=1, hidden=True)
    ws.freeze_panes = ws.cell(GT + 1, 3)
    ws.sheet_properties.outlinePr.summaryBelow = False
    ws.sheet_properties.outlinePr.summaryRight = False
    return ws


def match_new(name, sku, fams):
    key = bus.k_(name)
    if key in SPLIT_HALF:
        return "half", [(f, w) for f, w in SPLIT_HALF[key] if f in fams]
    if NEW_ALIAS.get(key) in sku:
        return "sku", [(NEW_ALIAS[key], 1.0)]
    if key in sku:
        return "sku", [(key, 1.0)]
    if key in fams:
        return "fam", [(key, 1.0)]
    t = key.split(" ")[0]
    if t in fams:
        return "fam", [(t, 1.0)]
    return "none", []


def sheet_new(wb, ch, codes, sku, fams, new_tot):
    ws = wb.create_sheet("מוצרים חדשים - איחוד")
    ws.sheet_view.rightToLeft = True
    ws["A1"] = "מוצרים חדשים 2027 - איחוד מכל הערוצים ופירוק למידות"
    ws["A1"].font = F(size=14, bold=True)
    ws["A2"] = ("מוצר חדש עם שם מאוחד מכל הערוצים (שורה ירוקה) ומפורק למידות לפי 'נתח מידה במשפחה' של אותה משפחה בגיליון "
                "'איחוד משפחות ומידות' (נתח מיח' 2027 המאוחדות). ₪ מתחלק באותו יחס. '213 CTS' = חצי 213CTSR וחצי 213CTSL, "
                "כל חצי לפי המידות שלו. שם שהוא מק\"ט קיים - בלי פירוק. מוצר חדש בלי שם או בלי משפחה קיימת - שורה אחת בלי מידות. "
                "פירוט יח' לפי ערוץ - עמודות מקופלות (+).")
    ws["A2"].font = F(italic=True, color="595959"); ws["A2"].alignment = Alignment(wrap_text=True, vertical="top")
    ws.merge_cells("A2:H2"); ws.row_dimensions[2].height = 50
    groups = {}
    unnamed = []
    for c in codes:
        un = [x for x in ch[c]["new"] if not x[3]]
        if un:
            unnamed.append((c, len(un), sum(x[1] for x in un), sum(x[2] for x in un)))
        for nm, u, m, named in ch[c]["new"]:
            if not named:
                continue
            g = groups.setdefault(bus.k_(nm), dict(u={}, m={}))
            g["u"][c] = g["u"].get(c, 0) + u
            g["m"][c] = g["m"].get(c, 0) + m
    order = sorted(groups, key=lambda k: (-sum(groups[k]["u"].values()), k))
    H = 7
    cols = ["מוצר חדש / ITEM NO.", "משפחה לפירוק", "אופן פירוק", "נתח מידה", "יח' 2027", "₪ 2027", "מחיר ממוצע ₪/יח'", "ערוצים"]
    n = len(codes)
    CU = len(cols) + 1; LAST = CU + n - 1
    hdr_rows(ws, H, cols, [(CU, LAST, "יח' 2027 לפי ערוץ (לפני פירוק)", [ch[c]["label"] for c in codes])], LAST)
    MODE = {"half": "חצי ימין / חצי שמאל, לפי מידות", "fam": "לפי מידות המשפחה", "sku": "מק\"ט קיים / מידה אחת - בלי פירוק",
            "none": "אין משפחה קיימת - בלי פירוק"}
    r = H + 2
    first = r
    grp_rows, report = [], []
    for k in order:
        g = groups[k]
        mode, targets = match_new(k, sku, fams)
        gr = r
        grp_rows.append(gr)
        U, M = sum(g["u"].values()), sum(g["m"].values())
        ws.cell(gr, 1, k); ws.cell(gr, 2, (sku[targets[0][0]]["f"] if mode == "sku" else " + ".join(t for t, _ in targets)) if mode != "none" else "-")
        ws.cell(gr, 3, MODE[mode]); ws.cell(gr, 5, U); ws.cell(gr, 6, M)
        ws.cell(gr, 7, '=IF(E%d=0,"",F%d/E%d)' % (gr, gr, gr)); ws.cell(gr, 8, len(g["u"]))
        for j, c in enumerate(codes):
            if c in g["u"]:
                ws.cell(gr, CU + j, g["u"][c])
        for c in range(1, LAST + 1):
            x = ws.cell(gr, c); x.fill = NEWF; x.font = F(bold=True); x.border = BD
            x.number_format = NM if c in (6, 7) else NU
        rows = []
        if mode in ("half", "fam"):
            for f, w in targets:
                for it in fams[f]:
                    sh = sku[it]["share"] * w
                    if sh > 0:
                        rows.append((it, f, sh))
            rows.sort(key=lambda x: -x[2])
        report.append((k, MODE[mode], len(rows)))
        for i, (it, f, sh) in enumerate(rows):
            rr = gr + 1 + i
            ws.cell(rr, 1, it); ws.cell(rr, 2, f); ws.cell(rr, 3, sku[it]["name"]); ws.cell(rr, 4, sh)
            ws.cell(rr, 5, "=$E$%d*D%d" % (gr, rr)); ws.cell(rr, 6, "=$F$%d*D%d" % (gr, rr))
            ws.cell(rr, 7, '=IF(E%d=0,"",F%d/E%d)' % (rr, rr, rr))
            for c in range(1, 9):
                x = ws.cell(rr, c); x.font = F(); x.border = BD
                x.number_format = "0.0%" if c == 4 else (NM if c in (6, 7) else NU)
            ws.row_dimensions[rr].outlineLevel = 1
        if rows:
            ck = gr + len(rows) + 1
            ws.cell(ck, 1, "בקרת פירוק"); ws.cell(ck, 4, "=SUM(D%d:D%d)" % (gr + 1, ck - 1))
            ws.cell(ck, 5, "=ABS(SUM(E%d:E%d)-E%d)<0.01" % (gr + 1, ck - 1, gr))
            for c in range(1, 6):
                ws.cell(ck, c).font = F(italic=True, color="808080")
            ws.cell(ck, 4).number_format = "0.0%"
            ws.row_dimensions[ck].outlineLevel = 1
            r = ck + 1
        else:
            r = gr + 1
    named_last = r - 1
    r += 1
    ws.cell(r, 1, "מוצרים חדשים ללא שם (לא מפורקים)").font = F(bold=True, size=11)
    r += 1
    un0 = r
    for c, cnt, u, m in unnamed:
        ws.cell(r, 1, "%s - %d מוצרים חדשים ללא שם" % (ch[c]["label"], cnt)); ws.cell(r, 3, "ללא שם - בלי פירוק")
        ws.cell(r, 5, u); ws.cell(r, 6, m); ws.cell(r, 7, '=IF(E%d=0,"",F%d/E%d)' % (r, r, r)); ws.cell(r, 8, 1)
        ws.cell(r, CU + codes.index(c), u)
        for cc in range(1, LAST + 1):
            x = ws.cell(r, cc); x.border = BD; x.font = F(); x.number_format = NM if cc in (6, 7) else NU
        r += 1
    un1 = r - 1
    TT = r + 1
    gl = ",".join("E%d" % g for g in grp_rows); glm = ",".join("F%d" % g for g in grp_rows)
    ws.cell(TT, 1, 'סה"כ מוצרים חדשים עם שם'); ws.cell(TT, 5, "=SUM(%s)" % gl); ws.cell(TT, 6, "=SUM(%s)" % glm)
    ws.cell(TT + 1, 1, 'סה"כ מוצרים חדשים ללא שם'); ws.cell(TT + 1, 5, "=SUM(E%d:E%d)" % (un0, un1)); ws.cell(TT + 1, 6, "=SUM(F%d:F%d)" % (un0, un1))
    ws.cell(TT + 2, 1, 'סה"כ מוצרים חדשים 2027'); ws.cell(TT + 2, 5, "=E%d+E%d" % (TT, TT + 1)); ws.cell(TT + 2, 6, "=F%d+F%d" % (TT, TT + 1))
    ws.cell(TT + 2, 7, '=IF(E%d=0,"",F%d/E%d)' % (TT + 2, TT + 2, TT + 2))
    ws.cell(TT + 3, 1, "בקרה: = Σ מוצרים חדשים בקבצי התקציב (%s יח' / ₪%s)" % (format(round(new_tot[0]), ","), format(round(new_tot[1]), ",")))
    ws.cell(TT + 3, 5, "=ABS(E%d-%r)<1" % (TT + 2, round(new_tot[0], 4))); ws.cell(TT + 3, 6, "=ABS(F%d-%r)<1" % (TT + 2, round(new_tot[1], 4)))
    for rr in range(TT, TT + 4):
        for cc in range(1, 9):
            x = ws.cell(rr, cc); x.fill = GR; x.font = F(bold=True); x.border = BD
            x.number_format = NM if cc in (6, 7) else NU
    ws["A4"] = "סיכום"; ws["A4"].font = F(bold=True, size=11)
    for j, (lb, fx, nf) in enumerate((("יח' חדשים", "=E%d" % (TT + 2), NU), ("₪ חדשים", "=F%d" % (TT + 2), NM),
                                      ("מוצרים עם שם", str(len(order)), NU), ("מתוכם מפורקים למידות", "=COUNTIF(C%d:C%d,\"לפי*\")+COUNTIF(C%d:C%d,\"חצי*\")" % (first, named_last, first, named_last), NU))):
        a, b = ws.cell(4, 3 + j * 2, lb), ws.cell(5, 3 + j * 2, fx if fx.startswith("=") else int(fx))
        a.font = F(bold=True); b.font = F(bold=True); b.number_format = nf; b.fill = GR
    for c, w in {1: 26, 2: 18, 3: 30, 4: 9, 5: 11, 6: 13, 7: 11, 8: 8}.items():
        ws.column_dimensions[L(c)].width = w
    for c in range(CU, LAST + 1):
        ws.column_dimensions[L(c)].width = 9
    ws.column_dimensions.group(L(CU), L(LAST), outline_level=1, hidden=True)
    ws.freeze_panes = ws.cell(H + 2, 2)
    ws.sheet_properties.outlinePr.summaryBelow = False
    return report


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--dir", required=True)
    ap.add_argument("--out", required=True)
    a = ap.parse_args()
    tmp = os.path.join(tempfile.mkdtemp(), "s.xlsx")
    subprocess.run([sys.executable, os.path.join(HERE, "build_budget_summary.py"), "--dir", a.dir, "--out", tmp],
                   check=True, capture_output=True)
    ch, chk = bus.read(a.dir)
    codes = ["SP", "BE", "ME", "PH", "ORT", "PHS"] + [c for c in ch if c.startswith("DIS ")] + ["CLA", "OTH", "ONIL"]
    for c in codes:
        assert abs(sum(s[4] for s in ch[c]["skus"]) - chk[c][1]) < 1, c
    sku, fams, forder, fcls, ftot = consolidate(ch, codes)
    file_tot = (sum(s[4] for c in codes for s in ch[c]["skus"]), sum(s[6] for c in codes for s in ch[c]["skus"]))
    new_tot = (sum(x[1] for c in codes for x in ch[c]["new"]), sum(x[2] for c in codes for x in ch[c]["new"]))
    wb = openpyxl.load_workbook(tmp)
    sheet_families(wb, ch, codes, sku, fams, forder, fcls, file_tot)
    report = sheet_new(wb, ch, codes, sku, fams, new_tot)
    wb.save(a.out)
    print("families", len(forder), "skus", len(sku), "file totals", file_tot, "new", new_tot)
    for x in report:
        print(" new:", x)
    print(subprocess.run([sys.executable, RECALC, a.out, "300"], capture_output=True, text=True).stdout[-200:])


if __name__ == "__main__":
    main()
