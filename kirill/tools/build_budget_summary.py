#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
build_budget_summary.py - קובץ "סיכום תקציב":
  גיליון 1 'סיכום ערוצים 2027' - טבלת הסיכום (build_channel_summary.py).
  גיליון 2 'A B C חדשים' - איחוד תקציב 2027 (יח' + ₪) של כל משפחה מכל הערוצים (בלי פירוק למידות/תוויות),
     סיווג מאוחד A/B/C לפי נתח מצטבר של ₪ 2027 (ספים = תאי קלט, ברירת מחדל 80%/95%, אותו כלל כמו F1),
     עמודת סיווג לכל ערוץ; באדום: ערוץ שבו המשפחה B והמאוחד A, או C והמאוחד A/B - וגם שורת המשפחה.
     מתחת: המוצרים החדשים לפי ערוץ (לא נכנסים לסיווג). משלוחים (ONIL) ולקוחות חדשים (OTH) - רק בגיליון 1.

python3 tools/build_budget_summary.py --dir outputs --out "outputs/סיכום תקציב.xlsx"
"""
import argparse, os, subprocess, sys, tempfile
import openpyxl
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import build_units_summary as bus  # noqa: E402
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.formatting.rule import FormulaRule
from openpyxl.utils import get_column_letter as GL
from openpyxl.comments import Comment

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
RECALC = "/mnt/skills/public/xlsx/scripts/recalc.py"
F1 = [("2026-12-04-תקציב-2027-SP-BE-ME DEC26.xlsx", ["SP", "BE", "ME"]), ("תקציב PAR-PHS-ORT DEC26.xlsx", ["PH", "ORT", "PHS"]),
      ("CLA-OTH תקציב DEC26.xlsx", ["CLA", "OTH"]), ("ONIL תקציב DEC26.xlsx", ["ONIL"])]
ORDER_TAIL = ["CLA", "OTH", "ONIL"]


def key(v):
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).strip()


def read_all(d):
    ch = {}   # code -> dict(fam={fam: [cls,u,m]}, new=[(name,u,m)], label)
    for fn, codes in F1:
        wb = openpyxl.load_workbook(os.path.join(d, fn), data_only=True)
        for c in codes:
            fam = wb["משפחות " + c]
            fams, r = {}, 4
            while fam.cell(r, 1).value != 'סה"כ':
                fams[key(fam.cell(r, 1).value)] = [fam.cell(r, 8).value, fam.cell(r, 15).value or 0, fam.cell(r, 16).value or 0]
                r += 1
            b = wb["תקציב 2027 " + c]
            new = []
            for rr in range(1, b.max_row + 1):
                nm = b.cell(rr, 2).value
                if isinstance(nm, str) and nm.startswith("מוצר חדש #") and isinstance(b.cell(rr, 20).value, (int, float)):
                    dn = b.cell(rr, 4).value
                    new.append((dn if dn and dn != "שם משפחה (להשלמה)" else nm, b.cell(rr, 5).value, b.cell(rr, 19).value, b.cell(rr, 20).value))
            # מק"טים שמשויכים בסיכומים למשפחה אחרת (build_units_summary.canon, למשל 364XL+) - מעבירים את הכמות/₪
            for rr in range(5, b.max_row + 1):
                if b.cell(rr, 25).value == "SKU":
                    it, nm0, f0 = bus.k_(b.cell(rr, 3).value), b.cell(rr, 2).value, key(b.cell(rr, 4).value)
                    f1 = bus.canon(it, nm0, f0)[1]
                    if f1 != f0:
                        u, m = b.cell(rr, 19).value or 0, b.cell(rr, 20).value or 0
                        fams[f0][1] -= u; fams[f0][2] -= m
                        tgt = fams.setdefault(f1, [fams[f0][0], 0, 0])
                        tgt[1] += u; tgt[2] += m
            ch[c] = dict(fam=fams, new=new, label=c, file=fn)
    wb = openpyxl.load_workbook(os.path.join(d, "DIS DEC26.xlsx"), data_only=True)
    for sh in wb.sheetnames[2:14]:
        ws = wb[sh]
        fams, new = {}, []
        for rr in range(19, ws.max_row + 1):
            b2 = ws.cell(rr, 2).value
            if isinstance(b2, str) and b2.startswith("משפחה ") and ws.cell(rr, 3).value is not None:
                k = key(ws.cell(rr, 3).value)
                assert k not in fams, (sh, k)
                fams[k] = [ws.cell(rr, 4).value, ws.cell(rr, 20).value or 0, ws.cell(rr, 21).value or 0]
            elif isinstance(b2, str) and b2.startswith("מוצר חדש #") and isinstance(ws.cell(rr, 21).value, (int, float)):
                new.append((b2, ws.cell(rr, 4).value, ws.cell(rr, 20).value, ws.cell(rr, 21).value))
        ch["DIS " + sh] = dict(fam=fams, new=new, label=sh, file="DIS DEC26.xlsx")
    return ch


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--dir", required=True)
    ap.add_argument("--out", required=True)
    a = ap.parse_args()
    tmp = os.path.join(tempfile.mkdtemp(), "sum.xlsx")
    subprocess.run([sys.executable, os.path.join(os.path.dirname(os.path.abspath(__file__)), "build_channel_summary.py"),
                    "--dir", a.dir, "--out", tmp], check=True, capture_output=True)
    ch = read_all(a.dir)
    codes = ["SP", "BE", "ME", "PH", "ORT", "PHS"] + [c for c in ch if c.startswith("DIS ")] + ORDER_TAIL
    allf = {}
    for c in codes:
        for k, (cl, u, m) in ch[c]["fam"].items():
            allf.setdefault(k, {})[c] = (cl, u, m)
    wb = openpyxl.load_workbook(tmp)
    s1 = wb.active
    gt = next(r for r in range(1, s1.max_row + 1) if s1.cell(r, 1).value == 'סה"כ כל הערוצים')

    def fam_sheet(by, title, other):
        MI = 2 if by == "m" else 1            # אינדקס במבנה (cls, u, m)
        MC = "C" if by == "m" else "B"        # עמודת המדד בגיליון
        BYW = "₪ 2027" if by == "m" else "יח' 2027"
        fam_order = sorted(allf, key=lambda k: (-sum(v[MI] for v in allf[k].values()), k))

        ws = wb.create_sheet(title)
        ws.sheet_view.rightToLeft = True
        FN = "Arial"
        F = lambda **k: Font(name=FN, size=k.pop("size", 10), **k)
        thin = Side(style="thin", color="BFBFBF"); BD = Border(left=thin, right=thin, top=thin, bottom=thin)
        HDR = PatternFill("solid", fgColor="1F4E78"); GR = PatternFill("solid", fgColor="FFF2CC")
        RED_F = PatternFill("solid", fgColor="FFC7CE"); RED_T = Font(name=FN, size=10, bold=True, color="C00000")
        NU, NP = "#,##0;(#,##0);\"-\"", "0.0%"
        ws["A1"] = "תקציב 2027 - איחוד משפחות מכל הערוצים, סיווג A/B/C מאוחד לפי %s (מהגדול לקטן), ומוצרים חדשים" % ("כסף" if by == "m" else "יחידות")
        ws["A1"].font = F(size=14, bold=True)
        ws["A2"] = ("כל משפחה = סכום תקציב 2027 (יח' ו-₪) שלה בכל הערוצים, בלי פירוק למידות/תוויות. סיווג מאוחד לפי נתח מצטבר של " + BYW + " "
                    "(ממוין מהגדולה לקטנה): A כשהנתח המצטבר לפני המשפחה < סף A, B < סף B, אחרת C. עמודות הערוצים = הסיווג המקורי "
                    "של המשפחה בכל ערוץ (לפי ₪ של הלקוח עצמו). אדום = בערוץ הזה המשפחה B והמאוחד A, או C והמאוחד A/B. "
                    "עמודות I-J: הסיווג המאוחד בגיליון '" + other + "' והאם הוא שונה (כתום).")
        ws["A2"].font = F(italic=True, color="595959")
        ws["A3"] = "סף A (נתח מצטבר)"; ws["B3"] = 0.8
        ws["C3"] = "סף B (נתח מצטבר)"; ws["D3"] = 0.95
        for c in ("B3", "D3"):
            ws[c].font = F(color="0000FF", bold=True); ws[c].number_format = "0%"; ws[c].fill = PatternFill("solid", fgColor="FFFFE0")
        for c in ("A3", "C3"):
            ws[c].font = F(bold=True)
        THA, THB = "$B$3", "$D$3"

        # כותרת הטבלה
        H = 12
        D0 = H + 2
        D1 = D0 + len(fam_order) - 1
        fixed = ["משפחה", "סה\"כ יח' 2027", "סה\"כ ₪ 2027", "נתח " + ("₪" if by == "m" else "יח'"), "נתח מצטבר (כולל)",
                 "סיווג מאוחד (" + ("כסף" if by == "m" else "יחידות") + ")", "ערוצים לשדרוג (אדום)", "מס' ערוצים",
                 "סיווג לפי " + ("יחידות" if by == "m" else "כסף"), "שונה?"]
        for j, h in enumerate(fixed):
            ws.cell(H, 1 + j, h); ws.merge_cells(start_row=H, start_column=1 + j, end_row=H + 1, end_column=1 + j)
        C_CLS = len(fixed) + 1
        C_M = C_CLS + len(codes)
        C_U = C_M + len(codes)
        ws.cell(H, C_CLS, "סיווג המשפחה בכל ערוץ (מקורי)")
        ws.merge_cells(start_row=H, start_column=C_CLS, end_row=H, end_column=C_M - 1)
        ws.cell(H, C_M, "₪ 2027 לפי ערוץ")
        ws.merge_cells(start_row=H, start_column=C_M, end_row=H, end_column=C_U - 1)
        ws.cell(H, C_U, "יח' 2027 לפי ערוץ")
        ws.merge_cells(start_row=H, start_column=C_U, end_row=H, end_column=C_U + len(codes) - 1)
        for i, c in enumerate(codes):
            for base in (C_CLS, C_M, C_U):
                ws.cell(H + 1, base + i, ch[c]["label"] if not c.startswith("DIS ") else "DIS " + ch[c]["label"])
        LAST = C_U + len(codes) - 1
        for r in (H, H + 1):
            for c in range(1, LAST + 1):
                x = ws.cell(r, c); x.font = F(bold=True, color="FFFFFF"); x.fill = HDR; x.border = BD
                x.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.row_dimensions[H + 1].height = 42
        L = GL
        cls_rng = lambda r: "%s%d:%s%d" % (L(C_CLS), r, L(C_M - 1), r)
        for i, k in enumerate(fam_order):
            r = D0 + i
            ws.cell(r, 1, k)
            for j, c in enumerate(codes):
                v = allf[k].get(c)
                if v:
                    ws.cell(r, C_CLS + j, v[0])
                    ws.cell(r, C_M + j, round(v[2], 2))
                    ws.cell(r, C_U + j, round(v[1], 2))
            ws.cell(r, 2, "=SUM(%s%d:%s%d)" % (L(C_U), r, L(LAST), r))
            ws.cell(r, 3, "=SUM(%s%d:%s%d)" % (L(C_M), r, L(C_U - 1), r))
            ws.cell(r, 4, "=IF($%s$%d=0,0,%s%d/$%s$%d)" % (MC, D1 + 1, MC, r, MC, D1 + 1))
            ws.cell(r, 9, "=IFERROR(INDEX('%s'!$F$%d:$F$%d,MATCH($A%d,'%s'!$A$%d:$A$%d,0)),\"\")" % (other, D0, D1, r, other, D0, D1))
            ws.cell(r, 10, '=IF(I%d=F%d,"","שונה")' % (r, r))
            ws.cell(r, 5, "=SUM($D$%d:D%d)" % (D0, r))
            ws.cell(r, 6, '=IF(%s%d<=0,"X",IF(E%d-D%d<%s,"A",IF(E%d-D%d<%s,"B","C")))' % (MC, r, r, r, THA, r, r, THB))
            rg = cls_rng(r)
            ws.cell(r, 7, '=SUMPRODUCT((%s="B")*(F%d="A")+(%s="C")*((F%d="A")+(F%d="B")))' % (rg, r, rg, r, r))
            ws.cell(r, 8, '=COUNTA(%s)' % rg)
            for c in range(1, LAST + 1):
                x = ws.cell(r, c); x.border = BD; x.font = F()
                if c in (2, 3) or c >= C_M:
                    x.number_format = NU
                if c in (4, 5):
                    x.number_format = NP
                if C_CLS <= c < C_M or c in (6, 7, 8, 9, 10):
                    x.alignment = Alignment(horizontal="center")
            ws.cell(r, 6).font = F(bold=True)
        TR = D1 + 1
        ws.cell(TR, 1, 'סה"כ (%d משפחות)' % len(fam_order))
        for c in [2, 3] + list(range(C_M, LAST + 1)):
            ws.cell(TR, c, "=SUM(%s%d:%s%d)" % (L(c), D0, L(c), D1))
        ws.cell(TR, 4, "=SUM(D%d:D%d)" % (D0, D1))
        ws.cell(TR, 7, '=COUNTIF(G%d:G%d,">0")&" משפחות"' % (D0, D1))
        for c in range(1, LAST + 1):
            x = ws.cell(TR, c); x.fill = GR; x.font = F(bold=True); x.border = BD
            if c in (2, 3) or c >= C_M:
                x.number_format = NU
            if c == 4:
                x.number_format = NP
        # עיצוב מותנה: אדום
        data = "%s%d:%s%d" % (L(C_CLS), D0, L(C_M - 1), D1)
        tl = "%s%d" % (L(C_CLS), D0)
        ws.conditional_formatting.add(data, FormulaRule(
            formula=['OR(AND(%s="B",$F%d="A"),AND(%s="C",OR($F%d="A",$F%d="B")))' % (tl, D0, tl, D0, D0)],
            fill=RED_F, font=RED_T))
        ws.conditional_formatting.add("A%d:H%d" % (D0, D1), FormulaRule(formula=["$G%d>0" % D0], fill=RED_F, font=RED_T))
        ORG_F = PatternFill("solid", fgColor="FCE4D6"); ORG_T = Font(name=FN, size=10, bold=True, color="C65911")
        ws.conditional_formatting.add("I%d:J%d" % (D0, D1), FormulaRule(formula=['$J%d="שונה"' % D0], fill=ORG_F, font=ORG_T))
        ws.cell(TR, 10, '=COUNTIF(J%d:J%d,"שונה")' % (D0, D1))
        ws["A11"] = ('="משפחות שהסיווג המאוחד שלהן שונה בין כסף ליחידות: "&COUNTIF(J%d:J%d,"שונה")&" (עמודות I-J, כתום)"'
                     % (D0, D1))
        ws["A11"].font = Font(name=FN, size=10, bold=True, color="C65911")
        # סיכום לפי סיווג (שורות 5-10)
        ws["A5"] = "סיכום לפי סיווג מאוחד"; ws["A5"].font = F(bold=True, size=11)
        hdr = ["סיווג מאוחד", "משפחות", "יח' 2027", "₪ 2027", "נתח " + ("₪" if by == "m" else "יח'"), "משפחות באדום (עלו בסיווג)",
               "₪ לפי הסיווג המקורי בערוצים", "הפרש ₪ (מאוחד - מקורי)"]
        for j, h in enumerate(hdr):
            x = ws.cell(6, 1 + j, h); x.font = F(bold=True, color="FFFFFF"); x.fill = HDR; x.border = BD
            x.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.row_dimensions[6].height = 30
        FR = lambda col: "%s%d:%s%d" % (col, D0, col, D1)
        for i, k in enumerate("ABC"):
            r = 7 + i
            ws.cell(r, 1, k)
            ws.cell(r, 2, '=COUNTIF(%s,"%s")' % (FR("F"), k))
            ws.cell(r, 3, '=SUMIF(%s,"%s",%s)' % (FR("F"), k, FR("B")))
            ws.cell(r, 4, '=SUMIF(%s,"%s",%s)' % (FR("F"), k, FR("C")))
            ws.cell(r, 5, ("=IF($D$10=0,0,D%d/$D$10)" if by == "m" else "=IF($C$10=0,0,C%d/$C$10)") % r)
            ws.cell(r, 6, '=COUNTIFS(%s,"%s",%s,">0")' % (FR("F"), k, FR("G")))
            ws.cell(r, 7, '=SUMIF(%s,"%s",%s)' % (data, k, "%s%d:%s%d" % (L(C_M), D0, L(C_U - 1), D1)))
            ws.cell(r, 8, "=D%d-G%d" % (r, r))
        ws.cell(10, 1, 'סה"כ')
        for c in range(2, 9):
            if c != 5:
                ws.cell(10, c, "=SUM(%s7:%s9)" % (L(c), L(c)))
        ws.cell(10, 5, "=SUM(E7:E9)")
        for r in range(7, 11):
            for c in range(1, 9):
                x = ws.cell(r, c); x.border = BD; x.font = F(bold=(r == 10))
                x.number_format = NP if c == 5 else NU
                if r == 10:
                    x.fill = GR
        ws["J6"] = "בקרה"; ws["J6"].font = F(bold=True)
        cA, cB, cC = (L(s1_col) for s1_col in (4, 6, 8))
        ws["J7"] = "Σ ₪ משפחות = Σ A+B+C קיים בגיליון הסיכום"
        ws["K7"] = "=ABS(D10-('%s'!%s%d+'%s'!%s%d+'%s'!%s%d))<1" % (s1.title, cA, gt, s1.title, cB, gt, s1.title, cC, gt)
        ws["J8"] = "Σ יח' משפחות = Σ A+B+C קיים בגיליון הסיכום"
        ws["K8"] = "=ABS(C10-('%s'!C%d+'%s'!E%d+'%s'!G%d))<1" % (s1.title, gt, s1.title, gt, s1.title, gt)
        for c in ("J7", "J8"):
            ws[c].font = F()
        for c in ("K7", "K8"):
            ws[c].font = F(bold=True)

        # מוצרים חדשים
        NR = TR + 3
        ws.cell(NR, 1, "מוצרים חדשים לפי ערוץ (לא נכנסים לסיווג המאוחד; בכל הערוצים מוצר חדש = A)").font = F(bold=True, size=11)
        nh = ["ערוץ", "מוצר", "סיווג", "יח' 2027", "₪ 2027"]
        for j, h in enumerate(nh):
            x = ws.cell(NR + 1, 1 + j, h); x.font = F(bold=True, color="FFFFFF"); x.fill = HDR; x.border = BD
            x.alignment = Alignment(horizontal="center")
        r = NR + 2
        first = r
        sub_rows = []
        for c in codes:
            lst = ch[c]["new"]
            if not lst:
                continue
            lab = ch[c]["label"] if not c.startswith("DIS ") else "DIS " + ch[c]["label"]
            hr = r
            ws.cell(hr, 1, lab); ws.cell(hr, 2, "%d מוצרים" % len(lst))
            ws.cell(hr, 4, "=SUBTOTAL(9,D%d:D%d)" % (hr + 1, hr + len(lst)))
            ws.cell(hr, 5, "=SUBTOTAL(9,E%d:E%d)" % (hr + 1, hr + len(lst)))
            for cc in range(1, 6):
                x = ws.cell(hr, cc); x.font = F(bold=True); x.fill = PatternFill("solid", fgColor="DDEBF7"); x.border = BD
                x.number_format = NU
            sub_rows.append(hr)
            for i, (nm, cl, u, m) in enumerate(lst):
                rr = hr + 1 + i
                ws.cell(rr, 1, lab); ws.cell(rr, 2, nm); ws.cell(rr, 3, cl); ws.cell(rr, 4, round(u, 2)); ws.cell(rr, 5, round(m, 2))
                for cc in range(1, 6):
                    x = ws.cell(rr, cc); x.font = F(); x.border = BD; x.number_format = NU
                ws.row_dimensions[rr].outlineLevel = 1
            r = hr + len(lst) + 1
        ws.cell(r, 1, 'סה"כ מוצרים חדשים')
        ws.cell(r, 4, "=SUBTOTAL(9,D%d:D%d)" % (first, r - 1))
        ws.cell(r, 5, "=SUBTOTAL(9,E%d:E%d)" % (first, r - 1))
        ws.cell(r, 2, "=COUNTA(B%d:B%d)-%d&\" מוצרים\"" % (first, r - 1, len(sub_rows)))
        for cc in range(1, 6):
            x = ws.cell(r, cc); x.fill = GR; x.font = F(bold=True); x.border = BD; x.number_format = NU
        ws["J9"] = "Σ מוצרים חדשים (₪) = עמודת חדשים בגיליון הסיכום"
        ws["K9"] = "=ABS(E%d-'%s'!J%d)<1" % (r, s1.title, gt)
        ws["J9"].font = F(); ws["K9"].font = F(bold=True)
        ws["J10"] = "כל הבדיקות תקינות"; ws["J10"].font = F(bold=True)
        ws["K10"] = "=AND(K7:K9)"; ws["K10"].font = F(bold=True)
        # רוחב, הקפאה, קיבוץ
        widths = {1: 14, 2: 12, 3: 14, 4: 8, 5: 10, 6: 9, 7: 10, 8: 8}
        for c, w in widths.items():
            ws.column_dimensions[L(c)].width = w
        for c in range(C_CLS, C_M):
            ws.column_dimensions[L(c)].width = 6.5
        for c in range(C_M, LAST + 1):
            ws.column_dimensions[L(c)].width = 10
        ws.column_dimensions.group(L(C_M), L(LAST), outline_level=1, hidden=True)
        ws.column_dimensions["J"].width = max(ws.column_dimensions["J"].width or 0, 6.5)
        ws.freeze_panes = ws.cell(D0, 2)
        ws.sheet_properties.outlinePr.summaryBelow = False
        ws.sheet_properties.outlinePr.summaryRight = False

    fam_sheet("m", "A B C חדשים - כסף", "A B C חדשים - יחידות")
    fam_sheet("u", "A B C חדשים - יחידות", "A B C חדשים - כסף")
    wb.active = 0
    wb.save(a.out)
    print(subprocess.run([sys.executable, RECALC, a.out, "120"], capture_output=True, text=True).stdout)


if __name__ == "__main__":
    main()
