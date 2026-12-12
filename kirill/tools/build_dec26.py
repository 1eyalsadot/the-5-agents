#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
build_dec26.py - גרסת DEC26 של קבצי התקציב: אימוץ השינויים הידניים של המשתמש (12/2026).

החלטות המשתמש:
  * לאמץ את כל השינויים (התאמת משפחה ידנית %, סיווג שהוקלד ידנית כולל X) - בלי לסגור ליעד הכספי.
  * המשפחות שלא שונו קפואות: ה-Shift (B29/C29 בפרמטרים) מוחלף בערך הקבוע מהגרסה הקודמת,
    כך שרק המשפחות שהמשתמש שינה זזות, והתקציב חורג מהיעד בגובה השינויים.
  * שינויי שם: SP 60 -> 61, BE 20 <-> 202. המשפחה החדשה משתמשת בבסיס ובנתונים של הקודמת
    (שם המשפחה ו-ITEM NO. מתעדכנים בגיליון הבסיס ובשורת המשפחה בתקציב).
  * בדיקות 'Σ = יעד' הופכות למידע (הפרש מהיעד) ולא נכללות ב'כל הבדיקות תקינות'.

python3 tools/build_dec26.py --user-main <SP-BE-ME מהמשתמש> --user-co <CLA-OTH מהמשתמש> --prev outputs --out outputs
"""
import argparse, os, re, shutil, subprocess, sys
import openpyxl

RECALC = "/mnt/skills/public/xlsx/scripts/recalc.py"
RENAMES = {"SP": {"60": "61"}, "BE": {"20": "202", "202": "20"}}
NOTE = "DEC26: Shift קפוא (ערך מהגרסה הקודמת) - התקציב לא נסגר ליעד; רק המשפחות ששונו ידנית זזות"


def fix_client(wb, prev_vals, c):
    p = wb["פרמטרים " + c]
    pv = prev_vals["פרמטרים " + c]
    p["B29"] = pv["B29"].value
    p["C29"] = pv["C29"].value
    p["A29"] = "Shift (נק' %) - קבוע DEC26 (הערך מהגרסה הקודמת, לא מחושב מחדש)"
    p["A24"] = NOTE
    fam, bud, base = wb["משפחות " + c], wb["תקציב 2027 " + c], wb["בסיס 2026 " + c]
    changes = []
    # משפחות: שם כטקסט, סיווג באותיות גדולות, החזרת קישורי O/P שנדרסו
    for r in range(4, fam.max_row + 1):
        a = fam.cell(r, 1).value
        if a is None:
            continue
        if isinstance(a, (int, float)):
            fam.cell(r, 1).value = str(int(a))
        h = fam.cell(r, 8).value
        if isinstance(h, str) and not h.startswith("=") and h != h.upper():
            changes.append("%s משפחות %s: סיווג '%s' -> '%s'" % (c, fam.cell(r, 1).value, h, h.upper()))
            fam.cell(r, 8).value = h.upper()
        m = fam.cell(r, 13).value
        if isinstance(m, str) and m.startswith("='תקציב 2027"):
            want_o, want_p = m.replace("$O$", "$S$"), m.replace("$O$", "$T$")
            if fam.cell(r, 15).value != want_o or fam.cell(r, 16).value != want_p:
                changes.append("%s משפחות שורה %d: הוחזר קישור תקציב 2027 (O/P)" % (c, r))
                fam.cell(r, 15).value, fam.cell(r, 16).value = want_o, want_p
    # שינויי שם
    ren = RENAMES.get(c, {})
    if ren:
        for r in range(5, base.max_row + 1):
            f = base.cell(r, 6).value
            if f is not None and str(f) in ren:
                new = ren[str(f)]
                base.cell(r, 6).value = new
                it = str(base.cell(r, 3).value)
                base.cell(r, 3).value = re.sub(r"^" + re.escape(str(f)) + r"(?=\s|$)", new, it)
        for r in range(5, bud.max_row + 1):
            if bud.cell(r, 25).value == "FAM" and str(bud.cell(r, 4).value) in ren:
                old = str(bud.cell(r, 4).value)
                bud.cell(r, 4).value = ren[old]
                changes.append("%s: משפחה %s -> %s (בסיס ונתוני %s)" % (c, old, ren[old], old))
    # בדיקות: Σ = יעד -> מידע בלבד
    ch = wb["בדיקות " + c]
    for r, w in ((4, "יח'"), (5, "₪")):
        ch.cell(r, 1).value = "מידע DEC26: Σ תקציב קיים %s מול יעד קיים (לא נסגר ליעד - החלטת משתמש). עמודה D = הפרש" % w
        ch.cell(r, 4).value = "=B%d-C%d" % (r, r)
        ch.cell(r, 4).number_format = "#,##0;(#,##0)"
    # בדיקות 19/20: סיווג/תווית X ידני מותר
    fr = re.search(r"\$H\$4:\$H\$(\d+)", ch.cell(20, 2).value).group(1)
    br = re.search(r"\$Y\$5:\$Y\$(\d+)", ch.cell(19, 2).value).group(1)
    F, B = "'משפחות %s'!" % c, "'תקציב 2027 %s'!" % c
    xf = lambda col: 'COUNTIFS(%s$H$4:$H$%s,"X",%s$%s$4:$%s$%s,">0")' % (F, fr, F, col, col, fr)
    ch.cell(8, 1).value = ch.cell(8, 1).value + " - פרט למשפחות שסומנו X ידנית"
    ch.cell(8, 3).value = "=" + xf("M")
    ch.cell(9, 1).value = ch.cell(9, 1).value + " - פרט למשפחות שסומנו X ידנית"
    ch.cell(9, 3).value = "=" + xf("N")
    ch.cell(19, 1).value = "כל מק\"ט פעיל קיבל תווית (A1..C3), פרט למשפחות שסומנו X ידנית"
    ch.cell(19, 3).value = ('=COUNTIFS(%s$Y$5:$Y$%s,"SKU",%s$M$5:$M$%s,">0")-COUNTIFS(%s$Y$5:$Y$%s,"SKU",%s$M$5:$M$%s,">0",%s$E$5:$E$%s,"X")'
                            % (B, br, B, br, B, br, B, br, B, br))
    ch.cell(20, 1).value = "כל משפחה עם בסיס > 0 קיבלה סיווג A/B/C, או X ידני"
    ch.cell(20, 3).value = "=COUNTIF(%s$E$4:$E$%s,\">0\")-%s" % (F, fr, xf("E"))
    ch.cell(19, 3).value = (ch.cell(19, 3).value or "")
    allr = None
    for r in range(30, ch.max_row + 1):
        if ch.cell(r, 1).value == "כל הבדיקות תקינות":
            allr = r
    f = ch.cell(allr, 4).value
    ch.cell(allr, 4).value = f.replace("AND(D4:", "AND(D6:")
    return changes


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--user-main", required=True)
    ap.add_argument("--user-co", required=True)
    ap.add_argument("--prev", required=True)
    ap.add_argument("--out", required=True)
    a = ap.parse_args()
    log = []
    jobs = [(a.user_main, "2026-12-04-תקציב-2027-SP-BE-ME.xlsx", "2026-12-04-תקציב-2027-SP-BE-ME DEC26.xlsx", ["SP", "BE", "ME"]),
            (a.user_co, "CLA-OTH תקציב.xlsx", "CLA-OTH תקציב DEC26.xlsx", ["CLA", "OTH"])]
    for src, prev, out, codes in jobs:
        wb = openpyxl.load_workbook(src)
        pv = openpyxl.load_workbook(os.path.join(a.prev, prev), data_only=True)
        for c in codes:
            log += fix_client(wb, pv, c)
        dst = os.path.join(a.out, out)
        wb.save(dst)
        print(subprocess.run([sys.executable, RECALC, dst, "300"], capture_output=True, text=True).stdout[-300:])
    for prev, out in (("תקציב PAR-PHS-ORT.xlsx", "תקציב PAR-PHS-ORT DEC26.xlsx"), ("ONIL תקציב.xlsx", "ONIL תקציב DEC26.xlsx"),
                      ("DIS.xlsx", "DIS DEC26.xlsx")):
        shutil.copyfile(os.path.join(a.prev, prev), os.path.join(a.out, out))
    print("\n".join(log))


if __name__ == "__main__":
    main()
