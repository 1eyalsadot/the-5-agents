#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
build_manual.py - מדריך PDF לקבצי תקציב 2027: אילו קבצים יש, איך חושב כל ערוץ, ואיך משנים נתונים.

ה"מסכים" במדריך הם קטעים אמיתיים מהקבצים (ערכים מחושבים + עיצוב התאים מהקובץ), מצוירים כטבלת Excel
(אותיות עמודה, מספרי שורה, שורת נוסחה, לשונית גיליון) עם סימון ממוספר של התאים שמשנים.
HTML -> PDF דרך Chromium (Playwright).

python3 tools/build_manual.py --dir outputs --out "outputs/מדריך תקציב 2027.pdf"
"""
import argparse
import datetime as dt
import html
import os
import re

import openpyxl
from openpyxl.utils import column_index_from_string as CI, get_column_letter as GL

_WB = {}


def wbs(path):
    if path not in _WB:
        _WB[path] = (openpyxl.load_workbook(path), openpyxl.load_workbook(path, data_only=True))
    return _WB[path]


def fmt_val(v, nf):
    if v is None:
        return ""
    if isinstance(v, bool):
        return "TRUE" if v else "FALSE"
    if isinstance(v, (dt.datetime, dt.date)):
        return v.strftime("%d/%m/%y")
    if isinstance(v, (int, float)):
        nf = nf or "General"
        if "%" in nf:
            m = re.search(r"0\.(0+)%", nf)
            d = len(m.group(1)) if m else 0
            return ("{:.%df}%%" % d).format(v * 100)
        m = re.search(r"0\.(0+)", nf)
        d = len(m.group(1)) if m else (0 if (nf != "General" or abs(v) >= 100 or float(v).is_integer()) else 2)
        s = ("{:,.%df}" % d).format(abs(v))
        if v < 0:
            return "(%s)" % s if "(" in nf else "-" + s
        if v == 0 and '"-"' in nf:
            return "-"
        return s
    return str(v)


def rgb(c):
    try:
        if c is not None and c.type == "rgb" and isinstance(c.rgb, str) and len(c.rgb) == 8 and c.rgb != "00000000":
            return "#" + c.rgb[2:]
    except Exception:
        pass
    return None


def screen(d, fn, sheet, r1, r2, cols, marks=None, fx=None, caption="", maxw=240, wrap_rows=()):
    """קטע גיליון כ-HTML. cols: 'A:F' או רשימת אותיות. marks: {'B9': 1, ...}. fx: תא להצגה בשורת הנוסחה."""
    wf, wv = wbs(os.path.join(d, fn))
    sf, sv = wf[sheet], wv[sheet]
    if isinstance(cols, str):
        a, b = cols.split(":")
        cols = [GL(i) for i in range(CI(a), CI(b) + 1)]
    marks = marks or {}
    out = ['<figure class="scr"><div class="win">']
    out.append('<div class="titlebar"><span class="dots"><i></i><i></i><i></i></span>%s</div>' % html.escape(fn))
    if fx:
        fv = sf[fx].value
        out.append('<div class="fxbar"><span class="nm">%s</span><span class="fx">fx</span><span class="fv">%s</span></div>'
                   % (fx, html.escape(str(fv) if fv is not None else "")))
    ws_ = []
    for c in cols:
        w = sf.column_dimensions[c].width if c in sf.column_dimensions and sf.column_dimensions[c].width else 9
        ws_.append(max(40, min(maxw, int(w * 6.2))))
    avail = 690 - 26
    if sum(ws_) > avail:   # התאמה לרוחב העמוד; עמודה A (תוויות) נשארת קריאה
        first = min(ws_[0], 230) if cols[0] == "A" and len(ws_) > 2 else None
        if first:
            rest = avail - first
            k = rest / max(1, sum(ws_[1:]))
            ws_ = [first] + [max(30, int(w * min(1, k))) for w in ws_[1:]]
        if sum(ws_) > avail:
            k = avail / sum(ws_)
            ws_ = [max(26, int(w * k)) for w in ws_]
    out.append('<table class="grid" style="width:%dpx"><colgroup><col class="rn">' % (sum(ws_) + 26))
    for w in ws_:
        out.append('<col style="width:%dpx">' % w)
    out.append('</colgroup><tr><th class="corner"></th>' + "".join('<th class="ch">%s</th>' % c for c in cols) + "</tr>")
    for r in range(r1, r2 + 1):
        out.append('<tr><th class="rh">%d</th>' % r)
        for c in cols:
            ref = "%s%d" % (c, r)
            cf, cv = sf[ref], sv[ref]
            v = cv.value
            txt = fmt_val(v, cf.number_format)
            st = []
            bg = rgb(cf.fill.fgColor) if cf.fill is not None and cf.fill.fill_type == "solid" else None
            if bg:
                st.append("background:%s" % bg)
            fc = rgb(cf.font.color) if cf.font is not None else None
            if fc:
                st.append("color:%s" % fc)
            if cf.font is not None and cf.font.bold:
                st.append("font-weight:bold")
            num = isinstance(v, (int, float)) and not isinstance(v, bool)
            cls = ["num" if num else "txt"]
            if r in wrap_rows:
                cls.append("wr")
            badge = ""
            if ref in marks:
                cls.append("mk")
                badge = '<span class="badge">%s</span>' % marks[ref]
            out.append('<td class="%s" style="%s" title="%s">%s%s</td>'
                       % (" ".join(cls), ";".join(st), ref, badge, html.escape(txt)))
        out.append("</tr>")
    out.append('</table><div class="tabs"><span class="tab">%s</span></div></div>' % html.escape(sheet))
    if caption:
        out.append("<figcaption>%s</figcaption>" % caption)
    out.append("</figure>")
    return "".join(out)


CSS = r"""
@page { size: A4; margin: 16mm 14mm 18mm 14mm; }
body { font-family: 'Liberation Sans','DejaVu Sans',Arial,sans-serif; direction: rtl; color:#1f2328; font-size: 10.5pt; line-height:1.55; }
h1 { font-size: 20pt; color:#1F4E78; border-bottom: 3px solid #1F4E78; padding-bottom:4px; margin-top:0; page-break-before: always; }
h1.first { page-break-before: avoid; }
h2 { font-size: 14pt; color:#1F4E78; margin: 18px 0 6px; border-bottom:1px solid #c9d6e3; padding-bottom:2px; page-break-after: avoid; }
h3 { font-size: 11.5pt; color:#2E75B6; margin: 12px 0 4px; page-break-after: avoid; }
p { margin: 4px 0 7px; }
table.t { border-collapse: collapse; width:100%; margin: 6px 0 10px; font-size: 9.2pt; page-break-inside: avoid; }
table.t th { background:#1F4E78; color:#fff; padding:4px 5px; border:1px solid #9fb3c8; text-align:right; }
table.t td { border:1px solid #c8d3df; padding:3px 5px; vertical-align: top; }
table.t tr:nth-child(even) td { background:#f5f8fb; }
.ltr { direction:ltr; unicode-bidi: embed; font-family:'Liberation Mono','DejaVu Sans Mono',monospace; font-size:9pt; }
code { direction:ltr; unicode-bidi: embed; font-family:'Liberation Mono','DejaVu Sans Mono',monospace; font-size:9pt; background:#eef2f6; padding:0 3px; border-radius:3px; }
.box { border-right: 5px solid #2E75B6; background:#eef5fb; padding:7px 10px; margin:8px 0; page-break-inside: avoid; }
.warn { border-right: 5px solid #C00000; background:#fdf0f0; padding:7px 10px; margin:8px 0; page-break-inside: avoid; }
.ok { border-right: 5px solid #548235; background:#eff7ea; padding:7px 10px; margin:8px 0; page-break-inside: avoid; }
ol.steps { margin: 4px 22px 8px 0; padding:0; }
ol.steps li { margin: 3px 0; }
.cover { text-align:center; padding-top: 70mm; }
.cover .t1 { font-size: 30pt; color:#1F4E78; font-weight:bold; }
.cover .t2 { font-size: 15pt; color:#2E75B6; margin-top:10px; }
.cover .t3 { font-size: 10.5pt; color:#595959; margin-top:40mm; }
.toc { columns: 1; font-size: 11pt; }
.toc div { margin: 3px 0; }
figure.scr { margin: 8px 0 12px; page-break-inside: avoid; }
.win { border:1px solid #8a9aab; border-radius:6px; overflow:hidden; box-shadow: 0 1px 4px rgba(0,0,0,.18); display:inline-block; max-width:100%; }
.titlebar { background:#217346; color:#fff; font-size:8.5pt; padding:3px 8px; direction:rtl; }
.titlebar .dots { float:left; } .titlebar .dots i { display:inline-block; width:8px; height:8px; border-radius:50%; background:#fff; opacity:.6; margin-left:4px; }
.fxbar { background:#fff; border-bottom:1px solid #d0d7de; font-size:8.5pt; padding:2px 6px; direction:ltr; text-align:left; white-space:nowrap; overflow:hidden; text-overflow:ellipsis; }
.fxbar .nm { display:inline-block; min-width:42px; border-right:1px solid #ccc; margin-right:6px; color:#333; }
.fxbar .fx { font-style: italic; color:#777; margin-right:6px; }
.fxbar .fv { font-family:'Liberation Mono','DejaVu Sans Mono',monospace; }
table.grid { border-collapse: collapse; table-layout: fixed; font-size: 7.6pt; direction: rtl; background:#fff; }
table.grid th, table.grid td { border:1px solid #d9dee4; padding:1px 3px; height:15px; overflow:hidden; white-space:nowrap; text-overflow: ellipsis; }
table.grid td.wr { white-space: normal; }
table.grid th.ch, table.grid th.rh, table.grid th.corner { background:#eef0f2; color:#555; font-weight:normal; text-align:center; font-size:7.2pt; }
table.grid col.rn { width: 26px; } .win { width: fit-content; }
table.grid td.num { text-align:left; direction:ltr; }
table.grid td.txt { text-align:right; }
table.grid td.mk { outline: 2px solid #E00000; outline-offset:-2px; position: relative; }
.badge { float:right; background:#E00000; color:#fff; border-radius:50%; font-size:6.8pt; font-weight:bold; width:12px; height:12px; line-height:12px; text-align:center; margin-left:2px; direction:ltr; }
.tabs { background:#e9ecef; border-top:1px solid #c5ccd3; padding:2px 8px; font-size:8pt; direction: rtl; }
.tabs .tab { background:#fff; border:1px solid #b9c2cc; border-top:none; padding:1px 10px; color:#217346; font-weight:bold; }
figcaption { font-size: 8.8pt; color:#444; margin-top:3px; }
.legend span { display:inline-block; padding:1px 8px; margin-left:6px; border:1px solid #bbb; font-size:9pt; }
"""


def build(d):
    S = lambda *a, **k: screen(d, *a, **k)
    F_MAIN, F_PH, F_CO, F_ON, F_DIS = ("2026-12-04-תקציב-2027-SP-BE-ME DEC26.xlsx", "תקציב PAR-PHS-ORT DEC26.xlsx",
                                       "CLA-OTH תקציב DEC26.xlsx", "ONIL תקציב DEC26.xlsx", "DIS DEC26.xlsx")
    F_SUM1, F_SUM2 = "2026-12-05-סיכום-תקציב-2027-ערוצים DEC26.xlsx", "סיכום תקציב DEC26.xlsx"
    today = dt.date.today().strftime("%d/%m/%Y")
    H = []
    a = H.append
    a('<div class="cover"><div class="t1">תקציב מכירות 2027</div><div class="t2">מדריך לקבצים, לשיטת החישוב ולעדכון נתונים</div>'
      '<div class="t3">מיועד למי שמקבל את הקבצים ולא היה שותף לבנייה<br>עודכן: %s</div></div>' % today)

    a('<h1>תוכן עניינים</h1><div class="toc">')
    for t in ["1. תמונה כללית – מה בנינו ולמה", "2. הקבצים: מה יש, איפה, ומה בכל אחד",
              "3. מושגי יסוד ושיטת החישוב (F1)", "4. מבנה הגיליונות בכל ערוץ", "5. איך חושב כל ערוץ",
              "6. איך משנים נתונים – מדריך צעד-אחר-צעד עם מסכים", "7. בדיקות תקינות – איך יודעים שהכל סוגר",
              "8. קבצי הסיכום והסיווג המאוחד", "9. עבודה שוטפת, עדכון קבצי הסיכום ושגיאות נפוצות",
              "נספח א' – יומן החלטות", "נספח ב' – פערים ידועים ונקודות פתוחות", "נספח ג' – סקריפטים ובנייה מחדש"]:
        a("<div>%s</div>" % t)
    a("</div>")

    # 1
    a('<h1>1. תמונה כללית – מה בנינו ולמה</h1>')
    a("<p>הקבצים מחלקים את יעד המכירות של 2027 לכל ערוץ מכירה (לקוח) עד רמת המק\"ט: כמה יחידות וכמה ₪ צפוי כל פריט למכור. "
      "לכל ערוץ יש יעד אחד ב-₪ (מטבלאות היעד של ההנהלה), והיעד מחולק לשני חלקים:</p>")
    a('<ul><li><b>מוצרים קיימים</b> – פריטים שנמכרו ב-2026. החלוקה ביניהם לפי ביצועי 2026, משפחות ו-A/B/C (פרק 3).</li>'
      '<li><b>מוצרים חדשים</b> – פריטים שעוד לא נמכרו. בכל ערוץ יש כלל משלו לכמה מוצרים ובאיזה גודל (פרק 5).</li></ul>')
    a('<p>בשני ערוצים יש גם שורה שאינה מוצר: ב-ONIL (אתר אונליין) <b>הכנסות ממשלוחים</b>, וב-OTH (Other) <b>לקוחות חדשים לא מזוהים</b>.</p>')
    a('<div class="box"><b>העיקרון המרכזי:</b> בכל ערוץ הסה"כ (קיים + חדש + שורה נוספת) <b>סוגר בדיוק</b> ליעד ה-₪. '
      'הסגירה נעשית בנוסחה ("Shift", פרק 3), כך שגם אחרי שינוי פרמטר או יעד הסה"כ ממשיך לסגור לבד. '
      'בכל קובץ יש גיליון "בדיקות" שמראה TRUE/FALSE לכל בדיקה (פרק 7).</div>')
    a('<h2>10 ערוצים, 5 קבצי תקציב, 2 קבצי סיכום</h2>')
    a('<table class="t"><tr><th>קוד</th><th>ערוץ</th><th>קובץ</th><th>יעד ₪ 2027</th></tr>' + "".join(
        "<tr><td><b>%s</b></td><td>%s</td><td>%s</td><td class='ltr'>%s</td></tr>" % x for x in [
            ("SP", "סופר פארם", F_MAIN, "6,321,431"), ("BE", "BE", F_MAIN, "1,063,106"), ("ME", "מאוחדת", F_MAIN, "946,934"),
            ("PH", "בתי מרקחת", F_PH, "3,880,000"), ("ORT", "מכונים אורטופדיים", F_PH, "2,130,000"),
            ("PHS", "מכוני פיזיותרפיה", F_PH, "430,000"), ("DIS", "מפיצים בחו\"ל (12)", F_DIS, "3,444,000"),
            ("CLA", "קופ\"ח כללית", F_CO, "3,900,000"), ("OTH", "Other – לקוחות שונים", F_CO, "350,000"),
            ("ONIL", "אתר אונליין", F_ON, "8,000,000")]) + "</table>")

    # 2
    a('<h1>2. הקבצים: מה יש, איפה, ומה בכל אחד</h1>')
    a('<p>כל הקבצים נמצאים בתיקייה <code>kirill/outputs/</code> במאגר הפרויקט (ענף git: <code>claude/dazzling-meitner-5ytgeh</code>). '
      'הסקריפטים שבנו אותם נמצאים ב-<code>kirill/tools/</code> (נספח ג\').</p>')
    a('<h2>קבצי התקציב הסופיים (לעבודה)</h2><table class="t"><tr><th>קובץ</th><th>ערוצים</th><th>גיליונות</th><th>הערות</th></tr>')
    rows = [(F_MAIN, "SP, BE, ME", "21 (6 SP, 6 BE, 9 ME)", "SP סופי – לא משנים (החלטת הנהלה). ME כולל 3 גיליונות מקור (מכירות 2026 ME, 113 ME, Chmi ME)."),
            (F_PH, "PH, ORT, PHS", "25 (9 PH, 8 ORT, 8 PHS)", "מוצרים חדשים לפי רשימה מדויקת (קובץ 'תוספת מוצרים חדשים'). יח' קיים לפי מחיר 2026."),
            (F_DIS, "12 מפיצים", "16", "גיליון פרמטרים אחד לכל המפיצים, גיליון לכל מפיץ, גיליון בדיקות וסיכום."),
            (F_CO, "CLA, OTH", "16 (8 לכל ערוץ)", "OTH: קיים = 2026, שורה נפרדת ללקוחות חדשים."),
            (F_ON, "ONIL", "8", "משלוחים בשורה נפרדת; 20% לחדשים; מחיר 2026.")]
    a("".join("<tr><td><b>%s</b></td><td>%s</td><td>%s</td><td>%s</td></tr>" % r for r in rows) + "</table>")
    a('<h2>קבצי סיכום (לקריאה – נבנים מקבצי התקציב)</h2><table class="t"><tr><th>קובץ</th><th>מה יש בו</th></tr>'
      '<tr><td><b>%s</b></td><td>טבלה אחת: לכל ערוץ (ולכל מפיץ) יח\'/₪ לפי A/B/C/חדשים/שורה נוספת, סה"כ מול יעד, פער ו"סוגר?".</td></tr>'
      '<tr><td><b>%s</b></td><td>הטבלה + 2 גיליונות איחוד משפחות מכל הערוצים: "A B C חדשים - כסף" ו-"A B C חדשים - יחידות", עם סימון באדום של משפחות שעולות בסיווג.</td></tr></table>'
      % (F_SUM1, F_SUM2))
    a('<div class="warn"><b>חשוב:</b> קבצי הסיכום מכילים <b>ערכים</b> שנלקחו מקבצי התקציב ביום הבנייה – הם לא מתעדכנים לבד. '
      'אחרי כל שינוי בקובץ תקציב צריך לבנות אותם מחדש (פרק 9).</div>')
    a('<h2>קבצים היסטוריים – לא לעבודה</h2><p>בתיקייה יש גם גרסאות ביניים שנשמרו לתיעוד בלבד: '
      '<code>2026-12-04-תקציב-2027-סופר-פארם*.xlsx</code> (v1/v2/v3/ניתוחB/F1), <code>2026-12-04-תקציב-2027-F1-SP-BE-ME.xlsx</code>, '
      '<code>מאוחדת מאוחד.xlsx</code> (מקור ה-ME שבקובץ הראשי). שאר הקבצים בתיקייה (2026-08-*, יולי 26) שייכים לתהליך הדוחות היומי ואינם חלק מהתקציב.</p>')

    # 3
    a('<h1>3. מושגי יסוד ושיטת החישוב (F1)</h1>')
    a('<p>כל הערוצים מחושבים באותה שיטה ("F1"), כל ערוץ על הנתונים שלו בלבד.</p>')
    a('<h2>מבסיס 2026 לתקציב 2027 – בשלבים</h2><ol class="steps">'
      '<li><b>בסיס 2026:</b> מכירות 2026 (יח\' ו-₪ נטו) לכל פריט. הנתונים הם ינואר–נובמבר; ברוב הערוצים מנורמלים לשנה (×12/11) – ראה פרק 5. '
      'פריט עם סה"כ יח\' או ₪ ≤ 0 (החזרות נטו, מחיר 0) הוא "לא פעיל" – מסומן <b>X</b> ומקבל בסיס 0.</li>'
      '<li><b>משפחה:</b> נגזרת מ-ITEM NO. (הקוד בלי המידה, למשל <code>K078 L</code> → משפחה <code>K078</code>).</li>'
      '<li><b>סיווג משפחה A/B/C:</b> המשפחות ממוינות לפי ₪ 2026 מהגדולה לקטנה. משפחה היא A אם הנתח המצטבר <i>לפניה</i> קטן מ-80%, '
      'B אם קטן מ-95%, אחרת C. כלומר A = המשפחות שמרכיבות כ-80% מהמכירות.</li>'
      '<li><b>דירוג מידה 1/2/3:</b> בתוך כל משפחה, אותו עיקרון לפי ₪ של המידות: 1 עד 50%, 2 עד 85%, 3 השאר. התווית = אות + ספרה (A1…C3).</li>'
      '<li><b>גידול משפחה:</b> לכל סיווג פער יחסי קבוע (<b>FamSpread</b>): A=0, B=-8%, C=-18% (נקודות אחוז). '
      'על זה מתווסף <b>Shift</b> – אותה תוספת לכל המשפחות, מחושבת בנוסחה סגורה כך שסה"כ הקיים = יעד הקיים בדיוק. '
      'גידול משפחה = (1 + FamSpread + Shift) × (1 + התאמה ידנית) − 1. מחושב בנפרד ליח\' ול-₪.</li>'
      '<li><b>חלוקה למידות:</b> תקציב המשפחה מחולק בין המידות לפי בסיס 2026 × (1 + מקדם מידה). מקדמי המידה (SizeAdj): 1=+5%, 2=0, 3=-10%.</li>'
      '<li><b>מוצרים חדשים:</b> שורות "מוצר חדש #k" בתחתית גיליון התקציב, לפי כלל הערוץ (פרק 5).</li></ol>')
    a('<div class="box"><b>נוסחת ה-Shift:</b> <span class="ltr">Shift = (יעד קיים − Σ nb·(1+s)·(1+m)) / Σ nb·(1+m)</span> – '
      'nb = בסיס המשפחה, s = FamSpread, m = התאמה ידנית. מופיעה בגיליון הפרמטרים בשורות 26–29. '
      'מכאן: <b>שינוי FamSpread משנה רק את הפערים בין A, B ו-C – הסה"כ נשאר על היעד.</b></div>')
    a('<h2>צבעי התאים</h2><p class="legend"><span style="color:#0000FF;background:#FFFFE0">כחול על צהוב = קלט (מותר לשנות)</span>'
      '<span>שחור = נוסחה (לא לערוך)</span><span style="color:#008000">ירוק = קישור לגיליון אחר</span>'
      '<span style="background:#DDEBF7">כחול בהיר = שורת סיכום משפחה</span></p>')
    a('<h2>Named Ranges (שמות)</h2><p>כל פרמטר הוא שם עם סיומת הערוץ, למשל <code>Target_ExistMoney_CLA</code>, '
      '<code>FamSpread_B_SP</code>, <code>Shift_Money_ORT</code>, <code>SizeAdj_A1_ONIL</code>. ב-Excel: נוסחאות ← מנהל השמות. '
      'הנוסחאות משתמשות בשמות, לכן <b>אין להזיז או למחוק שורות בגיליון הפרמטרים</b>.</p>')

    # 4
    a('<h1>4. מבנה הגיליונות בכל ערוץ</h1>')
    a('<p>לכל ערוץ אותם 6 גיליונות F1 (עם סיומת הקוד, למשל "פרמטרים CLA"), ולפניהם גיליונות המקור:</p>')
    a('<table class="t"><tr><th>גיליון</th><th>מה יש בו</th><th>משנים כאן?</th></tr>' + "".join(
        "<tr><td><b>%s</b></td><td>%s</td><td>%s</td></tr>" % x for x in [
            ("מכירות 2026 XX", "המכירות לפי פריט (איחוד מקורות, נרמול). עמודות H/I = סה\"כ 2026 שנתי = הבסיס.", "לא"),
            ("גיליון המקור (107/112/114/Other…)", "דוח NetSuite מסוכם לפריט (כל הלקוחות/סניפים יחד), 11 חודשים; תא J2 = מספר החודשים לנרמול.", "רק J2 (נרמול)"),
            ("פרמטרים XX", "יעדים, ספי סיווג, FamSpread, SizeAdj, מספר וגודל מוצרים חדשים, Shift, גבולות הסיווג ב-₪.", "<b>כן – המקום העיקרי</b>"),
            ("בסיס 2026 XX", "בסיס לכל מק\"ט (פעיל/X, אחרי נרמול), משפחה.", "משפחה (עמודה C) אם צריך לשייך מחדש"),
            ("משפחות XX", "שורה לכל משפחה: בסיס, נתח, סיווג, גידול, תקציב 2027.", "התאמה ידנית % (עמודה I)"),
            ("תקציב 2027 XX", "הגיליון המרכזי: משפחות ומתחתיהן המידות (מקופלות), תקציב 2027 יח'/₪, ובתחתית המוצרים החדשים והסיכומים.", "X להוצאת פריט (K), שם/חודש השקה למוצר חדש"),
            ("בדיקות XX", "כל בדיקות התקינות, TRUE/FALSE, ושורה 'כל הבדיקות תקינות'.", "לא – רק לבדוק"),
            ("מסקנות XX", "סיכום מילולי שמתעדכן לבד (נוסחאות).", "לא")]) + "</table>")
    a(S(F_CO, "תקציב 2027 CLA", 4, 14, "A:U", caption="'תקציב 2027 CLA' – שורה כחולה = סיכום משפחה (סיווג, גידול), מתחתיה המידות. "
        "עמודות S/T = תקציב 2027 יח'/₪; I = התווית (A1…); K = דגל הוצאה (X)."))

    # 5
    a('<h1>5. איך חושב כל ערוץ</h1>')
    a('<table class="t"><tr><th>ערוץ</th><th>מקור 2026</th><th>נרמול</th><th>יעד</th><th>מוצרים חדשים</th><th>יחידות</th></tr>' + "".join(
        "<tr><td><b>%s</b></td><td>%s</td><td>%s</td><td>%s</td><td>%s</td><td>%s</td></tr>" % x for x in [
            ("SP", "גיליון 'סופר פארם' (קובץ המשתמש)", "×12/11", "קיים = בסיס 2026 (5,898,862); חדש = יעד פחות בסיס (422,568)", "10 מוצרים: 3 A / 5 B / 2 C, נתח ₪ 60/30/10%", "יעד יח' קיים = בסיס"),
            ("BE", "גיליון 'כללי' עמודות F/G", "×0.91 (הנחה 9%), ×12/11", "קיים 26,552 / 823,106; חדש 4,000 / 240,000", "כולם A, כל אחד 80% ממשפחת A ממוצעת → N=15", "מהטבלה"),
            ("ME", "113 (NetSuite) + Chmi (גיליון המשתמש)", "113 בלי נרמול; Chmi כבר ×0.91×12/11", "קיים 24,209 / 696,934; חדש 3,822 / 250,000", "כולם A, 80% → N=16", "מהטבלה; חדש בהתאמה ל-250K"),
            ("PH", "107 (NetSuite) + Parchmi (המשתמש)", "107 ×12/11; Parchmi כבר מנורמל", "קיים ₪ 1,789,993; חדש = הרשימה (2,087,482)", "14 מוצרים בשם, יח'/₪ מהרשימה", "קיים לפי מחיר 2026"),
            ("ORT", "102 (NetSuite)", "×12/11", "סה\"כ 2,130,000; חדש = הרשימה; קיים = סה\"כ פחות חדש", "18 מוצרים מהרשימה", "קיים לפי מחיר 2026"),
            ("PHS", "103 (NetSuite)", "×12/11", "סה\"כ 430,000; חדש = הרשימה; קיים = הפרש", "15 מוצרים מהרשימה", "קיים לפי מחיר 2026"),
            ("DIS", "דוח 'Dis' לפי Sale Type (מפיץ)", "ללא נרמול", "יעד לכל מפיץ (טבלה); חדש = 5% מהיעד; קיים = 95%", "5 מוצרים A לכל מפיץ, חלקים שווים", "מהטבלה, 5% לחדש"),
            ("CLA", "112 (NetSuite)", "×12/11", "סה\"כ 3,900,000; חדש 10,000 / 333,500; קיים = הפרש", "כולם A, 80% → N=1", "קיים לפי מחיר 2026"),
            ("OTH", "גיליון Other – 36 לקוחות כלקוח אחד", "ללא נרמול", "סה\"כ 350,000 (לא יותר); קיים = 2026 בדיוק; חדש 69,150", "כולם A, 80% → N=32", "קיים = 2026; לקוחות חדשים לפי מחיר 2026"),
            ("ONIL", "114 (NetSuite), בלי שורות משלוח M92–M95", "×12/11", "8,000,000 כולל משלוחים; משלוחים = 9.4%; חדש = 20% מהמוצרים", "כולם A, 80% → N=10", "קיים וחדש לפי מחיר 2026")]) + "</table>")
    a('<h2>פירוט לפי ערוץ</h2>')
    ch_txt = [
        ("SP – סופר פארם", "הערוץ הראשון והסופי. <b>לא משנים אותו</b>. כל הגידול מיוחס לחדשים: קיים = בסיס 2026 מנורמל, חדש = יעד הסה\"כ פחות הבסיס. "
         "10 מוצרים חדשים בחלוקה A/B/C לפי כמות (30/50/20%) ונתח (60/30/10%)."),
        ("BE", "מגיליון 'כללי' (לפני הנחת 9% ועד נובמבר) – לכן ×0.91 ו-×12/11. יעדים מטבלת ההנהלה; החדש הוקטן ל-240,000 והיחידות בהתאם. "
         "כל מוצר חדש = 80% ממשפחת A קיימת ממוצעת (₪ 2027), ומספר המוצרים מחושב: N = יעד חדש ÷ (80% × ממוצע A)."),
        ("ME – מאוחדת", "איחוד שני מקורות לפי ITEM NO.: דוח 113 (NetSuite, נטו, בלי שורת הבונוס, בלי נרמול) + גיליון Chmi של המשתמש (שכבר כולל ×0.91 ×12/11). "
         "החדש הוגדל ל-250,000 והיחידות בהתאמה."),
        ("PH – בתי מרקחת", "איחוד 107 (×12/11) + Parchmi. חדש = 14 מוצרים בדיוק מהרשימה 'תוספת מוצרים חדשים' (גיליון 'בתי מרקחת'). "
         "יח' הקיים מחושבות לפי המחיר הממוצע של 2026 (המחיר לא עולה, הכמויות עולות)."),
        ("ORT / PHS", "מקור יחיד (102/103) ×12/11. סה\"כ מטבלת ההנהלה; חדש = הרשימה המדויקת (18/15 מוצרים); קיים ₪ = סה\"כ פחות חדש; יח' קיים לפי מחיר 2026."),
        ("DIS – מפיצים", "12 מפיצים (Amazon ו-SuperPharm Online הוצאו – אינם מפיצים). בסיס = ינואר–נובמבר בפועל בלי נרמול. "
         "חדש = 5% מיעד כל מפיץ (5 מוצרים A שווים); 95% לקיים. שורת 'הנחות לקוחות' של SALUS (−22,808) לא בבסיס."),
        ("CLA – כללית", "דוח 112 ×12/11 (33 פריטים). קיים ₪ = 3,900,000 − 333,500; יח' לפי מחיר 2026. בגלל הגודל של משפחות A יצא מוצר חדש אחד."),
        ("OTH – Other", "כל לקוחות הגיליון (חנויות, מכונים, בתי חולים…) כלקוח אחד, בלי נרמול. מוצרים קיימים = רמת 2026 בדיוק "
         "(FamSpread ו-SizeAdj מאופסים בערוץ זה). הגידול מגיע מלקוחות שלא קיימים היום – שורה נפרדת 'לקוחות חדשים (לא מזוהים)' = 350,000 − קיים − חדש."),
        ("ONIL – אתר אונליין", "דוח 114 ×12/11 בלי שורות משלוח (M92–M95). משלוחים: 464,139 עד נובמבר (מהבולם) ×12/11 = 506,333 = 9.4% מסה\"כ 2026 → "
         "9.4% × 8,000,000 = 755,414 כשורה תחתונה. מוצרים = 8,000,000 − משלוחים; 20% לחדשים. יח' = ₪ ÷ מחיר 2026 (לא פוגעים במחיר)."),
    ]
    for t, x in ch_txt:
        a("<h3>%s</h3><p>%s</p>" % (t, x))

    # 6
    a('<h1>6. איך משנים נתונים – מדריך צעד-אחר-צעד עם מסכים</h1>')
    a('<div class="box"><b>כלל זהב:</b> משנים רק תאים כחולים על רקע צהוב. אחרי כל שינוי: שומרים (Excel מחשב לבד), '
      'בודקים שגיליון "בדיקות" נשאר כולו TRUE (פרק 7), ומעדכנים את קבצי הסיכום (פרק 9).</div>')

    a('<h2>6.1 לשנות את יעד ה-₪ / היחידות של ערוץ</h2>')
    a('<p>יש שלושה סוגי ערוצים, לפי איפה יושב היעד:</p>')
    a('<h3>א. יעד קיים + יעד חדש (SP, BE, ME)</h3><p>בגיליון הפרמטרים: <b>B9</b> יח\' קיים, <b>B10</b> ₪ קיים, <b>B11</b> יח\' חדש, <b>B12</b> ₪ חדש. '
      'E13/E14 = הסה"כ מטבלת ההנהלה (לתצוגה), ו-F13/F14 בודקים שקיים + חדש = הסה"כ. אם משנים יעד – לעדכן גם את E13/E14.</p>')
    a(S(F_MAIN, "פרמטרים BE", 7, 14, "A:F", marks={"B9": 1, "B10": 2, "B11": 3, "B12": 4, "E13": 5, "E14": 5}, fx="B10",
        caption="1–4: יעדי קיים/חדש (קלט). 5: סה\"כ הטבלה – לעדכן יחד. F13/F14 = TRUE כשהם תואמים."))
    a('<h3>ב. סה"כ כעוגן (ORT, PHS, CLA, OTH, ONIL)</h3><p>היעד הוא <b>E14</b> (סה"כ ₪). קיים ₪ (B10) הוא נוסחה = E14 − חדש. '
      'משנים רק את E14 (ואת יעד החדש אם צריך) – כל השאר מתעדכן, כולל יח\' לפי מחיר 2026.</p>')
    a(S(F_CO, "פרמטרים CLA", 7, 14, "A:F", marks={"E14": 1, "B11": 2, "B12": 2, "B9": 3}, fx="B9",
        caption="1: סה\"כ ₪ 2027 (קלט). 2: יעד חדש (קלט). 3: יח' קיים = ₪ קיים ÷ מחיר 2026 (נוסחה – לא לגעת)."))
    a('<h3>ג. ONIL – סה"כ, אחוז חדש ומשלוחים</h3><p><b>E14</b> = 8,000,000 (כולל משלוחים), <b>B15</b> = אחוז החדשים מתקציב המוצרים (20%), '
      '<b>B70</b> = משלוחים 2026 עד נובמבר. כל השאר מחושב.</p>')
    a(S(F_ON, "פרמטרים ONIL", 7, 15, "A:F", marks={"E14": 1, "B15": 2}, fx="B12",
        caption="1: יעד כולל משלוחים. 2: % חדש. B12 = (E14 − משלוחים) × B15."))
    a(S(F_ON, "פרמטרים ONIL", 69, 75, "A:B", marks={"B70": 3}, fx="B73",
        caption="3: משלוחים 2026 עד נובמבר (קלט). שורות 71–75: נרמול, % מסה\"כ 2026, משלוחים 2027, תקציב מוצרים."))
    a('<h3>ד. DIS – יעד למפיץ</h3><p>בגיליון "פרמטרים DIS", טבלת המפיצים (שורות 32–43): <b>E</b> = יעד יח\', <b>F</b> = יעד ₪, '
      '<b>G</b> = % חדש למפיץ (ריק = הגלובלי בתא B5, כרגע 5%).</p>')
    a(S(F_DIS, "פרמטרים DIS", 30, 37, "A:H", marks={"F32": 1, "E32": 2, "G32": 3, "B5": 4}, caption="1: יעד ₪ למפיץ. 2: יעד יח'. 3: % חדש ספציפי (ריק = גלובלי)."))
    a(S(F_DIS, "פרמטרים DIS", 3, 8, "A:D", marks={"B5": 4}, caption="4: % מוצרים חדשים גלובלי לכל המפיצים."))

    a('<h2>6.2 לשנות את הפערים בין A, B ו-C, או את ספי הסיווג</h2>')
    a('<p>בגיליון הפרמטרים, שורות 17–20: <b>B18:B20</b> = FamSpread (A/B/C), <b>C18:C19</b> = ספי הסיווג (80%/95%). '
      'שורות 39–41 = ספי המידות, שורות 46–48 = מקדמי המידה. הסה"כ נשאר על היעד; רק החלוקה משתנה.</p>')
    a(S(F_CO, "פרמטרים CLA", 16, 22, "A:F", marks={"B19": 1, "B20": 1, "C18": 2, "C19": 2},
        caption="1: FamSpread של B ו-C (למשל -8% → -5% מקטין את הפער של B מ-A). 2: ספי A ו-B."))
    a(S(F_CO, "פרמטרים CLA", 44, 53, "A:D", marks={"B46": 3, "B52": 4, "B53": 5}, fx="B52",
        caption="3: מקדמי מידה. 4: N מוצרים חדשים (מחושב מ-5). 5: גודל מוצר חדש = 80% ממשפחת A ממוצעת."))
    a('<div class="warn">ב-SP אין לשנות דבר. ב-OTH הפערים והמקדמים מאופסים בכוונה (קיים = 2026) – אם משנים, הקיים כבר לא יהיה 2026.</div>')

    a('<h2>6.3 לשנות מספר או גודל של מוצרים חדשים</h2>')
    a('<ul><li><b>BE/ME/CLA/OTH/ONIL:</b> תא <b>B53</b> (גודל מוצר כ-% ממשפחת A ממוצעת). N בתא B52 מחושב ממנו (תקרה 50). '
      'לקבע N ידנית – לכתוב מספר ב-B52 במקום הנוסחה.</li>'
      '<li><b>SP:</b> N בתא B52 (קלט), חלוקה A/B/C בעמודות D/E בשורות 18–20.</li>'
      '<li><b>PH/ORT/PHS:</b> המוצרים הם רשימה מדויקת בתחתית גיליון התקציב: עמודה D שם, S יח\', T ₪ (קלט). '
      'B11/B12 בפרמטרים = סכום הרשימה. להוספת מוצר – לכתוב בשורה הריקה הבאה בתוך הטווח ולעדכן את B52 (N).</li>'
      '<li><b>DIS:</b> 5 מוצרים לכל מפיץ; ה-% בתא B5 או בעמודה G בטבלת המפיצים.</li></ul>')
    a(S(F_PH, "תקציב 2027 ORT", 753, 760, ["A", "B", "D", "E", "S", "T"], marks={"D755": 1, "S755": 2, "T755": 2},
        caption="ORT – מוצרים חדשים מהרשימה. 1: שם המוצר. 2: יח' ו-₪ (קלט)."))

    a('<h2>6.4 להוציא פריט מהתקציב, או לשנות גידול של משפחה מסוימת</h2>')
    a('<ul><li><b>הוצאת מק"ט:</b> בגיליון "תקציב 2027 XX" לכתוב <b>X</b> בעמודה K בשורת המידה. הפריט מקבל 0 וה-Shift מחלק מחדש כך שהסה"כ נשאר.</li>'
      '<li><b>גידול שונה למשפחה:</b> בגיליון "משפחות XX", עמודה <b>I</b> (התאמה ידנית %). למשל 10% = המשפחה תגדל ב-10% יותר מהסיווג שלה. '
      'שאר המשפחות מתאזנות אוטומטית.</li>'
      '<li><b>שיוך פריט למשפחה אחרת:</b> בגיליון "בסיס 2026 XX", עמודה C (משפחה).</li></ul>')
    a(S(F_MAIN, "משפחות SP", 3, 10, "A:P", marks={"I4": 1, "H4": 2}, caption="1: התאמה ידנית % למשפחה (קלט). 2: הסיווג – מחושב, לא לשנות ישירות (משנים ספים)."))

    a('<h2>6.5 לשנות נרמול</h2><p>בגיליון המקור של הערוץ (למשל "112 CLA", "114 ONIL") תא <b>J2</b> = מספר החודשים בדוח (11). '
      'הבסיס השנתי = סה"כ × 12 ÷ J2. אם יגיע דוח עם 12 חודשים – לשנות ל-12 (ולהדביק את הנתונים מחדש – ראה פרק 9).</p>')
    a(S(F_CO, "112 CLA", 1, 9, ["A", "B", "C", "D", "E", "I", "J"], marks={"J2": 1}, wrap_rows=(), caption="1: חודשי נתונים לנרמול. שורה 3: הערת הנרמול."))

    # 7
    a('<h1>7. בדיקות תקינות – איך יודעים שהכל סוגר</h1>')
    a('<p>בכל ערוץ יש גיליון "בדיקות XX" עם 50–60 בדיקות: סכומים מול המקור, סגירת קיים ליעד, מוצרים חדשים, ספים תקינים, אין משפחה שלילית וכו\'. '
      'בשורה האחרונה – <b>"כל הבדיקות תקינות"</b>. אחרי כל שינוי היא חייבת להיות TRUE.</p>')
    a(S(F_PH, "בדיקות ORT", 3, 12, "A:D", caption="עמודה D = תקין? (TRUE/FALSE). FALSE צבוע אדום."))
    a('<p>בנוסף, בגיליון הפרמטרים: <b>F13/F14</b> (קיים + חדש = סה"כ הטבלה), <b>C22/D22/E22/F22</b> (ספים ו-100%), <b>C35</b> (אין משפחה עם תקציב שלילי).</p>')
    a('<div class="warn"><b>FALSE ידוע ומאושר:</b> PH, תא F14 – 1,789,993 + 2,087,482 = 3,877,475 מול 3,880,000 בטבלה (פער ₪2,525 מעיגול). '
      'הבדיקה הזו מוצגת רק בפרמטרים ולא בגיליון הבדיקות.</div>')
    a('<h3>משפחה עם תקציב שלילי</h3><p>אם יעד הקיים נמוך מאוד ביחס ל-2026 (ירידה חדה), Shift שלילי + FamSpread של C יכולים להביא משפחה מתחת לאפס. '
      'הבדיקה תציג FALSE. פתרון: להקטין את FamSpread של C (למשל ל-0) או לבחון את היעד.</p>')

    # 8
    a('<h1>8. קבצי הסיכום והסיווג המאוחד</h1>')
    a('<h2>טבלת הסיכום</h2><p>בקובץ "%s" ובגיליון הראשון של "%s": לכל ערוץ – יח\'/₪ של פריטי A, B, C קיימים, חדשים, שורה נוספת, סה"כ, יעד, פער ו"סוגר?" '
      '(ירוק = כן, צהוב = כן בעיגול, אדום = לא). שורות המפיצים מקופלות מתחת ל"מפיצים (12)" – כפתור + בצד.</p>' % (F_SUM1, F_SUM2))
    a(S(F_SUM2, "סיכום ערוצים 2027", 4, 12, "A:R", caption="טבלת הסיכום – עמודה P = יעד הלקוח (כחול), Q = פער, R = סוגר?"))
    a('<h2>איחוד משפחות – כסף ויחידות</h2><p>בגיליונות "A B C חדשים - כסף" ו-"A B C חדשים - יחידות": כל משפחה = סכום תקציב 2027 שלה בכל 21 הערוצים '
      '(10 ערוצים, DIS כ-12), בלי פירוק למידות. הסיווג המאוחד לפי נתח מצטבר (B3/D3 = 80%/95%) של ₪ או של יח\'.</p>'
      '<ul><li>עמודות הערוצים = הסיווג המקורי בכל ערוץ.</li><li><b>אדום</b> = בערוץ הזה המשפחה B והמאוחד A, או C והמאוחד A/B (התא + שורת המשפחה). '
      'עמודה G = בכמה ערוצים.</li><li><b>כתום</b> (עמודות I–J) = הסיווג שונה בין גיליון הכסף לגיליון היחידות.</li>'
      '<li>מתחת: המוצרים החדשים לפי ערוץ. ₪/יח\' לכל ערוץ – עמודות מקופלות בצד.</li></ul>')
    a(S(F_SUM2, "A B C חדשים - כסף", 5, 22, "A:Q", marks={"B3": 1, "D3": 1}, caption="1: ספי הסיווג המאוחד (קלט). אדום = משפחה שעולה בסיווג באחד הערוצים."))

    # 9
    a('<h1>9. עבודה שוטפת, עדכון קבצי הסיכום ושגיאות נפוצות</h1>')
    a('<h2>שינוי ידני בקובץ תקציב</h2><ol class="steps"><li>פותחים את הקובץ ב-Excel, משנים תא קלט (פרק 6).</li>'
      '<li>Excel מחשב אוטומטית (אם לא – נוסחאות ← אפשרויות חישוב ← אוטומטי, או F9).</li>'
      '<li>בודקים "כל הבדיקות תקינות" = TRUE.</li><li>שומרים.</li>'
      '<li>מעדכנים את קבצי הסיכום – הם לא מתעדכנים לבד. דרך אחת: לבקש מקיריל (סוכן הנתונים) "לבנות מחדש את קבצי הסיכום". '
      'דרך שנייה: להריץ את שני הסקריפטים (נספח ג\').</li></ol>')
    a('<h2>נתוני 2026 חדשים / דוח מעודכן</h2><p>הדוחות נטענים לקבצים דרך הסקריפטים (לא בהעתק-הדבק): מעבירים את הקובץ החדש ומריצים את בניית הערוץ. '
      'שימו לב: <b>בנייה מחדש דורסת שינויים ידניים</b> שנעשו בקובץ התקציב – את ההחלטות יש לעדכן בהגדרות הסקריפט (CLIENTS), שם הן מתועדות.</p>')
    a('<h2>שגיאות נפוצות</h2><table class="t"><tr><th>מה קרה</th><th>למה</th><th>מה עושים</th></tr>' + "".join(
        "<tr><td>%s</td><td>%s</td><td>%s</td></tr>" % x for x in [
            ("#REF! / #NAME?", "נמחקה או הוזזה שורה בגיליון הפרמטרים / שם הגיליון שונה", "לבטל (Ctrl+Z). לא למחוק שורות ולא לשנות שמות גיליונות."),
            ("בדיקה FALSE אחרי שינוי יעד", "E13/E14 (סה\"כ הטבלה) לא עודכנו בערוצי קיים+חדש", "לעדכן E13/E14 או את יעדי הקיים/החדש כך שיסתכמו."),
            ("משפחה עם תקציב שלילי", "ירידה חדה ביעד + FamSpread של C", "להקטין את FamSpread_C או להוסיף התאמה ידנית חיובית."),
            ("N מוצרים חדשים = 50", "N הגיע לתקרה (B53 קטן מדי)", "להגדיל את B53 או לקבע N."),
            ("קבצי הסיכום לא תואמים", "לא נבנו מחדש אחרי שינוי", "לבנות מחדש (נספח ג')."),
            ("המחיר הממוצע 'זז'", "בערוצים עם יעד יח' קבוע (BE/ME/SP/DIS) היח' לא נגזרות מהמחיר", "זה מכוון; בשאר הערוצים יח' = ₪ ÷ מחיר 2026.")]) + "</table>")

    # נספחים
    a('<h1>נספח א\' – יומן החלטות</h1><table class="t"><tr><th>נושא</th><th>החלטה</th></tr>' + "".join(
        "<tr><td>%s</td><td>%s</td></tr>" % x for x in [
            ("שיטה", "F1 לכל הערוצים: משפחות A/B/C לפי ₪ 2026 של הלקוח עצמו (80/95%), מידות 1/2/3 (50/85%), FamSpread 0/-8/-18%, SizeAdj +5/0/-10%, Shift סוגר ליעד."),
            ("פריט/משפחה בלי מכר", "מסומן X (לא '-')."),
            ("SP", "סופי, לא משנים ולא שואלים עליו. כלל ה-80% לא חל עליו."),
            ("BE / ME", "כל מוצר חדש A, 80% ממשפחת A קיימת. BE חדש 240,000; ME חדש 250,000; יח' בהתאמה."),
            ("ME מקורות", "113 בלי בונוס ובלי ×0.91; Chmi לפי גיליון המשתמש; שורות ריקות = X."),
            ("PH / ORT / PHS", "חדש = רשימת המוצרים המדויקת; קיים = הפרש ליעד; יח' קיים לפי מחיר 2026 (לא מעלים מחיר)."),
            ("DIS", "בלי Amazon ו-SuperPharm Online; בלי נרמול; 5% חדש, 5 מוצרים A; בלי הנחות SALUS."),
            ("CLA", "נרמול ×12/11; סה\"כ 3,900,000 הוא היעד."),
            ("OTH", "כל הלקוחות כאחד; בלי נרמול; קיים = 2026; גידול = לקוחות חדשים לא מזוהים; סה\"כ 350,000 לא יותר."),
            ("ONIL", "נרמול; 20% לחדשים; משלוחים מחוץ למוצרים כשורה תחתונה (9.4%); לא פוגעים במחיר – מורידים יח' (יעד 71,000 לייחוס בלבד)."),
            ("סיכום", "סיווג מאוחד לפי תקציב 2027; אדום לכל ערוץ שבו המשפחה נמוכה מהמאוחד; גיליון כסף וגיליון יחידות.")]) + "</table>")
    a('<h1>נספח ב\' – פערים ידועים ונקודות פתוחות</h1><ul>'
      '<li><b>PH:</b> פער עיגול ₪2,525 מול טבלת היעד (מאושר).</li>'
      '<li><b>ONIL:</b> אחוז המשלוחים חושב בהנחה ש-464,139 אינם כלולים במכר המוצרים בדוח 114.</li>'
      '<li><b>OTH:</b> הטבלה המקורית (קיים 315,585 + חדש 69,150) לא הסתכמה ל-350,000; הסה"כ 350,000 נקבע כיעד.</li>'
      '<li><b>CLA:</b> בטבלה קיים + חדש = 3,903,966 מול סה"כ 3,900,000; הסה"כ נקבע כיעד.</li>'
      '<li><b>שגיאות בגיליונות המקור של המשתמש:</b> SUM בשורה 3 של Chmi מדלג על שורה 6; SUM ב-Parchmi מדלג על שורה 581; 364 XL מופיע פעמיים. '
      'הקבצים שולפים שורה-שורה ולכן לא מושפעים; תועד בהערות בתאים.</li>'
      '<li><b>פריטי שירות בבסיס:</b> M93 (משלוח) נשאר בבסיס PH; ב-ONIL שורות המשלוח הוצאו.</li></ul>')
    a('<h1>נספח ג\' – סקריפטים ובנייה מחדש</h1><p>כל קובץ נבנה מסקריפט Python בתיקייה <code>kirill/tools/</code>. '
      'ההחלטות לכל ערוץ שמורות בהגדרות (CLIENTS) בתוך הסקריפטים, וההסבר המלא ב-<code>kirill/tools/README.md</code>. '
      'אחרי בנייה הסקריפט מריץ חישוב מחדש (LibreOffice) ומוודא שאין שגיאות נוסחה.</p>')
    a('<table class="t"><tr><th>קובץ</th><th>סקריפט</th></tr>' + "".join("<tr><td>%s</td><td class='ltr'>%s</td></tr>" % x for x in [
        (F_MAIN, "build_all_sp_be_me.py (משתמש ב-build_budget_f1.py, build_budget_multi.py, build_me_unified.py)"),
        (F_PH, "build_unified_client.py --client PH / ORT / PHS (--into)"),
        (F_DIS, "build_dis.py"), (F_CO, "build_unified_client.py --client CLA / OTH (--into)"),
        (F_ON, "build_unified_client.py --client ONIL"), (F_SUM1, "build_channel_summary.py --dir outputs --out ..."),
        (F_SUM2, "build_budget_summary.py --dir outputs --out ..."), ("מדריך זה", "build_manual.py")]) + "</table>")
    a('<p>עדכון קבצי הסיכום אחרי שינוי (מתוך התיקייה <code>kirill</code>):</p>'
      '<p class="ltr" style="text-align:left">python3 tools/build_channel_summary.py --dir outputs --out "outputs/%s"<br>'
      'python3 tools/build_budget_summary.py --dir outputs --out "outputs/%s"</p>' % (F_SUM1, F_SUM2))
    a('<div class="ok">הדרך הפשוטה: לבקש מראובן/קיריל במערכת הסוכנים – "עדכנתי את קובץ X, תבנה מחדש את קבצי הסיכום ותבדוק שהכל סוגר".</div>')
    return '<!DOCTYPE html><html lang="he" dir="rtl"><head><meta charset="utf-8"><style>%s</style></head><body>%s</body></html>' % (CSS, "".join(H))


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--dir", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--html", help="שמירת ה-HTML לבדיקה")
    a = ap.parse_args()
    doc = build(a.dir)
    hp = a.html or os.path.splitext(a.out)[0] + ".html"
    with open(hp, "w", encoding="utf-8") as f:
        f.write(doc)
    # Playwright (Node) מותקן מראש עם Chromium
    js = r"""
const { chromium } = require('playwright');
(async () => {
  const [hp, out] = process.argv.slice(1);
  const b = await chromium.launch();
  const pg = await b.newPage();
  await pg.goto('file://' + hp, { waitUntil: 'load' });
  await pg.pdf({ path: out, format: 'A4', printBackground: true, displayHeaderFooter: true,
    headerTemplate: '<span></span>',
    footerTemplate: '<div style="font-size:8px;width:100%;text-align:center;color:#888;font-family:Liberation Sans">' +
      'תקציב 2027 – מדריך | עמוד <span class="pageNumber"></span> מתוך <span class="totalPages"></span></div>',
    margin: { top: '16mm', bottom: '18mm', left: '14mm', right: '14mm' } });
  await b.close();
})();
"""
    import subprocess
    subprocess.run(["node", "-e", js, os.path.abspath(hp), os.path.abspath(a.out)], check=True)
    if not a.html:
        os.remove(hp)
    print(a.out)


if __name__ == "__main__":
    main()
