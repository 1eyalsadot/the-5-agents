#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
build_unified_client.py - גרסה פרמטרית של build_me_unified.py: מכירות 2026 של לקוח משני מקורות
(דוח NetSuite ישיר + גיליון מצרפי של המשתמש) + 6 גיליונות F1 עם סיומת קוד הלקוח.

build_me_unified.py לא שונה ונשאר ה-builder של "מאוחדת מאוחד". כאן כל מה שהיה קבוע שם הוא פרמטר:
  - קוד לקוח (סיומת גיליונות " PH" ו-Named Ranges "_PH"), שם הלקוח;
  - הגיליון הישיר (NetSuite): שם, תווית, שורת נתונים ראשונה, שורת בונוס להשמטה (אופציונלי),
    נרמול ×12/חודשים (אופציונלי; חודשי הנרמול = תא קלט אחד בגיליון הישיר);
  - הגיליון המצרפי: שם, תווית, שורת כותרת/נתונים, עמודות שם/ITEM NO./יח'/₪, ועמודת מק"ט - או מק"ט מקובץ
    חיצוני (גיליון "כללי") לפי התאמת שורות אחת-לאחת, עם אימות שם + ITEM NO.;
  - יעדי 2027 (4 תאי קלט) + סה"כ טבלת המשתמש (תצוגה בפרמטרים בלבד);
  - מוצרים חדשים: כולם A, גודל = % ממשפחה A קיימת ממוצעת (N מחושב), מספר שורות מוכנות = תקרת N.

הלקוחות מוגדרים ב-CLIENTS. דוגמה (בתי מרקחת):
  python3 tools/build_unified_client.py --client PH --source ph2.xlsx --sku-source sp.xlsx \
      --calc-date 04/12/26 --out "outputs/תקציב PAR-PHS-ORT.xlsx"
"""
import argparse
import copy
import json
import os
import subprocess
import sys
import tempfile

import openpyxl
from openpyxl.styles import Alignment, Font
from openpyxl.utils import column_index_from_string as CI, get_column_letter as GL
from openpyxl.workbook.defined_name import DefinedName

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import build_budget_f1 as f1  # noqa: E402
import re  # noqa: E402
from build_me_unified import norm, cm, copy_sheet, MONTHS  # noqa: E402
from build_all_sp_be_me import all_new_a_80, set_targets, style_like  # noqa: E402

RECALC = "/mnt/skills/public/xlsx/scripts/recalc.py"
EN_MONTHS = ("January", "February", "March", "April", "May", "June", "July", "August",
             "September", "October", "November")

CLIENTS = {
    "PH": dict(
        client="בתי מרקחת",
        direct=dict(sheet="107 - Pharmacies", label="107", first_row=3, bonus=None, normalize_months=11,
                    title="107 - בתי מרקחת: מכירות ישירות 2026 לפי פריט (NetSuite, ינואר-נובמבר)",
                    norm_note=("המשתמש אישר לנרמל ×12/11: המכירות הישירות נמשכות כל השנה וחסר רק דצמבר. "
                               "ללא ×0.91 (Amount (Net) כבר נטו).")),
        agg=dict(sheet="Parchmi", label="Parchmi", header_row=4, first_row=5,
                 cols=dict(name="A", item="B", units="G", money="H", sku=None),
                 expect={"B4": "ITEM NO.", "G4": "סה\"כ יחידות", "H4": "סה\"כ כספי"},
                 expect_prefix={"G2": "התאמה לדצמבר"},
                 desc="עמודות G/H = 'התאמה לדצמבר' (נתון Parchmi לשנה: ×0.91 ואז ×12/11, בגיליון המשתמש)",
                 sum_row=3, sum_cols="EFGH"),
        sku_source=dict(sheet="כללי", first_row=3, col_sku="A", col_name="B", col_item="C"),
        targets=dict(exist_units=48784, exist_money=1789993, new_units=29724, new_money=2087482,
                     total_units=78508, total_money=3880000),
        new_pct_a=0.8, new_rows=150,
    ),
    # ערוצים עם מקור ישיר בלבד (agg=None): דוח NetSuite אחד, נרמול ×12/11 כמו 107, ללא ×0.91.
    # targets: סה"כ 2027 (קלט) + טבלת המשתמש המקורית לייחוס; יעד חדש = Σ רשימת המוצרים החדשים (new_list),
    # יעד קיים = סה"כ - חדש (נוסחאות בפרמטרים). מוסיפים לקובץ PH הקיים עם --into.
    "ORT": dict(
        client="אורטופדיה",
        direct=dict(sheet="102 - Orthopedic institutes", label="102", first_row=3, bonus=None, normalize_months=11,
                    title="102 - מכונים אורטופדיים: מכירות ישירות 2026 לפי פריט (NetSuite, ינואר-נובמבר)",
                    norm_note=("נרמול ×12/11 כמו 107 (בתי מרקחת): המכירות נמשכות כל השנה וחסר רק דצמבר. "
                               "ללא ×0.91 (Amount (Net) כבר נטו).")),
        agg=None,
        targets=dict(total_units=20530, total_money=2130000,
                     table=dict(exist_units=10366, exist_money=858957, new_units=10164, new_money=1270314)),
        new_list=dict(sheet="אורטופדיה ", first_row=2, expected_n=18),
        new_pct_a=0.8, new_rows=50,
    ),
    "PHS": dict(
        client="פיזיותרפיה",
        direct=dict(sheet="103 - Physiotherapy institutes", label="103", first_row=3, bonus=None, normalize_months=11,
                    title="103 - מכוני פיזיותרפיה: מכירות ישירות 2026 לפי פריט (NetSuite, ינואר-נובמבר)",
                    norm_note=("נרמול ×12/11 כמו 107 (בתי מרקחת): המכירות נמשכות כל השנה וחסר רק דצמבר. "
                               "ללא ×0.91 (Amount (Net) כבר נטו).")),
        agg=None,
        targets=dict(total_units=4783, total_money=430000,
                     table=dict(exist_units=2008, exist_money=150000, new_units=2775, new_money=276031)),
        new_list=dict(sheet="פיזיוטרפיה ", first_row=2, expected_n=15),
        new_pct_a=0.8, new_rows=50,
    ),
    # כללית / Other (05/12/26): מקור ישיר בלבד. CLA = לקוח אחד, נרמול ×12/11; OTH = הרבה לקוחות - מתעלמים
    # מפירוט הלקוחות (סכום לפי פריט, כלקוח אחד), ללא נרמול. אין רשימת מוצרים חדשים: כל החדשים A, 80% מ-A קיימת.
    # anchor_total: סה"כ 2027 (קלט) הוא היעד; יעד חדש מהטבלה; קיים ₪ = סה"כ - חדש;
    # keep_price: יח' קיים = ₪ קיים / מחיר ממוצע 2026 (המחיר לא עולה, הכמויות עולות - כלל המשתמש מ-PAR-PHS-ORT).
    "CLA": dict(
        client="כללית",
        direct=dict(sheet="112 - Kupat Holim Clalit", label="112", first_row=3, bonus=None, normalize_months=11,
                    title="112 - קופ\"ח כללית: מכירות ישירות 2026 לפי פריט (NetSuite, ינואר-נובמבר)",
                    norm_note=("המשתמש ביקש לנרמל את כללית ×12/11: חסר רק דצמבר. "
                               "ללא ×0.91 (Amount (Net) כבר נטו).")),
        agg=None,
        targets=dict(anchor_total=True, keep_price=True, total_units=163032, total_money=3900000,
                     new_units=10000, new_money=333500, exist_units=153032, exist_money=3566500,
                     table=dict(exist_units=153032, exist_money=3570466, new_units=10000, new_money=333500)),
        new_pct_a=0.8, new_rows=50,
    ),
    "OTH": dict(
        client="Other",
        direct=dict(sheet="Other", label="Other", first_row=3, bonus=None, normalize_months=None,
                    title="Other - לקוחות שונים (101/104/105/106/109): מכירות 2026 לפי פריט, כל הלקוחות כלקוח אחד (NetSuite, ינואר-נובמבר)",
                    norm_note="ללא נרמול (כלל המשתמש: רק כללית מנורמלת)."),
        agg=None,
        targets=dict(anchor_total=True, keep_price=True, total_units=5760, total_money=350000,
                     new_units=1319, new_money=69150, exist_units=4441, exist_money=280850,
                     table=dict(exist_units=5220, exist_money=315585, new_units=1319, new_money=69150),
                     new_customers=True,
                     growth_note=("החלטת המשתמש: הגידול ב-Other מגיע מלקוחות שלא קיימים היום ואי אפשר לצפות אותם. "
                                  "לכן: מוצרים קיימים = רמת 2026 בדיוק (Spread ומקדמי מידה = 0); מוצרים חדשים = הטבלה; "
                                  "כל השאר עד הסה\"כ (₪350,000, לא יותר) = שורה נפרדת 'לקוחות חדשים (לא מזוהים)', "
                                  "יח' לפי מחיר ממוצע 2026.")),
        new_pct_a=0.8, new_rows=50,
    ),
    # אתר אונליין (05/12/26): קובץ נפרד "ONIL תקציב". יעד 2027 = 71,000 יח' / ₪8,000,000 (קלט E13/E14);
    # 20% מהיעד (יח' ו-₪) לגידול מוצרים חדשים (תא קלט B15); קיים = סה"כ - חדש; נרמול ×12/11.
    "ONIL": dict(
        client="אתר אונליין",
        direct=dict(sheet="114 - IL online", label="114", first_row=3, bonus=None, normalize_months=11,
                    exclude=("M92", "M93", "M94", "M95"),
                    title="114 - אתר אונליין (IL online): מכירות 2026 לפי פריט (NetSuite, ינואר-נובמבר)",
                    norm_note=("המשתמש ביקש לנרמל את מכר 2026 ×12/11 כבסיס להשוואה (חסר רק דצמבר). "
                               "ללא ×0.91 (Amount (Net) כבר נטו).")),
        agg=None,
        # shipping_ytd: משלוחים 2026 עד נובמבר (המשתמש, מהבולם) -> נרמול ×12/11 -> % מסה"כ 2026 -> % × יעד 2027;
        # יורד מהסה"כ (לא מוצרים) ומוצג כשורה תחתונה "הכנסות ממשלוחים". 20% חדש = מתקציב המוצרים.
        # keep_price (המשתמש, 05/12/26): לא לפגוע במחיר בין 2026 ל-2027 - יח' קיים וחדש = ₪ / מחיר ממוצע 2026;
        # יעד 71,000 יח' נשאר לייחוס בלבד.
        targets=dict(anchor_total=True, keep_price=True, new_share=0.2, total_units=71000, total_money=8000000,
                     shipping_ytd=464139,
                     new_units=14200, new_money=1600000, exist_units=56800, exist_money=6400000,
                     table=dict(exist_units=56800, exist_money=6400000, new_units=14200, new_money=1600000)),
        new_pct_a=0.8, new_rows=50,
    ),
}


def read_new_list(path, cfg):
    """רשימת מוצרים חדשים (A שם/קוד, B יח', C ₪). מוצר חדש = שורה עם ערך (יח' או ₪ != 0)."""
    ws = openpyxl.load_workbook(path, data_only=True)[cfg["sheet"]]
    items, zeros = [], []
    for r in range(cfg["first_row"], ws.max_row + 1):
        nm = ws.cell(r, 1).value
        if nm in (None, ""):
            continue
        if isinstance(nm, float) and nm.is_integer():
            nm = int(nm)
        nm = norm(str(nm))
        u, m = ws.cell(r, 2).value or 0, ws.cell(r, 3).value or 0
        if u == 0 and m == 0:
            zeros.append(nm)
            continue
        if not (u > 0 and m > 0):
            sys.exit("רשימת מוצרים חדשים '%s' שורה %d: יח'/₪ לא עקביים (%r, %r)" % (cfg["sheet"], r, u, m))
        items.append(dict(name=nm, u=u, m=round(m, 2), row=r))
    if cfg.get("expected_n") and len(items) != cfg["expected_n"]:
        sys.exit("רשימת מוצרים חדשים '%s': %d מוצרים (צפוי %d)" % (cfg["sheet"], len(items), cfg["expected_n"]))
    return items, zeros


def loose(x):
    """מפתח להתאמה רופפת: רצף הטוקנים אחרי פיצול לפי רווח/מקף/לוכסן (אותיות גדולות).
    מחמיר מ-build_me_unified.loose: גבולות הטוקנים חייבים להישמר, כך ש-'363 L/R' = '363-L-R'
    אבל 'T45X L' != 'T45 XL' (מוצר אחר: T45X = מגן עם חור לפיקה, T45 = רגיל)."""
    return tuple(t for t in re.split(r"[\s\-/]+", norm(x).upper()) if t)


def fmt(x, d=0):
    return format(x, ",.%df" % d)


def read_direct(path, cfg):
    """דוח NetSuite: שורה 1 חודשים (I + 5k), שורה 2 תתי-כותרות; מסוכם לרמת פריט (ייבוא רזה)."""
    ws = openpyxl.load_workbook(path, data_only=True)[cfg["sheet"]]
    last = ws.max_row
    while last > cfg["first_row"] and all(ws.cell(last, c).value in (None, "") for c in range(1, 8)):
        last -= 1
    total_row = None
    for r in range(cfg["first_row"], last + 1):
        if str(ws.cell(r, 1).value or "").startswith("Total"):
            total_row = r
            break
    data_last = (total_row - 1) if total_row else last
    q0 = CI("J")
    for k, m in enumerate(EN_MONTHS):
        h = ws.cell(1, CI("I") + 5 * k).value
        if not (h and str(h).startswith(m)):
            sys.exit("מבנה '%s' השתנה: עמודה %s = %r" % (cfg["sheet"], GL(CI("I") + 5 * k), h))
        if ws.cell(2, q0 + 5 * k).value != "Quantity" or ws.cell(2, q0 + 5 * k + 1).value != "Amount (Net)":
            sys.exit("מבנה '%s' השתנה בתתי-הכותרות של %s" % (cfg["sheet"], m))
    items, bonus, raw_u, raw_m, neg, custs, lines, excl = {}, None, 0.0, 0.0, 0, set(), 0, {}
    for r in range(cfg["first_row"], data_last + 1):
        key = norm(ws.cell(r, 6).value)
        if not key:
            continue
        lines += 1
        u = [ws.cell(r, q0 + 5 * k).value or 0 for k in range(11)]
        m = [ws.cell(r, q0 + 5 * k + 1).value or 0 for k in range(11)]
        raw_u += sum(u); raw_m += sum(m)
        neg += any(x < 0 for x in u + m)
        custs.add(ws.cell(r, 2).value)
        if (cfg.get("bonus") and key == cfg["bonus"]) or key in cfg.get("exclude", ()):
            ex = excl.setdefault(key, dict(name=ws.cell(r, 7).value, u=0, m=0))
            ex["u"] += sum(u); ex["m"] += sum(m)
            bonus = (bonus or [[0] * 11, [0] * 11])
            bonus = [[a + b for a, b in zip(bonus[0], u)], [a + b for a, b in zip(bonus[1], m)]]
            continue
        it = items.setdefault(key, dict(name=ws.cell(r, 7).value, u=[0] * 11, m=[0] * 11, rows=0))
        it["u"] = [a + b for a, b in zip(it["u"], u)]
        it["m"] = [a + b for a, b in zip(it["m"], m)]
        it["rows"] += 1
    return dict(items=items, bonus=bonus, excl=excl, raw_u=raw_u, raw_m=raw_m, total_row=total_row,
                data_rows=(cfg["first_row"], data_last), neg_lines=neg, customers=len(custs), lines=lines)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--client", required=True, choices=sorted(CLIENTS))
    ap.add_argument("--source", required=True, help="קובץ המשתמש (גיליון ישיר + גיליון מצרפי)")
    ap.add_argument("--sku-source", help="קובץ עם גיליון 'כללי' (מק\"ט לפי שורה) כשאין עמודת מק\"ט בגיליון המצרפי")
    ap.add_argument("--calc-date", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--direct-sheet", help="דריסת שם הגיליון הישיר")
    ap.add_argument("--agg-sheet", help="דריסת שם הגיליון המצרפי")
    ap.add_argument("--normalize-months", type=float, help="חודשי נרמול לגיליון הישיר (0 = בלי נרמול)")
    ap.add_argument("--agg-cols", help="דריסת עמודות המצרפי: name=A,item=B,units=G,money=H,sku=")
    ap.add_argument("--new-rows", type=int, help="שורות מוכנות למוצרים חדשים = תקרת N")
    ap.add_argument("--tmpdir", default=None)
    ap.add_argument("--into", help="קובץ קיים: הגיליונות נוספים לחוברת הזו (הגיליונות הקיימים לא נוגעים)")
    ap.add_argument("--new-list", help="קובץ רשימת מוצרים חדשים (לקוח עם new_list): חדש = הרשימה בדיוק")
    ap.add_argument("--no-final-recalc", action="store_true", help="לא להריץ recalc על הקובץ הסופי")
    a = ap.parse_args()
    C = json.loads(json.dumps(CLIENTS[a.client]))
    code = a.client
    D, G = C["direct"], C["agg"]
    has_agg = G is not None
    NL = C.get("new_list")
    if NL and not a.new_list:
        sys.exit("ללקוח %s נדרש --new-list (קובץ רשימת המוצרים החדשים)" % code)
    if a.direct_sheet:
        D["sheet"] = a.direct_sheet
    if a.agg_sheet and has_agg:
        G["sheet"] = a.agg_sheet
    if a.normalize_months is not None:
        D["normalize_months"] = a.normalize_months or None
    if a.agg_cols and has_agg:
        for kv in a.agg_cols.split(","):
            k, v = kv.split("=")
            G["cols"][k.strip()] = v.strip() or None
    new_rows = a.new_rows or C.get("new_rows") or f1.NEW_ROWS
    calc_dt = f1.parse_date(a.calc_date)
    LD, LG, CLIENT = D["label"], (G["label"] if has_agg else None), C["client"]
    SD, SG, SMG = "%s %s" % (LD, code), ("%s %s" % (LG, code) if has_agg else None), "מכירות 2026 %s" % code
    F = f1
    NFU, NFM = F.NF_UNITS, F.NF_MONEY2

    # ------------------------------------------------------------ קריאת המקורות
    dr = read_direct(a.source, D)
    items_d = dr["items"]
    # תאים שליליים אחרי סיכום לפריט (כפי שנכתבים לגיליון הישיר) - לבדיקה/תיעוד
    neg_cells = sum(sum(1 for j in range(11) if it["u"][j] < 0) + sum(1 for j in range(11) if round(it["m"][j], 2) < 0)
                    for it in items_d.values())
    new_items, new_zeros = (read_new_list(a.new_list, NL) if NL else (None, None))
    grows, sku_mismatch, sku_info, sr = [], [], None, None
    G0 = G1 = None
    if has_agg:
        src_f = openpyxl.load_workbook(a.source)
        src_v = openpyxl.load_workbook(a.source, data_only=True)
        gf, gv = src_f[G["sheet"]], src_v[G["sheet"]]
        for ref, val in G.get("expect", {}).items():
            if norm(gv[ref].value) != val:
                sys.exit("מבנה '%s' השתנה: %s = %r (צפוי %r)" % (G["sheet"], ref, gv[ref].value, val))
        for ref, val in G.get("expect_prefix", {}).items():
            if not norm(gv[ref].value).startswith(val):
                sys.exit("מבנה '%s' השתנה: %s = %r" % (G["sheet"], ref, gv[ref].value))
        gc = {k: (CI(v) if v else None) for k, v in G["cols"].items()}
        G0 = G["first_row"]
        G1 = max(r for r in range(G0, gv.max_row + 1) if gv.cell(r, gc["item"]).value not in (None, ""))
        grows = []
        for r in range(G0, G1 + 1):
            grows.append(dict(r=r, sku=gv.cell(r, gc["sku"]).value if gc["sku"] else None,
                              name=gv.cell(r, gc["name"]).value, raw_item=gv.cell(r, gc["item"]).value,
                              item=norm(gv.cell(r, gc["item"]).value),
                              u=gv.cell(r, gc["units"]).value or 0, m=gv.cell(r, gc["money"]).value or 0))
        for d in grows:
            if d["raw_item"] != d["item"]:
                sys.exit("ITEM NO. ב-%s עם רווחים חריגים (SUMIF לא יתאים): שורה %d %r" % (G["sheet"], d["r"], d["raw_item"]))
        # מק"ט מקובץ חיצוני (גיליון "כללי"), התאמה אחת-לאחת לפי סדר השורות + אימות שם/ITEM NO.
        sku_mismatch = []
        sku_info = None
        if not gc["sku"]:
            S = C.get("sku_source")
            if not (S and a.sku_source):
                sys.exit("אין עמודת מק\"ט בגיליון המצרפי - צריך --sku-source")
            ks = openpyxl.load_workbook(a.sku_source, data_only=True)[S["sheet"]]
            for i, d in enumerate(grows):
                kr = S["first_row"] + i
                sku = ks[f"{S['col_sku']}{kr}"].value
                kn, ki = ks[f"{S['col_name']}{kr}"].value, ks[f"{S['col_item']}{kr}"].value
                d["sku"], d["sku_row"] = sku, kr
                if norm(kn) != norm(d["name"]) or norm(ki) != d["item"]:
                    sku_mismatch.append(dict(row=d["r"], kr=kr, name=d["name"], item=d["item"], k_name=kn, k_item=ki))
            nxt = ks[f"{S['col_item']}{S['first_row'] + len(grows)}"].value
            sku_info = dict(file=os.path.basename(a.sku_source), sheet=S["sheet"], rows=(S["first_row"],
                            S["first_row"] + len(grows) - 1), next_row_item=nxt)
            if nxt not in (None, ""):
                sku_mismatch.append(dict(row=None, kr=S["first_row"] + len(grows), note="שורה נוספת ב'כללי'", k_item=nxt))
        sr = G.get("sum_row")

    # ------------------------------------------------------------ איחוד מפתחות
    g_items = {}
    for d in grows:
        g_items.setdefault(d["item"], []).append(d)
    g_loose = {}
    for k in g_items:
        g_loose.setdefault(loose(k), []).append(k)
    canon, matches = {}, []
    for k in items_d:
        if k in g_items:
            canon[k] = k
        elif len(g_loose.get(loose(k), [])) == 1 and loose(k) not in {loose(x) for x in items_d if x != k}:
            canon[k] = g_loose[loose(k)][0]
            matches.append((k, canon[k]))
        else:
            canon[k] = k
    rows, seen = [], set()
    for d in grows:
        if d["item"] in seen:
            continue
        seen.add(d["item"])
        grp = g_items[d["item"]]
        main_d = max(grp, key=lambda x: (x["m"], x["u"]))
        rows.append(dict(sku=main_d["sku"], name=main_d["name"], item=d["item"], grp=grp))
    only_d = sorted([k for k in items_d if canon[k] not in seen], key=lambda k: -sum(items_d[k]["m"]))
    for k in only_d:
        rows.append(dict(sku=None, name=items_d[k]["name"], item=k, grp=[]))
    d_by_item = {}
    for k in items_d:
        d_by_item.setdefault(canon[k], []).append(k)
    both = sum(1 for d in rows if d["grp"] and d_by_item.get(d["item"]))

    # ------------------------------------------------------------ חוברת
    pre_sheets = []
    if a.into:
        wb = openpyxl.load_workbook(a.into)
        pre_sheets = list(wb.sheetnames)
        for s in (SMG, SD) + ((SG,) if has_agg else ()):
            if s in pre_sheets:
                sys.exit("הגיליון '%s' כבר קיים בקובץ %s" % (s, a.into))
        wsM = wb.create_sheet(SMG)
    else:
        wb = openpyxl.Workbook()
        wsM = wb.active; wsM.title = SMG
    ws1 = wb.create_sheet(SD)
    wsC = wb.create_sheet(SG) if has_agg else None
    for w in (wsM, ws1):
        w.sheet_view.rightToLeft = True

    # ---- גיליון מצרפי: העתק כמו שהוא
    if has_agg:
        copy_sheet(gf, wsC)
    if has_agg and sr:
        fx = gf.cell(sr, CI(G["cols"]["units"])).value
        wsC.cell(sr, CI(G["cols"]["units"])).comment = cm(
            "הערת קיריל: נוסחאות הסיכום בשורה %d (למשל %s) מסתיימות בשורה %d ולכן לא כוללות את השורה האחרונה %d "
            "(%s). הגיליון '%s' שולף שורה-שורה (שורות %d-%d), לא משורה %d. הגיליון הועתק מקובץ המשתמש כמו שהוא."
            % (sr, fx, G1 - 1, G1, gv.cell(G1, gc["item"]).value, SMG, G0, G1, sr))
    if has_agg:
        wsC.cell(G["header_row"], gc["units"]).comment = cm(G["desc"] + ". הגיליון '%s' מפנה לכאן." % SMG)

    # ---- גיליון ישיר
    nm_months = D.get("normalize_months")
    ws1["A1"] = D["title"]; ws1["A1"].font = F.F_TITLE
    ws1["A2"] = "תאריך חישוב:"; ws1["A2"].font = F.F_BOLD
    ws1["B2"] = calc_dt; F.style_cell(ws1["B2"], font=F.F_BOLD, nf=F.NF_DATE, align=Alignment(horizontal="right"))
    MREF = None
    if nm_months:
        ws1["D2"] = "חודשי נתונים בדוח (נרמול לשנה = סה\"כ × 12 / חודשים):"; ws1["D2"].font = F.F_BOLD
        F.input_cell(ws1, "J2", nm_months, "0", "קלט: מספר החודשים שבדוח (ינואר-נובמבר = 11). " + D["norm_note"])
        MREF = f"'{SD}'!$J$2"
        wb.defined_names["DirectMonths_" + code] = DefinedName("DirectMonths_" + code, attr_text=f"'{SD}'!$J$2")
    if dr["bonus"] and D.get("exclude"):
        ws1["A3"] = ("הושמטו שורות משלוח (לא קשור למוצרים; המשלוחים מתוקצבים בנפרד בפרמטרים): "
                     + "; ".join("%s '%s' %s יח' / ₪%s" % (k, v["name"], fmt(v["u"]), fmt(v["m"], 2)) for k, v in dr["excl"].items())
                     + ". סה\"כ הושמט: %s יח' / ₪%s. " % (fmt(sum(dr["bonus"][0])), fmt(sum(dr["bonus"][1]), 2))
                     + (D.get("norm_note", "") if nm_months else ""))
    elif dr["bonus"]:
        ws1["A3"] = "הושמטה שורת '%s' (%s יח' / ₪%s)." % (D["bonus"], fmt(sum(dr["bonus"][0])), fmt(sum(dr["bonus"][1])))
    elif dr["neg_lines"] == 0:
        ws1["A3"] = ("Quantity ו-Amount (Net) - נטו, ללא ×0.91. " + (D.get("norm_note", "") if nm_months else "ללא נרמול.")
                     + " אין בדוח שורות בונוס ואין ערכים שליליים (%d לקוחות, %d שורות)." % (dr["customers"], dr["lines"]))
    else:
        # יש זיכויים/החזרות: נכנסים נטו לפי פריט (כמו בדוח); פריט שהסה"כ שלו <=0 יוצא מהבסיס בכלל 'פעיל'
        n_np = sum(1 for it in items_d.values() if not (sum(it["u"]) > 0 and sum(it["m"]) > 0))
        ws1["A3"] = ("Quantity ו-Amount (Net) - נטו, ללא ×0.91. " + (D.get("norm_note", "") if nm_months else "ללא נרמול.")
                     + " אין שורות בונוס/הנחה נפרדות. %d מתוך %d שורות בדוח (%d לקוחות) כוללות ערך שלילי (זיכוי/החזרה) - "
                     "נכנסו נטו לפריט; %d פריטים עם סה\"כ יח' או ₪ <= 0 מקבלים בסיס 0 (כלל 'פעיל')."
                     % (dr["neg_lines"], dr["lines"], dr["customers"], n_np)
                     + (" כולל פריט משלוח M93 ('%s'): %s יח' / ₪%s (נשאר בבסיס, כמו ב-107 PH)."
                        % (items_d["M93"]["name"], fmt(sum(items_d["M93"]["u"])), fmt(sum(items_d["M93"]["m"]), 2))
                        if "M93" in items_d else ""))
    ws1["A3"].font = Font(name=F.FONT, size=10, bold=True, color="C00000")
    ws1["A4"] = ("ייבוא רזה: סכום כל הלקוחות/סניפים לכל פריט (Item: Name, אחרי strip וכיווץ רווחים); הפירוט לפי לקוח "
                 "לא יובא. ערכי החודשים מהדוח הגולמי; הסה\"כים בנוסחה. עמודה A = מפתח האיחוד בגיליון '%s'." % SMG)
    ws1["A4"].font = F.F_NOTE
    H5, H6, T7, D0 = 5, 6, 7, 8
    for c, h in ((1, "מפתח איחוד (ITEM NO. במאוחד)"), (2, "ITEM NO. (%s)" % LD), (3, "שם פריט")):
        ws1.cell(H5, c, h); ws1.merge_cells(start_row=H5, start_column=c, end_row=H6, end_column=c)
    for k, mname in enumerate(MONTHS):
        c = 4 + 2 * k
        ws1.cell(H5, c, mname + " 2026")
        ws1.merge_cells(start_row=H5, start_column=c, end_row=H5, end_column=c + 1)
        ws1.cell(H6, c, "יח'"); ws1.cell(H6, c + 1, "₪")
    CZ, CA = 26, 27
    ws1.cell(H5, CZ, "סה\"כ 2026 (11 חודשים)"); ws1.merge_cells(start_row=H5, start_column=CZ, end_row=H5, end_column=CA)
    ws1.cell(H6, CZ, "יח'"); ws1.cell(H6, CA, "₪")
    LASTC = CA
    if nm_months:
        ws1.cell(H5, 28, '="סה""כ שנתי (×12/"&$J$2&")"')
        ws1.merge_cells(start_row=H5, start_column=28, end_row=H5, end_column=29)
        ws1.cell(H6, 28, "יח'"); ws1.cell(H6, 29, "₪")
        LASTC = 29
    for rr in (H5, H6):
        for c in range(1, LASTC + 1):
            F.style_cell(ws1.cell(rr, c), font=F.F_HDR, fill=F.FILL_HDR,
                         align=Alignment(horizontal="center", vertical="center", wrap_text=True), border=F.BORDER)
    ws1.row_dimensions[H5].height = 30
    order_d = sorted(items_d, key=lambda k: (-sum(items_d[k]["m"]), k))
    L1 = D0 + len(order_d) - 1
    for i, k in enumerate(order_d):
        r = D0 + i
        it = items_d[k]
        c = ws1.cell(r, 1, canon[k]); c.font = F.F_BASE
        if canon[k] != k:
            c.comment = cm("התאמה לא טריוויאלית: ב-%s '%s', ב-%s '%s' (אותו פריט, הפרש בפורמט מפרידים)." % (LD, k, LG, canon[k]))
        ws1.cell(r, 2, k).font = F.F_BASE
        ws1.cell(r, 3, it["name"]).font = F.F_BASE
        for j in range(11):
            F.style_cell(ws1.cell(r, 4 + 2 * j, it["u"][j]), nf=NFU)
            F.style_cell(ws1.cell(r, 5 + 2 * j, round(it["m"][j], 2)), nf=NFM)
        F.style_cell(ws1.cell(r, CZ, f"=SUMIF($D${H6}:$Y${H6},\"יח'\",D{r}:Y{r})"), font=F.F_BOLD, nf=NFU)
        F.style_cell(ws1.cell(r, CA, f"=SUMIF($D${H6}:$Y${H6},\"₪\",D{r}:Y{r})"), font=F.F_BOLD, nf=NFM)
        if nm_months:
            F.style_cell(ws1.cell(r, 28, f"=Z{r}*12/$J$2"), font=F.F_BOLD, nf=NFU)
            F.style_cell(ws1.cell(r, 29, f"=AA{r}*12/$J$2"), font=F.F_BOLD, nf=NFM)
    ws1.cell(T7, 3, "סה\"כ (%d פריטים)" % len(order_d))
    for c in range(1, LASTC + 1):
        cell = ws1.cell(T7, c)
        if c >= 4:
            L = GL(c)
            cell.value = f"=SUM({L}{D0}:{L}{L1})"
            cell.number_format = NFU if (c - 4) % 2 == 0 else NFM
        F.style_cell(cell, font=F.F_BOLD, fill=F.FILL_GRAND, nf=cell.number_format, border=F.BORDER)
    ws1["B7"].comment = cm("בקרה מול הדוח הגולמי: סכום כל השורות (%d-%d) = %s יח' / ₪%s (= עמודות Total בדוח). %s"
                           % (dr["data_rows"][0], dr["data_rows"][1], fmt(dr["raw_u"]), fmt(dr["raw_m"], 2),
                              "אין בדוח שורת Total." if not dr["total_row"] else "שורת Total: %d." % dr["total_row"]))
    ws1["A5"].comment = cm("מקור: %s, גיליון '%s', שורות %d-%d (עמודות F/G + Quantity/Amount (Net) של כל חודש)."
                           % (os.path.basename(a.source), D["sheet"], dr["data_rows"][0], dr["data_rows"][1]))
    ws1.column_dimensions["A"].width = 16; ws1.column_dimensions["B"].width = 16; ws1.column_dimensions["C"].width = 32
    for c in range(4, LASTC + 1):
        ws1.column_dimensions[GL(c)].width = 9 if (c - 4) % 2 == 0 else 11
    for c in range(CZ, LASTC + 1):
        ws1.column_dimensions[GL(c)].width = 10 if (c - CZ) % 2 == 0 else 13
    ws1.freeze_panes = f"D{D0}"
    LU, LM = (GL(28), GL(29)) if nm_months else (GL(CZ), GL(CA))

    # ---- מכירות 2026 <code>
    M0 = 5
    M1 = M0 + len(rows) - 1
    RD = lambda col: f"'{SD}'!${col}${D0}:${col}${L1}"
    RG = lambda col: f"'{SG}'!${col}${G0}:${col}${G1}"
    GI, GU, GM = (G["cols"]["item"], G["cols"]["units"], G["cols"]["money"]) if has_agg else (None, None, None)
    if has_agg:
        wsM["A1"] = "מכירות %s 2026 - מאוחד (%s ישיר + %s), נטו, שנתי" % (CLIENT, LD, LG)
    else:
        wsM["A1"] = "מכירות %s 2026 - %s (NetSuite, ישיר בלבד), נטו, שנתי" % (CLIENT, LD)
    wsM["A1"].font = F.F_TITLE
    wsM["A2"] = "תאריך חישוב:"; wsM["A2"].font = F.F_BOLD
    wsM["B2"] = calc_dt; F.style_cell(wsM["B2"], font=F.F_BOLD, nf=F.NF_DATE, align=Alignment(horizontal="right"))
    if has_agg:
        wsM["C2"] = ("%s = גיליון '%s' (נטו%s); %s = עמודות %s/%s בגיליון '%s' (×0.91, ×12/11). שורה לכל ITEM NO. "
                     "(איחוד; מפתח = strip + כיווץ רווחים). סה\"כ 2026 = %s + %s."
                     % (LD, SD, ", שנתי ×12/חודשים" if nm_months else "", LG, GU, GM, SG, LD, LG))
    else:
        wsM["C2"] = ("מקור יחיד: גיליון '%s' (דוח NetSuite %s, נטו). D/E = ינואר-נובמבר; F/G = השלמה לשנה (שנתי פחות "
                     "11 חודשים, לפי J2 בגיליון '%s'); H/I = סה\"כ 2026 שנתי (×12/חודשים) = הבסיס. אין גיליון מצרפי; "
                     "שורה לכל ITEM NO. (מפתח = strip + כיווץ רווחים)." % (SD, LD, SD))
    wsM["C2"].font = F.F_NOTE
    if has_agg:
        hdrs = ["מק\"ט", "שם פריט", "ITEM NO.", "יח' %s" % LD, "₪ %s" % LD, "יח' %s" % LG, "₪ %s" % LG,
                "סה\"כ יח' 2026", "סה\"כ ₪ 2026", "מקור", "מפתח (עזר לבסיס)"]
    else:
        hdrs = ["מק\"ט", "שם פריט", "ITEM NO.", "יח' %s (11 חודשים)" % LD, "₪ %s (11 חודשים)" % LD,
                "יח' השלמה לשנה", "₪ השלמה לשנה", "סה\"כ יח' 2026 (שנתי)", "סה\"כ ₪ 2026 (שנתי)", "מקור",
                "מפתח (עזר לבסיס)"]
    F.hdr_row(wsM, 4, hdrs, height=32)
    near_rej = []
    s_both, s_d, s_g = "שניהם", "%s בלבד" % LD, "%s בלבד" % LG
    for i, d in enumerate(rows):
        r = M0 + i
        c = wsM.cell(r, 1, d["sku"]); c.font = F.F_BASE
        if len(d["grp"]) > 1:
            c.comment = cm("ב-%s %d שורות עם ITEM NO. '%s': %s. %s = סכום כולן (SUMIF); המק\"ט המוצג = בעל המכר."
                           % (LG, len(d["grp"]), d["item"], ", ".join(
                               "שורה %d, מק\"ט %s (%s יח')" % (g["r"], g["sku"], fmt(g["u"])) for g in d["grp"]), LG))
        wsM.cell(r, 2, d["name"]).font = F.F_BASE
        c = wsM.cell(r, 3, d["item"]); c.font = F.F_BASE
        srcd = d_by_item.get(d["item"], [])
        if not d["grp"]:
            near = [k for k in g_items if re.sub(r"[\s\-/]", "", k).upper() == re.sub(r"[\s\-/]", "", d["item"]).upper()]
            if near:
                near_rej.append((d["item"], near))
                c.comment = cm(("לא אוחד עם %s ב-%s: אותם תווים בלי מפרידים, אבל גבולות הטוקנים שונים - מוצר אחר "
                                "(שם כאן: '%s'; שם ב-" + LG + ": %s). נשאר שורה נפרדת (%s בלבד).")
                               % (", ".join("'%s'" % k for k in near), LG, d["name"],
                                  "; ".join("'%s'" % g_items[k][0]["name"] for k in near), LD))
        if any(k != d["item"] for k in srcd):
            c.comment = cm("התאמה לא טריוויאלית: ב-%s מופיע כ-%s. משויך דרך עמודת 'מפתח איחוד' בגיליון '%s'."
                           % (LD, ", ".join("'%s'" % k for k in srcd if k != d["item"]), SD))
        if has_agg:
            fx = {4: f"=SUMIF({RD('A')},$C{r},{RD(LU)})", 5: f"=SUMIF({RD('A')},$C{r},{RD(LM)})",
                  6: f"=SUMIF({RG(GI)},$C{r},{RG(GU)})", 7: f"=SUMIF({RG(GI)},$C{r},{RG(GM)})",
                  8: f"=D{r}+F{r}", 9: f"=E{r}+G{r}"}
        else:
            fx = {4: f"=SUMIF({RD('A')},$C{r},{RD('Z')})", 5: f"=SUMIF({RD('A')},$C{r},{RD('AA')})",
                  6: f"=SUMIF({RD('A')},$C{r},{RD(LU)})-D{r}", 7: f"=SUMIF({RD('A')},$C{r},{RD(LM)})-E{r}",
                  8: f"=D{r}+F{r}", 9: f"=E{r}+G{r}"}
        for col, f_ in fx.items():
            F.style_cell(wsM.cell(r, col, f_), font=F.F_BOLD if col >= 8 else F.F_LINK,
                         nf=NFU if col % 2 == 0 else NFM)
        if has_agg:
            wsM.cell(r, 10, (f'=IF(COUNTIF({RD("A")},$C{r})>0,IF(COUNTIF({RG(GI)},$C{r})>0,"{s_both}","{s_d}"),'
                             f'IF(COUNTIF({RG(GI)},$C{r})>0,"{s_g}","-"))')).font = F.F_BASE
        else:
            wsM.cell(r, 10, f'=IF(COUNTIF({RD("A")},$C{r})>0,"{LD}","-")').font = F.F_BASE
        wsM.cell(r, 11, f'=IF(A{r}<>"",A{r},C{r})').font = F.F_HELPER
    wsM["B3"] = "סה\"כ (%d פריטים)" % len(rows)
    for col in range(1, 12):
        cell = wsM.cell(3, col)
        if 4 <= col <= 9:
            L = GL(col)
            cell.value = f"=SUM({L}{M0}:{L}{M1})"
            cell.number_format = NFU if col % 2 == 0 else NFM
        F.style_cell(cell, font=F.F_BOLD, fill=F.FILL_GRAND, nf=cell.number_format, border=F.BORDER)
    if has_agg:
        wsM["J3"] = (f'=COUNTIF(J{M0}:J{M1},"{s_both}")&" שניהם / "&COUNTIF(J{M0}:J{M1},"{s_d}")&" {LD} / "'
                     f'&COUNTIF(J{M0}:J{M1},"{s_g}")&" {LG}"')
    else:
        wsM["J3"] = f'=COUNTIF(J{M0}:J{M1},"{LD}")&" פריטים מ-{LD}"'
    wsM["J3"].font = F.F_BOLD
    if sku_info:
        wsM["A4"].comment = cm(
            "מק\"ט: אין עמודת מק\"ט בגיליון %s - נלקח מגיליון '%s' בקובץ %s, שורות %d-%d, שתואמות אחת-לאחת לשורות "
            "%d-%d ב-%s לפי סדר; אומת ששם הפריט וה-ITEM NO. זהים בכל השורות (%s). פריט שקיים רק ב-%s - ריק."
            % (LG, sku_info["sheet"], sku_info["file"], sku_info["rows"][0], sku_info["rows"][1], G0, G1, LG,
               "0 אי-התאמות" if not sku_mismatch else "%d אי-התאמות!" % len(sku_mismatch), LD))
    elif has_agg:
        wsM["A4"].comment = cm("מק\"ט מגיליון %s; פריט שקיים רק ב-%s - ריק." % (LG, LD))
    else:
        wsM["A4"].comment = cm("מק\"ט: אין בדוח NetSuite (%s) - העמודה ריקה, והמזהה בגיליונות ה-F1 הוא ITEM NO. "
                               "(עמודה K)." % LD)
    wsM["K4"].comment = cm("עזר לגיליונות ה-F1: מק\"ט, ואם אין - ITEM NO. (מזהה ייחודי לכל שורה).")
    if not has_agg:
        wsM["C4"].comment = cm("ITEM NO. = Item: Name מדוח %s (strip + כיווץ רווחים), שורה לכל פריט; ממוין לפי ₪ "
                               "יורד. מקור יחיד - אין איחוד ואין התאמות רופפות." % LD)
    else:
        wsM["C4"].comment = cm(
            "איחוד לפי ITEM NO. (strip + כיווץ רווחים). התאמה 'רופפת' (רווח/מקף/לוכסן שקולים, אותם טוקנים באותו סדר, "
            "רק כשהיא חד-ערכית): "
            + ("; ".join("'%s' -> '%s'" % m for m in matches) if matches else "לא נדרשה - אין התאמות כאלה.")
            + ("" if not near_rej else ". נדחו (גבולות טוקנים שונים): " + "; ".join(
                "'%s' (%s) מול %s" % (k, LD, ", ".join("'%s'" % x for x in v)) for k, v in near_rej)))
    for col, w in zip("ABCDEFGHIJK", (11, 36, 15, 10, 12, 10, 12, 12, 13, 13, 12)):
        wsM.column_dimensions[col].width = w
    wsM.freeze_panes = f"D{M0}"

    # ------------------------------------------------------------ recalc זמני (ה-builder קורא ערכים)
    tmpdir = tempfile.mkdtemp(dir=a.tmpdir)
    tmp = os.path.join(tmpdir, "%s_stage1.xlsx" % code.lower())
    wb.save(tmp)
    res = json.loads(subprocess.run([sys.executable, RECALC, tmp, "600" if a.into else "180"],
                                    capture_output=True, text=True).stdout)
    if res.get("status") != "success":
        sys.exit("recalc שלב 1 נכשל: %s" % res)
    if not a.into:
        wb = openpyxl.load_workbook(tmp)
    # --into: ממשיכים עם החוברת שבזיכרון (בלי סבב LibreOffice נוסף על הגיליונות הקיימים); tmp משמש רק לקריאת ערכים

    # ------------------------------------------------------------ 6 גיליונות F1
    T_ = C["targets"]
    BASE = lambda col: f"'בסיס 2026 {code}'!${col}$5:${col}${5 + len(rows) - 1}"
    MG = lambda col: f"'{SMG}'!${col}${M0}:${col}${M1}"
    act_u = f"SUMPRODUCT(({MG('H')}>0)*({MG('I')}>0)*{MG('H')})"
    act_m = f"SUMPRODUCT(({MG('H')}>0)*({MG('I')}>0)*{MG('I')})"
    P_ = "[%s] " % code
    Z, AA = "Z", "AA"
    if not has_agg:
        extra = [
            (P_ + "Σ %s יח' (שנתי) = Σ %s שנתי" % (SMG, SD), f"='{SMG}'!$H$3", f"=SUM({RD(LU)})", NFU, "eq"),
            (P_ + "Σ %s ₪ (שנתי) = Σ %s שנתי" % (SMG, SD), f"='{SMG}'!$I$3", f"=SUM({RD(LM)})", NFM, "eq"),
            (P_ + "עמודת יח' 11 חודשים במכירות = Σ %s 11 חודשים (כל הפריטים שויכו)" % SD, f"='{SMG}'!$D$3",
             f"=SUM({RD(Z)})", NFU, "eq"),
            (P_ + "עמודת ₪ 11 חודשים במכירות = Σ %s 11 חודשים" % SD, f"='{SMG}'!$E$3", f"=SUM({RD(AA)})", NFM, "eq"),
        ]
    else:
      extra = [
        (P_ + "Σ %s יח' = Σ %s %s (שנתי) + Σ %s (%s, עמודה %s)" % (SMG, LD, code, LG, SG, GU), f"='{SMG}'!$H$3",
         f"=SUM({RD(LU)})+SUM({RG(GU)})", NFU, "eq"),
        (P_ + "Σ %s ₪ = Σ %s %s (שנתי) + Σ %s (%s, עמודה %s)" % (SMG, LD, code, LG, SG, GM), f"='{SMG}'!$I$3",
         f"=SUM({RD(LM)})+SUM({RG(GM)})", NFM, "eq"),
        (P_ + "עמודת יח' %s במאוחד = Σ %s שנתי (כל פריטי %s שויכו)" % (LD, SD, LD), f"='{SMG}'!$D$3", f"=SUM({RD(LU)})", NFU, "eq"),
        (P_ + "עמודת ₪ %s במאוחד = Σ %s שנתי" % (LD, SD), f"='{SMG}'!$E$3", f"=SUM({RD(LM)})", NFM, "eq"),
        (P_ + "עמודת יח' %s במאוחד = Σ %s!%s (שורות %d-%d)" % (LG, SG, GU, G0, G1), f"='{SMG}'!$F$3", f"=SUM({RG(GU)})", NFU, "eq"),
        (P_ + "עמודת ₪ %s במאוחד = Σ %s!%s (שורות %d-%d)" % (LG, SG, GM, G0, G1), f"='{SMG}'!$G$3", f"=SUM({RG(GM)})", NFM, "eq"),
      ]
    extra += [
        (P_ + "Σ %s 11 חודשים יח' = סכום הדוח הגולמי (%s)" % (SD, fmt(dr["raw_u"] - (sum(dr["bonus"][0]) if dr["bonus"] else 0))),
         f"=SUM({RD(Z)})", "=%r" % float(dr["raw_u"] - (sum(dr["bonus"][0]) if dr["bonus"] else 0)), NFU, "eq"),
        (P_ + "Σ %s 11 חודשים ₪ = סכום הדוח הגולמי (%s)" % (SD, fmt(dr["raw_m"] - (sum(dr["bonus"][1]) if dr["bonus"] else 0), 2)),
         f"=SUM({RD(AA)})", "=%r" % round(dr["raw_m"] - (sum(dr["bonus"][1]) if dr["bonus"] else 0), 2), NFM, "eq"),
    ]
    if nm_months:
        extra += [
            (P_ + "Σ %s שנתי יח' = Σ 11 חודשים × 12 / חודשי נתונים (J2)" % SD, f"=SUM({RD(LU)})",
             f"=SUM({RD(Z)})*12/{MREF}", NFU, "eq"),
            (P_ + "Σ %s שנתי ₪ = Σ 11 חודשים × 12 / חודשי נתונים (J2)" % SD, f"=SUM({RD(LM)})",
             f"=SUM({RD(AA)})*12/{MREF}", NFM, "eq"),
        ]
    if neg_cells == 0:
        extra += [
            (P_ + "אין ערכים שליליים בגיליון %s (חודשים)" % SD, f"=COUNTIF('{SD}'!$D${D0}:$Y${L1},\"<0\")", "=0", "0", "eq"),
        ]
    else:
        extra += [
            (P_ + "תאים שליליים בגיליון %s (חודשים, זיכויים/החזרות נטו לפריט) = %d כמתועד בבנייה" % (SD, neg_cells),
             f"=COUNTIF('{SD}'!$D${D0}:$Y${L1},\"<0\")", "=%d" % neg_cells, "0", "eq"),
        ]
    if has_agg and sr:
        extra += [
            (P_ + "שורה %d בגיליון %s (SUM של המשתמש) + השורה האחרונה %d = Σ שורה-שורה (%s)" % (sr, SG, G1, GU),
             f"='{SG}'!${GU}${sr}+'{SG}'!${GU}${G1}", f"=SUM({RG(GU)})", NFU, "eq"),
            (P_ + "שורה %d בגיליון %s + השורה האחרונה %d = Σ שורה-שורה (%s)" % (sr, SG, G1, GM),
             f"='{SG}'!${GM}${sr}+'{SG}'!${GM}${G1}", f"=SUM({RG(GM)})", NFM, "eq"),
        ]
    extra += [
        (P_ + "כל מפתחות %s נמצאים במאוחד" % SD, f"=SUMPRODUCT(--ISNUMBER(MATCH({RD('A')},{MG('C')},0)))",
         f"=COUNTA({RD('A')})", "0", "eq"),
    ] + ([
        (P_ + "כל ITEM NO. של %s נמצאים במאוחד" % SG, f"=SUMPRODUCT(--ISNUMBER(MATCH({RG(GI)},{MG('C')},0)))",
         f"=COUNTA({RG(GI)})", "0", "eq"),
    ] if has_agg else []) + [
        (P_ + "ITEM NO. ייחודי במאוחד", f"=SUMPRODUCT(1/COUNTIF({MG('C')},{MG('C')}))", f"=COUNTA({MG('C')})", "0", "eq"),
        (P_ + "Σ בסיס (עמודה D, לפני כלל פעיל) יח' = Σ %s" % SMG, f"=SUM({BASE('D')})", f"='{SMG}'!$H$3", NFU, "eq"),
        (P_ + "Σ בסיס (עמודה E, לפני כלל פעיל) ₪ = Σ %s" % SMG, f"=SUM({BASE('E')})", f"='{SMG}'!$I$3", NFM, "eq"),
        (P_ + "Σ בסיס 2026 יח' = Σ %s בשורות פעילות (יח'>0 וגם ₪>0)" % SMG, f"=SUM({BASE('G')})", "=" + act_u, NFU, "eq"),
        (P_ + "Σ בסיס 2026 ₪ = Σ %s בשורות פעילות (יח'>0 וגם ₪>0)" % SMG, f"=SUM({BASE('H')})", "=" + act_m, NFM, "eq"),
        (P_ + "חודשים = 12 והנחה = 0% (בסיס = הסה\"כ כמו שהוא)", "=AND(Months=12,Discount=0)", "TRUE", "General", "bool"),
        (P_ + "כל המוצרים החדשים בסיווג A (nA = N)", "=NewCount_A", "=N_New", "0", "eq"),
        (P_ + "N מחושב לפני תקרה (פרמטרים C52) = N בפועל - לא נחתך בתקרה של %d שורות" % new_rows,
         "='פרמטרים %s'!$C$52" % code, "=N_New", "0", "eq"),
    ]
    if new_items is not None:
        # כלל המשתמש: חדש = הרשימה בדיוק; קיים = סה"כ היעד פחות החדש
        nl_u = sum(x["u"] for x in new_items)
        nl_m = round(sum(x["m"] for x in new_items), 2)
        T_ = dict(T_, new_units=nl_u, new_money=nl_m, exist_units=T_["total_units"] - nl_u,
                  exist_money=round(T_["total_money"] - nl_m, 2))
        TB = T_["table"]
        n_list = len(new_items)
        extra += [
            (P_ + "N = מספר המוצרים ברשימת המוצרים החדשים (%d)" % n_list, "=N_New", "%d" % n_list, "0", "eq"),
            (P_ + "יעד חדש יח' = Σ הרשימה (%s)" % fmt(nl_u), "=Target_NewUnits", "=%r" % float(nl_u), NFU, "eq"),
            (P_ + "יעד חדש ₪ = Σ הרשימה (%s)" % fmt(nl_m, 2), "=Target_NewMoney", "=%r" % float(nl_m), NFM, "eq"),
            (P_ + "יעד קיים + יעד חדש = סה\"כ 2027 (פרמטרים E13) - יח'", "=Target_TotalUnits",
             "='פרמטרים %s'!$E$13" % code, NFU, "eq"),
            (P_ + "יעד קיים + יעד חדש = סה\"כ 2027 (פרמטרים E14) - ₪", "=Target_TotalMoney",
             "='פרמטרים %s'!$E$14" % code, NFM, "eq"),
        ]
        tnote = ("יעדי 2027 (טבלת המשתמש): סה\"כ %s יח' / ₪%s. כלל המשתמש: חדש = רשימת המוצרים החדשים בדיוק "
                 "(%d מוצרים, %s יח' / ₪%s); קיים = סה\"כ פחות חדש (%s יח' / ₪%s). בטבלה המקורית: קיים %s / ₪%s, "
                 "חדש %s / ₪%s."
                 % (fmt(T_["total_units"]), fmt(T_["total_money"]), n_list, fmt(nl_u), fmt(nl_m),
                    fmt(T_["exist_units"]), fmt(T_["exist_money"]), fmt(TB["exist_units"]), fmt(TB["exist_money"]),
                    fmt(TB["new_units"]), fmt(TB["new_money"])))
    elif T_.get("anchor_total"):
        TB = T_["table"]
        T_ = dict(T_, exist_money=round(T_["total_money"] - T_["new_money"], 2),
                  exist_units=T_["total_units"] - T_["new_units"])  # יח' קיים - זמני; מוחלף בנוסחת מחיר 2026 אחרי הבנייה
        tnote = ("יעדי 2027 (טבלת המשתמש): סה\"כ %s יח' / ₪%s; חדש %s יח' / ₪%s. כלל המשתמש: קיים ₪ = סה\"כ פחות חדש "
                 "(₪%s); יח' קיים = ₪ קיים / מחיר ממוצע 2026. בטבלה המקורית: קיים %s / ₪%s."
                 % (fmt(T_["total_units"]), fmt(T_["total_money"]), fmt(T_["new_units"]), fmt(T_["new_money"]),
                    fmt(T_["exist_money"]), fmt(TB["exist_units"]), fmt(TB["exist_money"])))
        if T_.get("new_share"):
            tnote = ("יעדי 2027 (המשתמש): סה\"כ ₪%s%s; %d%% מתקציב המוצרים לגידול מוצרים חדשים; קיים = מוצרים פחות חדש. "
                     "%s" % (fmt(T_["total_money"]), " כולל הכנסות ממשלוחים (שורה נפרדת)" if T_.get("shipping_ytd") else "",
                             round(T_["new_share"] * 100),
                             ("יח' = ₪ / מחיר ממוצע 2026 (לא לפגוע במחיר; יעד מקורי %s יח')." % fmt(T_["total_units"]))
                             if T_.get("keep_price") else "יח': סה\"כ %s." % fmt(T_["total_units"])))
        extra += [
            (P_ + "יעד קיים + יעד חדש = סה\"כ 2027 (פרמטרים E14) - ₪", "=Target_TotalMoney",
             "='פרמטרים %s'!$E$14" % code, NFM, "eq") if not T_.get("shipping_ytd") else
            (P_ + "קיים + חדש (מוצרים) + הכנסות ממשלוחים = סה\"כ 2027 (פרמטרים E14) - ₪", "=Target_TotalMoney+Ship_2027_%s" % code,
             "='פרמטרים %s'!$E$14" % code, NFM, "eq"),
        ] + ([
            (P_ + "מחיר ממוצע קיים 2027 = מחיר ממוצע 2026 (±0.5%; יח' קיים = ₪ קיים / מחיר 2026)",
             "=ABS((Target_ExistMoney/Target_ExistUnits)/('פרמטרים %s'!$C$10/'פרמטרים %s'!$C$9)-1)<0.005" % (code, code),
             "TRUE", "General", "bool"),
        ] if T_.get("keep_price") else [
            (P_ + "יעד קיים + יעד חדש = סה\"כ 2027 (פרמטרים E13) - יח'", "=Target_TotalUnits",
             "='פרמטרים %s'!$E$13" % code, NFU, "eq"),
        ]) + ([
            (P_ + "יעד חדש = %d%% מתקציב המוצרים 2027 (פרמטרים B15) - ₪" % round(T_["new_share"] * 100), "=Target_NewMoney",
             ("=('פרמטרים %s'!$E$14-Ship_2027_%s)*'פרמטרים %s'!$B$15" % (code, code, code)) if T_.get("shipping_ytd")
             else "='פרמטרים %s'!$E$14*'פרמטרים %s'!$B$15" % (code, code), NFM, "eq"),
        ] if T_.get("new_share") else [])
    else:
        tnote = ("יעדי 2027 מטבלת המשתמש: קיים %s יח' / ₪%s; חדש %s יח' / ₪%s (סה\"כ בטבלה %s / ₪%s)."
                 % (fmt(T_["exist_units"]), fmt(T_["exist_money"]), fmt(T_["new_units"]), fmt(T_["new_money"]),
                    fmt(T_["total_units"]), fmt(T_["total_money"])))
    parser = f1.make_parser()
    argv = ["--source", tmp, "--sheet", SMG, "--header-row", "4", "--first-row", str(M0), "--last-row", str(M1),
            "--col-sku", "K", "--col-name", "B", "--col-item", "C", "--col-units", "H", "--col-money", "I",
            "--exist-units", repr(float(T_["exist_units"])), "--exist-money", repr(float(T_["exist_money"])),
            "--new-units", repr(float(T_["new_units"])), "--new-money", repr(float(T_["new_money"])),
            "--target-note", tnote, "--n", str(n_list) if new_items is not None else "10", "--client", CLIENT, "--calc-date", a.calc_date,
            "--months", "12", "--discount", "0", "--sheet-suffix", " " + code, "--name-suffix", "_" + code,
            "--show-class-bounds", "--link-source", "--new-rows", str(new_rows), "--out", a.out, "--no-recalc"]
    args = parser.parse_args(argv)
    # הבדיקות הנוספות עוברות דרך f1 (סיומת שמות מתווספת אוטומטית); NewSize_PctA_<code> כבר עם סיומת
    args.extra_checks = extra
    info = f1.build(args, wb=wb)

    # ------------------------------------------------------------ יעדים + מוצרים חדשים (כמו BE/ME בקובץ הראשי)
    fam = wb["משפחות " + code]
    fam_last = next(r for r in range(4, fam.max_row + 1) if fam.cell(r, 1).value == 'סה"כ') - 1
    gap_note = ('="%s פער ₪ קיים+חדש מול סה""כ הטבלה: "&TEXT(B14-E14,"#,##0;-#,##0;0")&" (עיגול בטבלת המשתמש; '
                'המשתמש אישר שהפער לא משמעותי). יחידות: "&TEXT(B13-E13,"#,##0;-#,##0;0")&"."' % tnote.replace('"', '""'))
    set_targets(wb, code, T_["exist_units"], T_["exist_money"], T_["new_units"], T_["new_money"],
                T_["total_units"], T_["total_money"], gap_note)
    all_new_a_80(wb, code, fam_last, cap=new_rows)
    p = wb["פרמטרים " + code]
    p["B53"] = C["new_pct_a"]
    p["C52"] = "=MAX(1,ROUND(Target_NewMoney_%s/(NewSize_PctA_%s*%s),0))" % (code, code, (
        '(SUMIF(\'משפחות {c}\'!$H$4:$H${r},"A",\'משפחות {c}\'!$P$4:$P${r})/COUNTIF(\'משפחות {c}\'!$H$4:$H${r},"A"))'
        .format(c=code, r=fam_last)))
    style_like(p["C52"], p["B52"], "0")
    p["C52"].comment = cm("N לפני תקרה (עזר לבדיקה): אם גדול מ-%d, N בתא B52 נחתך - להגדיל --new-rows." % new_rows)
    p["F14"].comment = cm("FALSE צפוי: 1,789,993 + 2,087,482 = 3,877,475 מול 3,880,000 בטבלת המשתמש (פער ₪2,525 מעיגול). "
                          "המשתמש אישר שהפער לא משמעותי. בדיקה זו מוצגת כאן בלבד ואינה בגיליון הבדיקות."
                          if code == "PH" else "בדיקת תצוגה בלבד.")
    p["A7"] = "יעדי 2027 - 4 תאי קלט (יעד קיים + יעד חדש) - מטבלת המשתמש"
    for ref in ("B9", "B10", "B11", "B12"):
        p[ref].comment = cm(tnote + " (הוזן ע\"י המשתמש)")
    p["E13"].comment = cm("סה\"כ 2027 בטבלת המשתמש (תצוגה). F13/F14 = בדיקה שקיים + חדש = הסה\"כ הזה.")
    if has_agg:
        p["G5"] = ("הנתונים כבר שנתיים: %s = ינואר-נובמבר ×12/%s (גיליון '%s', J2); %s = %s/%s בגיליון '%s' (כבר ×12/11). "
                   "לכן 12 = ללא נרמול נוסף." % (LD, fmt(nm_months or 12), SD, LG, GU, GM, SG))
    else:
        p["G5"] = ("הנתונים כבר שנתיים: %s = ינואר-נובמבר ×12/%s (גיליון '%s', J2). לכן 12 = ללא נרמול נוסף."
                   % (LD, fmt(nm_months or 12), SD))
    p["B5"].comment = cm("12 = בסיס = סה\"כ 2026 כמו שהוא בגיליון '%s' (כבר שנתי)." % SMG)
    if has_agg:
        p["B6"].comment = cm("0%% - הנתונים כבר נטו: %s = Amount (Net); %s %s/%s כבר אחרי ×0.91 בגיליון המשתמש." % (LD, LG, GU, GM))
    else:
        p["B6"].comment = cm("0%% - הנתונים כבר נטו: %s = Amount (Net) מדוח NetSuite; ללא ×0.91." % LD)
    p["C54"] = "סכום ישיר מהמקור (פעילים, נטו, שנתי)"
    ctrl = ("סכום ישיר מגיליון '%s' (עמודות H/I, שורות %d-%d) בזמן הבנייה: Σ יח'/₪ של שורות פעילות (יח'>0 וגם ₪>0), "
            "נטו ושנתי. ערך קבוע לבקרה מול הנוסחאות." % (SMG, M0, M1))
    p["C55"].comment = cm(ctrl); p["C56"].comment = cm(ctrl)
    p["A55"] = "בסיס מהמקור - יחידות (= C55 / חודשים × 12)"
    p["A56"] = "בסיס מהמקור - ₪ (= C56 × (1-הנחה) / חודשים × 12)"
    p["B53"].comment = cm("קלט (המשתמש, כמו BE/ME): גודל מוצר חדש = 80%% ממשפחה A קיימת ממוצעת (₪ 2027). "
                          "N (B52) מחושב מזה; תקרה %d (שורות מוכנות בגיליון התקציב)." % new_rows)

    b = wb["בסיס 2026 " + code]
    if not has_agg:
        b["A1"] = "בסיס 2026 - %s (מגיליון '%s': %s ישיר, נטו, שנתי)" % (CLIENT, SMG, LD)
        b["D4"] = "יחידות 2026 (מקושר למכירות)"; b["E4"] = "₪ 2026 נטו (מקושר למכירות)"; b["H4"] = "בסיס 2026 ₪ (שנתי, נטו)"
        b["A4"].comment = cm("עמודה A = ITEM NO. (אין מק\"ט בדוח NetSuite). D/E = הפניה חיה לעמודות H/I בגיליון '%s' "
                             "(אותה שורה). Months=12, Discount=0 -> G/H = D/E בשורות פעילות." % SMG)
    else:
      b["A1"] = "בסיס 2026 - %s (מגיליון '%s': %s + %s, נטו, שנתי)" % (CLIENT, SMG, LD, LG)
      b["D4"] = "יחידות 2026 (מקושר למאוחד)"; b["E4"] = "₪ 2026 נטו (מקושר למאוחד)"; b["H4"] = "בסיס 2026 ₪ (שנתי, נטו)"
      b["A4"].comment = cm("עמודה A = מק\"ט (מ'כללי'), ולפריט שקיים רק ב-%s - ה-ITEM NO. D/E = הפניה חיה לעמודות H/I "
                         "בגיליון '%s' (אותה שורה). Months=12, Discount=0 -> G/H = D/E בשורות פעילות." % (LD, SMG))

    # ---- מוצרים חדשים מרשימה מדויקת (כמו העריכה הידנית ב-PH): שורה לכל מוצר, יח'/₪ = קלט מהרשימה,
    #      N = מספר המוצרים (קלט), יעד חדש = Σ שורות הרשימה (נוסחה), יעד קיים = סה"כ 2027 - חדש (נוסחה).
    nl_rows = None
    if new_items is not None:
        bud = wb["תקציב 2027 " + code]
        NF0 = info["rows"]["new_first"]
        NH = NF0 - 2
        assert bud["D4"].value == "משפחה" and bud["K4"].value == "דגל הוצאה (X)"
        assert str(bud["S%d" % NH].value).startswith("תקציב 2027 יח'") and str(bud["T%d" % NH].value).startswith("תקציב 2027 ₪")
        bud["D%d" % NH] = "שם מוצר (מקובץ תוספת מוצרים חדשים)"
        bud["S%d" % NH] = "תקציב 2027 יח' (חדש) - מהרשימה"
        bud["T%d" % NH] = "תקציב 2027 ₪ (חדש) - מהרשימה"
        src_nm = "%s, גיליון '%s'" % (os.path.basename(a.new_list), NL["sheet"])
        for k, it in enumerate(new_items):
            r = NF0 + k
            assert bud["A%d" % r].value == k + 1
            ref = bud["K%d" % r]
            for col, v in (("D", it["name"]), ("S", it["u"]), ("T", it["m"])):
                c = bud["%s%d" % (col, r)]
                c.value = v
                c.font = copy.copy(ref.font); c.fill = copy.copy(ref.fill)
            bud["D%d" % r].comment = cm("מוצר חדש מהרשימה: %s, שורה %d (%s יח' / ₪%s)."
                                        % (src_nm, it["row"], fmt(it["u"]), fmt(it["m"], 2)))
        nl_rows = (NF0, NF0 + len(new_items) - 1)
        rS = "'תקציב 2027 %s'!$S$%d:$S$%d" % (code, nl_rows[0], nl_rows[1])
        rT = "'תקציב 2027 %s'!$T$%d:$T$%d" % (code, nl_rows[0], nl_rows[1])
        # יעדים: E13/E14 = קלט (סה"כ 2027); B11/B12 = Σ שורות הרשימה בלבד (קבועים - בלי הפניה מעגלית);
        #         B9/B10 = סה"כ - חדש
        p["B11"] = "=SUM(%s)" % rS
        p["B12"] = "=SUM(%s)" % rT
        p["B9"] = "=E13-Target_NewUnits_%s" % code
        p["B10"] = "=E14-Target_NewMoney_%s" % code
        for ref in ("B9", "B10", "B11", "B12"):
            style_like(p[ref], p["B13"], p[ref].number_format)
        p["B9"].comment = cm("נוסחה (כלל המשתמש): יעד קיים = סה\"כ 2027 (E13) פחות יעד חדש (B11).")
        p["B10"].comment = cm("נוסחה (כלל המשתמש): יעד קיים = סה\"כ 2027 (E14) פחות יעד חדש (B12).")
        p["B11"].comment = cm("נוסחה: Σ יח' של שורות הרשימה בגיליון 'תקציב 2027 %s' (S%d:S%d) - %d מוצרים מ-%s."
                              % (code, nl_rows[0], nl_rows[1], len(new_items), src_nm))
        p["B12"].comment = cm("נוסחה: Σ ₪ של שורות הרשימה בגיליון 'תקציב 2027 %s' (T%d:T%d) - %d מוצרים מ-%s."
                              % (code, nl_rows[0], nl_rows[1], len(new_items), src_nm))
        p["A7"] = "יעדי 2027 - סה\"כ (E13/E14, קלט מטבלת המשתמש); חדש = Σ רשימת המוצרים החדשים; קיים = סה\"כ פחות חדש"
        p["B8"] = "יעד 2027 (מחושב)"
        p["E8"] = "סה\"כ 2027 (קלט - טבלת המשתמש)"
        p["E13"].comment = cm("קלט: סה\"כ 2027 יח' מטבלת המשתמש. יעד קיים (B9) = E13 - יעד חדש.")
        p["E14"].comment = cm("קלט: סה\"כ 2027 ₪ מטבלת המשתמש. יעד קיים (B10) = E14 - יעד חדש.")
        p["F14"].comment = cm("תמיד TRUE: יעד קיים מחושב כסה\"כ פחות חדש. נבדק גם בגיליון הבדיקות.")
        p["G14"] = ("יעדים: סה\"כ %s / ₪%s (טבלת המשתמש); חדש = סה\"כ הרשימה המדויקת: %s יח' / ₪%s (%d מוצרים); "
                    "קיים = סה\"כ פחות חדש: %s / ₪%s." % (fmt(T_["total_units"]), fmt(T_["total_money"]), fmt(nl_u),
                                                       fmt(nl_m), len(new_items), fmt(T_["exist_units"]),
                                                       fmt(T_["exist_money"])))
        # N = מספר המוצרים ברשימה (קלט), C52 = B52 (כמו ב-PH)
        p["B52"] = len(new_items)
        style_like(p["B52"], p["B51"], "0")
        p["C52"] = "=B52"
        p["G52"] = ("מספר המוצרים החדשים = %d לפי הרשימה המדויקת של המשתמש (%s). כלל ה-80%% (B53) לא בשימוש."
                    % (len(new_items), src_nm))
        p["G53"] = "לא בשימוש - המוצרים החדשים, הכמויות והסכומים נלקחו מהרשימה המדויקת."
        p["B53"].comment = cm("לא בשימוש בערוץ זה: N והכמויות/סכומים מהרשימה המדויקת.")
        # טבלת ייחוס: ערכי טבלת המשתמש המקוריים
        R0 = 69
        p["A%d" % R0] = "ייחוס: טבלת יעדי 2027 המקורית של המשתמש (לא בשימוש בחישוב)"
        style_like(p["A%d" % R0], p["A63"])
        hdr = ["מדד", "קיים (טבלה)", "חדש (טבלה)", "קיים + חדש (טבלה)", "חדש לפי הרשימה (בשימוש)", "קיים בשימוש (סה\"כ - רשימה)"]
        for j, h in enumerate(hdr):
            c = p.cell(R0 + 1, 1 + j, h); style_like(c, p["A64"])
        for i, (lbl, ek, nk, tk, cur_new, cur_ex, nf) in enumerate((
                ("יחידות", "exist_units", "new_units", "total_units", "=Target_NewUnits_%s" % code,
                 "=Target_ExistUnits_%s" % code, p["B9"].number_format),
                ("₪", "exist_money", "new_money", "total_money", "=Target_NewMoney_%s" % code,
                 "=Target_ExistMoney_%s" % code, p["B10"].number_format))):
            r = R0 + 2 + i
            p.cell(r, 1, lbl).font = copy.copy(p["A65"].font)
            for j, v in enumerate((TB[ek], TB[nk], "=B%d+C%d" % (r, r), cur_new, cur_ex)):
                c = p.cell(r, 2 + j, v)
                style_like(c, p["B13"] if (isinstance(v, str)) else p["B51"], nf)
        p["A%d" % (R0 + 4)] = ('="הפרש הרשימה מול הטבלה (חדש): "&TEXT(ROUND(E{a}-C{a},0),"+#,##0;-#,##0;0")&" יח\' / "'
                               '&TEXT(ROUND(E{b}-C{b},0),"+₪#,##0;-₪#,##0;₪0")&". בטבלה: קיים + חדש = "&TEXT(D{a},"#,##0")'
                               '&" יח\' / "&TEXT(D{b},"₪#,##0")&" מול סה""כ "&TEXT(E13,"#,##0")&" / "&TEXT(E14,"₪#,##0")'
                               '&" (פער "&TEXT(ROUND(E13-D{a},0),"+#,##0;-#,##0;0")&" יח\' / "&TEXT(ROUND(E14-D{b},0),"+₪#,##0;-₪#,##0;₪0")'
                               '&"). לכן הקיים בשימוש מול הטבלה: "&TEXT(ROUND(F{a}-B{a},0),"+#,##0;-#,##0;0")&" יח\' / "'
                               '&TEXT(ROUND(F{b}-B{b},0),"+₪#,##0;-₪#,##0;₪0")&"."'
                               .format(a=R0 + 2, b=R0 + 3))
        p["A%d" % (R0 + 4)].font = copy.copy(p["G66"].font)

    # ---- סה"כ כעוגן + מחיר 2026 (CLA / OTH)
    if T_.get("anchor_total"):
        p["B10"] = "=E14-Target_NewMoney_%s" % code
        p["B9"] = "=ROUND(B10*C9/C10,0)"
        p["E13"] = "=B9+B11"
        for ref in ("B9", "B10"):
            style_like(p[ref], p["B13"], p[ref].number_format)
        p["B9"].comment = cm("נוסחה (כלל המשתמש): יח' קיים = ₪ קיים (B10) / מחיר ממוצע 2026 (C10/C9) - המחיר לא עולה, "
                             "הכמויות עולות. בטבלה המקורית: %s." % fmt(TB["exist_units"]))
        p["B10"].comment = cm("נוסחה (כלל המשתמש): ₪ קיים = סה\"כ 2027 (E14) פחות יעד חדש (B12). בטבלה המקורית: ₪%s."
                              % fmt(TB["exist_money"]))
        p["B11"].comment = cm("קלט: יעד חדש יח' מטבלת המשתמש.")
        p["B12"].comment = cm("קלט: יעד חדש ₪ מטבלת המשתמש.")
        p["E14"].comment = cm("קלט: סה\"כ 2027 ₪ מטבלת המשתמש = היעד. ₪ קיים (B10) = E14 - חדש.")
        p["E13"].comment = cm("נוסחה: יח' קיים (לפי מחיר 2026) + יח' חדש. בטבלת המשתמש: %s." % fmt(T_["total_units"]))
        p["F14"].comment = cm("תמיד TRUE: ₪ קיים מחושב כסה\"כ פחות חדש. נבדק גם בגיליון הבדיקות.")
        p["A7"] = "יעדי 2027 - סה\"כ ₪ (E14) ויעד חדש (B11/B12) = קלט מטבלת המשתמש; ₪ קיים = סה\"כ - חדש; יח' קיים = לפי מחיר 2026"
        p["E8"] = "סה\"כ 2027 (₪ = קלט; יח' = מחושב)"
        p["G9"] = "יח' קיים = ₪ קיים ÷ מחיר ממוצע 2026 (C10/C9): המחיר הממוצע לא עולה, הכמויות עולות."
        p["G13"] = ("סה\"כ יח' בטבלת המשתמש %s (קיים %s + חדש %s); כאן יח' קיים לפי מחיר 2026."
                    % (fmt(T_["total_units"]), fmt(TB["exist_units"]), fmt(TB["new_units"])))
        p["G14"] = ("יעדים: סה\"כ ₪%s (טבלת המשתמש); חדש %s יח' / ₪%s; קיים = ₪%s (סה\"כ פחות חדש; בטבלה ₪%s, "
                    "פער ₪%s)." % (fmt(T_["total_money"]), fmt(T_["new_units"]), fmt(T_["new_money"]),
                                   fmt(T_["exist_money"]), fmt(TB["exist_money"]),
                                   fmt(TB["exist_money"] - T_["exist_money"])))
        if T_.get("new_share"):
            # יעד חדש = % מהסה"כ (קלט B15); יח' קיים = סה"כ יח' (קלט E13) - חדש (בלי כלל מחיר 2026: המשתמש נתן יעד יח')
            p["A15"] = "% מיעד 2027 לגידול מוצרים חדשים (יח' ו-₪)"
            style_like(p["A15"], p["A14"])
            p["B15"] = T_["new_share"]
            style_like(p["B15"], p["B51"], "0%")
            p["B15"].comment = cm("קלט (המשתמש): %d%% מהיעד נשמרים לגידול מוצרים חדשים." % round(T_["new_share"] * 100))
            wb.defined_names["NewShare_" + code] = DefinedName("NewShare_" + code, attr_text="'פרמטרים %s'!$B$15" % code)
            p["B11"] = "=ROUND(E13*B15,0)"
            p["B12"] = "=E14*B15"
            p["B9"] = "=E13-Target_NewUnits_%s" % code
            p["E13"] = T_["total_units"]
            style_like(p["E13"], p["B51"], p["B13"].number_format)
            if T_.get("keep_price"):
                p["B9"] = "=ROUND(B10*C9/C10,0)"
                p["B11"] = "=ROUND(B12*C9/C10,0)"
                p["E13"] = "=B9+B11"
                style_like(p["E13"], p["B13"], p["B13"].number_format)
            for ref in ("B9", "B11", "B12"):
                style_like(p[ref], p["B13"], p[ref].number_format)
            if T_.get("keep_price"):
                p["B9"].comment = cm("נוסחה (המשתמש: לא לפגוע במחיר): יח' קיים = ₪ קיים (B10) / מחיר ממוצע 2026 (C10/C9).")
                p["B11"].comment = cm("נוסחה (המשתמש: לא לפגוע במחיר): יח' חדש = ₪ חדש (B12) / מחיר ממוצע 2026 (C10/C9).")
            else:
                p["B9"].comment = cm("נוסחה: יח' קיים = סה\"כ 2027 יח' (E13) פחות יעד חדש (B11).")
                p["B11"].comment = cm("נוסחה: יח' חדש = E13 × B15.")
            p["B12"].comment = cm("נוסחה: ₪ חדש = E14 × B15.")
            p["E13"].comment = cm("נוסחה: יח' קיים + חדש לפי מחיר 2026 (יעד מקורי %s יח' - לייחוס)." % fmt(T_["total_units"])
                                  if T_.get("keep_price") else "קלט: יעד 2027 יח' (המשתמש).")
            p["E14"].comment = cm("קלט: יעד 2027 ₪ (המשתמש).")
            p["F13"].comment = cm("תמיד TRUE: יח' קיים מחושב כסה\"כ פחות חדש.")
            p["A7"] = "יעדי 2027 - סה\"כ (E13/E14) = קלט; חדש = B15 × סה\"כ; קיים = סה\"כ - חדש"
            p["E8"] = "סה\"כ 2027 (קלט)"
            p["G9"] = ('="מחיר ממוצע: 2026 ₪"&TEXT(C10/C9,"0.00")&" | 2027 קיים ₪"&TEXT(B10/B9,"0.00")&" | 2027 חדש ₪"'
                       '&TEXT(B12/B11,"0.00")&%s"' % ('" - המחיר לא משתנה (המשתמש), היחידות נגזרות מה-₪.' if T_.get("keep_price")
                                                    else '" - לפי יעד היחידות שנתן המשתמש.'))
            p["G13"] = (("יח' 2027 = ₪ / מחיר ממוצע 2026 (המשתמש: לא לפגוע במחיר, להוריד יחידות). היעד המקורי היה %s יח'."
                         % fmt(T_["total_units"])) if T_.get("keep_price") else None)
            p["G14"] = ("יעדים (המשתמש): סה\"כ 2027 %s יח' / ₪%s; %d%% לגידול מוצרים חדשים (%s יח' / ₪%s); "
                        "קיים = סה\"כ פחות חדש (%s יח' / ₪%s)." % (
                            fmt(T_["total_units"]), fmt(T_["total_money"]), round(T_["new_share"] * 100),
                            fmt(T_["new_units"]), fmt(T_["new_money"]), fmt(T_["exist_units"]), fmt(T_["exist_money"])))
        if T_.get("shipping_ytd"):
            R = p.max_row + 2
            p.cell(R, 1, "הכנסות ממשלוחים (לא קשור למוצרים) - יורד מהסה\"כ ומוצג כשורה תחתונה בגיליון התקציב")
            style_like(p.cell(R, 1), p["A63"])
            lines_ = [
                ("משלוחים 2026 עד נובמבר (קלט - המשתמש, מהבולם)", T_["shipping_ytd"], "in", "Ship_YTD"),
                ("משלוחים 2026 שנתי (× 12 / חודשי נתונים)", "=Ship_YTD_%s*12/DirectMonths_%s" % (code, code), "m", "Ship_2026"),
                ("מכר מוצרים 2026 שנתי (בסיס, בלי שורות משלוח)", "=Base_Money_%s" % code, "m", None),
                ("% משלוחים מסה\"כ 2026 (משלוחים / (מוצרים + משלוחים))",
                 "=Ship_2026_%s/(Ship_2026_%s+Base_Money_%s)" % (code, code, code), "pct", "Ship_Pct"),
                ("הכנסות ממשלוחים 2027 = % × סה\"כ 2027 (E14)", "=Ship_Pct_%s*E14" % code, "m", "Ship_2027"),
                ("תקציב מוצרים 2027 = E14 - משלוחים (קיים + חדש)", "=E14-Ship_2027_%s" % code, "m", "Products_2027"),
            ]
            for i, (lbl, v, kind, nm_) in enumerate(lines_):
                r = R + 1 + i
                p.cell(r, 1, lbl).font = copy.copy(p["A9"].font)
                c = p.cell(r, 2, v)
                if kind == "in":
                    style_like(c, p["B51"], p["B12"].number_format)
                else:
                    style_like(c, p["B13"], "0.00%" if kind == "pct" else p["B12"].number_format)
                if nm_:
                    wb.defined_names[nm_ + "_" + code] = DefinedName(nm_ + "_" + code, attr_text="'פרמטרים %s'!$B$%d" % (code, r))
            p.cell(R + 1, 2).comment = cm("קלט: סכום המשלוחים בבולם ב-2026 עד עכשיו (ינואר-נובמבר), לפי המשתמש.")
            p.cell(R + 1, 7, "שורות המשלוח בדוח (M92-M95) הוצאו מבסיס המוצרים - ראה גיליון '%s' A3." % SD)
            p["B12"] = "=Products_2027_%s*B15" % code
            p["B10"] = "=Products_2027_%s-Target_NewMoney_%s" % (code, code)
            p["B12"].comment = cm("נוסחה: ₪ חדש = תקציב המוצרים 2027 (E14 פחות משלוחים) × B15.")
            p["B10"].comment = cm("נוסחה: ₪ קיים = תקציב המוצרים 2027 (E14 פחות משלוחים) פחות חדש.")
            p["F14"] = "=ABS(B14+Ship_2027_%s-E14)<0.01" % code
            p["F8"] = "מוצרים + משלוחים = סה\"כ?"
            p["A14"] = "סה\"כ 2027 מוצרים - ₪ (בלי משלוחים)"
            p["G14"] = ('="יעדים (המשתמש): ₪%s כולל משלוחים (יח\' = לפי מחיר 2026; יעד מקורי %s יח\'). משלוחים: "&TEXT(Ship_Pct_%s,"0.0%%")'
                        '&" מסה""כ 2026 -> ₪"&TEXT(Ship_2027_%s,"#,##0")&"; מוצרים ₪"&TEXT(Products_2027_%s,"#,##0")'
                        '&": %d%% חדש (₪"&TEXT(B12,"#,##0")&"), קיים ₪"&TEXT(B10,"#,##0")&"."'
                        % (fmt(T_["total_money"]), fmt(T_["total_units"]), code, code, code, round(T_["new_share"] * 100)))
            p["A7"] = "יעדי 2027 - סה\"כ (E13/E14) = קלט; משלוחים יורדים מהסה\"כ (שורות למטה); חדש = B15 × מוצרים; קיים = מוצרים - חדש"
            bud = wb["תקציב 2027 " + code]
            tr = next(r for r in range(bud.max_row, 1, -1) if bud.cell(r, 2).value == 'סה"כ 2027')
            bud.cell(tr, 2, 'סה"כ 2027 מוצרים')
            r1, r2 = tr + 3, tr + 4
            bud.cell(r1, 2, "הכנסות ממשלוחים (לא קשור למוצרים)")
            bud.cell(r1, 20, "=Ship_2027_%s" % code)
            bud.cell(r2, 2, 'סה"כ תקציב 2027 כולל משלוחים')
            bud.cell(r2, 20, "=T%d+T%d" % (tr, r1))
            for rr in (r1, r2):
                for c in range(1, 22):
                    style_like(bud.cell(rr, c), bud.cell(tr, c), bud.cell(tr, c).number_format)
            bud.cell(r1, 2).comment = cm("משלוחים 2026 (₪%s עד נובמבר, המשתמש) נורמלו לשנה; ה-%% מסה\"כ 2026 הושלך על יעד 2027. "
                                         "= פרמטרים Ship_2027." % fmt(T_["shipping_ytd"]))
        if T_.get("growth_note"):
            p["G15"] = T_["growth_note"]
            p["G15"].font = copy.copy(p["G14"].font)
        if T_.get("new_customers"):
            # קיים = 2026 בדיוק; לקוחות חדשים (לא מזוהים) = סה"כ - קיים - חדש (שורה 15 בפרמטרים + שורה בגיליון התקציב)
            p["B10"] = "=C10"
            p["B9"] = "=C9"
            p["B10"].comment = cm("החלטת המשתמש: מוצרים קיימים נשארים ברמת 2026 (= בסיס C10).")
            p["B9"].comment = cm("החלטת המשתמש: מוצרים קיימים נשארים ברמת 2026 (= בסיס C9).")
            for ref in ("B18", "B19", "B20", "B46", "C46", "D46", "B47", "C47", "D47", "B48", "C48", "D48"):
                p[ref] = 0
            p["B18"].comment = cm("OTH: FamSpread = 0 בכל הסיווגים ומקדמי מידה = 0, כך שכל מוצר קיים = 2026 בדיוק (Shift = 0).")
            p["A15"] = "לקוחות חדשים (לא מזוהים) - B = יח', C = ₪"
            style_like(p["A15"], p["A14"])
            p["C15"] = "=E14-Target_ExistMoney_%s-Target_NewMoney_%s" % (code, code)
            p["B15"] = "=ROUND(C15*C9/C10,0)"
            style_like(p["C15"], p["B14"], p["B14"].number_format)
            style_like(p["B15"], p["B13"], p["B13"].number_format)
            p["C15"].comment = cm("נוסחה: ₪ לקוחות חדשים = סה\"כ 2027 (E14, ₪350,000 - לא יותר) פחות קיים פחות מוצרים חדשים.")
            p["B15"].comment = cm("נוסחה: יח' לקוחות חדשים = ₪ (C15) / מחיר ממוצע 2026 (C10/C9).")
            p["D15"] = '=IF(Base_Money_%s=0,"",C15/Base_Money_%s)' % (code, code)
            style_like(p["D15"], p["D12"], p["D12"].number_format)
            for nm_, ref in (("NewCust_Units_" + code, "$B$15"), ("NewCust_Money_" + code, "$C$15")):
                wb.defined_names[nm_] = DefinedName(nm_, attr_text="'פרמטרים %s'!%s" % (code, ref))
            p["B13"] = "=Target_ExistUnits_%s+Target_NewUnits_%s+NewCust_Units_%s" % (code, code, code)
            p["B14"] = "=Target_ExistMoney_%s+Target_NewMoney_%s+NewCust_Money_%s" % (code, code, code)
            p["E13"] = "=B9+B11+B15"
            p["A13"] = "סה\"כ 2027 - יחידות (קיים + חדש + לקוחות חדשים)"
            p["A14"] = "סה\"כ 2027 - ₪ (קיים + חדש + לקוחות חדשים)"
            p["A7"] = "יעדי 2027 - קיים = 2026; חדש = טבלת המשתמש; לקוחות חדשים (לא מזוהים) = סה\"כ (E14) - קיים - חדש"
            p["G9"] = "קיים = רמת 2026 (החלטת המשתמש): כל מוצר קיים = 2026 בדיוק."
            p["G13"] = ("סה\"כ יח' בטבלת המשתמש %s; כאן: קיים 2026 + חדש %s + לקוחות חדשים לפי מחיר 2026."
                        % (fmt(T_["total_units"]), fmt(T_["new_units"])))
            p["G14"] = ("יעדים: סה\"כ ₪%s (לא יותר); מוצרים חדשים %s יח' / ₪%s (טבלה); קיים = 2026; היתרה = לקוחות חדשים "
                        "(לא מזוהים). בטבלה המקורית: קיים ₪%s." % (fmt(T_["total_money"]), fmt(T_["new_units"]),
                                                                   fmt(T_["new_money"]), fmt(TB["exist_money"])))
            bud = wb["תקציב 2027 " + code]
            tr = next(r for r in range(bud.max_row, 1, -1) if bud.cell(r, 2).value == 'סה"כ 2027')
            nr = next(r for r in range(tr, 1, -1) if bud.cell(r, 2).value == "סה\"כ מוצרים חדשים")
            nl = next(r for r in range(tr, 1, -1) if bud.cell(r, 2).value == "מוצרים חדשים - סיכום")
            new_last = int(str(bud.cell(nl, 19).value).split(":")[-1].strip(")").lstrip("S"))
            cr = new_last + 1
            assert all(bud.cell(cr, c).value in (None, "") for c in range(1, 22)), "שורה %d לא ריקה" % cr
            bud.cell(cr, 2, "לקוחות חדשים (לא מזוהים) - גידול שאינו משויך למוצר")
            bud.cell(cr, 19, "=NewCust_Units_%s" % code)
            bud.cell(cr, 20, "=NewCust_Money_%s" % code)
            for c in range(1, 22):
                style_like(bud.cell(cr, c), bud.cell(nr, c), bud.cell(nr, c).number_format)
            for c in (19, 20):
                L = GL(c)
                bud.cell(tr, c).value = "=SUBTOTAL(9,%s5:%s%d)" % (L, L, cr)
            bud.cell(cr, 2).comment = cm("החלטת המשתמש: הגידול ב-Other מלקוחות שלא קיימים היום - שורה נפרדת, לא מחולק למוצרים. "
                                         "= פרמטרים B15/C15.")
            extra_ws = wb["בדיקות " + code]
            sum_r = next(r for r in range(1, extra_ws.max_row + 1) if extra_ws.cell(r, 1).value == "כל הבדיקות תקינות")
            sum_style = [copy.copy(extra_ws.cell(sum_r, c)._style) for c in range(1, 5)]
            for c in range(1, 5):
                extra_ws.cell(sum_r, c).value = None
            last = max(r for r in range(1, sum_r) if isinstance(extra_ws.cell(r, 4).value, str)
                       and str(extra_ws.cell(r, 4).value).startswith("="))
            first_chk = next(r for r in range(1, sum_r) if isinstance(extra_ws.cell(r, 4).value, str)
                             and str(extra_ws.cell(r, 4).value).startswith("="))
            for r in range(1, sum_r):
                a_ = str(extra_ws.cell(r, 1).value or "")
                if a_.startswith('שורת סה"כ 2027 ₪ = Σ קיים + Σ חדש'):
                    extra_ws.cell(r, 3).value += "+NewCust_Money_%s" % code
                    extra_ws.cell(r, 1).value = a_ + " + לקוחות חדשים"
                elif a_.startswith("שורת סה\"כ 2027 יח' = Σ קיים + Σ חדש"):
                    extra_ws.cell(r, 3).value += "+NewCust_Units_%s" % code
                    extra_ws.cell(r, 1).value = a_ + " + לקוחות חדשים"
            rows_add = [
                ("[%s] סה\"כ 2027 ₪ (גיליון התקציב, כולל לקוחות חדשים) = E14 (₪%s)" % (code, fmt(T_["total_money"])),
                 "='תקציב 2027 %s'!$T$%d" % (code, tr), "='פרמטרים %s'!$E$14" % code),
                ("[%s] מוצרים קיימים ₪ = 2026" % code, "=Target_ExistMoney_%s" % code, "=Base_Money_%s" % code),
                ("[%s] מוצרים קיימים יח' = 2026" % code, "=Target_ExistUnits_%s" % code, "=Base_Units_%s" % code),
                ("[%s] לקוחות חדשים ₪ >= 0 (הסה\"כ לא נחצה)" % code, "=NewCust_Money_%s>=0" % code, "TRUE"),
            ]
            for i, (lbl, b_, c_) in enumerate(rows_add):
                r = last + 1 + i
                extra_ws.cell(r, 1, lbl); extra_ws.cell(r, 2, b_); extra_ws.cell(r, 3, c_ if c_ != "TRUE" else True)
                extra_ws.cell(r, 4, "=ABS(B%d-C%d)<0.01" % (r, r) if c_ != "TRUE" else "=B%d=C%d" % (r, r))
                for c in range(1, 5):
                    extra_ws.cell(r, c)._style = copy.copy(extra_ws.cell(last, c)._style)
            sr_ = last + len(rows_add) + 2
            extra_ws.cell(sr_, 1, "כל הבדיקות תקינות")
            extra_ws.cell(sr_, 4, "=AND(D%d:D%d)" % (first_chk, last + len(rows_add)))
            for c in range(1, 5):
                extra_ws.cell(sr_, c)._style = sum_style[c - 1]
        if not nm_months:
            p["G5"] = ("ללא נרמול: %s = ינואר-נובמבר כמו שהוא (גיליון '%s'), לפי בקשת המשתמש. 12 = הבסיס הוא הסה\"כ כמו שהוא."
                       % (LD, SD))

    # ---- מסקנות
    cn = wb["מסקנות " + code]
    if has_agg:
        cn["A1"] = "מסקנות - %s 2026 (%s + %s) ומסגרת תקציב 2027 F1" % (CLIENT, LD, LG)
    else:
        cn["A1"] = "מסקנות - %s 2026 (%s, NetSuite ישיר) ומסגרת תקציב 2027 F1" % (CLIENT, LD)
    orig = {r: cn.cell(r, 2).value for r in range(5, 11)}
    TX = lambda x, fm_="#,##0": f'TEXT({x},"{fm_}")'
    SX = lambda s: s.replace("_" + code, "")  # noqa: E731
    UD11, MD11 = f"SUM({RD(Z)})", f"SUM({RD(AA)})"
    UD, MD = f"SUM({RD(LU)})", f"SUM({RD(LM)})"
    UG, MGs = (f"SUM({RG(GU)})", f"SUM({RG(GM)})") if has_agg else (None, None)
    UT, MT = f"'{SMG}'!$H$3", f"'{SMG}'!$I$3"
    J = MG("J")
    avgA = (f"(SUMIF('משפחות {code}'!$H$4:$H${fam_last},\"A\",'משפחות {code}'!$P$4:$P${fam_last})"
            f"/COUNTIF('משפחות {code}'!$H$4:$H${fam_last},\"A\"))")
    if not has_agg:
        n_act = f"SUMPRODUCT(({MG('H')}>0)*({MG('I')}>0))"
        new_lines = [
            (f'="{CLIENT} 2026 (נטו, שנתי): ₪"&{TX(MT)}&" / "&{TX(UT)}&" יח\'. מקור יחיד: {LD} (NetSuite, {dr["customers"]} '
             f'לקוחות, {dr["lines"]} שורות): 11 חודשים ₪"&{TX(MD11)}&" / "&{TX(UD11)}&" יח\', שנתי (×12/"&{MREF or 12}'
             f'&") ₪"&{TX(MD)}&" / "&{TX(UD)}&" יח\'. אין גיליון מצרפי."'),
            (f'="מחיר ממוצע 2026: ₪"&TEXT({MD}/{UD},"0.00")&". זיכויים/החזרות: {dr["neg_lines"]} שורות בדוח עם ערך שלילי '
             f'- נכנסו נטו לפריט ("&COUNTIF(\'{SD}\'!$D${D0}:$Y${L1},"<0")&" תאי חודש שליליים אחרי סיכום). אין שורות '
             f'בונוס/הנחה נפרדות. משלוח (M93): ₪"&TEXT(SUMIF({MG("C")},"M93",{MG("I")}),"#,##0")&" שנתי (נשאר בבסיס, כמו ב-PH)."'),
            (f'="פריטים: "&COUNTA({MG("C")})&"; פעילים (יח\'>0 וגם ₪>0): "&{n_act}&"; ללא בסיס (סה""כ יח\' או ₪ <= 0, '
             f'כולל החזרות נטו ופריטים במחיר 0): "&(COUNTA({MG("C")})-{n_act})&" פריטים, ₪"&TEXT({MT}-{act_m},"#,##0;-#,##0;0")'
             f'&" / "&TEXT({UT}-{act_u},"#,##0;-#,##0;0")&" יח\' שנתי שלא נכנסו לבסיס."'),
            orig[5],
        ]
        if new_items is not None:
            new_lines.append(orig[6] + (
                f'&" כל החדשים בסיווג A, לפי הרשימה המדויקת של המשתמש (חדש = הרשימה; קיים = סה""כ 2027 פחות חדש); '
                f'ממוצע למוצר "&TEXT(Target_NewMoney_{code}/N_New_{code},"₪#,##0")&" ו-"'
                f'&TEXT(Target_NewUnits_{code}/N_New_{code},"#,##0")&" יח\'."'))
        else:
            new_lines.append(orig[6])
        new_lines.append(orig[9] + f'&IF(Neg_Fam_Count_{code}>0," אזהרה: "&Neg_Fam_Count_{code}&" משפחות עם תקציב שלילי."," אין משפחה עם תקציב שלילי.")')
    else:
      new_lines = [
        (f'="{CLIENT} 2026 (נטו, שנתי): ₪"&{TX(MT)}&" / "&{TX(UT)}&" יח\'. {LD} (NetSuite, {dr["customers"]} לקוחות): '
         f'11 חודשים ₪"&{TX(MD11)}&" / "&{TX(UD11)}&" יח\', שנתי (×12/"&{MREF or 12}&") ₪"&{TX(MD)}&" / "&{TX(UD)}&" יח\'; '
         f'{LG} (עמודות {GU}/{GM}): ₪"&{TX(MGs)}&" / "&{TX(UG)}&" יח\'."'),
        (f'="נתח {LD} מול {LG}: ₪ "&TEXT({MD}/{MT},"0.0%")&" / "&TEXT({MGs}/{MT},"0.0%")&"; יחידות "'
         f'&TEXT({UD}/{UT},"0.0%")&" / "&TEXT({UG}/{UT},"0.0%")&". מחיר ממוצע: {LD} ₪"&TEXT({MD}/{UD},"0.00")'
         f'&", {LG} ₪"&TEXT({MGs}/{UG},"0.00")&"."'),
        (f'="פריטים במאוחד: "&COUNTA({MG("C")})&" (שניהם "&COUNTIF({J},"{s_both}")&", רק {LD} "&COUNTIF({J},"{s_d}")'
         f'&", רק {LG} "&COUNTIF({J},"{s_g}")&"); פעילים (יח\'>0 וגם ₪>0): "'
         f'&SUMPRODUCT(({MG("H")}>0)*({MG("I")}>0))&". התאמות מפתח רופפות: {len(matches)}."'),
        orig[5],
        (orig[6] + (f'&" כל החדשים בסיווג A; גודל מוצר = "&TEXT(NewSize_PctA_{code},"0%")&" ממשפחה A קיימת ממוצעת ('
                    f'"&TEXT({avgA},"₪#,##0")&" ב-2027) -> N="&N_New_{code}&", בפועל "&TEXT(Target_NewMoney_{code}/N_New_{code},"₪#,##0")'
                    f'&" ו-"&TEXT(Target_NewUnits_{code}/N_New_{code},"#,##0")&" יח\' למוצר."')),
        (orig[9] + f'&IF(Neg_Fam_Count_{code}>0," אזהרה: "&Neg_Fam_Count_{code}&" משפחות עם תקציב שלילי."," אין משפחה עם תקציב שלילי.")'),
    ]
    for i, v in enumerate(new_lines):
        cn.cell(5 + i, 2, v)
        cn.row_dimensions[5 + i].height = 42
    for r in range(1, cn.max_row + 1):
        v = cn.cell(r, 2).value
        if isinstance(v, str) and "נתוני המקור לפני הנחה" in v and not has_agg:
            cn.cell(r, 2, "הנחה 0%% ו-12 חודשים: הנתונים כבר נטו ושנתיים (%s = Amount (Net) ×12/11, כמו 107 בבתי מרקחת), "
                          "ולכן בסיס 2026 = סה\"כ גיליון '%s' בשורות הפעילות." % (LD, SMG))
        elif isinstance(v, str) and v.startswith('="בסיס שנתי = ערך עד סוף התקופה') and not has_agg:
            cn.cell(r, 2, "בסיס שנתי = סה\"כ 2026 מגיליון המכירות כמו שהוא (Months=12): %s = ינו'-נוב' ×12/11 (המכירות "
                          "נמשכות כל השנה, חסר דצמבר; ללא ×0.91)." % LD)
        elif isinstance(v, str) and v.startswith('="מוצרים חדשים: N="') and new_items is not None:
            cn.cell(r, 2, f'="מוצרים חדשים: N="&N_New_{code}&" לפי הרשימה המדויקת של המשתמש ({os.path.basename(a.new_list)}, '
                          f'גיליון {NL["sheet"].strip()}); יח\' ו-₪ לכל מוצר = קלט מהרשימה (שורות {nl_rows[0]}-{nl_rows[1]} '
                          f'בגיליון התקציב); כולם בסיווג A; כל מוצר = שורה אחת ללא מידות; חודש השקה לא משפיע (הסכומים קבועים)."')
        elif isinstance(v, str) and "נתוני המקור לפני הנחה" in v:
            cn.cell(r, 2, "הנחה 0%% ו-12 חודשים: הנתונים כבר נטו ושנתיים (%s = Amount (Net) ×12/11, באישור המשתמש; "
                          "%s = %s/%s אחרי ×0.91 ו-×12/11 בגיליון המשתמש), ולכן בסיס 2026 = סה\"כ גיליון '%s' בשורות הפעילות."
                          % (LD, LG, GU, GM, SMG))
        elif isinstance(v, str) and v.startswith('="בסיס שנתי = ערך עד סוף התקופה'):
            cn.cell(r, 2, "בסיס שנתי = סה\"כ 2026 מהגיליון המאוחד כמו שהוא (Months=12): %s = ינו'-נוב' ×12/11 (המכירות "
                          "נמשכות כל השנה, חסר דצמבר; אושר ע\"י המשתמש); %s כבר מנורמל ×12/11 ע\"י המשתמש." % (LD, LG))
        elif isinstance(v, str) and v.startswith('="מוצרים חדשים: N="'):
            cn.cell(r, 2, f'="מוצרים חדשים: N="&N_New_{code}&" (מחושב: יעד חדש ₪ / ("&TEXT(NewSize_PctA_{code},"0%")'
                          f'&" × ממוצע ₪ 2027 של משפחות A), תקרה {new_rows}); כולם בסיווג A; כל מוצר = שורה אחת ברמת '
                          f'משפחה (ללא מידות); חודש השקה ברירת מחדל 1."')

    if a.into:
        mine = [SMG, SD] + ([SG] if has_agg else [])
        order = pre_sheets + mine + [s for s in wb.sheetnames if s not in pre_sheets and s not in mine]
        wb._sheets = [wb[s] for s in order]
        new_ws = [wb[s] for s in wb.sheetnames if s not in pre_sheets]
    else:
        head = [x for x in (SMG, SD, SG) if x]
        order = head + [s for s in wb.sheetnames if s not in head]
        wb._sheets = [wb[s] for s in order]
        wb.active = 0
        new_ws = list(wb)
    # פונט אחיד (Arial) גם בתאי העזר שה-F1 משאיר בברירת המחדל (Calibri) - רק בגיליונות שנבנו כאן
    for w in new_ws:
        for row in w.iter_rows():
            for c in row:
                if c.value is not None and c.font is not None and c.font.name != F.FONT:
                    fnt = copy.copy(c.font); fnt.name = F.FONT; c.font = fnt
    wb.save(a.out)
    res = None if a.no_final_recalc else subprocess.run(
        [sys.executable, RECALC, a.out, "600" if a.into else "300"], capture_output=True, text=True).stdout.strip()
    print(json.dumps(dict(out=a.out, rows=len(rows), m_rows=(M0, M1), direct_rows=(D0, L1), agg_rows=(G0, G1),
                          direct=dict(items=len(items_d), lines=dr["lines"], customers=dr["customers"],
                                      neg_lines=dr["neg_lines"], raw=(dr["raw_u"], dr["raw_m"]),
                                      total_row=dr["total_row"], data_rows=dr["data_rows"], bonus=dr["bonus"]),
                          agg_lines=len(grows), agg_items=len(g_items),
                          agg_dups={k: [g["r"] for g in v] for k, v in g_items.items() if len(v) > 1},
                          both=both, only_direct=only_d, only_agg=sum(1 for d in rows if d["grp"] and not d_by_item.get(d["item"])),
                          matches=matches, rejected_loose=near_rej, sku_mismatch=sku_mismatch, sku_info=sku_info, new_rows=new_rows,
                          fam_last=fam_last, families=info["families"], skus=info["skus"], active=info["active"],
                          checks_all=info["rows"]["checks_all"], neg_cells=neg_cells,
                          new_list=(dict(items=new_items, zeros=new_zeros, rows=nl_rows) if new_items is not None else None),
                          targets=T_, recalc=res), ensure_ascii=False, indent=1, default=str))


if __name__ == "__main__":
    main()
