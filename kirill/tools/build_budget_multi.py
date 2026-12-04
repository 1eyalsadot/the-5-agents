#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
build_budget_multi.py - חוברת תקציב 2027 מאוחדת לכמה לקוחות (שיטת F1), 6 גיליונות לכל לקוח.

משתמש ב-build_budget_f1.build() (ללא שינוי בלוגיקה) עם:
  * --sheet-suffix " <קוד>"  -> שמות גיליונות ייחודיים ללקוח.
  * --name-suffix "_<קוד>"   -> סט Named Ranges נפרד לכל לקוח (FamSpread_A_BE וכו'), כך שאין התנגשות
                                ואין הפניה בין-לקוחית.
  * --discount               -> ללקוחות מגיליון "כללי" (נתונים ברוטו, לפני הנחה 9%).
  * --user-total-*           -> יעד קיים = בסיס 2026 המדויק, יעד חדש = סה"כ המשתמש - קיים.
  * --show-class-bounds      -> גבולות הסיווג בש"ח בגיליון הפרמטרים.

SP נבנה בדיוק כמו בקובץ F1 (אותו מקור, יעדים וברירות מחדל); ההבדל היחיד הוא סיומת _SP לשמות.

דוגמה:
  python3 tools/build_budget_multi.py --source sp.xlsx --clients SP,BE,ME --calc-date 04/12/26 \
      --out "outputs/2026-12-04-תקציב-2027-F1-SP-BE-ME.xlsx"
להוספת לקוח מגיליון "כללי" (למשל בתי מרקחת, קוד PH, עמודות H/I):
  ... --clients SP,BE,ME,PH --totals PH=<יח' 2027>,<₪ 2027>
"""
import argparse
import json
import os
import subprocess
import sys

import openpyxl

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import build_budget_f1 as f1  # noqa: E402

SP_NOTE = ('ברירת מחדל = חלוקת ניתוח B (קיים = בסיס 2026, חדש = יעד סה"כ 2027 פחות הבסיס), '
           'מאושר ע"י המשתמש.')

# הגדרות לקוח. לקוחות מגיליון "כללי": header 2, נתונים 3-579, A/B/C = מק"ט/שם/ITEM NO, נתונים ברוטו (הנחה 9%).
CLIENTS = {
    "SP": dict(client="סופר פארם", sheet="סופר פארם", header_row=3, units="D", money="E",
               control="H2,I2", targets=(168972, 5898862.39, 10106, 422568.31), note=SP_NOTE),
    "BE": dict(client="BE", sheet="כללי", header_row=2, first_row=3, last_row=579, units="F", money="G",
               discount=0.09, totals=(32552, 1180000)),
    "ME": dict(client="מאוחדת", sheet="כללי", header_row=2, first_row=3, last_row=579, units="J", money="K",
               discount=0.09, totals=(31209, 1150000)),
    "PH": dict(client="בתי מרקחת", sheet="כללי", header_row=2, first_row=3, last_row=579, units="H", money="I",
               discount=0.09, totals=None),   # סה"כ 2027 חסר - להעביר ב---totals PH=יח',₪
}


def exact_base(source, cfg, months):
    """בסיס 2026 המדויק (אותם כללים כמו ה-builder): פעיל = יח'>0 וגם ₪>0; ₪ נטו אחרי הנחה."""
    cols = dict(sku="A", name="B", item="C", units=cfg["units"], money=cfg["money"])
    _, _, data = f1.read_source(source, cfg["sheet"], cfg["header_row"], cols,
                                cfg.get("first_row"), cfg.get("last_row"))
    net = 1 - cfg.get("discount", 0.0)
    bu = sum(d["units"] / months * 12 for d in data if d["units"] > 0 and d["money"] > 0)
    bm = sum(d["money"] * net / months * 12 for d in data if d["units"] > 0 and d["money"] > 0)
    return bu, bm


def client_argv(code, cfg, a):
    argv = ["--source", a.source, "--sheet", cfg["sheet"], "--header-row", str(cfg["header_row"]),
            "--col-units", cfg["units"], "--col-money", cfg["money"],
            "--n", str(a.n), "--client", cfg["client"], "--calc-date", a.calc_date, "--months", str(a.months),
            "--sheet-suffix", " " + code, "--name-suffix", "_" + code, "--show-class-bounds",
            "--out", a.out, "--no-recalc"]
    if cfg.get("first_row"):
        argv += ["--first-row", str(cfg["first_row"])]
    if cfg.get("last_row"):
        argv += ["--last-row", str(cfg["last_row"])]
    if cfg.get("control"):
        argv += ["--control-cells", cfg["control"]]
    if "targets" in cfg:
        eu, em, nu, nm = cfg["targets"]
        note = cfg.get("note")
    else:
        if not cfg.get("totals"):
            sys.exit("ללקוח %s חסר סה\"כ 2027 (--totals %s=יח',₪)" % (code, code))
        tu, tm = cfg["totals"]
        eu, em = exact_base(a.source, cfg, a.months)
        nu, nm = tu - eu, tm - em
        argv += ["--discount", repr(cfg["discount"]),
                 "--user-total-units", repr(float(tu)), "--user-total-money", repr(float(tm))]
        note = ("קיים = בסיס 2026 המדויק (₪ נטו אחרי הנחה %s); חדש = סה\"כ 2027 מהמשתמש (%s יח' / ₪%s) "
                "פחות הקיים. מאושר ע\"י המשתמש." % (format(cfg["discount"], ".0%"), format(tu, ",.0f"),
                                                     format(tm, ",.0f")))
    argv += ["--exist-units", repr(eu), "--exist-money", repr(em), "--new-units", repr(nu),
             "--new-money", repr(nm), "--target-note", note]
    return argv


def main():
    ap = argparse.ArgumentParser(description="חוברת תקציב 2027 F1 מאוחדת לכמה לקוחות")
    ap.add_argument("--source", required=True)
    ap.add_argument("--clients", default="SP,BE,ME")
    ap.add_argument("--totals", action="append", default=[], help="CODE=units,money (דורס/משלים סה\"כ 2027)")
    ap.add_argument("--calc-date", required=True)
    ap.add_argument("--months", type=float, default=11)
    ap.add_argument("--n", type=int, default=10)
    ap.add_argument("--out", required=True)
    ap.add_argument("--recalc", default="/mnt/skills/public/xlsx/scripts/recalc.py")
    ap.add_argument("--no-recalc", action="store_true")
    a = ap.parse_args()
    for t in a.totals:
        code, vals = t.split("=")
        u, m = (float(x) for x in vals.split(","))
        CLIENTS[code.strip()]["totals"] = (u, m)

    parser = f1.make_parser()
    wb = openpyxl.Workbook()
    default = wb.active
    infos = {}
    for code in [c.strip() for c in a.clients.split(",") if c.strip()]:
        args = parser.parse_args(client_argv(code, CLIENTS[code], a))
        infos[code] = f1.build(args, wb=wb)
    wb.remove(default)
    first_bud = [s for s in wb.sheetnames if s.startswith("תקציב 2027")][0]
    wb.active = wb.sheetnames.index(first_bud)
    wb.save(a.out)
    out = {"out": a.out, "sheets": wb.sheetnames,
           "clients": {k: dict(skus=v["skus"], families=v["families"], active=v["active"],
                               base_units=v["base_units"], base_money=v["base_money"])
                       for k, v in infos.items()}}
    if not a.no_recalc and os.path.exists(a.recalc):
        res = subprocess.run([sys.executable, a.recalc, a.out, "300"], capture_output=True, text=True)
        out["recalc"] = res.stdout.strip()
    print(json.dumps(out, ensure_ascii=False, indent=1))


if __name__ == "__main__":
    main()
