# build_budget.py - מודל תקציב 2027 ללקוח

> **גרסה 2 (04/12/26):** השיטה הוחלפה בסיווג דו-שכבתי. הגרסה הקודמת (ABC לפי מק"ט + נרמול תמידי ליעד) שמורה ב-`build_budget_v1.py`.
>
> - **שכבה 1 - משפחה A/B/C:** לפי ₪ הבסיס של כל המשפחה, מצטבר מהגדולה לקטנה. משפחה היא A אם הנתח המצטבר *לפניה* < `Fam_Thr_A` (80%), B אם < `Fam_Thr_B` (95%), אחרת C. משפחה בבסיס 0 = "—".
> - **שכבה 2 - דירוג מידה 1/2/3 בתוך המשפחה:** לפי ₪ הבסיס של המק"ט, עם ספים `Size_Thr_1` (50%) ו-`Size_Thr_2` (85%). תווית = אות + דירוג (A1..C3).
> - **החישוב:** תקציב משפחה = בסיס המשפחה לתקציב (בלי מק"טים שהוצאו ב-X או בסף מינימום) × (1+`FamGrowth_<אות>`) × (1+התאמה ידנית). משקל מק"ט = בסיס × (1+`SizeAdj_<אות><דירוג>`). תקציב מק"ט = תקציב משפחה × משקל / Σ משקלים. כך הגידול של כל משפחה יוצא מדויק, והמקדמים רק מחלקים אותו בין המידות. החישוב נעשה לכסף וליחידות בנפרד.
> - **`Normalize_ToTarget`:** ב-"לא" (ברירת המחדל) הסה"כ מחושב מלמטה למעלה, ומתחת לסה"כ הקיים מוצגות שורות פער מול היעד. ב-"כן" כל תקציבי הקיימים מוכפלים ביעד/Σ.
> - **מוצרים חדשים:** כל מוצר הוא שורה אחת ברמת משפחה, בלי מידות. שם המשפחה הוא קלט.
> - פרמטרים חדשים ב-CLI: `--fam-thr-a/b`, `--size-thr-1/2`, `--fg-a/b/c` (ברירת מחדל -2%/-10%/-20%), `--size-adj "0.05,0,-0.10"` (אותם ערכים לכל הסיווגים), `--normalize כן|לא`. הפרמטרים `--abc-*` ו-`--g-*` מ-v1 הוסרו. שאר הפרמטרים לא השתנו.
> - מיקומים בגיליון "פרמטרים" (v2): סף מינימום B42, N B43, מתג B35, בקרה B46/B47.

יוצר קובץ Excel עם הגיליונות: פרמטרים, בסיס 2026, משפחות, תקציב 2027, בדיקות, מסקנות.
כל החישובים הם נוסחאות חיות. ערכים קבועים יש רק בנתוני הבסיס ובהנחות (תאים כחולים על רקע צהוב).
הפרמטרים מוגדרים כ-Named Ranges, למשל `Growth_A`, `Thr_B`, `NewPct_C`, `NewShare_A`, `N_New`, `MinThreshold`, `Target_ExistMoney`.

## הרצה ללקוח חדש (מבנה גיליון "כללי")

בגיליון "כללי": שורה 2 היא שורת הכותרות והנתונים מתחילים בשורה 3. עמודות A/B/C הן מק"ט / שם / ITEM NO, ולכל לקוח יש זוג עמודות (יחידות, כסף):

| לקוח | יחידות | כסף |
|---|---|---|
| סופר פארם | D | E |
| BE | F | G |
| בתי מרקחת | H | I |
| מאוחדת | J | K |

דוגמה ל-BE (צריך להחליף את 4 היעדים במספרים האמיתיים):

```bash
cd /home/user/the-5-agents/kirill
python3 tools/build_budget.py \
  --source "<קובץ המקור>.xlsx" --sheet "כללי" --header-row 2 \
  --col-units F --col-money G \
  --exist-units <יעד יח' קיים> --exist-money <יעד ₪ קיים> \
  --new-units <יעד יח' חדש> --new-money <יעד ₪ חדש> \
  --n 10 --client "BE" --calc-date DD/MM/YY --months 11 \
  --out "outputs/YYYY-MM-DD-תקציב-2027-BE.xlsx"
```

הסקריפט מריץ את `recalc.py` בסוף ומדפיס את התוצאה (JSON). צריך לוודא ש-`"status": "success"` ושבגיליון "בדיקות" הכול TRUE.

## פרמטרים חשובים

- `--months`: מספר החודשים שיש עליהם נתונים (11 = עד נובמבר). **צריך לוודא את התקופה של גיליון "כללי"**: בסופר פארם, הסכומים בגיליון "כללי" גבוהים פי 1/0.91 בדיוק מהסכומים בגיליון "סופר פארם" (כלומר הם לפני הנחה/עמלה של 9%). צריך לבדוק על איזה בסיס כסף נקבעו היעדים של כל לקוח.
- `--control-cells H2,I2`: התאים בקובץ המקור שבהם מופיע סה"כ הבסיס המנורמל, לבקרה. אם לא מעבירים את הפרמטר, הבקרה מחושבת מהנתונים הגולמיים.
- `--family-overrides map.csv`: קובץ CSV עם העמודות `sku,family`, כדי לקבוע משפחה ידנית (למשל לאחד בין 45 ל-45B). אחרי שינוי משפחה בקובץ קיים צריך להריץ את ה-builder מחדש, כי המיון והקיבוץ לפי משפחות נבנים בזמן היצירה.
- ברירות המחדל (v2) אפשר לשנות כאן או אחר כך בגיליון "פרמטרים": `--fam-thr-a 0.8 --fam-thr-b 0.95 --size-thr-1 0.5 --size-thr-2 0.85 --fg-a -0.02 --fg-b -0.10 --fg-c -0.20 --size-adj 0.05,0,-0.10 --normalize לא --new-pct-a 0.3 --new-pct-b 0.5 --new-pct-c 0.2 --share-a 0.6 --share-b 0.3 --share-c 0.1 --min-threshold 0`.

## כללים שה-builder מיישם

- מק"ט פעיל = יחידות > 0 **וגם** כסף > 0. מק"ט לא פעיל מקבל בסיס 0, תקציב 0 ותווית "—".
- גזירת משפחה מ-ITEM NO: לוקחים את הטוקן הראשון לפני הרווח, ומסירים סיומות אחרי מקף אם הן מידה, צבע או מספר (מידות נעליים). גם ניקוד עברי שנכנס בטעות מוסר. כל מק"ט שהמשפחה שלו נגזרה בצורה לא טריוויאלית מקבל הערת תא בעמודה F בגיליון "בסיס 2026".
- אם יש מק"טים כפולים במקור, הסקריפט עוצר.
- נבנות 50 שורות למוצרים חדשים, ולכן N יכול להיות בין 0 ל-50.

## עדכון נתונים בלי builder

אפשר להדביק נתונים חדשים בגיליון "בסיס 2026" (עמודות D/E) רק אם **רשימת המק"טים זהה**, כי גיליון התקציב שולף את הנתונים לפי מק"ט. אם רשימת המק"טים או המשפחות שונה, צריך להריץ את ה-builder מחדש, כי הקיבוץ למשפחות נבנה בזמן היצירה. הסיווגים והדירוגים מחושבים בנוסחאות ואינם תלויים בסדר השורות.

## build_budget_f1.py - גרסה F1: יעד קיים + יעד חדש, Spread + Shift (04/12/26)

עותק של `build_budget.py` (v2), שנבנה במקום לשנות את v2. **v2 לא השתנה.**

- **קלט:** 4 יעדים בגיליון הפרמטרים (B9:B12): קיים יח'/₪, חדש יח'/₪. מתחתם מוצגים (מחושבים) סה"כ 2027, בסיס 2026 מגיליון הבסיס וגידול % מול הבסיס.
- **`FamSpread_A/B/C`** (B18:B20, ברירת מחדל 0% / -8% / -18%) מחליפים את FamGrowth: הם קובעים רק את הפער היחסי בנק' % בין הסיווגים.
- **`Shift_Units` / `Shift_Money`** (B29/C29) מחושבים בנוסחה סגורה, בלי Goal Seek: `Shift = (יעד קיים - Σ nb·(1+s)·(1+m)) / Σ nb·(1+m)`. גידול משפחה = `(1+s+Shift)·(1+m) - 1`, בנפרד ליחידות ול-₪. כך הקיימים סוגרים ליעד בדיוק תמיד, ולכן **אין מתג Normalize_ToTarget**.
- טבלת "גידול בפועל לכל סיווג" (B32:E34) מציגה את Spread+Shift ואת הגידול הממומש. B35 סופר משפחות עם גידול נמוך מ-100%- (תקציב שלילי), ויש עליו אזהרה ובדיקה.
- גיליון המשפחות: J = Spread, K/L = גידול משפחה יח'/₪, S/T = סטייה (צפוי 0), V/W = Shift מובלע (צפוי = Shift).
- **`--sheet-suffix " SP"`** מוסיף סיומת לשמות כל הגיליונות. ההפניות, ה-Named Ranges והטקסטים מתעדכנים בהתאם. ברירת המחדל היא "" (בלי סיומת).
- שינויים ב-CLI: `--spread-a/b/c` במקום `--fg-a/b/c`, ו-`--normalize` הוסר. נוספו `--sheet-suffix` ו-`--target-note`, שהוא טקסט מקור ליעדים שנכנס להערת התא ולהנחות.
- מיקומים בגיליון הפרמטרים (F1): סף מינימום B51, N B52, בקרה B55/B56.

```bash
python3 tools/build_budget_f1.py --source sp.xlsx --sheet "סופר פארם" --header-row 3 \
  --col-units D --col-money E \
  --exist-units 168972 --exist-money 5898862.39 --new-units 10106 --new-money 422568.31 \
  --n 10 --client "סופר פארם" --calc-date 04/12/26 --months 11 --sheet-suffix " SP" \
  --control-cells H2,I2 --out "outputs/2026-12-04-תקציב-2027-סופר-פארם-F1.xlsx"
```

## build_budget_multi.py - חוברת F1 מאוחדת לכמה לקוחות (04/12/26)

בונה **קובץ אחד** עם 6 גיליונות לכל לקוח ("פרמטרים SP" ... "מסקנות ME"), דרך `build_budget_f1.build()`.
**ה-F1 לא השתנה בלוגיקה.** נוספו לו רק דגלים אופציונליים, ובלי הדגלים הפלט זהה לגמרי (נבדק תא-תא מול קובץ F1 של SP):

- `--name-suffix "_BE"`: לכל לקוח סט Named Ranges משלו (`FamSpread_A_BE`, `Discount_ME`, `Target_ExistMoney_SP` וכו'). הסיומת מתווספת אוטומטית בכל הנוסחאות של הלקוח (לא בתוך מחרוזות טקסט), ושם כפול עוצר את הבנייה.
- `--discount 0.09`: תא `Discount` (B6). בסיס ₪ = ₪ × (1-הנחה) / חודשים × 12, ויחידות בלי הנחה. הבקרה במקרה הזה: C55/C56 = סכום ישיר מהמקור (שורות פעילות, ברוטו), ו-B55/B56 = נרמול בנוסחה.
- `--user-total-units/--user-total-money`: תצוגה של סה"כ 2027 שנמסר מהמשתמש (E13/E14) ובדיקה ש-קיים + חדש = הסה"כ הזה (F13/F14 + שתי שורות בגיליון הבדיקות).
- `--show-class-bounds`: טבלת גבולות הסיווג בש"ח (שורות 63-67): ₪ של המשפחה הגדולה/הקטנה בכל סיווג.

לקוחות מוגדרים ב-`CLIENTS` בראש הסקריפט: SP מגיליון "סופר פארם" (נטו, בקרה H2/I2, היעדים של F1), ו-BE/ME מגיליון "כללי" (שורות 3-579, ברוטו, הנחה 9%). אצל BE/ME יעד קיים = בסיס 2026 המדויק, ויעד חדש = סה"כ המשתמש פחות הקיים. ארבעת תאי היעד נשארים קלט שאפשר לשנות ידנית.

```bash
python3 tools/build_budget_multi.py --source sp.xlsx --clients SP,BE,ME --calc-date 04/12/26 \
  --out "outputs/2026-12-04-תקציב-2027-F1-SP-BE-ME.xlsx"
```

### הוספת לקוח רביעי (בתי מרקחת, עמודות H/I ב"כללי")

הרשומה `PH` כבר קיימת ב-`CLIENTS` (H/I, הנחה 9%), וחסר לה רק סה"כ 2027. מוסיפים אותה לרשימה ומעבירים את הסה"כ:

```bash
python3 tools/build_budget_multi.py --source sp.xlsx --clients SP,BE,ME,PH \
  --totals PH=<יח' 2027>,<₪ 2027> --calc-date DD/MM/YY --out "outputs/<תאריך>-תקציב-2027-F1-SP-BE-ME-PH.xlsx"
```

כך נוספים 6 גיליונות עם הסיומת " PH" ושמות עם `_PH`. אם ללקוח יש הנחה אחרת, מעדכנים את `discount` ברשומה שלו, ואפשר גם לשנות אחר כך את התא B6 בגיליון הפרמטרים שלו. אחרי הבנייה צריך לוודא ש-recalc מחזיר success, ושבכל אחד מגיליונות הבדיקות התא "כל הבדיקות תקינות" הוא TRUE.

## build_me_unified.py - "מאוחדת מאוחד": מכירות מאוחדת 2026 משני מקורות + 6 גיליונות F1 (04/12/26)

קלט: קובץ עם הגיליונות "113 - Kupat Holim Meuhedet" (דוח NetSuite) ו-"Chmi" (גיליון המשתמש). פלט: "מכירות 2026 ME"
(איחוד לפי ITEM NO., נוסחאות SUMIF), "113 ME" (סיכום רזה לפריט, בלי שורת "בונוסים ללקוחות", נטו, בלי נרמול),
"Chmi ME" (העתק, Chemi = H/I), ועוד 6 גיליונות F1 עם סיומת " ME" / שמות `_ME`: Months=12, Discount=0, יעד קיים
מקושר לבסיס (`=Base_Units_ME` / `=Base_Money_ME`), יעד חדש 0 ("יעדי 2027 טרם נקבעו").
התאמות מפתח לא טריוויאליות (הפרש מקף/רווח/לוכסן בלבד, התאמה חד-ערכית) מתועדות בהערות תא.

```bash
python3 tools/build_me_unified.py --source me.xlsx --calc-date 04/12/26 --out "outputs/מאוחדת מאוחד.xlsx"
```

דגלים חדשים ב-`build_budget_f1.py` (opt-in; בלעדיהם הפלט זהה - נבדק מול build_budget_multi):
- `--link-source`: עמודות D/E בגיליון הבסיס = הפניה לגיליון המקור באותה חוברת (רק עם `build(args, wb=...)`).
- `args.extra_checks` (רק תכנותי): רשימת בדיקות נוספות (תווית, בפועל, צפוי, nf, op) שנוספות לגיליון הבדיקות.

## build_unified_client.py - גרסה פרמטרית של "מאוחד" (בתי מרקחת PH, 04/12/26)

הכללה של `build_me_unified.py` (שלא שונה ונשאר ה-builder של "מאוחדת מאוחד"). הלקוחות מוגדרים ב-`CLIENTS`:
קוד לקוח (סיומת גיליונות/שמות), הגיליון הישיר (NetSuite: שם, שורה ראשונה, שורת בונוס אופציונלית, נרמול ×12/חודשים
אופציונלי - תא קלט J2 בגיליון הישיר, שם `DirectMonths_<קוד>`), הגיליון המצרפי (שם, שורת כותרת/נתונים, עמודות
שם/ITEM NO./יח'/₪/מק"ט), ומק"ט מגיליון "כללי" (`--sku-source`) כשאין עמודת מק"ט - עם אימות שם + ITEM NO. שורה-שורה.
יעדי 2027 (4 קלטים) + סה"כ טבלת המשתמש (E13/E14, בדיקה F13/F14 בפרמטרים בלבד), וכל המוצרים החדשים בסיווג A
בגודל % ממשפחה A ממוצעת (B53, `NewSize_PctA_<קוד>`), N מחושב (B52), C52 = N לפני תקרה.

התאמה רופפת כאן מחמירה יותר: רווח/מקף/לוכסן שקולים, אבל רצף הטוקנים חייב להיות זהה ('363 L/R' = '363-L-R',
אבל 'T45X L' != 'T45 XL'). התאמות שנדחו מתועדות בהערת תא.

```bash
python3 tools/build_unified_client.py --client PH --source ph2.xlsx --sku-source sp.xlsx \
    --calc-date 04/12/26 --out "outputs/תקציב PAR-PHS-ORT.xlsx"
```

שינויים opt-in משותפים (בלעדיהם הפלט זהה - נבדק: build_me_unified ו-build_all_sp_be_me, 0 הפרשי ערך/נוסחה):
- `build_budget_f1.py --new-rows N` (או `args.new_rows`): מספר השורות המוכנות למוצרים חדשים = תקרת N (ברירת מחדל 50).
- `build_all_sp_be_me.all_new_a_80(..., cap=50)`: תקרת N בנוסחת B52.

### ערוצים עם מקור ישיר בלבד + הוספה לקובץ קיים (ORT / PHS, 05/12/26)

ב-`CLIENTS` של `build_unified_client.py` נוספו `ORT` (גיליון "102 - Orthopedic institutes") ו-`PHS` (גיליון "103 - Physiotherapy institutes").
השינויים הם opt-in, ובלעדיהם הפלט של PH זהה (נבדק: 0 הפרשי ערך/נוסחה/הערה מול בנייה לפני השינוי).
- `agg=None`: אין גיליון מצרפי. "מכירות 2026 <קוד>": D/E = 11 חודשים, F/G = השלמה לשנה, H/I = שנתי (×12/J2) = הבסיס, ובלי מק"ט (המפתח הוא ITEM NO.). זיכויים נכנסים נטו לפריט, ובדיקה מוודאת שמספר התאים השליליים שווה למה שתועד.
- `--into <קובץ>`: מוסיף את הגיליונות לחוברת קיימת. הגיליונות הקיימים לא נוגעים: אין סבב LibreOffice עליהם, ופונט Arial מוחל רק על גיליונות חדשים. `--no-final-recalc` מאפשר לשרשר שתי הרצות.
- `--new-list <np.xlsx>` (ללקוח עם `new_list`): מוצר חדש = שורה עם ערך ברשימה. יח'/₪ נכנסים כקלט בגיליון התקציב, N = מספר המוצרים (C52 = B52), וכלל ה-80% מסומן "לא בשימוש". יעד חדש (B11/B12) = Σ שורות הרשימה בלבד (בלי הפניה מעגלית). E13/E14 = סה"כ 2027 (קלט), ויעד קיים (B9/B10) = סה"כ פחות חדש. בשורות 69-73 בגיליון הפרמטרים מוצגת טבלת המשתמש המקורית לייחוס.

```bash
python3 tools/build_unified_client.py --client ORT --source ort.xlsx --new-list np.xlsx \
    --into "outputs/תקציב PAR-PHS-ORT.xlsx" --calc-date 05/12/26 --out step1.xlsx --no-final-recalc
python3 tools/build_unified_client.py --client PHS --source ort.xlsx --new-list np.xlsx \
    --into step1.xlsx --calc-date 05/12/26 --out "outputs/תקציב PAR-PHS-ORT.xlsx"
```

### כללית + Other - קובץ "CLA-OTH תקציב" (05/12/26)

ב-`CLIENTS` נוספו `CLA` (גיליון "112 - Kupat Holim Clalit", נרמול ×12/11) ו-`OTH` (גיליון "Other": כל הלקוחות כלקוח אחד - סכום לפי פריט, ללא נרמול).
OTH: `new_customers` - קיים = 2026 בדיוק (Spread ומקדמי מידה = 0), שורה נפרדת "לקוחות חדשים (לא מזוהים)" = סה"כ - קיים - חדש (פרמטרים B15/C15).
מצב `anchor_total` + `keep_price`: סה"כ ₪ 2027 = קלט (E14), יעד חדש = קלט מהטבלה, ₪ קיים = סה"כ - חדש,
יח' קיים = ₪ קיים / מחיר ממוצע 2026 (`=ROUND(B10*C9/C10,0)`). מוצרים חדשים: כולם A, 80% ממשפחה A קיימת (N מחושב).

```
python3 tools/build_unified_client.py --client CLA --source cla.xlsx --calc-date 05/12/26 --out step1.xlsx --no-final-recalc
python3 tools/build_unified_client.py --client OTH --source cla.xlsx --into step1.xlsx --calc-date 05/12/26 --out "outputs/CLA-OTH תקציב.xlsx"
```

### אתר אונליין - קובץ "ONIL תקציב" (05/12/26)

`CLIENTS["ONIL"]`: גיליון "114 - IL online", נרמול ×12/11.
משלוחים: שורות M92-M95 הוצאו מבסיס המוצרים; משלוחים 2026 עד נובמבר (קלט, ₪464,139) ×12/11 -> % מסה"כ 2026 -> % × ₪8M = שורה תחתונה "הכנסות ממשלוחים"; 20% חדש = מתקציב המוצרים (8M פחות משלוחים). יעד 2027 = 71,000 יח' / ₪8,000,000 (E13/E14 קלט);
יח' = ₪ / מחיר ממוצע 2026 (קיים וחדש; המשתמש: לא לפגוע במחיר, יעד 71,000 לייחוס בלבד).
`new_share` = 20% (B15 קלט) -> חדש = E13/E14 × B15, קיים = סה"כ - חדש. מוצרים חדשים: כולם A, 80% ממשפחה A קיימת.

```
python3 tools/build_unified_client.py --client ONIL --source onil.xlsx --calc-date 05/12/26 --out "outputs/ONIL תקציב.xlsx"
```

### טבלת סיכום ערוצים 2027 (05/12/26)

`build_channel_summary.py` קורא את הערכים המחושבים מ-5 הקבצים הסופיים ובונה טבלה אחת: לכל ערוץ (DIS - גם לכל מפיץ, מקופל)
יח'/₪ לפי משפחות A/B/C קיימות, מוצרים חדשים, שורה נוספת (OTH לקוחות חדשים, ONIL משלוחים), סה"כ מול יעד ₪ של הלקוח, פער ו"סוגר?".

```
python3 tools/build_channel_summary.py --dir outputs --out "outputs/2026-12-05-סיכום-תקציב-2027-ערוצים.xlsx"
```

### קובץ "סיכום תקציב" (05/12/26)

`build_budget_summary.py`: גיליון 1 = טבלת הסיכום (build_channel_summary); גיליון 2 'A B C חדשים' = איחוד תקציב 2027 של כל משפחה מכל
21 הערוצים (SP/BE/ME/PH/ORT/PHS/12 מפיצים/CLA/OTH/ONIL), סיווג מאוחד לפי נתח מצטבר של ₪ 2027 (ספים B3/D3), עמודת סיווג מקורי לכל ערוץ;
אדום = B בערוץ והמאוחד A, או C בערוץ והמאוחד A/B (התא + שורת המשפחה). מוצרים חדשים בבלוק נפרד; משלוחים/לקוחות חדשים - רק בגיליון 1.
שני גיליונות משפחות: 'A B C חדשים - כסף' (מיון וסיווג לפי ₪ 2027) ו-'A B C חדשים - יחידות' (לפי יח' 2027); עמודות I-J = הסיווג בגיליון השני ו'שונה' (כתום).

```
python3 tools/build_budget_summary.py --dir outputs --out "outputs/סיכום תקציב.xlsx"
```

### מדריך PDF (05/12/26)

`build_manual.py` בונה את "outputs/מדריך תקציב 2027.pdf" (HTML -> PDF דרך Chromium): קבצים, שיטה, חישוב לכל ערוץ, איך משנים נתונים, עם מסכים שמצוירים מהקבצים עצמם. להריץ מחדש אחרי שינויים.

```
python3 tools/build_manual.py --dir outputs --out "outputs/מדריך תקציב 2027.pdf"
```

## build_units_summary.py — סיכום כמויות 2026-2027 (יחידות בלבד)
```
python3 tools/build_units_summary.py --dir outputs --out "outputs/סיכום כמויות 2026-2027 DEC26.xlsx"
```
- One list for all channels (21 columns), consolidated by ITEM NO.: a family row (SUBTOTAL) with the SKUs grouped under it.
- 2026 units = the normalized base used in each budget. 2027 units = the budget for existing products.
- Families and SKUs are sorted by 2027 units, largest to smallest.
- Consolidated label: family class by cumulative share of 2027 units (80/95). Size within the family is 1/2/3 (50/85). X = no 2027 budget.
- Per-channel columns are grouped and hidden. New products are listed at the bottom.
- Checks I5:I6: Σ 2026 = Σ base, and Σ 2027 = Σ existing targets for all channels.

## DEC26 — adopting the user's manual changes (12/2026)
All final files now end in ` DEC26` (budgets, summaries, units file, manual). The tools read the DEC26 names.

### build_dec26.py
```
python3 tools/build_dec26.py --user-main <SP-BE-ME from the user> --user-co <CLA-OTH from the user> --prev <folder with the previous version> --out outputs
```
- Adopts the manual changes made in the families sheets: manual adjustment %, and classes typed by hand (including X, which sets the family to 0).
- Does **not** close to the money target. Shift (params B29/C29) is replaced with a fixed value from the previous version, so families that were not touched stay exactly as they were.
- Renames, keeping the base and data of the old family:
  - SP: 60 → 61
  - BE: 20 ↔ 202
- Restores the O/P links in the families sheet that were overwritten, and turns a lowercase class into uppercase.
- Checks:
  - Checks 4/5 (Σ = target) become info only: column D shows the gap from target.
  - Checks 8/9/19/20 allow a manual X.
- PAR-PHS-ORT, ONIL and DIS are copied as-is under the new name.
- channel / budget / units summaries: `exist` is now the actual Σ budget (checks B4/B5), not the target.

### build_dec26_summary.py → "סיכום תקציב DEC26.xlsx"
```
python3 tools/build_dec26_summary.py --dir outputs --out "outputs/סיכום תקציב DEC26.xlsx"
```
- Sheets from build_budget_summary: channel table, ABC by money, ABC by units.
- **איחוד משפחות ומידות**:
  - Each family across all channels, with its consolidated size spread (ITEM NO.).
  - Columns: units and ₪ for 2026 and 2027, average price, size share within the family.
  - Sorted by 2027 units.
- **מוצרים חדשים - איחוד**:
  - New products with a name are consolidated across channels and split into sizes by the "size share" in the families sheet.
  - '213 CTS' is split half 213CTSR, half 213CTSL.
  - A name that is an existing ITEM NO., or has no family, is not split.
  - New products without a name: one row per channel.
- **364XL+** (toe separator with strap) is a separate product from 364 XL and comes in one size only.
  - `build_units_summary.canon` merges these into the ITEM NO. "364XL+ 0" in family "364XL+": "364XL+ 0- לא פעיל", "364 XL+ 0", and SP/BE rows of "364 XL" whose name starts with "364XL+".
  - This applies in every summary file, including the ABC sheets.
  - The new product "364 XL+" is mapped to that item and is not split by size.
  - The channel budget files themselves were not changed (the item stays in the 364 block there).
