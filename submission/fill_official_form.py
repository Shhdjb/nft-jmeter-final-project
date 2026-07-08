# -*- coding: utf-8 -*-
"""Fill the official SCE NFT submission form (original template)."""
import glob
import shutil
from copy import deepcopy
from docx import Document

TEMPLATE = glob.glob(r"C:\Users\Shhd\Downloads\2025*NFT.docx")[0]
OUTPUT_PROJECT = r"C:\Users\Shhd\Desktop\finalproject\submission\NFT_SUBMISSION_FILLED.docx"
OUTPUT_DOWNLOADS = TEMPLATE.replace(".docx", " - FILLED.docx")


def set_paragraph_text(paragraph, text):
    # Clear all content including fields/hyperlinks, then set plain text
    p = paragraph._element
    for child in list(p):
        if child.tag.endswith("}r") or child.tag.endswith("}hyperlink") or child.tag.endswith("}fldSimple"):
            p.remove(child)
    paragraph.add_run(text)


def fill_lines(doc, indices, lines):
    for idx, line in zip(indices, lines):
        set_paragraph_text(doc.paragraphs[idx], line)


ANSWERS = {
    11: (
        "נושא הפרויקט: בדיקת עומסים וביצועים (Load & Performance Testing) על אתר מסחר "
        "אלקטרוני באמצעות Apache JMeter – 10 משתמשים וירטואליים במקביל למשך 20 דקות."
    ),
    13: "פרויקט אחר: NONDEFAULT  – לא רלוונטי. הוגש פרויקט DEFAULT (Apache JMeter).",
    23: "כתובת האתר שנבחר לבדיקות NFT: https://automationexercise.com",
}

USE_CASES = [
    "תהליך עסקי: \"קניות באתר E-Commerce\" (E-Commerce Shopping Flow) – 7 שלבים:",
    "שלב 1 – GET / : כניסה לדף הבית של Automation Exercise.",
    "שלב 2 – GET /api/productsList : שליפת רשימת מוצרים (JSON). Correlation – חילוץ product_id ו-product_name.",
    "שלב 3 – GET /products?search={search_term} : חיפוש מוצר לפי מילה מקובץ CSV (Parameterization).",
    "שלב 4 – GET /product_details/{extracted_product_id} : צפייה בפרטי מוצר – ID מתוך תגובת ה-API.",
    "שלב 5 – GET /category_products/{category_id} : צפייה בקטגוריה לפי category_id מה-CSV.",
    "שלב 6 – GET /add_to_cart/{extracted_product_id} : הוספת מוצר לעגלה (Session Cookie). שלב 7 – GET /view_cart : צפייה בעגלה.",
]

JMETER_FUNCTIONS = [
    "Test Plan, HTTP Request Defaults, HTTP Header Manager, HTTP Cookie Manager, HTTP Cache Manager.",
    "CSV Data Set Config – Parameterization מקובץ data/products.csv.",
    "Thread Group – 10 threads, Ramp-Up 10 שניות, Duration 1200 שניות (20 דק'), Scheduler.",
    "Transaction Controller – קיבוץ 7 שלבי התהליך העסקי לטרנזקציה אחת.",
    "HTTP Request Samplers (7) – GET לכל שלב בתהליך.",
    "JSON PostProcessor – חילוץ extracted_product_id, extracted_product_name, api_response_code.",
    "JSON PostProcessor, Regex Extractor, Response Assertion, JSONPathAssertion, Duration Assertion, Constant Timer, Summary Report, HTML Dashboard (-e -o).",
]

PARAMETERIZATION = [
    "Parameterization באמצעות CSV Data Set Config + קובץ data/products.csv:",
    "1. csv_product_id – מזהה מוצר (1, 2, 3, 4, 5, 6, 7, 8, 28, 33).",
    "2. search_term – מילת חיפוש (top, shirt, dress, tshirt, jeans) → /products?search=${search_term}.",
    "3. category_id – מזהה קטגוריה (1=Dress, 2=Tops, 3=Tshirts, 6=Jeans) → /category_products/${category_id}.",
    "recycle=true – הקובץ חוזר על עצמו; shareMode.all – כל ה-threads חולקים נתונים.",
    "מטרה: מניעת Hard-Coded values ויצירת תרחישי בדיקה מגוונים וריאליסטיים.",
    "קובץ JMX: test-plans/automationexercise_load_test.jmx",
]

CORRELATION = [
    "Correlation = חילוץ ערך דינמי מתגובת שרת והעברתו לבקשה הבאה:",
    "1. extracted_product_id – JSONPath $.products[0].id מ-/api/productsList → product_details, add_to_cart.",
    "2. extracted_product_name – JSONPath $.products[0].name → Response Assertion בדף המוצר.",
    "3. api_response_code – JSONPath $.responseCode – מעקב אחר תקינות ה-API.",
    "4. html_product_title – Regex מ-HTML: product-information\">\\s*<h2>(.+?)</h2>",
    "5. Session Cookie – HTTP Cookie Manager שומר Set-Cookie → נדרש ל-Add to Cart ו-View Cart.",
    "ללא Correlation, בקשות עם product_id קבוע היו נכשלות או לא מייצגות שימוש אמיתי.",
]

REGEX = [
    "Regex Extractor – Product Title from HTML:",
    "Pattern: product-information\">\\s*<h2>(.+?)</h2>",
    "Template: $1$ | Reference: html_product_title | Match No.: 1 | Default: NOT_FOUND",
    "מטרה: חילוץ שם המוצר מדף HTML לאימות Data Integrity.",
    "JSON Extractors משתמשים ב-JSONPath (לא REGEX): $.products[0].id, $.products[0].name, $.responseCode.",
    "הערה: REGEX אופציונלי לפי דרישות הקורס – מומש בבוט.",
]

BEFORE_LOAD = [
    "1. Smoke Test – 1 משתמש, 15 שניות – וידוא תקינות JMX לפני Load Test.",
    "2. Response Code Validations – כל 7 הבקשות נבדקות ל-HTTP 200 (Response Assertion).",
    "3. Response Body Assertions – Homepage, Products API, Search, Product Name, Add to Cart, View Cart.",
    "4. Duration Assertion – דף הבית מתחת ל-10 שניות.",
    "5. Correlation Validation – extracted_product_id משמש ב-URL הבא (product_details, add_to_cart).",
    "6. Parameterization Validation – search_term ו-category_id משתנים לפי CSV בכל איטרציה.",
    "7. Cookie/Session Validation – Add to Cart עובד רק עם HTTP Cookie Manager פעיל.",
    "תוצאות Smoke Test: Error Rate 0% – כל הבדיקות עברו בהצלחה.",
]

AFTER_LOAD = [
    "הרצה: 28/06/2026, 18:49–19:09 | 10 משתמשים | Ramp-Up 10 שניות | Duration 1200 שניות (20 דקות) | Error Rate: 0.00%",
    "דוח HTML: results/html_report/index.html | קובץ תוצאות: results/load_test_results.jtl",
    "סה\"כ בקשות HTTP: 9,380 | Throughput: 7.82 בקשות/שנייה | זמן תגובה ממוצע: 272 ms | מקסימום: 7,795 ms",
    "Transaction \"TX - E-Commerce Shopping Flow\": 1,344 איטרציות | ממוצע 1,890 ms | מינימום 1,282 ms | מקסימום 7,795 ms",
    "Percentiles לטרנזקציה: P90=2,062 ms | P95=2,177 ms | P99=2,672 ms | Throughput=1.12 תהליכים/שנייה",
    "לפי Sampler: Homepage 277 ms | API 303 ms | Search 264 ms | Details 263 ms | Category 264 ms | Cart 249+253 ms – כולם 0% שגיאות",
    "מסקנה: automationexercise.com עומד ב-10 משתמשים במקביל 20 דקות ללא כשלונות; Correlation ו-Session יציבים.",
]

PRINCIPLES = [
    "1. Think Time – המתנה ריאליסטית (1 שנייה) בין איטרציות.",
    "2. Ramp-Up הדרגתי – 10 שניות – למניעת Spike מלאכותי.",
    "3. Correlation – טיפול בערכים דינמיים (product_id, session cookies).",
    "4. Assertions – וידוא תקינות תגובות, לא רק מהירות.",
    "5. Parameterization – נתונים מגוונים מ-CSV.",
    "6. Endurance Test – Duration 20 דקות (Soak Test).",
    "7. Baseline – Smoke Test לפני Load Test. דיווח – HTML Report + Percentiles.",
]


def main():
    shutil.copy2(TEMPLATE, OUTPUT_PROJECT)
    doc = Document(OUTPUT_PROJECT)

    for idx, text in ANSWERS.items():
        set_paragraph_text(doc.paragraphs[idx], text)

    fill_lines(doc, range(25, 32), USE_CASES)
    fill_lines(doc, range(34, 41), JMETER_FUNCTIONS)
    fill_lines(doc, range(43, 50), PARAMETERIZATION)
    fill_lines(doc, range(53, 60), CORRELATION)
    fill_lines(doc, range(62, 69), REGEX)
    fill_lines(doc, range(71, 79), BEFORE_LOAD)
    fill_lines(doc, range(83, 90), AFTER_LOAD)
    fill_lines(doc, range(92, 99), PRINCIPLES)

    # Leave personal fields empty (names, IDs, signatures, dates, team table)
    set_paragraph_text(doc.paragraphs[17], "תחומי אחריות אישית של כל אחד מצוות המגישים:")
    set_paragraph_text(
        doc.paragraphs[18],
        'תאריך אישור הקמת הצוות ע"י מרצה הקורס: ____________________________________',
    )
    set_paragraph_text(
        doc.paragraphs[19],
        "תאריך הגשת הפרויקט (כולל מסמך זה) לבדיקת המרצה: ____________________________",
    )

    table = doc.tables[0]
    for row_idx in range(1, len(table.rows)):
        for cell in table.rows[row_idx].cells:
            cell.text = ""

    doc.save(OUTPUT_PROJECT)
    shutil.copy2(OUTPUT_PROJECT, OUTPUT_DOWNLOADS)
    print(f"Saved: {OUTPUT_PROJECT}")
    print(f"Saved: {OUTPUT_DOWNLOADS}")


if __name__ == "__main__":
    main()
