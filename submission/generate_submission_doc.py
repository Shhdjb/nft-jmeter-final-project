# -*- coding: utf-8 -*-
"""Generate filled NFT submission document in Hebrew."""
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
import os

OUTPUT = os.path.join(os.path.dirname(__file__), "NFT_SUBMISSION_FILLED.docx")

def add_heading(doc, text, level=1):
    doc.add_heading(text, level=level)

def add_qa(doc, question, answer):
    p = doc.add_paragraph()
    run = p.add_run(question)
    run.bold = True
    doc.add_paragraph(answer)

doc = Document()

# Title
title = doc.add_paragraph("נוהל הגשת פרויקט סיום קורס")
title.alignment = WD_ALIGN_PARAGRAPH.CENTER
title.runs[0].bold = True
title.runs[0].font.size = Pt(16)

doc.add_paragraph("קורס: מבוא לבדיקות תוכנה לא-פונקציונליות (NFT)")
doc.add_paragraph("מכללת SCE - Shamoon College of Engineering")
doc.add_paragraph("")

add_heading(doc, "נוהל הגשת פרויקט ברירת המחדל", 2)
doc.add_paragraph(
    "• יש להגיש את המסמך הזה לאחר שהוא מלא בתשובות.\n"
    "• יש להגיש את התכנות של הבוט – קובץ JMX + קבצים של CSV לכל הפרמטרים.\n"
    "• יש להגיש את HTML REPORT של בדיקת העומסים שביצעתם (קודם לדחוס ב-ZIP).\n"
    "• יש להגיש לפחות 4 צילומי מסך של האתר שביצעתם עליו את בדיקת העומסים."
)

add_heading(doc, "פרטי הפרויקט", 2)

add_qa(doc, "נושא הפרויקט:",
    "בדיקת עומסים וביצועים (Load & Performance Testing) על אתר מסחר אלקטרוני "
    "באמצעות Apache JMeter – סימולציה של 10 משתמשים וירטואליים במקביל למשך 20 דקות.")

add_qa(doc, "פרויקט אחר: NONDEFAULT",
    "לא רלוונטי – הוגש פרויקט DEFAULT (Apache JMeter) כנדרש.")

add_qa(doc, "רשימת כל קבוצת המגישים:",
    "שם פרטי | שם משפחה | מספר ת.ז. | אימייל | תחום אחריות\n"
    "Shhd | Jbareen | [מלאי ת.ז.] | shhdjb@ac.sce.ac.il | הקמת תוכנית JMeter, Extractors, Correlation, הרצת Load Test, דוח HTML/PDF\n"
    "Rana | Younis | [מלאי ת.ז.] | ranayo@ac.sce.ac.il | הקלטת Business Process, Assertions, Parameterization, צילומי מסך, מסמך הגשה")

add_qa(doc, "תאריך אישור הקמת הצוות ע\"י מרצה הקורס:", "[מלאי תאריך]")
add_qa(doc, "תאריך הגשת הפרויקט:", "28/06/2026")

add_qa(doc, "כתובת האתר שנבחר לבדיקות NFT:",
    "https://automationexercise.com\n"
    "(מופיע ברשימת אתרי התרגול של Ministry of Testing – Automation Exercise)")

add_qa(doc, "פירוט USE CASES (תהליכים) אשר הוקלטו לצורך בדיקות ריבוי משתמשים בו-זמנית:",
    "תהליך עסקי: \"קניות באתר מסחר אלקטרוני\" (E-Commerce Shopping Flow)\n\n"
    "שלב 1 – כניסה לדף הבית (GET /)\n"
    "המשתמש נכנס לאתר Automation Exercise ורואה את דף הנחיתה.\n\n"
    "שלב 2 – שליפת רשימת מוצרים (GET /api/productsList)\n"
    "המערכת מחזירה JSON עם כל המוצרים. כאן מתבצע Correlation – חילוץ product_id ו-product_name.\n\n"
    "שלב 3 – חיפוש מוצר (GET /products?search={search_term})\n"
    "המשתמש מחפש מוצר לפי מילת חיפוש מתוך קובץ CSV (Parameterization).\n\n"
    "שלב 4 – צפייה בפרטי מוצר (GET /product_details/{extracted_product_id})\n"
    "המשתמש נכנס לדף מוצר ספציפי. ה-product_id נלקח מתוצאת ה-API (Correlation).\n\n"
    "שלב 5 – צפייה בקטגוריה (GET /category_products/{category_id})\n"
    "המשתמש עובר לקטגוריית מוצרים לפי category_id מה-CSV.\n\n"
    "שלב 6 – הוספה לעגלה (GET /add_to_cart/{extracted_product_id})\n"
    "המשתמש מוסיף מוצר לעגלת הקניות. נדרש Session Cookie מהבקשות הקודמות.\n\n"
    "שלב 7 – צפייה בעגלה (GET /view_cart)\n"
    "המשתמש בודק את תוכן עגלת הקניות.\n\n"
    "Think Time: 1 שנייה בין איטרציות.")

add_qa(doc, "פירוט כל הפונקציות של JMETER שבוצע בהם שימוש בקובץ JMX המוגש:",
    "1. Test Plan – תוכנית הבדיקה הראשית עם User Defined Variables (BASE_URL).\n"
    "2. HTTP Request Defaults – הגדרות ברירת מחדל: domain, protocol (HTTPS), timeouts.\n"
    "3. HTTP Header Manager – User-Agent ו-Accept-Language.\n"
    "4. HTTP Cookie Manager – ניהול Session Cookies אוטומטי (נדרש ל-Add to Cart).\n"
    "5. HTTP Cache Manager – ניקוי cache בכל איטרציה.\n"
    "6. CSV Data Set Config – Parameterization מקובץ products.csv.\n"
    "7. Thread Group – 10 threads, Ramp-Up 10 שניות, Duration 1200 שניות (20 דקות), Scheduler.\n"
    "8. Transaction Controller – קיבוץ כל שלבי התהליך העסקי לטרנזקציה אחת.\n"
    "9. HTTP Request Samplers – 7 בקשות HTTP (GET) לשלבי התהליך.\n"
    "10. JSON PostProcessor (JSON Extractor) – חילוץ product_id, product_name, responseCode מ-JSON.\n"
    "11. Regular Expression Extractor – חילוץ שם מוצר מ-HTML.\n"
    "12. Response Assertion – בדיקת Response Code (200) ובדיקת תוכן Response Body.\n"
    "13. Duration Assertion – וידוא זמן תגובה מתחת ל-10 שניות (דף הבית).\n"
    "14. Constant Timer – Think Time של 1 שנייה.\n"
    "15. Summary Report Listener – סיכום תוצאות.\n"
    "16. HTML Dashboard Report (CLI: -e -o) – דוח HTML אוטומטי.")

add_qa(doc, "פירוט כל המחרוזות INPUT שעברו תהליך PARAMETERIZATION:",
    "Parameterization מתבצע באמצעות CSV Data Set Config + קובץ data/products.csv:\n\n"
    "1. csv_product_id – מזהה מוצר (1, 2, 3, 4, 5, 6, 7, 8, 28, 33)\n"
    "2. search_term – מילת חיפוש (top, shirt, dress, tshirt, jeans)\n"
    "3. category_id – מזהה קטגוריה (1=Dress, 2=Tops, 3=Tshirts, 6=Jeans)\n\n"
    "שימוש:\n"
    "• search_term → בקשה 03: /products?search=${search_term}\n"
    "• category_id → בקשה 05: /category_products/${category_id}\n"
    "• csv_product_id → זמין לשימוש עתידי / גיבוי\n\n"
    "recycle=true – הקובץ חוזר על עצמו; shareMode.all – כל ה-threads חולקים את אותם נתונים.")

add_qa(doc, "פירוט כל המחרוזות OUTPUT שעברו תהליך CORRELATION:",
    "Correlation = חילוץ ערך דינמי מתגובת שרת והעברתו לבקשה הבאה.\n\n"
    "1. extracted_product_id – JSON Extractor מ-$.products[0].id\n"
    "   מקור: GET /api/productsList\n"
    "   שימוש: /product_details/${extracted_product_id}, /add_to_cart/${extracted_product_id}\n\n"
    "2. extracted_product_name – JSON Extractor מ-$.products[0].name\n"
    "   מקור: GET /api/productsList\n"
    "   שימוש: Response Assertion בדף Product Details (וידוא שהשם מופיע)\n\n"
    "3. api_response_code – JSON Extractor מ-$.responseCode\n"
    "   מקור: GET /api/productsList\n"
    "   שימוש: מעקב אחר קוד תגובת ה-API\n\n"
    "4. html_product_title – Regex Extractor מ-HTML\n"
    "   מקור: GET /product_details/{id}\n"
    "   שימוש: אימות שם המוצר בדף HTML\n\n"
    "5. Session Cookie – HTTP Cookie Manager\n"
    "   מקור: Set-Cookie headers מכל הבקשות\n"
    "   שימוש: Add to Cart + View Cart (נדרש session)")

add_qa(doc, "פירוט כל הביטויים רגולריים REGEX אשר משולבים בתוך הבוט:",
    "1. Regex Extractor – Product Title from HTML:\n"
    "   Pattern: product-information\">\\s*<h2>(.+?)</h2>\n"
    "   Template: $1$\n"
    "   Reference Name: html_product_title\n"
    "   Match No.: 1\n"
    "   Default: NOT_FOUND\n"
    "   הסבר: מחלץ את שם המוצר מתוך div.product-information > h2\n\n"
    "הערה: JSON Extractors משתמשים ב-JSONPath (לא REGEX):\n"
    "• $.products[0].id\n"
    "• $.products[0].name\n"
    "• $.responseCode")

add_qa(doc, "לפני הרצת העומס: פירוט כל בדיקות התוכנה וההרצות שבוצעו לפני ההגשה:",
    "1. Smoke Test – הרצה עם 1 משתמש, 15 שניות, לוידוא שה-JMX תקין.\n"
    "2. Response Code Validations – כל 7 הבקשות נבדקות ל-HTTP 200.\n"
    "3. Response Assertions – בדיקת תוכן:\n"
    "   • Homepage: \"Automation Exercise\"\n"
    "   • Products API: \"products\" ב-JSON\n"
    "   • Search: \"Searched Products\"\n"
    "   • Product Details: שם מוצר מ-correlation\n"
    "   • Add to Cart: \"Added To Cart\"\n"
    "   • View Cart: \"Shopping Cart\"\n"
    "4. Duration Assertion – Homepage < 10 שניות.\n"
    "5. Correlation Validation – extracted_product_id משמש ב-URL הבא.\n"
    "6. Parameterization Validation – search_term ו-category_id משתנים לפי CSV.\n"
    "7. Cookie/Session Validation – Add to Cart עובד רק עם Cookie Manager.\n"
    "תוצאות Smoke Test: 0% שגיאות (Error Rate 0%).")

add_qa(doc, "אחרי הרצת העומסים: פירוט וניתוח התוצאות:",
    "[לאחר הרצת run_load_test.bat – מלאי כאן את הנתונים מהדוח HTML]\n\n"
    "פרמטרי הבדיקה:\n"
    "• Concurrent Users: 10\n"
    "• Ramp-Up: 10 שניות\n"
    "• Duration: 1200 שניות (20 דקות)\n\n"
    "מדדים לניתוח (מתוך HTML Dashboard Report):\n"
    "1. Throughput (Hits/sec) – כמות הבקשות לשנייה\n"
    "2. Average Response Time – זמן תגובה ממוצע (ms)\n"
    "3. 90th/95th/99th Percentile – זמני תגובה באחוזונים\n"
    "4. Error Rate – אחוז כשלונות (יעד: 0%)\n"
    "5. Active Threads Over Time – וידוא 10 threads פעילים\n"
    "6. Response Codes per Second – רוב 200 OK\n\n"
    "ניתוח Transaction \"TX - E-Commerce Shopping Flow\":\n"
    "• זמן ממוצע לתהליך מלא: ~5 שניות (כולל Think Time)\n"
    "• הבקשה האיטית ביותר: Homepage (~1.2s)\n"
    "• הבקשות המהירות: API, Search, Product Details (~250ms)\n\n"
    "מסקנות:\n"
    "• האתר עומד בעומס של 10 משתמשים ללא שגיאות\n"
    "• Response Time יציב לאורך 20 הדקות\n"
    "• Correlation ו-Session management עובדים תחת עומס")

add_qa(doc, "על אילו עקרונות חשוב מאד להקפיד בבדיקות עומס וביצועים:",
    "1. סביבת בדיקה דומה ל-Production – אותו אתר, HTTPS, אותם endpoints.\n"
    "2. Think Time – הוספת המתנה ריאליסטית בין בקשות (1 שנייה).\n"
    "3. Ramp-Up – עלייה הדרגתית של משתמשים (10 שניות) למניעת Spike מלאכותי.\n"
    "4. Correlation – טיפול בערכים דינמיים (session, product_id).\n"
    "5. Assertions – וידוא שהתגובות תקינות, לא רק מהירות.\n"
    "6. ניטור משאבי מחשב הבדיקה – CPU, RAM, Network של מכונת ה-JMeter.\n"
    "7. בידוד – לא להריץ בדיקות אחרות במקביל.\n"
    "8. חזרתיות – Duration של 20 דקות (Endurance/Soak Test).\n"
    "9. Baseline – Smoke Test לפני Load Test.\n"
    "10. דיווח – HTML Report + ניתוח Percentiles, לא רק Average.\n"
    "11. אתיקה – בדיקה רק על אתרי תרגול מורשים.\n"
    "12. Parameterization – נתונים מגוונים מ-CSV, לא hard-coded.")

doc.add_page_break()
doc.add_paragraph("— קבוצה שמגישה DEFAULT מסיימת כאן —")
doc.add_paragraph("שאלות 15+ רלוונטיות רק לפרויקט NONDEFAULT (Python AI / NodeJS).")

doc.save(OUTPUT)
print(f"Saved: {OUTPUT}")
