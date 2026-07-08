# -*- coding: utf-8 -*-
"""Build the complete SCE NFT submission package."""
from __future__ import annotations

import glob
import os
import shutil
import sys
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt

PROJECT_ROOT = Path(__file__).resolve().parents[1]
SUBMISSION_DIR = PROJECT_ROOT / "submission"
OUTPUT_DOCX = SUBMISSION_DIR / "NFT_SUBMISSION_FILLED.docx"
OUTPUT_ZIP = SUBMISSION_DIR / "nft-jmeter-final-project.zip"
TEMPLATE = Path(glob.glob(r"C:\Users\Shhd\Downloads\2025*NFT.docx")[0])

GITHUB_URL = "https://github.com/Shhdjb/nft-jmeter-final-project"
TEAM = [
    ("Shhd", "Jbareen", "213626062", "shhdjb@ac.sce.ac.il"),
    ("Rana", "Younis", "213854714", "ranayo@ac.sce.ac.il"),
    ("ENAS", "ZREKAT", "213490121", "enaszrekat0@gmail.com"),
]
RESPONSIBILITIES = (
    "Shhd Jbareen: JMeter test plan design, business process implementation, correlation, "
    "GitHub repository organization.\n"
    "Rana Younis: CSV parameterization, assertions, screenshots, Word submission documentation.\n"
    "ENAS ZREKAT: scripts, smoke/load execution support, HTML/PDF report handling, Moodle ZIP packaging."
)

ANSWERS = {
    11: (
        "Project topic: Load and Performance Testing on an e-commerce website using Apache JMeter "
        "(DEFAULT). 10 concurrent virtual users for 20 minutes. "
        f"GitHub: {GITHUB_URL}"
    ),
    13: "Other project: NONDEFAULT - Not applicable. Submitted project type: DEFAULT (Apache JMeter).",
    17: "Individual responsibilities:\n" + RESPONSIBILITIES,
    18: "Team approval date by course instructor: 16/06/2026",
    19: "Project submission date: 10/07/2026",
    23: "Website selected for NFT testing: https://automationexercise.com",
}

USE_CASES = [
    'Business process: "E-Commerce Shopping Flow" - 7 steps:',
    "Step 1 - GET / : Homepage of Automation Exercise.",
    "Step 2 - GET /api/productsList : Products API (JSON). Correlation extracts product_id and product_name.",
    "Step 3 - GET /products?search={search_term} : Parameterized product search from CSV.",
    "Step 4 - GET /product_details/{extracted_product_id} : Product details using correlated ID.",
    "Step 5 - GET /category_products/{category_id} : Category page using CSV category_id.",
    "Step 6 - GET /add_to_cart/{extracted_product_id} : Add to cart. Step 7 - GET /view_cart : View cart.",
]

JMETER_FUNCTIONS = [
    "Test Plan, HTTP Request Defaults, HTTP Header Manager, HTTP Cookie Manager, HTTP Cache Manager.",
    "CSV Data Set Config - parameterization from data/products.csv.",
    "Thread Group - 10 threads, Ramp-Up 10 seconds, Duration 1200 seconds, Scheduler enabled.",
    "Transaction Controller - groups all 7 business-process steps into one transaction.",
    "7 HTTP Request Samplers - one GET request per business step.",
    "JSON PostProcessor extractors: extracted_product_id, extracted_product_name, api_response_code.",
    "Regex Extractor, Response Assertions, JSONPathAssertion, Duration Assertion, Constant Timer, HTML Dashboard (-e -o).",
]

PARAMETERIZATION = [
    "Parameterization via CSV Data Set Config and data/products.csv:",
    "1. csv_product_id - product IDs (1, 2, 3, 4, 5, 6, 7, 8, 28, 33).",
    "2. search_term - search words (top, shirt, dress, tshirt, jeans) -> /products?search=${search_term}.",
    "3. category_id - category IDs (1=Dress, 2=Tops, 3=Tshirts, 6=Jeans) -> /category_products/${category_id}.",
    "recycle=true and shareMode.all are enabled for realistic repeated data usage.",
    "Purpose: avoid hard-coded values and run varied realistic scenarios.",
    "JMX file: test-plans/automationexercise_load_test.jmx",
]

CORRELATION = [
    "Correlation = extract a dynamic value from a server response and reuse it in later requests:",
    "1. extracted_product_id - JSONPath $.products[0].id from /api/productsList -> product_details, add_to_cart.",
    "2. extracted_product_name - JSONPath $.products[0].name -> product page assertion.",
    "3. api_response_code - JSONPath $.responseCode - API validity tracking.",
    "4. html_product_title - Regex from HTML: product-information\">\\s*<h2>(.+?)</h2>",
    "5. Session Cookie - HTTP Cookie Manager stores Set-Cookie for cart operations.",
    "Without correlation, fixed product_id values would not represent real user behavior.",
]

REGEX = [
    "Regex Extractor - Product Title from HTML:",
    'Pattern: product-information">\\s*<h2>(.+?)</h2>',
    "Template: $1$ | Reference: html_product_title | Match No.: 1 | Default: NOT_FOUND",
    "Purpose: extract product title from HTML for data integrity validation.",
    "JSON extractors use JSONPath: $.products[0].id, $.products[0].name, $.responseCode.",
    "JSONPathAssertion on /api/productsList verifies $.products exists in the JSON response.",
]

BEFORE_LOAD = [
    "1. Smoke Test - 1 user, short duration - validates JMX before load test.",
    "2. Response Code Validations - all 7 requests assert HTTP 200.",
    "3. Response Body Assertions - homepage, products API, search, product name, cart pages.",
    "4. JSONPathAssertion - verifies products array exists in API JSON response.",
    "5. Duration Assertion - homepage response under 10 seconds.",
    "6. Correlation Validation - extracted_product_id is reused in later URLs.",
    "7. Parameterization Validation - search_term and category_id vary from CSV.",
    "8. Cookie/Session Validation - add to cart works only with HTTP Cookie Manager.",
    "Smoke test result: 0% errors.",
]

AFTER_LOAD = [
    "Run: 10 users | Ramp-Up 10 seconds | Duration 1200 seconds (20 minutes) | Error Rate: 0.00%",
    "HTML report: results/html_report/index.html | Results file: results/load_test_results.jtl",
    "Total HTTP requests: 9,380 | Throughput: 7.82 req/sec | Average response time: 272 ms",
    'Transaction "TX - E-Commerce Shopping Flow": 1,344 iterations | Average 1,890 ms',
    "Percentiles: P90=2,062 ms | P95=2,177 ms | P99=2,672 ms | Throughput=1.12 flows/sec",
    "Per sampler averages: Homepage 277 ms | API 303 ms | Search 264 ms | Details 263 ms | Category 264 ms | Cart 249+253 ms",
    "All requests completed with 0% errors. Correlation and session handling remained stable.",
]

PRINCIPLES = [
    "1. Think Time - realistic 1-second pause between iterations.",
    "2. Gradual Ramp-Up - 10 seconds to avoid artificial spikes.",
    "3. Correlation - handle dynamic values such as product_id and session cookies.",
    "4. Assertions - validate response correctness, not only speed.",
    "5. Parameterization - varied data from CSV instead of hard-coded values.",
    "6. Endurance test - 20-minute duration (soak test).",
    "7. Baseline smoke test before load test; report using HTML dashboard and percentiles.",
]

ENGLISH_SECTIONS = [
    ("A. Executive Summary", (
        "This project evaluates the performance and load behavior of automationexercise.com using "
        "Apache JMeter. The test simulates a realistic e-commerce user flow including homepage access, "
        "product search, product details, category browsing, adding a product to cart, and viewing the cart. "
        "The final load test used 10 concurrent virtual users for 20 minutes and completed with 0% errors."
    )),
    ("B. Scope", (
        "In scope: homepage, products API, product search, product details page, category products page, "
        "add to cart, view cart, session cookies, parameterization, correlation, assertions, load test, "
        "and dashboard report.\n"
        "Out of scope: login/registration, payment, real checkout, server-side infrastructure monitoring "
        "(PerfMon), and the Python AI / ML option."
    )),
    ("C. Test Environment", (
        "Tooling and artifacts:\n"
        "- Apache JMeter 5.6.3\n"
        "- Java\n"
        "- Windows batch scripts\n"
        "- Website: https://automationexercise.com\n"
        "- JMX: test-plans/automationexercise_load_test.jmx\n"
        "- CSV data: data/products.csv\n"
        "- Results: results/load_test_results.jtl\n"
        "- HTML report: results/html_report/index.html\n"
        "- PDF report: results/load_test_report.pdf\n"
        f"- GitHub: {GITHUB_URL}"
    )),
    ("D. Business Process Description", (
        "The implemented 7-step flow represents a realistic e-commerce journey: the user opens the homepage, "
        "loads the products API, searches for products, opens product details, browses a category, adds a "
        "product to the cart, and views the cart. This process combines static pages, JSON API access, "
        "dynamic correlation, and session-based cart behavior."
    )),
    ("E. Parameterization", (
        "File: data/products.csv\n"
        "Columns: product_id, search_term, category_id\n"
        "Purpose: run different searches and categories instead of hard-coded values."
    )),
    ("F. Correlation", (
        "The product ID is dynamically extracted from /api/productsList using JSONPath $.products[0].id. "
        "The extracted product ID is reused in /product_details/{id} and /add_to_cart/{id}. "
        "The HTTP Cookie Manager maintains session state required for cart operations."
    )),
    ("G. REGEX", (
        "A Regex Extractor extracts the product title from the HTML product details page.\n"
        'Pattern: product-information">\\s*<h2>(.+?)</h2>\n'
        "Reference name: html_product_title"
    )),
    ("H. Assertions", (
        "HTTP 200 checks ensure valid responses. Content assertions verify expected page and API content. "
        "A JSONPathAssertion verifies that the products API response contains a products array. "
        "A duration assertion checks that the homepage responds in under 10 seconds. "
        "These assertions support functional correctness during load testing."
    )),
    ("I. Load Test Configuration", (
        "Threads/users: 10\n"
        "Ramp-up: 10 seconds\n"
        "Duration: 1200 seconds / 20 minutes\n"
        "Think time: 1 second\n"
        "A Transaction Controller wraps the full business process."
    )),
    ("J. Results and Analysis", (
        "Error rate: 0%\n"
        "HTTP requests: 9,380\n"
        "Full iterations: 1,344\n"
        "Throughput: 7.82 requests/sec\n"
        "Average response time: 272 ms\n"
        "Average transaction time: 1,890 ms\n"
        "P90: 2,062 ms\n"
        "P95: 2,177 ms\n"
        "P99: 2,672 ms\n\n"
        "The website remained stable under the required load. The 0% error rate shows functional stability "
        "during the test. The average HTTP response time of 272 ms indicates fast individual request handling. "
        "The average full transaction time of 1,890 ms is acceptable for a complete multi-step e-commerce flow. "
        "P90/P95/P99 values show that most transactions completed around 2-2.7 seconds, which is reasonable "
        "for the tested load level."
    )),
    ("K. Conclusion", (
        "The project meets the course Step 1-4 requirements for the DEFAULT Apache JMeter final project. "
        "Java and JMeter were used, a business process was implemented, extractors/assertions/correlation "
        "were added, and a 10-user/20-minute load test was executed with HTML and PDF reports. "
        "The result was stable, with 0% errors."
    )),
    ("L. Limitations", (
        "PerfMon server monitoring was not implemented because the team did not have access to the tested "
        "website infrastructure. The test covers a selected business process and does not include payment "
        "or checkout. Login and registration were intentionally excluded from the tested flow."
    )),
]

ZIP_ITEMS = [
    "CREDITS.TXT",
    "README.md",
    "test-plans/automationexercise_load_test.jmx",
    "data/products.csv",
    "scripts/run_smoke_test.bat",
    "scripts/run_load_test.bat",
    "scripts/export_report_to_pdf.bat",
    "results/load_test_results.jtl",
    "results/load_test_report.pdf",
    "results/html_report",
    "screenshots/01_homepage.png",
    "screenshots/02_products_search.png",
    "screenshots/03_product_details.png",
    "screenshots/04_shopping_cart.png",
    "submission/NFT_SUBMISSION_FILLED.docx",
    "submission/MOODLE_CHECKLIST.md",
]


def set_paragraph_text(paragraph, text: str) -> None:
    element = paragraph._element
    for child in list(element):
        if child.tag.endswith(("}r", "}hyperlink", "}fldSimple")):
            element.remove(child)
    paragraph.add_run(text)


def fill_lines(doc: Document, indices: range, lines: list[str]) -> None:
    for idx, line in zip(indices, lines):
        set_paragraph_text(doc.paragraphs[idx], line)


def fill_team_table(doc: Document) -> None:
    table = doc.tables[0]
    for row_idx, member in enumerate(TEAM, start=1):
        for col_idx, value in enumerate(member):
            table.rows[row_idx].cells[col_idx].text = value


def append_english_report(doc: Document) -> None:
    doc.add_page_break()
    title = doc.add_paragraph("NFT Final Project - English Technical Report")
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title.runs[0].bold = True
    title.runs[0].font.size = Pt(16)

    meta = [
        "Course: Non-Functional Software Testing and Automation with AI",
        "College: SCE - Shamoon College of Engineering",
        "Project type: DEFAULT - Apache JMeter",
        "Website tested: https://automationexercise.com",
        "Tool: Apache JMeter 5.6.3 + Java",
        f"GitHub repository: {GITHUB_URL}",
        "Submission date: 10/07/2026",
    ]
    for line in meta:
        doc.add_paragraph(line)

    doc.add_paragraph("")
    doc.add_paragraph("Team members:")
    for first, last, student_id, email in TEAM:
        doc.add_paragraph(f"- {first} {last} | ID {student_id} | {email}")

    doc.add_paragraph("")
    doc.add_paragraph("Team responsibilities:")
    doc.add_paragraph(RESPONSIBILITIES)

    for heading, body in ENGLISH_SECTIONS:
        heading_para = doc.add_paragraph()
        heading_run = heading_para.add_run(heading)
        heading_run.bold = True
        heading_run.font.size = Pt(13)
        doc.add_paragraph(body)


def build_word_document() -> None:
    shutil.copy2(TEMPLATE, OUTPUT_DOCX)
    doc = Document(OUTPUT_DOCX)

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
    fill_team_table(doc)
    append_english_report(doc)
    doc.save(OUTPUT_DOCX)


def validate_repository() -> list[str]:
    missing: list[str] = []
    checks = {
        "JMX": PROJECT_ROOT / "test-plans/automationexercise_load_test.jmx",
        "CSV": PROJECT_ROOT / "data/products.csv",
        "HTML report": PROJECT_ROOT / "results/html_report/index.html",
        "PDF report": PROJECT_ROOT / "results/load_test_report.pdf",
        "JTL": PROJECT_ROOT / "results/load_test_results.jtl",
        "Screenshot 1": PROJECT_ROOT / "screenshots/01_homepage.png",
        "Screenshot 2": PROJECT_ROOT / "screenshots/02_products_search.png",
        "Screenshot 3": PROJECT_ROOT / "screenshots/03_product_details.png",
        "Screenshot 4": PROJECT_ROOT / "screenshots/04_shopping_cart.png",
        "Word doc": OUTPUT_DOCX,
        "CREDITS": PROJECT_ROOT / "CREDITS.TXT",
    }
    for label, path in checks.items():
        if not path.exists():
            missing.append(f"{label}: {path}")

    try:
        ET.parse(PROJECT_ROOT / "test-plans/automationexercise_load_test.jmx")
    except ET.ParseError as exc:
        missing.append(f"JMX XML invalid: {exc}")

    csv_text = (PROJECT_ROOT / "data/products.csv").read_text(encoding="utf-8")
    if not csv_text.startswith("product_id,search_term,category_id"):
        missing.append("CSV header unexpected in data/products.csv")

    exe_files = list(PROJECT_ROOT.rglob("*.exe"))
    submission_exes = [
        p for p in exe_files
        if "tools" not in p.parts and ".git" not in p.parts
    ]
    if submission_exes:
        missing.append(f"Unexpected EXE files outside tools/: {submission_exes}")

    return missing


def create_zip() -> None:
    if OUTPUT_ZIP.exists():
        OUTPUT_ZIP.unlink()

    with zipfile.ZipFile(OUTPUT_ZIP, "w", compression=zipfile.ZIP_DEFLATED) as archive:
        for rel_path in ZIP_ITEMS:
            abs_path = PROJECT_ROOT / rel_path
            if abs_path.is_dir():
                for file_path in abs_path.rglob("*"):
                    if file_path.is_file():
                        archive.write(file_path, file_path.relative_to(PROJECT_ROOT).as_posix())
            else:
                archive.write(abs_path, rel_path.replace("\\", "/"))


def main() -> int:
    sys.stdout.reconfigure(encoding="utf-8")
    build_word_document()
    missing = validate_repository()
    create_zip()

    print("Built:", OUTPUT_DOCX)
    print("ZIP:", OUTPUT_ZIP)
    if missing:
        print("Missing or invalid items:")
        for item in missing:
            print(" -", item)
        return 1
    print("Validation: all required files present")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
