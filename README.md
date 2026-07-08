# NFT Final Project - Apache JMeter Load Testing

SCE course: **Non-Functional Software Testing and Automation with AI (NFT)**  
Project type: **DEFAULT - Apache JMeter**

## Team

| Name | ID | Email |
|------|----|-------|
| Shhd Jbareen | 213626062 | shhdjb@ac.sce.ac.il |
| Rana Younis | 213854714 | ranayo@ac.sce.ac.il |
| ENAS ZREKAT | 213490121 | enaszrekat0@gmail.com |

See also: `CREDITS.TXT`

## Website Tested

[Automation Exercise](https://automationexercise.com)

## Tools

- Apache JMeter 5.6.3
- Java 64-bit
- Windows batch scripts

## Business Process

The JMeter test plan simulates a 7-step e-commerce flow:

1. Homepage (`GET /`)
2. Products API (`GET /api/productsList`)
3. Product search (`GET /products?search={search_term}`)
4. Product details (`GET /product_details/{extracted_product_id}`)
5. Category page (`GET /category_products/{category_id}`)
6. Add to cart (`GET /add_to_cart/{extracted_product_id}`)
7. View cart (`GET /view_cart`)

Implemented JMeter features:

- CSV parameterization (`data/products.csv`)
- JSON extractors and correlation
- Regex extractor for HTML product title
- Response assertions (HTTP 200 and content checks)
- JSONPathAssertion on `/api/productsList` (`$.products`)
- Duration assertion on homepage
- 1-second think time
- Transaction Controller for the full business flow

## Setup

1. Install Java 64-bit
2. Download [Apache JMeter 5.6.3](https://jmeter.apache.org/download_jmeter.cgi)
3. Extract to `tools/apache-jmeter-5.6.3/`

## How to Run

### Smoke test

```bat
scripts\run_smoke_test.bat
```

### Load test (10 users, 20 minutes)

```bat
scripts\run_load_test.bat
```

### Generate HTML report

The load-test script already generates the HTML dashboard report with:

```bat
jmeter -n -t test-plans\automationexercise_load_test.jmx -l results\load_test_results.jtl -e -o results\html_report
```

Open: `results\html_report\index.html`

### Export HTML report to PDF

```bat
scripts\export_report_to_pdf.bat
```

Output: `results\load_test_report.pdf`

## Results Summary

Load test configuration:

- 10 concurrent virtual users
- Ramp-up: 10 seconds
- Duration: 1200 seconds (20 minutes)
- Think time: 1 second

Recorded results:

| Metric | Value |
|--------|-------|
| Error rate | 0% |
| HTTP requests | 9,380 |
| Full business-process iterations | 1,344 |
| Throughput | 7.82 requests/sec |
| Average response time | 272 ms |
| Average transaction time | 1,890 ms |
| P90 / P95 / P99 | 2,062 / 2,177 / 2,672 ms |

Artifacts:

- `results/load_test_results.jtl`
- `results/html_report/index.html`
- `results/load_test_report.pdf`

## GitHub

https://github.com/Shhdjb/nft-jmeter-final-project

## Submission Contents

- `CREDITS.TXT`
- `submission/NFT_SUBMISSION_FILLED.docx`
- `submission/MOODLE_CHECKLIST.md`
- `submission/nft-jmeter-final-project.zip`
- `test-plans/automationexercise_load_test.jmx`
- `data/products.csv`
- `scripts/*.bat`
- `results/load_test_results.jtl`
- `results/html_report/`
- `results/load_test_report.pdf`
- `screenshots/` (4 website screenshots)

## Limitations

- PerfMon server monitoring was not implemented because the team had no access to the remote website infrastructure.
- Payment and checkout are out of scope for this business process.
