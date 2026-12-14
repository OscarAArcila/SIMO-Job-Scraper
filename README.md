# SIMO Job Offers Scraper

A Python web scraper that automatically collects civil-service job offers from **SIMO** (Sistema de Información de Mercado de Ofertas), the official Colombian public employment portal operated by the CNSC (*Comisión Nacional del Servicio Civil*), and exports them to a structured Excel file.

---

## Table of Contents

- [Overview](#overview)
- [Features](#features)
- [Requirements](#requirements)
- [Installation](#installation)
- [Usage](#usage)
- [Configuration](#configuration)
- [How It Works](#how-it-works)
- [Output Format](#output-format)
- [Project Structure](#project-structure)
- [Architecture & Design Decisions](#architecture--design-decisions)
- [Troubleshooting](#troubleshooting)
- [Limitations & Known Issues](#limitations--known-issues)
- [Contributing](#contributing)
- [License](#license)
- [Disclaimer](#disclaimer)

---

## Overview

SIMO hosts thousands of public-sector job offers across Colombia. Each offer typically includes information such as the job title, level, denomination, grade, code, OPEC number, entity ID, salary, application deadline, required studies, required experience, and — critically — **one or more geographic locations** with their respective vacancy counts.

Manually copying all of this data is slow and error-prone. This scraper automates the entire process:

1. Launches a headless Chrome browser.
2. Navigates to the SIMO offer portal.
3. Detects how many result pages exist.
4. Iterates through every page and every offer.
5. Extracts 18 fields per offer.
6. Splits offers with multiple locations into **one row per location**.
7. Writes everything to a `.xlsx` file.

The result is a clean, analysis-ready spreadsheet that can be loaded into Excel, Google Sheets, pandas, Power BI, or any other data tool.

---

## Features

- **Fully automated** — one command runs the entire pipeline end to end.
- **Headless browser support** — runs invisibly by default (`HEADLESS = True`), useful for servers and CI environments.
- **Robust field extraction** — uses CSS selectors anchored to accessibility labels (`aria-label`) instead of fragile absolute XPath paths, so the scraper keeps working when the site adds new fields.
- **Multi-location handling** — an offer with N locations becomes N rows, each preserving the full offer metadata plus the specific location's department, municipality, and vacancy count.
- **Pagination aware** — reads the total page count directly from the SIMO grid footer and paginates until the last page.
- **Intelligent page-change detection** — instead of a fixed `sleep()`, it waits until the first row ID on the page actually changes, making pagination both fast and reliable.
- **Crash-resilient** — results are saved in a `finally` block, so even if scraping fails halfway through, the data collected so far is preserved.
- **Extensible** — all selectors, field names, and configuration options live in clearly labeled constants at the top of `main.py`.
- **Test mode** — set `PAGE_LIMIT` to a small number to validate the scraper without downloading the entire dataset.
- **Empty-value normalization** — missing fields are consistently set to `"N/A"` (configurable via `EMPTY_VALUE`).

---

## Requirements

- **Python** `>= 3.11` (declared in `pyproject.toml`)
- **Google Chrome** or **Chromium** installed on the system
- **ChromeDriver** compatible with your Chrome version (Selenium 4.6+ handles driver management automatically in most cases)

### Python dependencies

| Package   | Version     | Purpose                          |
|-----------|-------------|----------------------------------|
| `selenium`| `>= 4.51.0` | Browser automation               |
| `pandas`  | `>= 3.0.6`  | DataFrames and Excel export      |
| `openpyxl`| `>= 3.1.5`  | `.xlsx` writing engine for pandas|

---

## Installation

### Option 1 — With [`uv`](https://github.com/astral-sh/uv) (recommended)

`uv` will read `pyproject.toml` and `uv.lock` and create a reproducible environment:

```bash
# Clone the repository
git clone https://github.com/<your-username>/simoscript.git
cd simoscript

# Install dependencies into a virtual environment
uv sync
```

Run the scraper:

```bash
uv run python main.py
```

### Option 2 — With plain `pip`

```bash
git clone https://github.com/<your-username>/simoscript.git
cd simoscript

python -m venv .venv
source .venv/bin/activate      # On Windows: .venv\Scripts\activate

pip install "selenium>=4.51.0" "pandas>=3.0.6" "openpyxl>=3.1.5"
```

Run the scraper:

```bash
python main.py
```

### Chromium on Linux

The script currently sets an explicit binary path for Chromium:

```python
options.binary_location = "/usr/bin/chromium-browser"
```

If you are on Ubuntu/Debian and Chromium is installed via `snap`, the path may be `/snap/bin/chromium`. Adjust the line in `create_driver()` accordingly, or install Google Chrome and remove that line.

```bash
# Ubuntu/Debian (Chromium via apt)
sudo apt install chromium-browser chromium-chromedriver

# macOS (Google Chrome)
brew install --cask google-chrome
```

---

## Usage

### Basic run

```bash
python main.py
```

The scraper will:

1. Open a headless Chrome window.
2. Navigate to `https://simo.cnsc.gov.co/#ofertaEmpleo`.
3. Dismiss the site's informational popup.
4. Read the total number of pages.
5. Loop through every offer on every page.
6. Write results to `simo_job_offers.xlsx` in the current directory.

You will see progress output like:

```
Pages to read: 358
Page 1/358 - offer 1/10 (OPEC 123456, 3 location(s))
Page 1/358 - offer 2/10 (OPEC 123457, 1 location(s))
...
Saved 12847 rows (one per offer location) to simo_job_offers.xlsx
Finished in 1842.73 seconds
```

### Quick test run

Before scraping the entire portal, validate the setup by limiting the scraper to a handful of pages. Edit `PAGE_LIMIT` in `main.py`:

```python
PAGE_LIMIT = 3   # Scrape only the first 3 pages
```

Then run:

```bash
python main.py
```

### Watching the browser

To debug the scraper visually, disable headless mode:

```python
HEADLESS = False
```

The Chrome window will remain visible during scraping, so you can watch each field being read.

---

## Configuration

All tunable values live in the **Configuration** section of `main.py`. Nothing is hardcoded deep inside functions.

| Constant                | Default                              | Description                                                                 |
|-------------------------|--------------------------------------|-----------------------------------------------------------------------------|
| `SIMO_URL`              | `https://simo.cnsc.gov.co/#ofertaEmpleo` | The page to scrape.                                                     |
| `OUTPUT_FILE`           | `simo_job_offers.xlsx`               | Name of the generated Excel file.                                           |
| `PAGE_LIMIT`            | `None`                               | `None` = all pages. Set to an integer to scrape only the first *N* pages.   |
| `HEADLESS`              | `True`                               | `True` = invisible Chrome; `False` = visible Chrome (useful for debugging). |
| `WAIT_TIMEOUT_SECONDS`  | `25`                                 | Maximum time to wait for page elements to appear.                          |
| `EMPTY_VALUE`           | `"N/A"`                              | Placeholder used when a field is missing or cannot be found.                |

### Field mapping

The 18 columns are defined in three dictionaries, one per section of the page:

#### `HEADER_FIELDS` — always-visible fields

| Column name             | Page label                    |
|-------------------------|-------------------------------|
| `title`                 | (link text)                   |
| `level`                 | `Nivel:`                      |
| `denomination`          | `Denominación:`               |
| `grade`                 | `Grado:`                      |
| `code`                  | `Código:`                     |
| `opec_number`           | `Número OPEC:`                |
| `entity_id`             | `ID único entidad:`           |
| `salary`                | `Asignación salarial:`        |
| `salary_validity`       | `Vigencia salarial:`          |
| `call_name`             | (call name text)              |
| `disability_type`       | `Empleo Discapacidad:`        |
| `registration_deadline` | `Cierre de inscripciones:`    |
| `total_vacancies`       | `Total de vacantes del empleo:` |

#### `DETAIL_FIELDS` — fields from the expandable detail panel

| Column name   | Label prefix   |
|---------------|----------------|
| `studies`     | `estudio`      |
| `experience`  | `experiencia`  |

#### `LOCATION_FIELDS` — per-location fields

| Column name           | Label prefix      |
|-----------------------|-------------------|
| `department`          | `dependencia`     |
| `municipality`        | `municipio`       |
| `location_vacancies`  | `total vacantes`  |

The final column order is:

```
title, level, denomination, grade, code, opec_number, entity_id,
salary, salary_validity, call_name, disability_type,
registration_deadline, total_vacancies,
studies, experience,
department, municipality, location_vacancies
```

---

## How It Works

### 1. Driver setup

`create_driver()` configures Selenium's Chrome driver. If `HEADLESS = True`, it passes `--headless=new`, `--no-sandbox`, and `--disable-dev-shm-usage` — flags commonly needed inside Docker containers and CI environments.

### 2. Page navigation and popup dismissal

After `driver.get(SIMO_URL)`, `read_total_pages()` first waits for the site's informational popup close button (an XPath selector) and clicks it. Only then does it read the last page link.

### 3. Reading the total page count

The SIMO grid footer contains a pagination control. The last numbered page link has text equal to the total page count (e.g., `"358"`). The scraper extracts the digits with a regex:

```python
match = re.search(r"\d+", last_page_link.get_attribute("textContent") or "")
```

### 4. Row-by-row iteration

Each offer is a `.dgrid-row` element inside the `#dgrid_1` grid. For every row, `scrape_offer()` calls three helpers:

- `read_header_field()` — finds one field by its CSS selector, then extracts only its **own text** via JavaScript (to avoid including nested elements like the entity ID inside the OPEC field).
- `read_detail_field()` — searches the row's detail panel for a label (e.g., `Estudio:`) and returns the text of the element immediately following it.
- `read_locations()` — runs a JavaScript loop that walks every label in the detail panel, grouping labels into location dictionaries whenever a repeated key appears (e.g., a second `dependencia` signals a new location).

### 5. Pagination

`go_to_next_page()` remembers the `id` of the first row before clicking "next", then polls until the first row's `id` changes. This guarantees the browser has actually finished loading the next page before scraping continues — no arbitrary timeouts.

### 6. Data assembly

`scrape_offer()` returns a **list of dictionaries** — one per location — via dictionary unpacking:

```python
return [{**offer, **location} for location in read_locations(driver, row)]
```

The `offers` list accumulates all rows across all pages and offers.

### 7. Excel export

`save_to_excel()` builds a `pandas.DataFrame` with `columns=COLUMN_ORDER` to enforce the schema, then writes it with `to_excel(..., index=False)`.

---

## Output Format

The output is a standard `.xlsx` file with **one row per (offer × location)** pair.

### Column reference

| Column                  | Type   | Description                                                     |
|-------------------------|--------|-----------------------------------------------------------------|
| `title`                 | string | Big heading of the offer (e.g., `AUXILIAR ADMINISTRATIVO`).     |
| `level`                 | string | Job level (e.g., `Asistencial`, `Profesional`).                 |
| `denomination`          | string | The `Denominación:` line (often equals `title`).                |
| `grade`                 | string | Grade number.                                                   |
| `code`                  | string | Job code.                                                       |
| `opec_number`           | string | Unique OPEC identifier for the offer.                           |
| `entity_id`             | string | Unique identifier of the hiring entity.                         |
| `salary`                | string | Salary assignment.                                              |
| `salary_validity`       | string | Salary validity period.                                         |
| `call_name`             | string | Name of the call/convocatoria.                                  |
| `disability_type`       | string | Disability type (often `N/A`).                                  |
| `registration_deadline` | string | Application close date.                                         |
| `total_vacancies`       | string | Total vacancies across **all** locations of the offer.          |
| `studies`               | string | Required studies.                                               |
| `experience`            | string | Required experience.                                            |
| `department`            | string | Department of this specific location.                           |
| `municipality`          | string | Municipality of this specific location.                         |
| `location_vacancies`    | string | Vacancies at this specific location.                            |

### Example

An offer with three locations produces three rows like:

| title | level | ... | department | municipality | location_vacancies |
|-------|-------|-----|------------|--------------|---------------------|
| AUXILIAR ADMINISTRATIVO | Asistencial | ... | Bogotá D.C. | Bogotá D.C. | 2 |
| AUXILIAR ADMINISTRATIVO | Asistencial | ... | Antioquia | Medellín | 1 |
| AUXILIAR ADMINISTRATIVO | Asistencial | ... | Valle del Cauca | Cali | 1 |

Every offer-level field is duplicated identically across all three rows.

---

## Project Structure

```
simoscript/
├── main.py              # The scraper (single-file implementation)
├── pyproject.toml       # Project metadata and dependency declarations
├── uv.lock              # Locked dependency graph for reproducible installs
├── README.md            # This file
└── simo_job_offers.xlsx # Generated output (created at runtime)
```

---

## Architecture & Design Decisions

This project is intentionally a single file so that non-technical maintainers (e.g., public-sector analysts) can read it end to end without jumping between modules. It is heavily commented for the same reason.

Key design choices and their rationale:

### CSS selectors over absolute XPath

Older versions of this scraper used absolute XPath paths like `/html/body/div[4]/div[2]/...`. Any layout change on SIMO would shift every path and silently read the wrong field. This version anchors each field to the **accessible label** printed before its value (`aria-label`, or label text), which is stable and semantically meaningful.

### Own-text extraction

Some fields (notably `opec_number` and `call_name`) contain nested `<span>` elements. Reading `element.text` would concatenate child text into the parent value. The scraper therefore executes a small JavaScript snippet (`OWN_TEXT_SCRIPT`) that filters `childNodes` to only `Node.TEXT_NODE` instances.

### Hidden detail panels

Offer details (studies, experience, locations) live inside a collapsible panel that is *present in the DOM but visually hidden*. JavaScript-based extraction (`LABELED_VALUE_SCRIPT`, `LOCATIONS_SCRIPT`) reads this hidden text without needing to click "expand" on every offer — a massive performance win.

### Change-detection pagination

`go_to_next_page()` does not use `time.sleep()`. It records the first row's `id` before clicking "next" and waits for `rows[0].id` to differ. This works regardless of network speed and avoids both flaky under-waiting and wasteful over-waiting.

### Multi-location expansion

The page shows locations as a sequence of labeled pairs:

```
Dependencia: X, Municipio: Y, Total vacantes: Z
Dependencia: X2, Municipio: Y2, Total vacantes: Z2
```

Some offers put each location on its own line; others pack several into one line. `LOCATIONS_SCRIPT` detects a new location whenever a label repeats, so it handles both layouts and even tolerates missing labels.

### Fail-safe saving

`main()` wraps everything in `try/finally`. The `finally` block calls `save_to_excel(offers)` **and** `driver.quit()`. Even if the scraper crashes on page 217, the data from pages 1–216 is preserved in the `.xlsx` file.

### `EMPTY_VALUE` normalization

Missing fields are consistently set to `"N/A"` — not empty strings, not `NaN`. This makes downstream filtering trivial (`df[df["disability_type"] != "N/A"]`) and avoids inconsistencies introduced by pandas' type coercion.

---

## Troubleshooting

### `selenium.common.exceptions.WebDriverException: Message: 'chromium-browser' executable needs to be in PATH`

The `options.binary_location` line in `create_driver()` points to `/usr/bin/chromium-browser`, which may not exist on your system. Options:

- Install Chromium to that path:
  ```bash
  sudo apt install chromium-browser
  ```
- Edit the path in `main.py` to match your installation:
  ```python
  options.binary_location = "/snap/bin/chromium"   # snap install
  # or
  options.binary_location = "/usr/bin/google-chrome"
  ```
- Or delete the line entirely and let Selenium find Chrome automatically.

### `TimeoutException` on popup close

If SIMO changes its popup markup, the XPath selector used in `read_total_pages()` may stop matching. Inspect the page in DevTools and update the `By.XPATH` selector accordingly.

### `TimeoutException` on `LAST_PAGE_LINK_SELECTOR`

The pagination footer may not have appeared yet, or the selector has changed. Increase `WAIT_TIMEOUT_SECONDS` or update `LAST_PAGE_LINK_SELECTOR`.

### Empty `simo_job_offers.xlsx` or only 1 page scraped

If `read_total_pages()` cannot find digits in the last-page link, it prints a warning and returns `1`. Make sure the popup closed successfully before the page count is read.

### The scraper hangs at page 1 forever

The `first_row_changed()` predicate waits indefinitely for a row `id` that never changes. This can happen if SIMO shows a "no results" state or a maintenance page. Set `WAIT_TIMEOUT_SECONDS` to a reasonable value and monitor the first run.

---

## Limitations & Known Issues

- **Single-threaded** — offers are scraped sequentially. For a portal with hundreds of pages and thousands of offers, a full run can take over an hour. Parallelization is non-trivial with Selenium and was deliberately omitted for reliability.
- **Site-dependent selectors** — SIMO markup changes will break the scraper. Field selectors are centralized so that fixes are localized, but they will still be required.
- **No retry logic** — if a page fails to load, the scraper will raise and the `finally` block will save partial results. There is no automatic retry.
- **English/Python naming** — page labels are Spanish (as they are on SIMO); column names are English to make the output internationally usable.
- **No incremental save** — the Excel file is written once at the end. Very long runs hold all rows in memory. For a multi-day run, consider saving to disk incrementally.
- **Free-text output** — every column is a string. No type coercion is applied to dates, numbers, or salary amounts. This is intentional (salary formats vary widely) but means further cleaning is left to the consumer.

---

## Contributing

Contributions are welcome, especially:

- **Selector fixes** when SIMO changes its page structure.
- **Performance improvements** that preserve stability.
- **Additional fields** (e.g., salary frequency, entity name, offer URL).
- **Tests** — the current project has no test coverage; integration tests against a mock SIMO page would be valuable.

Please open an issue describing the change before submitting a large pull request.

---

## License

This project is provided as-is. Add your preferred license here (e.g., MIT, Apache-2.0) before publishing to GitHub.

---

## Disclaimer

This scraper is intended for **personal, academic, and research use**. It accesses a publicly available government website. Users are responsible for:

- Respecting the site's **terms of service** and **robots.txt**.
- Not overloading the server (avoid running many instances simultaneously).
- Complying with **Colombian data-protection law** (Ley 1581 de 2012) if the scraped data is redistributed.
- Verifying any data before using it for decisions — scraped values may be outdated or inaccurate if the site changes between runs.

The authors assume no liability for misuse of this tool.
