"""
SIMO job offers scraper
=======================

Temporary adapted for pop up window!

What this program does, step by step:

1. Opens Chrome (controlled by Python, not by a person).
2. Goes to the SIMO portal (the Colombian civil-service job offers website).
3. Reads how many pages of offers exist.
4. On every page, reads each job offer (18 fields, listed in COLUMN_ORDER).
   An offer can have several locations: the Excel file gets ONE ROW PER
   LOCATION, repeating the data of the offer on each of those rows.
5. Saves everything into an Excel file.

How to run it
-------------
Install the required libraries once (type this in a terminal):

    pip install selenium pandas openpyxl

Then run:

    python simo_job_scraper.py

How to read this file
---------------------
- Text between triple quotes (like this block) is a "docstring": a description
  of a file or a function.
- Lines starting with "#" are comments. Python ignores them completely; they
  exist only so that humans can understand the code.
"""

# =============================================================================
# IMPORTS
# =============================================================================
# A "library" is a collection of ready-made tools written by other people.
# "import" loads a library so we can use it in this file.

import os
import re      # Regular expressions: lets us pull a number out of a piece of text.
import time    # Lets us measure how long the program takes.

import pandas as pd  # The standard tool for working with tables. "as pd" is a short nickname.

# Selenium is the library that controls a web browser with code.
from selenium import webdriver                                      # Opens and controls the browser.
from selenium.webdriver.chrome.options import Options               # Lets us configure Chrome before it opens.
from selenium.webdriver.common.by import By                         # Says HOW we search the page (here: by CSS selector).
from selenium.webdriver.remote.webdriver import WebDriver           # Only used as a type label (explained later).
from selenium.webdriver.remote.webelement import WebElement         # Only used as a type label (explained later).
from selenium.webdriver.support import expected_conditions as ec    # A catalog of conditions to wait for.
from selenium.webdriver.support.ui import WebDriverWait             # Waits until a condition becomes true.


# =============================================================================
# CONFIGURATION
# =============================================================================
# Everything you might want to change lives here, in one place, so you never
# have to hunt through the code. By convention, names written in
# UPPER_CASE are CONSTANTS: values that are set once and never modified.

SIMO_URL = "https://simo.cnsc.gov.co/#ofertaEmpleo"   # The page to scrape.
OUTPUT_FILE = "simo_job_offers.xlsx"                  # Name of the Excel file to create.

# How many pages to read.
#   None -> read ALL pages (the real, production behavior).
#   3    -> read only the first 3 pages (handy for quick tests).
PAGE_LIMIT = None

HEADLESS = True #False      # True = Chrome works invisibly. Keep False while testing so you can watch it.
WAIT_TIMEOUT_SECONDS = 25   # Maximum time to wait for the page to load something.

# Intentional marker for "this field is empty or could not be found".
# It is a text "N/A" on purpose, and this is the ONLY place where that choice is made.
EMPTY_VALUE = "N/A"


# =============================================================================
# CSS SELECTORS (how we point at things on the page)
# =============================================================================
# To read data from a web page we must tell Selenium exactly WHICH element we
# want. A "CSS selector" is a short description of an element, such as
# "a <span> inside a <div>".
#
# Why not the long XPath addresses used before?
#   - They started at the very top of the page ("/html/body/div[4]/...") and
#     counted positions ("the 5th span"). When the site added new items
#     (for example "Vigencia salarial"), every position shifted and the
#     script silently read the wrong fields.
#   - Here we find each offer's ROW once, then look for every field INSIDE
#     that row by what it IS (its label), not by where it happens to sit.
#
# Quick CSS cheat sheet for the selectors below:
#   #dgrid_0                 the element whose id is "dgrid_0"   ("#" means id)
#   .dgrid-row               any element with the class "dgrid-row"   ("." means class)
#   A B                      B anywhere inside A
#   A > B                    B that is a DIRECT child of A
#   span[aria-label^="Nivel"]  a <span> whose "aria-label" attribute STARTS WITH "Nivel"

# The table (grid) that holds all the job offers.
GRID_SELECTOR = "#dgrid_1"

# One row of the grid = one job offer. The table header is NOT matched by this
# selector, because it lives outside the ".dgrid-content" area.
ROW_SELECTOR = f"{GRID_SELECTOR} .dgrid-content > .dgrid-row"

# Fields that are ALWAYS visible in an offer.
# Each entry is:   column name -> (CSS selector, label printed before the value)
# The label is removed from the text, so "Nivel: Asistencial" becomes
# "Asistencial". Entries stay in this order, so Excel columns do too.
#
# The entries follow the same order in which the page shows them.
# NOTE: "title" is the big heading of the offer (for example "AUXILIAR
# ADMINISTRATIVO"), while "denomination" is the line labeled "Denominación:".
# They are often equal, but they are two different elements on the page.
# Some offers lack some fields (for example, most offers have no
# "disability_type"); those cells receive EMPTY_VALUE.
HEADER_FIELDS = {
    "title":                 ("a.enlaceOver",                                  ""),
    "level":                 ('span[aria-label^="Nivel del empleo"]',          "Nivel:"),
    "denomination":          ('span[aria-label^="Denominación del empleo"]',   "Denominación:"),
    "grade":                 ('span[aria-label^="Grado del empleo"]',          "Grado:"),
    "code":                  ('span[aria-label^="Código del empleo"]',         "Código:"),
    "opec_number":           ('span[aria-label^="Número OPEC del empleo"]',    "Número OPEC:"),
    "entity_id":             ('span[aria-label^="ID único entidad"]',          "ID único entidad:"),
    "salary":                ('span[aria-label^="Asignación salarial"]',       "Asignación salarial:"),
    "salary_validity":       ('span[aria-label^="Vigencia salarial"]',         "Vigencia salarial:"),
    "call_name":             (".empleoConv",                                   ""),
    "disability_type":       (".empleoDiscapacidades",                         "Empleo Discapacidad:"),
    "registration_deadline": (".empleoCier",                                   "Cierre de inscripciones:"),
    "total_vacancies":       ("div.empleoVaca",                                "Total de vacantes del empleo:"),
}

# Fields found in the expandable "details" panel of each offer.
# Each detail line looks like:   <span class="requLabel">Estudio:</span> <span>value</span>
# So we look for the label, then read the element right next to it.
# Entry:   column name -> beginning of the label text (lowercase)
# These two fields exist once per offer.
DETAIL_FIELDS = {
    "studies":    "estudio",
    "experience": "experiencia",
}

# Fields that describe WHERE an offer's vacancies are. An offer can have
# SEVERAL locations, each one written on the page like this:
#     Dependencia: ..., Municipio: ..., Total vacantes: ...
# The program reads ALL of them and writes ONE EXCEL ROW PER LOCATION:
# the data of the offer (title, salary, studies...) is repeated on each row,
# and only these three columns change from one row to the next.
# "location_vacancies" is the vacancy count of that single location, while
# "total_vacancies" (above) is the total of the whole offer.
# Entry:   column name -> beginning of the label text (lowercase)
LOCATION_FIELDS = {
    "department":         "dependencia",
    "municipality":       "municipio",
    "location_vacancies": "total vacantes",
}

# Where labels live inside the details panel of one offer.
DETAIL_LABEL_SELECTOR = ".detalleEmpleo .requLabel"

# Pagination controls (part of the "dgrid" table library used by SIMO).
NEXT_BUTTON_SELECTOR = f"{GRID_SELECTOR} .dgrid-next"
# The last numbered page link. Its text is the total number of pages.
LAST_PAGE_LINK_SELECTOR = "#dgrid_1 > div.dgrid-footer > div > div.dgrid-navigation > span.dgrid-pagination-links > span:nth-child(4)"

# The final Excel columns, in order.
# The "*" unpacks the keys of a dictionary into this list.
COLUMN_ORDER = [*HEADER_FIELDS, *DETAIL_FIELDS, *LOCATION_FIELDS]


# =============================================================================
# JAVASCRIPT SNIPPETS
# =============================================================================
# Selenium can run small pieces of JavaScript inside the page. We need three,
# because plain Selenium cannot do these things:

# 1) "Own text" of an element: only the text that is written directly inside
#    it, WITHOUT the text of elements nested inside.
#    Why? The OPEC number element contains a smaller element ("ID único
#    entidad: 10") and the call-name element contains another one ("Empleo
#    Discapacidad: ..."). Reading all the text would glue those together.
#    nodeType 3 means "plain text"; comments and tags are skipped.
OWN_TEXT_SCRIPT = """
return Array.from(arguments[0].childNodes)
    .filter(node => node.nodeType === Node.TEXT_NODE)
    .map(node => node.textContent)
    .join(' ');
"""

# 2) "Labeled value": in the details panel of one offer, find the first label
#    that starts with the given text (arguments[1]) and return the text of the
#    element right after it. The FIRST match is the main requirement; offers
#    with alternative requirements list those later, so they are never picked.
LABELED_VALUE_SCRIPT = """
const labels = arguments[0].querySelectorAll(arguments[2]);
for (const label of labels) {
    if (label.textContent.trim().toLowerCase().startsWith(arguments[1])) {
        const value = label.nextElementSibling;
        return value ? value.textContent : '';
    }
}
return '';
"""

# 3) "Locations": reads ALL the locations of one offer and returns them as a
#    list. Arguments: the offer's row (0), the label starts we look for (1)
#    and the selector of the labels (2).
#    How it works: it walks over the labels in the order they appear on the
#    page. Whenever a label shows up that the current location already has
#    (or when there is no current location yet), a NEW location begins.
#    This way it works whether each location sits on its own line or several
#    share one line, and it also copes with a location that lacks a label.
LOCATIONS_SCRIPT = """
const locations = [];
let current = null;
for (const label of arguments[0].querySelectorAll(arguments[2])) {
    const text = label.textContent.trim().toLowerCase();
    const key = arguments[1].find(start => text.startsWith(start));
    if (key === undefined) {
        continue;
    }
    if (current === null || key in current) {
        current = {};
        locations.push(current);
    }
    const value = label.nextElementSibling;
    current[key] = value ? value.textContent : '';
}
return locations;
"""


# =============================================================================
# SMALL HELPER FUNCTIONS
# =============================================================================
# A FUNCTION is a named, reusable block of code, defined with "def".
# It can receive inputs (called PARAMETERS) and hand back a result using
# "return".
#
# Notation like "row: WebElement" and "-> str" are TYPE HINTS: optional labels
# that say "this input is a page element" and "this function returns text".
# They do not change how the code runs; they make it easier to understand.

def create_driver() -> WebDriver:
    """Open Chrome with our settings and return the object that controls it."""
    options = Options()

    if HEADLESS:
        options.add_argument("--headless=new")
        options.add_argument("--no-sandbox")
        options.add_argument("--disable-dev-shm-usage")

    # UBUNTU FIX
    options.binary_location = "/usr/bin/chromium-browser"
    # UBUNTU FIX

    return webdriver.Chrome(options=options)

def normalize(raw_text: str, label: str = "") -> str:
    """Tidy up scraped text; return EMPTY_VALUE ("N/A") if nothing is left.

    Steps:
      1. "split()" breaks the text into words, ignoring line breaks, tabs and
         repeated spaces; " ".join(...) glues them back with single spaces.
      2. If a label was given, it is removed from the beginning of the text.
      3. If the result is an empty string, we return the empty marker instead.
         (An empty string counts as "False", so "or" falls back to EMPTY_VALUE.)
    """
    cleaned = " ".join(raw_text.split())
    cleaned = cleaned.removeprefix(label).strip()
    return cleaned or EMPTY_VALUE


def get_rows(driver: WebDriver) -> list[WebElement]:
    """Return every job-offer row currently shown on the page."""
    return driver.find_elements(By.CSS_SELECTOR, ROW_SELECTOR)


def read_header_field(driver: WebDriver, row: WebElement, selector: str, label: str) -> str:
    """Read one always-visible field of an offer, or EMPTY_VALUE if absent.

    We use "find_elements" (plural), which returns a LIST. If nothing matches,
    the list is simply empty. That is cleaner than "find_element" (singular),
    which raises an error when nothing matches.
    """
    matches = row.find_elements(By.CSS_SELECTOR, selector)
    if not matches:
        return EMPTY_VALUE
    own_text = driver.execute_script(OWN_TEXT_SCRIPT, matches[0])
    return normalize(own_text, label)


def read_detail_field(driver: WebDriver, row: WebElement, label_start: str) -> str:
    """Read one field of the details panel of an offer, or EMPTY_VALUE.

    The details are already inside the page even while the offer looks
    collapsed; they are just hidden by the page's styling. Reading
    the raw text through JavaScript works on hidden elements, so we never
    need to click "expand".
    """
    raw_value = driver.execute_script(LABELED_VALUE_SCRIPT, row, label_start, DETAIL_LABEL_SELECTOR)
    return normalize(raw_value)


def read_locations(driver: WebDriver, row: WebElement) -> list[dict[str, str]]:
    """Read ALL the locations of an offer, one dictionary per location.

    Each dictionary has the columns of LOCATION_FIELDS (department,
    municipality, location_vacancies). A field the page does not show for a
    location receives EMPTY_VALUE. If the offer shows no location at all, we
    still return ONE location full of EMPTY_VALUE, so the offer is never lost.
    """
    label_starts = list(LOCATION_FIELDS.values())    # ["dependencia", "municipio", "total vacantes"]
    raw_locations = driver.execute_script(LOCATIONS_SCRIPT, row, label_starts, DETAIL_LABEL_SELECTOR)

    locations = []
    for raw_location in raw_locations:
        # "raw_location.get(key, '')" returns the value, or '' if the key is missing.
        locations.append({
            column: normalize(raw_location.get(label_start, ""))
            for column, label_start in LOCATION_FIELDS.items()
        })

    if not locations:
        locations.append({column: EMPTY_VALUE for column in LOCATION_FIELDS})
    return locations


# =============================================================================
# READING THE PAGE
# =============================================================================

def read_total_pages(wait: WebDriverWait) -> int:
    """Read how many pages of offers exist.

    The text of the last page link is the page count (for example "358").
    "re.search(r'\\d+', text)" extracts the first run of digits from that text.
    """
    #Cierra ventana de aviso emeergente
    boton_cerrar = wait.until(ec.element_to_be_clickable((By.XPATH, "/html/body/div[7]/div[1]/span[3]")))
    boton_cerrar.click()
    wait.until(ec.invisibility_of_element_located(boton_cerrar))
    
    last_page_link = wait.until(
        ec.presence_of_element_located((By.CSS_SELECTOR, LAST_PAGE_LINK_SELECTOR))
    )
    match = re.search(r"\d+", last_page_link.get_attribute("textContent") or "")
    if match is None:
        print("WARNING: could not read the number of pages; only page 1 will be scraped.")
        return 1
    return int(match.group())


def scrape_offer(driver: WebDriver, row: WebElement) -> list[dict[str, str]]:
    """Read ALL the data of one job offer.

    Returns a LIST of dictionaries: one dictionary per location of the offer
    (an offer with 3 locations gives 3 dictionaries). All of them share the
    same offer data and differ only in the location columns.
    """
    offer = {}

    # Always-visible fields. "for column, (selector, label) in ..." walks over
    # every entry of the dictionary and unpacks its pieces into variables.
    for column, (selector, label) in HEADER_FIELDS.items():
        offer[column] = read_header_field(driver, row, selector, label)

    # Fields from the details panel that exist once per offer.
    for column, label_start in DETAIL_FIELDS.items():
        offer[column] = read_detail_field(driver, row, label_start)

    # One dictionary per location: "{**offer, **location}" merges the offer
    # data and the location data into a single new dictionary.
    return [{**offer, **location} for location in read_locations(driver, row)]


def go_to_next_page(driver: WebDriver, wait: WebDriverWait) -> None:
    """Click "next page" and wait until the new page has really loaded.

    How do we know the page changed? Every row of the table has a unique id
    (for example "dgrid_0-row-244280"). We remember the id of the FIRST row
    before clicking, then wait until the first row has a different id.
    This is far more reliable than pausing for a fixed amount of time.
    """
    first_row_id_before = get_rows(driver)[0].get_attribute("id")

    next_button = wait.until(ec.presence_of_element_located((By.CSS_SELECTOR, NEXT_BUTTON_SELECTOR)))

    # Click through JavaScript: it works even if the button is partly
    # off-screen or covered, where a normal click could be refused.
    driver.execute_script("arguments[0].click();", next_button)

    def first_row_changed(_driver: WebDriver) -> bool:
        """Return True once the first row is different from the one before."""
        rows = get_rows(_driver)
        if not rows:
            return False   # The table is being redrawn: keep waiting.
        return rows[0].get_attribute("id") != first_row_id_before

    wait.until(first_row_changed)


def scrape_all_pages(driver: WebDriver, wait: WebDriverWait, offers: list[dict[str, str]]) -> None:
    """Visit every page and append each offer to the `offers` list.

    The list is filled IN PLACE (instead of being returned at the end) so that,
    even if something crashes halfway, the caller still holds everything that
    was collected up to that moment.
    """
    # Wait until at least one offer row exists, which means the table has loaded.
    wait.until(ec.presence_of_all_elements_located((By.CSS_SELECTOR, ROW_SELECTOR)))

    total_pages = read_total_pages(wait)
    if PAGE_LIMIT is not None:
        total_pages = min(total_pages, PAGE_LIMIT)   # "min" picks the smaller of the two numbers.
    print(f"Pages to read: {total_pages}")

    # "range(1, total_pages + 1)" counts 1, 2, 3, ... total_pages.
    for page_number in range(1, total_pages + 1):
        rows = get_rows(driver)

        # "enumerate" gives us a counter together with each row (starting at 1).
        for position, row in enumerate(rows, start=1):
            offer_rows = scrape_offer(driver, row)   # One dictionary per location.
            offers.extend(offer_rows)                # "extend" adds ALL items of a list at once.
            print(f"Page {page_number}/{total_pages} - offer {position}/{len(rows)} "
                  f"(OPEC {offer_rows[0]['opec_number']}, {len(offer_rows)} location(s))")

        # Click "next" after every page except the last one.
        if page_number < total_pages:
            go_to_next_page(driver, wait)


# =============================================================================
# SAVING THE RESULTS
# =============================================================================

def save_to_excel(offers: list[dict[str, str]]) -> None:
    """Write the collected offers to an Excel file."""
    if not offers:
        print("No offers were collected, so no file was written.")
        return

    # A DataFrame is pandas' version of a table: rows and columns.
    # Each dictionary in `offers` becomes one row; each key becomes a column.
    # "columns=COLUMN_ORDER" forces the columns into the order we defined.
    table = pd.DataFrame(offers, columns=COLUMN_ORDER)

    # "index=False" stops pandas from adding an extra first column of row numbers.
    table.to_excel(OUTPUT_FILE, index=False)
    print(f"Saved {len(table)} rows (one per offer location) to {OUTPUT_FILE}")


# =============================================================================
# MAIN PROGRAM
# =============================================================================

def main() -> None:
    """Run the whole process from start to finish."""
    start_time = time.time()

    offers: list[dict[str, str]] = []   # Starts empty; scrape_all_pages fills it.
    driver = create_driver()
    wait = WebDriverWait(driver, WAIT_TIMEOUT_SECONDS)

    # "try ... finally" guarantees that the code in "finally" ALWAYS runs,
    # whether everything went well or the program crashed. That is exactly
    # what we want for cleanup: save what we have and close Chrome.
    try:
        driver.get(SIMO_URL)   # Same as typing the address in the browser and pressing Enter.
        scrape_all_pages(driver, wait, offers)
    finally:
        save_to_excel(offers)   # Even after a crash, the partial results are kept.
        driver.quit()           # Close Chrome and free its memory.

    print(f"Finished in {time.time() - start_time:.2f} seconds")


# This line means: "run main() only when this file is executed directly"
# (python simo_job_scraper.py), and NOT when another file merely imports it.
# For now, think of it as the program's start button.
if __name__ == "__main__":
    main()
