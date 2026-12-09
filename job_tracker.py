"""
Bertelsmann "Create Your Own Career" -> Excel job tracker
---------------------------------------------------------
Reads every job on jobsearch.createyourowncareer.com, picks out internships,
working-student and entry-level roles by their title, and ADDS NEW ROWS to an
existing Excel workbook (one tab per type). Jobs already in a tab (same Link)
are never added twice.

Columns (matched by the header text in row 1, any order):
    Business Unit | Unternehmen | Stadt | Land | Titel | Anstellung | Bereich | Sprachen | Link

Setup (once): double-click setup.bat (Windows). It installs the libraries,
asks for the workbook's path and schedules a daily run.

Run:
    python job_tracker.py --export data   # write data/*.csv for Excel (GitHub version)
    python job_tracker.py            # update the workbook
    python job_tracker.py --dry-run  # show what would be added, change nothing
    python job_tracker.py --cleanup  # force the closed-job check now
    python job_tracker.py --selftest # check the rules offline

Every run adds new jobs. Once every 7 days the same run also checks every
link in the workbook and removes jobs that no longer take applications.

Close the workbook in Excel before running, otherwise it can't be saved.
"""

import os
import re
import shutil
import sys
import time
from urllib.parse import unquote, urljoin

# ============================ SETTINGS ============================

EXCEL_PATH = os.environ.get("JOB_TRACKER_XLSX") or r"C:\Users\NAME\OneDrive\Jobs.xlsx"

# Category -> tab name in the workbook (created if missing)
SHEETS = {
    "Internship": "Internship",
    "Working student": "Working student",
    "Entry": "Entry",
}

# Title keywords per category: (keyword, whole_word_only)
# "intern" is whole-word only, so "International" / "Internal Audit" don't match.
CATEGORIES = [
    ("Internship", [("intern", True), ("interns", True), ("internship", False),
                    ("praktikum", False), ("praktikant", False),
                    ("stagiaire", False), ("stagiair", False), ("stage", True),      # FR / NL
                    ("becario", False), ("becaria", False), ("prácticas", False),    # ES
                    ("practicas", False), ("tirocinio", False), ("stagista", False), # IT
                    ("staż", False), ("praktyk", False), ("stáž", False),            # PL / CZ
                    ("co op", True), ("summer analyst", False)]),
    ("Working student", [("werkstudent", False), ("working student", False),
                         ("werkstudierende", False), ("studentische", False),
                         ("student assistant", False), ("student job", False),
                         ("student employee", False), ("hilfskraft", False)]),
    ("Entry", [("junior", False), ("trainee", False), ("einstieg", False),
               ("berufseinsteiger", False), ("graduate", True), ("graduates", True),
               ("entry level", False), ("absolvent", False), ("young professional", False)]),
]

# Left out completely: open applications, school-pupil internships, talent pools
EXCLUDE_TITLES = re.compile(
    r"initiativ|schülerpraktikum|schuelerpraktikum|internships and entry opportunities", re.I)
EXCLUDE_BUSINESS_UNITS = {"Bertelsmann Stiftung"}

# "Bereich" column: Creative is checked first, then Data & IT; everything else is Business
BEREICH_RULES = [
    ("Creative", re.compile(
        r"design|grafik|graphic|animation|video|redaktion|editor|edición|edicion|lektorat|"
        r"content|journalis|radio|\btv\b|film|produktion|production|realización|realizacion|"
        r"kreativ|creative|\bart\b|foto|photo|bild|motion|copywrit|texter|podcast|"
        r"social media|storytell|illustrat|\bux\b|\bui\b", re.I)),
    ("Data & IT", re.compile(
        r"data|daten|analytics|\bbi\b|business intelligence|\bit\b|software|developer|"
        r"entwickler|programm|cyber|security|\bsap\b|cloud|\bai\b|\bki\b|machine learning|"
        r"informatik|network|devops|systems|java|python|database|automation|it support|"
        r"quality assurance", re.I)),
]
DEFAULT_BEREICH = "Business"

HEADERS = ["Business Unit", "Unternehmen", "Stadt", "Land", "Titel", "Anstellung", "Bereich", "Sprachen", "Link"]

SKIP_US_JOBS = False

# Only jobs in these countries are kept (the country is the last part of the
# job's address, as the career site writes it). Anything else - USA, Asia,
# Canada, Australia, Turkey, and any country not listed - is left out.
# To include another country, add its English name here.
EUROPE_ONLY = True
ALLOWED_COUNTRIES = {
    # EU
    "Austria", "Belgium", "Bulgaria", "Croatia", "Cyprus", "Czech Republic", "Czechia",
    "Denmark", "Estonia", "Finland", "France", "Germany", "Greece", "Hungary", "Ireland",
    "Italy", "Latvia", "Lithuania", "Luxembourg", "Malta", "Netherlands", "Poland",
    "Portugal", "Romania", "Slovakia", "Slovenia", "Spain", "Sweden",
    # rest of Western Europe
    "United Kingdom", "Switzerland", "Norway", "Iceland", "Liechtenstein",
}
LOCALE = "de_DE"
PAUSE_SECONDS = 2              # pause between requests to the site
RETRY_WAITS = [0, 20, 60, 120] # the site briefly answers 403 after bursts
MAX_PAGES = 100

# Weekly clean-up: every CLEANUP_EVERY_DAYS the script checks each link in the
# workbook and removes jobs that are closed. Removed jobs are listed in
# removed_jobs.csv next to the workbook.
# Output of scheduled runs goes to job_tracker.log in this script's folder.
CLEANUP_EVERY_DAYS = 7

# Brand code in the job link (/RTL/job/...) -> (Business Unit, Unternehmen).
# Jobs whose code isn't listed here have no known Business Unit and are
# left out of the spreadsheet; add the code here to include them.
BRANDS = {
    "RTL":                   ("RTL Group", "RTL Deutschland"),
    "FREMANTLE":             ("RTL Group", "Fremantle"),
    "smartclip":             ("RTL Group", "smartclip"),
    "weareera":              ("RTL Group", "We Are Era"),
    "PRH_DEU":               ("Penguin Random House", "Penguin Random House Verlagsgruppe"),
    "PRH_US":                ("Penguin Random House", "Penguin Random House US"),
    "PRH_UK":                ("Penguin Random House", "Penguin Random House UK"),
    "PRH_GRUPO":             ("Penguin Random House", "Penguin Random House Grupo Editorial"),
    "PRH_ANZ":               ("Penguin Random House", "Penguin Random House Australia & NZ"),
    "PRH_CANADA":            ("Penguin Random House", "Penguin Random House Canada"),
    "Dorling_Kindersley":    ("Penguin Random House", "Dorling Kindersley"),
    "BMG":                   ("BMG", "BMG"),
    "ARVATO":                ("Arvato Group", "Arvato"),
    "Arvato_Systems":        ("Arvato Group", "Arvato Systems"),
    "Riverty":               ("Arvato Group", "Riverty"),
    "infoscore":             ("Arvato Group", "Riverty (infoscore)"),
    "bfs_finance":           ("Arvato Group", "bfs finance"),
    "BFS_Health_Finance":    ("Arvato Group", "BFS health finance"),
    "Mohn_Media":            ("Bertelsmann Marketing Services", "Mohn Media"),
    "GGP_Media":             ("Bertelsmann Marketing Services", "GGP Media"),
    "Sonopress":             ("Bertelsmann Marketing Services", "Sonopress"),
    "TERRITORY":             ("Bertelsmann Marketing Services", "Territory"),
    "Campaign":              ("Bertelsmann Marketing Services", "Campaign"),
    "VIVENO_Group":          ("Bertelsmann Marketing Services", "Viveno Group"),
    "Digital_Marketing_IT":  ("Bertelsmann Marketing Services", "Digital Marketing IT"),
    "Relias_Learning":       ("Bertelsmann Education Group", "Relias"),
    "Alliant":               ("Bertelsmann Education Group", "Alliant International University"),
    "Bertelsmann_Corporate": ("Bertelsmann Corporate Center", "Bertelsmann SE & Co. KGaA"),
    "BertelsmannStiftung":   ("Bertelsmann Stiftung", "Bertelsmann Stiftung"),
    "SDSH":                  ("Bertelsmann Stiftung", "Stiftung Deutsche Schlaganfall-Hilfe"),
}

# Languages looked for in the job ad, shown in this order
LANGUAGES = [
    ("Deutsch",       r"deutsch(?!land)|german"),
    ("Englisch",      r"englisch|english"),
    ("Französisch",   r"französisch|franzoesisch|french|français|francais"),
    ("Spanisch",      r"spanisch|spanish|español|espanol|castellano"),
    ("Niederländisch", r"niederländisch|niederlaendisch|dutch|nederlands"),
    ("Italienisch",   r"italienisch|italian|italiano"),
    ("Polnisch",      r"polnisch|polish|polski"),
    ("Portugiesisch", r"portugiesisch|portuguese|português|portugues"),
    ("Tschechisch",   r"tschechisch|czech"),
    ("Türkisch",      r"türkisch|tuerkisch|turkish"),
    ("Chinesisch",    r"chinesisch|chinese|mandarin"),
]
NO_LANGUAGE = "nicht angegeben"   # written when the ad names no language

# A language only counts if one of these appears close to it
LANGUAGE_CONTEXT = re.compile(
    r"kenntnis|sprach|language|fluent|fluency|fließend|fliessend|verhandlungssicher|"
    r"wort und schrift|skills|proficien|native|mutterspr|spoken|written|niveau|level|"
    r"\b[abc][12]\b|sehr gut|business|idioma|langue|taal", re.I)

# ==================================================================

BASE = "https://jobsearch.createyourowncareer.com"
SEARCH = BASE + "/search/?q=&locale={loc}&sortColumn=referencedate&sortDirection=desc&startrow={row}"
PAGE_SIZE = 25
HTTP_HEADERS = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                              "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124 Safari/537.36"}
JOB_PATH = re.compile(r"/job/[^/]+/(\d+)")
US_PATTERNS = [
    re.compile(r"United States", re.I),
    re.compile(r"Vereinigte Staaten", re.I),
    re.compile(r"\bUSA\b"),
    re.compile(r"\bU\.S\."),
    re.compile(r"(?:^|[\s,|(])US(?:$|[\s,|)])"),
]


# ------------------------------ RULES ------------------------------
def normalize(text):
    return " " + re.sub(r"\W+", " ", text.lower()).strip() + " "


def classify(title):
    t = normalize(title)
    found = []
    for label, words in CATEGORIES:
        for word, whole in words:
            if (f" {word} " in t) if whole else (word in t):
                found.append(label)
                break
    return found


def is_us(location):
    return any(p.search(location) for p in US_PATTERNS)


def bereich(title):
    for name, pattern in BEREICH_RULES:
        if pattern.search(title):
            return name
    return DEFAULT_BEREICH


def is_excluded(job):
    """Open applications, excluded units, unknown Business Units, and (with
    EUROPE_ONLY) jobs outside the allowed countries."""
    bu = job.get("Business Unit")
    if EXCLUDE_TITLES.search(job["Titel"]) or not bu or bu in EXCLUDE_BUSINESS_UNITS:
        return True
    if EUROPE_ONLY and "Land" in job and job["Land"] not in ALLOWED_COUNTRIES:
        return True
    return False


def anstellung(category, title):
    """Value for the Anstellung column: trainee roles in the Entry tab say 'Trainee'."""
    if category == "Entry" and re.search(r"trainee", title, re.I):
        return "Trainee"
    return category


def split_location(location):
    """'Köln, Picassoplatz 1, Germany' -> ('Köln', 'Germany')"""
    parts = [p.strip() for p in (location or "").split(",") if p.strip()]
    if not parts:
        return "", ""
    return parts[0], (parts[-1] if len(parts) > 1 else "")


def brand_info(code):
    if code in BRANDS:
        return BRANDS[code]
    return ("", code.replace("_", " ") if code else "")


def find_languages(text):
    found = []
    for name, pattern in LANGUAGES:
        for m in re.finditer(pattern, text, re.I):
            window = text[max(0, m.start() - 60): m.end() + 60]
            if LANGUAGE_CONTEXT.search(window):
                found.append(name)
                break
    return ", ".join(found)


# ------------------------------ READ THE SITE ------------------------------
def http_get(url):
    """GET without cookies (the site 403s paging once its session cookie is sent),
    retrying when the site briefly refuses."""
    import requests

    error = None
    for wait in RETRY_WAITS:
        if wait:
            print(f"    refused ({error}), retrying in {wait}s")
            time.sleep(wait)
        try:
            resp = requests.get(url, headers=HTTP_HEADERS, timeout=30)
            if resp.status_code in (403, 429, 502, 503):
                error = f"HTTP {resp.status_code}"
                continue
            resp.raise_for_status()
            return resp.text
        except Exception as exc:
            error = str(exc)
    raise RuntimeError(error)


def parse_search_page(html):
    from bs4 import BeautifulSoup

    soup = BeautifulSoup(html, "html.parser")
    jobs = []
    for row in soup.select("tr.data-row"):
        link = row.select_one("a.jobTitle-link")
        if not link:
            continue
        href = link.get("href", "")
        m = JOB_PATH.search(href)
        if not m:
            continue
        loc = row.select_one("td.colLocation .jobLocation") or row.select_one(".jobLocation")
        posted = row.select_one(".jobDate")
        parts = [p for p in href.split("/") if p]
        code = unquote(parts[parts.index("job") - 1]) if "job" in parts and parts.index("job") > 0 else ""
        bu, company = brand_info(code)
        standort = " ".join(loc.get_text().split()) if loc else ""
        stadt, land = split_location(standort)
        title = " ".join(link.get_text().split())
        jobs.append({
            "id": m.group(1),
            "Business Unit": bu,
            "Unternehmen": company,
            "Stadt": stadt,
            "Land": land,
            "Titel": title,
            "Bereich": bereich(title),
            "Standort": standort,
            "Link": urljoin(BASE, href.split("?")[0]),
            "posted": posted.get_text().strip() if posted else "",
        })
    return jobs


def fetch_all_jobs():
    """Return (jobs_by_id, complete)."""
    jobs = {}
    for page in range(MAX_PAGES):
        try:
            html = http_get(SEARCH.format(loc=LOCALE, row=page * PAGE_SIZE))
        except RuntimeError as exc:
            print(f"  ! Page {page + 1} failed ({exc}); stopping with what was read so far.")
            return jobs, False
        found = parse_search_page(html)
        new = [j for j in found if j["id"] not in jobs]
        if not found or not new:
            return jobs, True
        for j in new:
            jobs[j["id"]] = j
        print(f"  page {page + 1}: {len(found)} jobs")
        time.sleep(PAUSE_SECONDS)
    print(f"  ! Stopped at MAX_PAGES ({MAX_PAGES}); there may be more jobs.")
    return jobs, False


def job_ad_text(html):
    from bs4 import BeautifulSoup

    soup = BeautifulSoup(html, "html.parser")
    desc = soup.select_one('[itemprop="description"]') or soup.body or soup
    return desc.get_text(" ", strip=True)


def fetch_languages(job):
    try:
        text = job_ad_text(http_get(job["Link"]))
    except RuntimeError as exc:
        print(f"    ! couldn't read ad for languages ({exc}): {job['Titel']}")
        return ""
    return find_languages(text) or NO_LANGUAGE


# ------------------------------ WRITE THE WORKBOOK ------------------------------
def _key(header):
    k = re.sub(r"\s+", " ", str(header)).strip().lower()
    return "anstellung" if k == "anstellum" else k


def header_map(ws):
    from openpyxl.styles import Font

    headers = {_key(c.value): c.column for c in ws[1] if c.value not in (None, "")}
    if not headers:
        for col, name in enumerate(HEADERS, start=1):
            ws.cell(row=1, column=col, value=name).font = Font(bold=True)
            headers[_key(name)] = col
        ws.freeze_panes = "A2"
    return headers


def last_used_row(ws, cols):
    row = ws.max_row
    while row > 1 and all(ws.cell(row=row, column=c).value in (None, "") for c in cols):
        row -= 1
    return row


def existing_links(ws, headers):
    col = headers.get("link")
    end = last_used_row(ws, list(headers.values()))
    links = set()
    for r in range(2, end + 1):
        v = ws.cell(row=r, column=col).value
        if v:
            links.add(str(v).split("?")[0].rstrip("/"))
    return links, end


def append_rows(ws, headers, jobs, start_row):
    row = start_row
    for job in jobs:
        for name, col in headers.items():
            value = next((v for k, v in job.items() if _key(k) == name), None)
            if value is None:
                continue
            cell = ws.cell(row=row, column=col, value=value)
            if name == "link":
                cell.hyperlink = value
                cell.style = "Hyperlink"
        row += 1


# ------------------------------ WEEKLY CLEAN-UP ------------------------------
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
# Where the run-tracking file, the removed-jobs list and the backup go.
# On GitHub this is the repository's state/ folder (set by the workflow).
STATE_DIR = os.environ.get("JOB_TRACKER_STATE_DIR") or SCRIPT_DIR


def state_path():
    os.makedirs(STATE_DIR, exist_ok=True)
    return os.path.join(STATE_DIR, "job_tracker_state.json")


def load_state():
    import json
    try:
        with open(state_path(), encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return {}


def save_state(state):
    import json
    with open(state_path(), "w", encoding="utf-8") as f:
        json.dump(state, f, indent=2)


def cleanup_due(state):
    from datetime import date
    last = state.get("last_cleanup")
    if not last:
        return True
    return (date.today() - date.fromisoformat(last)).days >= CLEANUP_EVERY_DAYS


# Closed jobs keep their page but show this notice instead of the ad
CLOSED_NOTICE = re.compile(
    r"position has been filled|Stelle wurde leider bereits besetzt|bereits besetzt|"
    r"no longer available|nicht mehr verf(ü|ue)gbar|poste a (été|ete) pourvu|"
    r"vacature is (al )?vervuld|puesto ya ha sido cubierto", re.I)


def link_status(url):
    """'open', 'closed' or 'unknown'. Closed jobs show a "position has been filled" notice (or redirect to an error page)."""
    import requests

    for wait in RETRY_WAITS:
        if wait:
            time.sleep(wait)
        try:
            resp = requests.get(url, headers=HTTP_HEADERS, timeout=30, allow_redirects=True)
        except Exception:
            continue
        if resp.status_code in (403, 429, 502, 503):
            continue
        if "/errorpage" in resp.url or resp.status_code in (404, 410):
            return "closed"
        if 'itemprop="description"' not in resp.text and CLOSED_NOTICE.search(resp.text):
            return "closed"           # page loads but shows "position has been filled"
        if resp.status_code == 200 and 'itemprop="description"' in resp.text:
            return "open"
        return "unknown"
    return "unknown"


def job_id_from_link(link):
    m = JOB_PATH.search(str(link or ""))
    return m.group(1) if m else None


def cleanup(wb, live_ids, dry_run):
    """Remove rows whose job is gone from the listing AND whose link is closed."""
    import csv
    from datetime import date

    removed_log = []
    unknown = 0
    for sheet_name in SHEETS.values():
        if sheet_name not in wb.sheetnames:
            continue
        ws = wb[sheet_name]
        headers = header_map(ws)
        link_col = headers.get("link")
        if not link_col:
            continue
        end = last_used_row(ws, list(headers.values()))
        to_delete = []
        for r in range(2, end + 1):
            link = ws.cell(row=r, column=link_col).value
            job_id = job_id_from_link(link)
            title = str(ws.cell(row=r, column=headers["titel"]).value or "") if "titel" in headers else ""
            bu = ws.cell(row=r, column=headers["business unit"]).value if "business unit" in headers else ""
            land = ws.cell(row=r, column=headers["land"]).value if "land" in headers else None
            row_job = {"Titel": title, "Business Unit": bu}
            if land:
                row_job["Land"] = land
            if is_excluded(row_job):
                status = "closed"             # excluded by the rules above
            elif not job_id or job_id in live_ids:
                continue                      # still listed (or not a job link) -> keep
            else:
                status = link_status(str(link))
                time.sleep(PAUSE_SECONDS)
            if status == "closed":
                to_delete.append(r)
                row_values = {name: ws.cell(row=r, column=c).value for name, c in headers.items()}
                removed_log.append([date.today().isoformat(), sheet_name,
                                    row_values.get("titel", ""), row_values.get("unternehmen", ""), link])
                print(f"  - [{sheet_name}] closed: {row_values.get('titel', link)}")
            elif status == "unknown":
                unknown += 1
        if dry_run or not to_delete:
            continue
        for r in reversed(to_delete):
            ws.delete_rows(r)
        # openpyxl doesn't move hyperlinks with deleted rows: set them again
        for r in range(2, ws.max_row + 1):
            cell = ws.cell(row=r, column=link_col)
            if cell.value:
                cell.hyperlink = str(cell.value)
                cell.style = "Hyperlink"

    if removed_log and not dry_run:
        log = os.path.join(STATE_DIR if os.environ.get("JOB_TRACKER_STATE_DIR")
                           else os.path.dirname(os.path.abspath(EXCEL_PATH)), "removed_jobs.csv")
        new_file = not os.path.exists(log)
        with open(log, "a", newline="", encoding="utf-8-sig") as f:
            w = csv.writer(f, delimiter=";")
            if new_file:
                w.writerow(["Entfernt am", "Tab", "Titel", "Unternehmen", "Link"])
            w.writerows(removed_log)
    if unknown:
        print(f"  {unknown} link(s) couldn't be checked; they stay and are checked next time.")
    return len(removed_log)


COLUMN_WIDTHS = {"business unit": 26, "unternehmen": 30, "stadt": 18, "land": 15, "titel": 60,
                 "anstellung": 16, "bereich": 12, "sprachen": 26, "link": 50}


def finish_sheets(wb):
    """Filter arrows on the header row and readable column widths on every job tab."""
    from openpyxl.utils import get_column_letter
    for sheet_name in SHEETS.values():
        if sheet_name not in wb.sheetnames:
            continue
        ws = wb[sheet_name]
        headers = header_map(ws)
        for name, col in headers.items():
            if name in COLUMN_WIDTHS:
                ws.column_dimensions[get_column_letter(col)].width = COLUMN_WIDTHS[name]
        last_col = get_column_letter(max(headers.values()))
        ws.auto_filter.ref = f"A1:{last_col}{max(ws.max_row, 2)}"
        ws.freeze_panes = "A2"


def save_workbook(wb):
    """Save via a temp file in the same folder, then swap it in, so OneDrive never
    syncs a half-written workbook. Names starting with ~$ are ignored by OneDrive.
    The previous version is kept as a backup in the script's folder."""
    folder = os.path.dirname(os.path.abspath(EXCEL_PATH))
    tmp = os.path.join(folder, "~$jobs_tmp.xlsx")
    wb.save(tmp)
    try:
        if not os.environ.get("JOB_TRACKER_STATE_DIR"):   # on GitHub, OneDrive's version history is the backup
            shutil.copy2(EXCEL_PATH, os.path.join(STATE_DIR, "backup_" + os.path.basename(EXCEL_PATH)))
        os.replace(tmp, EXCEL_PATH)
    except PermissionError:
        os.remove(tmp)
        raise


def main(dry_run=False, force_cleanup=False):
    from openpyxl import load_workbook

    if not os.path.exists(EXCEL_PATH):
        sys.exit(f"Workbook not found: {EXCEL_PATH}")
    try:
        wb = load_workbook(EXCEL_PATH)
    except PermissionError:
        sys.exit("The workbook is open or locked. Close it and run again.")

    print("Reading job list...")
    all_jobs, complete = fetch_all_jobs()
    print(f"{len(all_jobs)} jobs read{'' if complete else ' (INCOMPLETE)'}.")
    if not all_jobs:
        sys.exit("No jobs found - workbook left unchanged.")

    plan = []   # (worksheet, headers, start_row, [new jobs])
    to_read = {}
    for cat, sheet_name in SHEETS.items():
        if sheet_name not in wb.sheetnames:
            print(f"Creating tab '{sheet_name}'")
            wb.create_sheet(sheet_name)
        ws = wb[sheet_name]
        headers = header_map(ws)
        if "link" not in headers:
            print(f"! Tab '{sheet_name}' has no 'Link' column; skipped.")
            continue
        seen, end = existing_links(ws, headers)
        new = []
        for job in all_jobs.values():
            if cat not in classify(job["Titel"]) or is_excluded(job):
                continue
            if SKIP_US_JOBS and is_us(job["Standort"]):
                continue
            if job["Link"].rstrip("/") in seen:
                continue
            new.append(dict(job, Anstellung=anstellung(cat, job["Titel"])))
            to_read[job["id"]] = job
        new.sort(key=lambda j: j["id"])
        plan.append((ws, headers, end + 1, new))
        print(f"{sheet_name}: {len(new)} new")

    if to_read:
        print(f"Reading {len(to_read)} job ads for languages...")
        for i, job in enumerate(to_read.values(), 1):
            job["Sprachen"] = fetch_languages(job)
            if i % 10 == 0:
                print(f"  {i}/{len(to_read)}")
            time.sleep(PAUSE_SECONDS)

    total = 0
    for ws, headers, start, new in plan:
        for job in new:
            job["Sprachen"] = to_read[job["id"]].get("Sprachen", "")
            if dry_run:
                print(f"  + [{ws.title}] {job['Titel']} | {job['Unternehmen']} | {job['Sprachen']}")
        if not dry_run:
            append_rows(ws, headers, new, start)
        total += len(new)

    removed = 0
    state = load_state()
    if force_cleanup or cleanup_due(state):
        if complete:
            print("Weekly check: looking for closed jobs...")
            removed = cleanup(wb, set(all_jobs), dry_run)
            print(f"Weekly check: {removed} closed job(s) {'would be ' if dry_run else ''}removed.")
        else:
            print("Weekly check skipped: the job list was incomplete. It will run next time.")

    if dry_run:
        print(f"Dry run: {total} rows would be added. Workbook not changed.")
        return 0
    finish_sheets(wb)
    try:
        save_workbook(wb)
    except PermissionError:
        sys.exit("Couldn't save - the workbook is open in Excel. Close it and run again.")
    if (force_cleanup or cleanup_due(state)) and complete:
        from datetime import date
        state["last_cleanup"] = date.today().isoformat()
        save_state(state)
    print(f"Done. {total} new rows added, {removed} closed removed.")
    return 0 if complete else 2


# ------------------------------ SELF-TEST ------------------------------
def selftest():
    for title, expected in {
        "Praktikant:in im Bereich Public Affairs (m/w/d)": ["Internship"],
        "Software Engineer (Intern)": ["Internship"],
        "Working-Student Marketing": ["Working student"],
        "Junior Werkstudent Controlling": ["Working student", "Entry"],
        "Trainee Media Management": ["Entry"],
        "International Sales Manager": [],
        "Internal Audit Manager": [],
    }.items():
        assert classify(title) == expected, (title, classify(title))
    assert is_us("Houston, TX, USA") and not is_us("Gütersloh, DE, 33332")

    assert find_languages("Du verfügst über sehr gute Deutschkenntnisse") == "Deutsch"
    assert find_languages("Fließende Deutsch- und Englischkenntnisse in Wort und Schrift") == "Deutsch, Englisch"
    assert find_languages("You are fluent in English and Dutch.") == "Englisch, Niederländisch"
    assert find_languages("Bei RTL Deutschland unterhalten wir Millionen") == ""
    assert find_languages("Arbeite mit internationalen Teams in Deutschland") == ""

    assert brand_info("RTL") == ("RTL Group", "RTL Deutschland")
    assert classify("Becario/a – Departamento Laboral") == ["Internship"]
    assert classify("Industrial Engineer - Open to Prospective Graduates") == ["Entry"]
    assert split_location("Köln, Picassoplatz 1, Germany") == ("Köln", "Germany")
    assert split_location("Kuala Lumpur, 199, Jalan Tun Razak, GTower, Malaysia") == ("Kuala Lumpur", "Malaysia")
    for title, expected in {
        "Graphic Design Intern (m/w/d)": "Creative",
        "Praktikum Redaktion (w/m/d)": "Creative",
        "Prácticas- Edición (Madrid)": "Creative",
        "Werkstudent Data & Analytics (m/w/d)": "Data & IT",
        "AIP Intern - Java/Python Track": "Data & IT",
        "Internship in Information Security Services": "Data & IT",
        "Junior Technical Engineer": "Business",
        "Werkstudent Digital Supply Chain Management (m/w/d)": "Business",
        "Junior Sales Manager (m/w/d)": "Business",
        "Influencer marketing en account support intern": "Business",
    }.items():
        assert bereich(title) == expected, (title, bereich(title))
    assert is_excluded({"Titel": "Initiativbewerbung Praktikum BFS", "Business Unit": "Arvato Group"})
    assert is_excluded({"Titel": "Praktikum Projekt", "Business Unit": "Bertelsmann Stiftung"})
    assert not is_excluded({"Titel": "Praktikum Redaktion", "Business Unit": "RTL Group"})
    assert not is_excluded({"Titel": "Praktikum", "Business Unit": "RTL Group", "Land": "France"})
    assert not is_excluded({"Titel": "Intern", "Business Unit": "RTL Group", "Land": "United Kingdom"})
    for land in ("United States", "Malaysia", "Canada", "Australia", "Turkey", "Türkiye", ""):
        assert is_excluded({"Titel": "Praktikum", "Business Unit": "RTL Group", "Land": land}), land
    assert is_excluded({"Titel": "Praktikum Accounting", "Business Unit": ""})
    assert anstellung("Entry", "Trainee - Central IT (m/f/d)") == "Trainee"
    assert anstellung("Entry", "Junior Sales Manager") == "Entry"
    assert anstellung("Internship", "Praktikum Redaktion") == "Internship"
    assert brand_info("Some_New_Brand") == ("", "Some New Brand")

    html = """<table><tr class="data-row"><td class="colTitle">
      <span class="jobTitle hidden-phone"><a href="/RTL/job/K%C3%B6ln-Praktikum-Content-Management-VOD/1447446733/" class="jobTitle-link">Praktikum Content Management VOD</a></span>
      <span class="jobDate visible-phone">18.11.2026 </span></td>
      <td class="colLocation hidden-phone"><span class="jobLocation"> Köln, Picassoplatz 1, Germany </span></td></tr></table>"""
    [job] = parse_search_page(html)
    assert job["Link"] == BASE + "/RTL/job/K%C3%B6ln-Praktikum-Content-Management-VOD/1447446733/"
    assert job["Standort"] == "Köln, Picassoplatz 1, Germany"
    assert job["Business Unit"] == "RTL Group"
    assert job_id_from_link(job["Link"]) == "1447446733"
    assert CLOSED_NOTICE.search("<p><strong>Sorry, this position has been filled.</strong></p>")
    assert CLOSED_NOTICE.search("<p><strong>Diese Stelle wurde leider bereits besetzt.</strong></p>")
    print("Self-test passed.")


# ------------------------------ CSV EXPORT (for Excel Power Query) ------------------------------
EXPORT_FILES = {
    "Internship": "internships.csv",
    "Working student": "working_students.csv",
    "Entry": "entry.csv",
}
EXPORT_COLUMNS = HEADERS + ["Gefunden am"]


def _load_json(path, default):
    import json
    try:
        with open(path, encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return default


def _save_json(path, data):
    import json
    tmp = path + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=1, sort_keys=True)
    os.replace(tmp, path)


def export_csv(out_dir):
    """Write one CSV per tab with every matching OPEN job, for Excel to import.
    Languages and the first-seen date are cached in STATE_DIR, so each run only
    reads the ads of jobs it hasn't seen before."""
    import csv
    from datetime import date

    os.makedirs(out_dir, exist_ok=True)
    os.makedirs(STATE_DIR, exist_ok=True)
    lang_path = os.path.join(STATE_DIR, "languages.json")
    seen_path = os.path.join(STATE_DIR, "first_seen.json")
    meta_path = os.path.join(STATE_DIR, "last_export.json")
    languages = _load_json(lang_path, {})
    first_seen = _load_json(seen_path, {})
    meta = _load_json(meta_path, {})

    print("Reading job list...")
    all_jobs, complete = fetch_all_jobs()
    print(f"{len(all_jobs)} jobs read{'' if complete else ' (INCOMPLETE)'}.")
    if not complete:
        print("Job list incomplete - keeping yesterday's files unchanged.")
        return 2
    previous = meta.get("jobs_on_site", 0)
    if previous and len(all_jobs) < previous * 0.5:
        print(f"Only {len(all_jobs)} jobs vs {previous} last time - looks like a site problem; "
              "keeping yesterday's files unchanged.")
        return 2

    rows = {cat: [] for cat in EXPORT_FILES}
    selected = {}
    outside = {}
    for job_id, job in all_jobs.items():
        if EUROPE_ONLY and classify(job["Titel"]) and job.get("Land") not in ALLOWED_COUNTRIES:
            outside[job.get("Land") or "?"] = outside.get(job.get("Land") or "?", 0) + 1
        if is_excluded(job):
            continue
        for cat in classify(job["Titel"]):
            if cat in rows:
                rows[cat].append(job)
                selected[job_id] = job

    if outside:
        print("Left out (outside Europe): " + ", ".join(f"{k} {v}" for k, v in sorted(outside.items())))
    missing = [i for i in selected if i not in languages]
    if missing:
        print(f"Reading {len(missing)} new job ads for languages...")
    for n, job_id in enumerate(missing, 1):
        languages[job_id] = fetch_languages(selected[job_id])
        if n % 10 == 0:
            print(f"  {n}/{len(missing)}")
        time.sleep(PAUSE_SECONDS)

    today = date.today().isoformat()
    for job_id in selected:
        first_seen.setdefault(job_id, today)
    # forget jobs that are no longer listed, so the caches stay small
    languages = {i: v for i, v in languages.items() if i in selected}
    first_seen = {i: v for i, v in first_seen.items() if i in selected}

    for cat, filename in EXPORT_FILES.items():
        jobs = sorted(rows[cat], key=lambda j: (j["Land"] != "Germany", j["Land"], j["Bereich"],
                                                j["Unternehmen"] or "", j["Titel"]))
        path = os.path.join(out_dir, filename)
        with open(path + ".tmp", "w", newline="", encoding="utf-8-sig") as f:
            w = csv.writer(f)
            w.writerow(EXPORT_COLUMNS)
            for j in jobs:
                record = dict(j, Anstellung=anstellung(cat, j["Titel"]),
                              Sprachen=languages.get(j["id"]) or NO_LANGUAGE,
                              **{"Gefunden am": first_seen[j["id"]]})
                w.writerow([record.get(c, "") for c in EXPORT_COLUMNS])
        os.replace(path + ".tmp", path)
        print(f"{filename}: {len(jobs)} jobs")

    _save_json(lang_path, languages)
    _save_json(seen_path, first_seen)
    _save_json(meta_path, {"date": today, "jobs_on_site": len(all_jobs),
                           "exported": {f: len(rows[c]) for c, f in EXPORT_FILES.items()}})
    with open(os.path.join(out_dir, "last_updated.txt"), "w", encoding="utf-8") as f:
        f.write(today + "\n")
    return 0


def start_log():
    """--log: append all output to job_tracker.log next to this script
    (used by the scheduled task, which has no window)."""
    from datetime import datetime
    log = open(os.path.join(SCRIPT_DIR, "job_tracker.log"), "a", encoding="utf-8")
    sys.stdout = sys.stderr = log
    print(f"\n===== {datetime.now():%Y-%m-%d %H:%M} =====")


if __name__ == "__main__":
    if "--log" in sys.argv:
        start_log()
    elif sys.stdout is not None:
        try:
            sys.stdout.reconfigure(errors="replace")   # Windows console + unusual characters
        except AttributeError:
            pass
    if "--export" in sys.argv:
        i = sys.argv.index("--export")
        out = sys.argv[i + 1] if len(sys.argv) > i + 1 else "data"
        sys.exit(export_csv(out))
    if "--selftest" in sys.argv:
        selftest()
        sys.exit(0)
    sys.exit(main(dry_run="--dry-run" in sys.argv, force_cleanup="--cleanup" in sys.argv))
