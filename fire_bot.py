#!/usr/bin/env python3
"""
fire_bot.py - scrape every CAL FIRE status update for one incident and
(a) fill the compiled spreadsheet, or (b) check an existing spreadsheet
against the live website and report every cell that differs.

Usage
-----
  # Fill: build a fresh workbook from the website
  python fire_bot.py fill  --incident eaton     -o eaton_fire_compiled.xlsx
  python fire_bot.py fill  --incident palisades -o palisades_fire_compiled.xlsx

  # Check: compare an existing workbook with the website
  python fire_bot.py check --incident eaton --workbook eaton_fire_compiled.xlsx

  # Verify: compare every cell with the saved PDFs (offline, no browser).
  # Fill runs this automatically at the end unless --no-pdf / --no-verify.
  python fire_bot.py verify --incident eaton --workbook eaton_fire_compiled.xlsx

Useful options
  --limit 5          only process the first 5 reports (quick test run)
  --no-pdf           skip print-to-PDF (faster; PDF columns stay empty)
  --newest-first     number rows 001 = newest instead of 001 = oldest
  --template X.xlsx  copy the column order from an existing workbook
  --show-browser     run Chrome visibly instead of headless
  --incident URL     any CAL FIRE ".../updates" index URL also works
"""
from __future__ import annotations

import argparse
import base64
import datetime as dt
import io
import re
import sys
import time
from dataclasses import dataclass, field
from pathlib import Path

import openpyxl
from bs4 import BeautifulSoup, NavigableString, Tag
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

# --------------------------------------------------------------------------
# 1. Configuration
# --------------------------------------------------------------------------
INCIDENTS = {
    "eaton": "https://www.fire.ca.gov/incidents/2025/1/7/eaton-fire/updates",
    "palisades": "https://www.fire.ca.gov/incidents/2025/1/7/palisades-fire/updates",
}
SHEET_NAMES = {"eaton": "Eaton_Updates", "palisades": "Palisades_Updates"}
# Report_ID prefix, as in the instructions' example "PF_20250107_1106"
ID_PREFIX = {"eaton": "EF", "palisades": "PF"}

# The professor's template (blank workbook). When it is in the working folder
# the bot fills a copy of it, so header colours, widths and formats match.
DEFAULT_TEMPLATE = "Eaton_fire_compiled_template (blank).xlsx"
# Column B has a blank header in the template; the instructions make it
# Report_ID (e.g. "PF_20250107_1106"), so the bot writes that header and value.
# The index-page title ("Update as of ...") is kept on the Sources sheet.
TITLE_COL = "Update_Title"
EXTRA_SHEET = "Extra_Sections"      # only read, for workbooks made by older versions

# Template column order: the template's 70 columns (A..BR). Sections the
# template has no column for (EXTRA_COLUMNS, or new headings) are added as new
# columns to the right of the template's columns, as Rule 4 asks.
COLUMNS = [
    "Report_Sequence", "Report_ID", "Incident_Name_Header", "Report_Date", "Report_Time",
    "Agencies_Listed_Top (social media links)", "Public_Information_Line", "Media_Line",
    "Online_Fire_Information", "Incident_Name", "Start_Date_Time", "Incident_Status", "Location",
    "Type", "Cause", "Counties", "Administration_Unit", "Unified_Command_Agency_Size", "Containment",
    "Structures_Threatened", "Structures_Destroyed", "Structures_Damaged", "Civilian_Injuries",
    "Firefighter_Injuries", "Civilian_Fatalities", "Firefighter_Fatalities", "Situation_Summary",
    "Operational_Update", "Evacuation_Zone_Change_Notice", "Initial_Protective_Actions",
    "Additional_Resources", "Incident_Demographics_Title", "Damage_Assessment_Text",
    "Disaster_Assessment", "Federal_Assistance_Text", "Disaster_Resource_Center_Text",
    "DRC_Westside", "DRC_Eastside", "DRC_Ventura", "Governors_Office_Press_Releases",
    "Family_Assistance_Text", "Missing_Persons_Hotline", "Public_Health_Information",
    "Operational_Briefings", "Community_Meeting", "Community_Meeting_Livestream",
    "Incident_Photos_Videos", "State_Park_Closures", "Evacuation_Order_Zones",
    "Evacuation_Order_Open_To_Residents", "Curfew_Order", "Evacuation_Warning_Zones",
    "Evacuation_Warning_Open_To_Residents", "Evacuation_Orders_Details", "Evacuation_Shelters",
    "Road_Closure_Sources", "Animal_Evacuation_Missing_Pets_Line", "Small_Animal_Shelters",
    "Large_Animal_Shelters", "Assigned_Resources_Text", "Engines", "Water_Tenders", "Helicopters",
    "Dozers", "Hand_Crews", "Other", "Total_Personnel", "Cooperating_Agencies", "PDF_File_Name",
    "PDF_Page_Count",
]
EXTRA_COLUMNS = [
    "School_Closures", "Do_Not_Drink_Order", "Unsafe_Drinking_Water_Notice",
    "California_Wildfires_Reunifications", "Forest_Closures", "Pasadena_Unified_School_District",
    "Repopulation_Recovery_Information", "Shelter_In_Place", "Fuels_Treatment_Effectiveness_Report",
]

# <dt> label on the page  ->  column.  (Incident Facts + Assigned Resources)
FACT_LABELS = {
    "name": "Incident_Name",
    "start date/time": "Start_Date_Time",
    "incident status": "Incident_Status",
    "location": "Location",
    "type": "Type",
    "cause": "Cause",
    "counties": "Counties",
    "county": "Counties",
    "administration unit": "Administration_Unit",
    "size": "Unified_Command_Agency_Size",          # existing workbook stores acreage here
    "containment": "Containment",
    "structures threatened": "Structures_Threatened",
    "structures destroyed": "Structures_Destroyed",
    "structures damaged": "Structures_Damaged",
    "civilian injuries": "Civilian_Injuries",
    "firefighter injuries": "Firefighter_Injuries",
    "civilian fatalities": "Civilian_Fatalities",
    "firefighter fatalities": "Firefighter_Fatalities",
    "engines": "Engines",
    "water tenders": "Water_Tenders",
    "helicopters": "Helicopters",
    "dozers": "Dozers",
    "hand crews": "Hand_Crews",
    "other": "Other",
    "total personnel": "Total_Personnel",
}
UNIFIED_COMMAND_LABEL = "unified command agency(s)"   # used for Administration_Unit if that is blank

# Section heading (h2/h3/h4) -> column.  Several aliases per column, because
# CAL FIRE re-words headings between updates.  Matching ignores case and
# punctuation, and an alias also matches when the heading *starts with* it.
HEADING_ALIASES = {
    "Situation_Summary": ["situation summary", "current situation summary"],
    "Operational_Update": ["operational update", "operations update"],
    "Evacuation_Zone_Change_Notice": ["evacuation zone change", "evacuation zones changed",
                                       "evacuation zone changes"],
    "Initial_Protective_Actions": ["initial protective actions"],
    "Additional_Resources": ["additional resources"],
    "Incident_Demographics_Title": ["incident demographics", "demographics"],
    "Damage_Assessment_Text": ["damage assessment", "damage inspection"],
    "Disaster_Assessment": ["disaster assessment"],
    "Federal_Assistance_Text": ["federal assistance"],
    "Disaster_Resource_Center_Text": ["disaster resource center", "disaster recovery center",
                                      "local assistance center"],
    "Governors_Office_Press_Releases": ["governors office press releases", "governor's office",
                                        "governors office", "governors press releases"],
    "Family_Assistance_Text": ["family assistance center", "family assistance"],
    "Missing_Persons_Hotline": ["missing persons hotline", "missing persons"],
    "Public_Health_Information": ["public health information", "public health"],
    "Operational_Briefings": ["press conferences and operational briefings",
                              "operational briefings", "press conferences", "operational briefing"],
    "Community_Meeting_Livestream": ["community meeting livestream", "community meeting live stream"],
    "Community_Meeting": ["community meeting", "community meetings"],
    "Incident_Photos_Videos": ["incident photos and videos", "incident photos", "photos and videos"],
    "State_Park_Closures": ["state park closures", "state parks closures", "park closures"],
    "Evacuation_Orders_Details": ["evacuation information", "evacuation orders details"],
    "Evacuation_Order_Zones": ["evacuation orders", "evacuation order"],
    "Evacuation_Warning_Zones": ["evacuation warnings", "evacuation warning"],
    "Evacuation_Shelters": ["evacuation shelters", "evacuation shelter", "evacuation centers"],
    "Road_Closure_Sources": ["road closures", "road closure"],
    "Small_Animal_Shelters": ["small animal shelters", "small animals"],
    "Large_Animal_Shelters": ["large animal shelters", "large animals"],
    "Animal_Evacuation_Missing_Pets_Line": ["animal evacuation shelters", "animal evacuation",
                                            "animal shelters"],
    "Assigned_Resources_Text": ["assigned resources"],
    "Cooperating_Agencies": ["cooperating agencies"],
    "School_Closures": ["school closures", "school closure"],
    "Do_Not_Drink_Order": ["do not drink order", "do not drink"],
    "Unsafe_Drinking_Water_Notice": ["unsafe drinking water notice", "unsafe drinking water"],
    "California_Wildfires_Reunifications": ["california wildfires reunifications",
                                            "california wildfires reunification", "reunification"],
    "Forest_Closures": ["forest closures", "forest closure", "national forest closure"],
    "Pasadena_Unified_School_District": ["pasadena unified school district"],
    "Repopulation_Recovery_Information": ["repopulation recovery information", "repopulation",
                                          "recovery information"],
    "Shelter_In_Place": ["shelter in place", "shelter-in-place"],
    "Fuels_Treatment_Effectiveness_Report": ["fuels treatment effectiveness report",
                                             "fuels treatment effectiveness", "fuels treatment"],
}
# Headings that are part of a section's content rather than a section of their
# own. They route to an existing column (Rule 4: a new column only when nothing
# fits) and the heading text itself is copied into the cell, so nothing is lost.
CONTENT_HEADINGS = {
    "state & local road closures": "Road_Closure_Sources",
    "virtual community meeting": "Community_Meeting",
    "angeles national forest closure": "Forest_Closures",
    # sub-headings inside the "Do Not Drink Order" section
    "eaton fire evacuated areas of pasadena water and power water system": "Do_Not_Drink_Order",
    "do not drink your water in the evacuated areas": "Do_Not_Drink_Order",
    "failure to follow this advisory could result in illness": "Do_Not_Drink_Order",
}
# Top-level h2 bands that only group sub-sections; their own text (if any)
# goes nowhere unless listed above (Assigned Resources is listed above).
GROUP_HEADINGS = {"incident facts", "current situation", "evacuation zones",
                  "quick links", "programs", "grants"}

# Inline labels at the start of a paragraph / list item inside a section.
#   scope "block": only that paragraph goes to the column
#   scope "until": that paragraph and everything after it, until the next
#                  heading or the next inline label
INLINE_LABELS = [
    # (label prefix, column, scope)
    ("missing pets line", "Animal_Evacuation_Missing_Pets_Line", "block"),
    ("missing pets", "Animal_Evacuation_Missing_Pets_Line", "block"),
    ("small animals", "Small_Animal_Shelters", "until"),
    ("large animals", "Large_Animal_Shelters", "until"),
    ("disaster resource center", "Disaster_Resource_Center_Text", "until"),
    ("disaster recovery center", "Disaster_Resource_Center_Text", "until"),
    ("westside location", "DRC_Westside", "until"),
    ("eastside location", "DRC_Eastside", "until"),
    ("ventura location", "DRC_Ventura", "until"),
    ("ventura county location", "DRC_Ventura", "until"),
    ("missing persons hotline", "Missing_Persons_Hotline", "block"),
    ("open to residents only", "{OPEN_TO_RESIDENTS}", "block"),   # resolved per section below
    ("livestream", "Community_Meeting_Livestream", "block"),
    ("live stream", "Community_Meeting_Livestream", "block"),
]
OPEN_TO_RESIDENTS = {"Evacuation_Order_Zones": "Evacuation_Order_Open_To_Residents",
                     "Evacuation_Warning_Zones": "Evacuation_Warning_Open_To_Residents"}

# Whole paragraphs matching these patterns are moved to a column, wherever
# they sit inside the evacuation sections.
LINE_RULES = [
    (re.compile(r"\bcurfew\b", re.I), "Curfew_Order",
     {"Evacuation_Order_Zones", "Evacuation_Warning_Zones", "Evacuation_Orders_Details",
      "Evacuation_Order_Open_To_Residents", "Evacuation_Warning_Open_To_Residents"}),
]

BLOCK_TAGS = {"p", "li", "div", "section", "article", "ul", "ol", "table", "tr", "td", "th",
              "dl", "dt", "dd", "blockquote", "figure", "figcaption", "header", "footer"}
HEADING_TAGS = {"h1", "h2", "h3", "h4", "h5", "h6"}
DROP_CLASSES = {"sr-only", "visually-hidden", "visually-hidden-focusable", "visuallyhidden"}
DROP_TEXT = re.compile(r"^\s*(print status update report|external link)\s*$", re.I)


# --------------------------------------------------------------------------
# 2. Parsing one report page (pure function: HTML in, dict out - testable)
# --------------------------------------------------------------------------
def norm_key(s: str) -> str:
    s = s.lower().replace("’", "'")
    s = re.sub(r"[^a-z0-9' ]+", " ", s)
    return re.sub(r"\s+", " ", s).strip(" :")


_ALIAS_INDEX = sorted(((norm_key(a), col) for col, al in HEADING_ALIASES.items() for a in al),
                      key=lambda x: -len(x[0]))   # longest alias first
_INLINE_INDEX = sorted(((norm_key(a), col, sc) for a, col, sc in INLINE_LABELS),
                       key=lambda x: -len(x[0]))


_FACT_INDEX = {norm_key(k): v for k, v in FACT_LABELS.items()}
_CONTENT_INDEX = sorted(((norm_key(k), v) for k, v in CONTENT_HEADINGS.items()),
                        key=lambda x: -len(x[0]))


def content_heading_column(text: str) -> str | None:
    k = norm_key(text)
    for key, col in _CONTENT_INDEX:
        if k == key or k.startswith(key + " "):
            return col
    return None


def heading_to_column(text: str) -> str | None:
    k = norm_key(text)
    for alias, col in _ALIAS_INDEX:
        if k == alias or k.startswith(alias + " "):
            return col
    return None


def new_column_name(text: str) -> str:
    # "Utility Restoration" -> "Utility_Restoration" (keeps the page's capitalization)
    words = re.findall(r"[A-Za-z0-9]+", text)
    return "_".join(words)[:60] or "Unnamed_Section"


def clean_lines(text: str) -> str:
    lines = [re.sub(r"[ \t ]+", " ", ln).strip() for ln in text.split("\n")]
    return "\n".join(ln for ln in lines if ln and not DROP_TEXT.match(ln))


@dataclass
class Block:
    kind: str            # "heading", "text", "fact"
    text: str = ""
    level: int = 0
    label: str = ""      # for facts


def _prune(root: Tag) -> None:
    for t in root.find_all(["script", "style", "noscript", "button", "thead", "svg", "form"]):
        t.decompose()
    for t in root.find_all(True):
        if getattr(t, "decomposed", False):
            continue
        cls = set(t.get("class") or [])
        if cls & DROP_CLASSES or t.get("aria-hidden") == "true":
            t.decompose()
    for a in root.find_all(["a", "span"]):
        if DROP_TEXT.match(a.get_text(" ", strip=True) or "x"):
            a.decompose()


def _flatten(root: Tag) -> list[Block]:
    """Turn the page into an ordered list of headings / paragraphs / dt-dd facts."""
    blocks: list[Block] = []
    buf: list[str] = []

    def flush():
        txt = clean_lines("".join(buf))
        buf.clear()
        if txt:
            blocks.append(Block("text", txt))

    def walk(node: Tag):
        for ch in node.children:
            if isinstance(ch, NavigableString):
                if type(ch) is NavigableString:   # skip comments etc.
                    buf.append(str(ch))
                continue
            if not isinstance(ch, Tag):
                continue
            name = ch.name
            if name in HEADING_TAGS:
                flush()
                blocks.append(Block("heading", clean_lines(ch.get_text(" ")).replace("\n", " "),
                                    level=int(name[1])))
            elif name == "dt":
                flush()
                dd = ch.find_next_sibling()
                val = ""
                if dd is not None and dd.name == "dd":
                    val = clean_lines(dd.get_text("\n"))
                blocks.append(Block("fact", val, label=ch.get_text(" ", strip=True)))
            elif name == "dd":
                continue                                   # consumed with its dt
            elif name == "br":
                buf.append("\n")
            elif name in BLOCK_TAGS:
                flush()
                walk(ch)
                flush()
            else:                                          # inline: a, span, strong, em ...
                walk(ch)
    walk(root)
    flush()
    return blocks


def parse_report(html: str, url: str = "") -> tuple[dict, list[tuple[str, str]]]:
    """Return (row_dict, unmapped_headings[(heading, new_column)])."""
    soup = BeautifulSoup(html, "html.parser")
    main = soup.find("main") or soup.body or soup
    row: dict[str, str] = {}
    unmapped: list[tuple[str, str]] = []

    def put(col: str, text: str):
        text = text.strip()
        if not text:
            return
        row[col] = (row[col] + "\n" + text) if row.get(col) else text

    # ---- header area: title, date/time, social links, phone lines --------
    h1 = main.find("h1")
    if h1:
        name = re.sub(r"^\s*incident update\s*", "", h1.get_text(" ", strip=True), flags=re.I)
        put("Incident_Name_Header", name)
    for dl in main.find_all("dl"):
        dts = {d.get_text(strip=True).rstrip(":").lower(): d for d in dl.find_all("dt")}
        if "date" in dts and "time" in dts:
            put("Report_Date", dts["date"].find_next_sibling("dd").get_text(strip=True))
            put("Report_Time", dts["time"].find_next_sibling("dd").get_text(strip=True))
            dl.decompose()
            break

    first_band = None
    for h2 in main.find_all("h2"):
        if norm_key(h2.get_text()) == "incident facts":
            first_band = h2
            break
    header_nodes: list[Tag] = []
    if first_band is not None:
        # everything that comes before the "Incident Facts" band
        for el in main.find_all(True):
            if el is first_band:
                break
            header_nodes.append(el)
        socials = []
        for a in [e for e in header_nodes if e.name == "a"]:
            href = a.get("href", "")
            txt = a.get_text(" ", strip=True)
            txt = re.sub(r"\s*External Link\s*$", "", txt, flags=re.I).strip()
            if href.startswith("http") and "fire.ca.gov" not in href and txt:
                socials.append(txt)
        if socials:
            put("Agencies_Listed_Top (social media links)", "\n".join(socials))
        # one line per leaf block, so "Public Information Line:" stays with its number
        header_text = "\n".join(
            re.sub(r"\s+", " ", e.get_text(" ")).strip() for e in header_nodes
            if e.name in ("p", "li", "div") and not e.find(["p", "li", "div"]))
        for ln in dict.fromkeys(header_text.split("\n")):
            low = ln.lower()
            if "public information line" in low:
                put("Public_Information_Line", ln)
            elif "media line" in low:
                put("Media_Line", ln)
            elif "online" in low and "information" in low:
                put("Online_Fire_Information", ln)
            elif re.search(r"https?://", ln):
                # other "Agency: https://..." links in the same header block
                put("Online_Fire_Information", ln)

    _prune(main)
    blocks = _flatten(main)

    # ---- body: state machine over headings / paragraphs / facts ----------
    unified_cmd = ""
    headings: dict[str, list[str]] = {}
    section: str | None = None        # current column from heading
    inline: str | None = None         # current column from an "until" inline label
    seen_first_band = first_band is None
    for b in blocks:
        if b.kind == "heading":
            if b.level == 1:
                continue
            if not seen_first_band:
                if norm_key(b.text) == "incident facts":
                    seen_first_band = True
                continue
            if not b.text.strip():
                continue                                   # blank heading: keep section
            inline = None
            col = content_heading_column(b.text)
            if col:                                        # heading is part of the content
                section = col
                put(col, b.text)
                headings.setdefault(col, []).append(b.text)
                continue
            col = heading_to_column(b.text)
            if col:
                section = col
                headings.setdefault(col, []).append(b.text)
            elif norm_key(b.text) in GROUP_HEADINGS:
                section = None
            else:
                col = new_column_name(b.text)
                unmapped.append((b.text, col))
                headings.setdefault(col, []).append(b.text)
                section = col
            continue
        if not seen_first_band:
            continue
        if b.kind == "fact":
            key = norm_key(b.label)
            if key in _FACT_INDEX:
                put(_FACT_INDEX[key], b.text)
            elif key == norm_key(UNIFIED_COMMAND_LABEL):
                unified_cmd = b.text
            elif key not in ("date", "time"):
                col = new_column_name(b.label)
                unmapped.append((b.label, col))
                put(col, b.text)
            continue
        # plain paragraph / list item
        text = b.text
        if section in ("Cooperating_Agencies",):
            text = "\n".join(ln for ln in text.split("\n")
                             if norm_key(ln) not in ("name", "phone", "address", "url",
                                                     "name phone address url"))
        k = norm_key(text)
        target = inline or section
        matched = False
        for alias, col, scope in _INLINE_INDEX:
            if k == alias or k.startswith(alias + " "):   # whole words: "centers" != "center"
                if col == "{OPEN_TO_RESIDENTS}":
                    col = OPEN_TO_RESIDENTS.get(section or "", None)
                    if col is None:
                        break
                rest = re.sub(r"^\W*" + r"\W*".join(map(re.escape, alias.split()))
                              + r"[\s:!.\-–—]*", "", text, flags=re.I).strip()
                if scope == "until":
                    inline = col
                put(col, rest)
                matched = True
                break
        if matched:
            continue
        for rx, col, within in LINE_RULES:
            if target in within and rx.search(text):
                target = col
                break
        if target:
            put(target, text)

    if not row.get("Administration_Unit") and unified_cmd:
        put("Administration_Unit", unified_cmd)
    row["_headings"] = headings          # column -> page heading(s) it came from
    return row, unmapped


# --------------------------------------------------------------------------
# 3. Browser layer (Selenium + headless Chrome)
# --------------------------------------------------------------------------
@dataclass
class Report:
    url: str
    title_on_index: str
    index_pos: int
    html: str = ""
    page_title: str = ""
    pdf_bytes: bytes | None = None
    row: dict = field(default_factory=dict)
    when: dt.datetime | None = None


def make_driver(show: bool):
    from selenium import webdriver
    opts = webdriver.ChromeOptions()
    if not show:
        opts.add_argument("--headless=new")
    opts.add_argument("--window-size=1400,2000")
    opts.add_argument("--disable-gpu")
    opts.add_argument("--no-sandbox")
    return webdriver.Chrome(options=opts)        # Selenium Manager fetches chromedriver


def wait_css(driver, css: str, timeout: int = 30):
    from selenium.webdriver.common.by import By
    from selenium.webdriver.support import expected_conditions as EC
    from selenium.webdriver.support.ui import WebDriverWait
    WebDriverWait(driver, timeout).until(EC.presence_of_element_located((By.CSS_SELECTOR, css)))


def collect_index(driver, index_url: str) -> list[Report]:
    driver.get(index_url)
    wait_css(driver, "main a[href*='/updates/']")
    time.sleep(1.5)
    soup = BeautifulSoup(driver.page_source, "html.parser")
    base = re.match(r"https?://[^/]+", index_url).group(0)
    out, seen = [], set()
    for a in soup.select("main a[href]"):
        href = a["href"]
        if not re.search(r"/updates/[0-9a-f-]{20,}", href):
            continue
        url = href if href.startswith("http") else base + href
        if url in seen:
            continue
        seen.add(url)
        out.append(Report(url=url, title_on_index=a.get_text(" ", strip=True), index_pos=len(out)))
    return out


def fetch_report(driver, rep: Report, want_pdf: bool, retries: int = 3) -> None:
    last = None
    for attempt in range(retries):
        try:
            driver.get(rep.url)
            wait_css(driver, "main h2")
            time.sleep(1.0)
            rep.html = driver.page_source
            rep.page_title = driver.title
            if want_pdf:
                res = driver.execute_cdp_cmd("Page.printToPDF", {"printBackground": True})
                rep.pdf_bytes = base64.b64decode(res["data"])
            return
        except Exception as e:  # noqa: BLE001 - retry on any page error
            last = e
            time.sleep(2 * (attempt + 1))
    raise RuntimeError(f"Could not load {rep.url}: {last}")


# --------------------------------------------------------------------------
# 4. Assembling the table
# --------------------------------------------------------------------------
def report_datetime(row: dict) -> dt.datetime | None:
    try:
        return dt.datetime.strptime(f"{row.get('Report_Date','')} {row.get('Report_Time','')}",
                                    "%m/%d/%Y %I:%M %p")
    except ValueError:
        return None


def pdf_name_from_title(title: str) -> str:
    # "Eaton Fire: Incident Update on 08/06/2026 at 10:47 AM | CAL FIRE"
    # -> "Eaton Fire_ Incident Update on 08_06_2026 at 10_47 AM _ CAL FIRE.pdf"
    return re.sub(r'[:/\\|?*"<>]', "_", title).strip() + ".pdf"


def build_rows(reports: list[Report], pdf_dir: Path | None, newest_first: bool,
               columns: list[str], id_prefix: str = "EF"
               ) -> tuple[list[dict], list[tuple[str, str, str]]]:
    from pypdf import PdfReader

    new_cols: list[tuple[str, str, str]] = []
    used_names: dict[str, int] = {}
    for rep in sorted(reports, key=lambda r: r.index_pos):        # index order for _partN
        row, unmapped = parse_report(rep.html, rep.url)
        for heading, col in unmapped:
            new_cols.append((rep.url, heading, col))
        if rep.page_title:
            name = pdf_name_from_title(rep.page_title)
            n = used_names.get(name, 0) + 1
            used_names[name] = n
            if n > 1:
                name = name[:-4] + f"_part{n}.pdf"
            row["PDF_File_Name"] = name
            if rep.pdf_bytes:
                row["PDF_Page_Count"] = str(len(PdfReader(io.BytesIO(rep.pdf_bytes)).pages))
                if pdf_dir:
                    (pdf_dir / name).write_bytes(rep.pdf_bytes)
        row["_url"] = rep.url
        row[TITLE_COL] = rep.title_on_index            # column B, as in the template
        rep.row, rep.when = row, report_datetime(row)

    def sort_key(r: Report):
        # ties (two posts in the same minute): the one listed lower on the
        # index page was posted first
        return (r.when or dt.datetime.min, -r.index_pos)
    # Report_ID = <prefix>_<YYYYMMDD>_<HHMM, 24-hour>; a second post in the
    # same minute gets "_2", a third "_3" (numbered oldest first).
    id_count: dict[str, int] = {}
    for rep in sorted(reports, key=sort_key):
        if rep.when:
            base = f"{id_prefix}_{rep.when:%Y%m%d_%H%M}"
            n = id_count.get(base, 0) + 1
            id_count[base] = n
            rep.row["Report_ID"] = base if n == 1 else f"{base}_{n}"
    ordered = sorted(reports, key=sort_key, reverse=newest_first)
    rows = []
    for i, rep in enumerate(ordered, 1):
        rep.row["Report_Sequence"] = f"{i:03d}"
        rows.append(rep.row)
    return rows, new_cols


def quality_checks(rows: list[dict], columns: list[str]) -> list[str]:
    problems = []
    seq = [r["Report_Sequence"] for r in rows]
    if seq != [f"{i:03d}" for i in range(1, len(rows) + 1)]:
        problems.append("Report_Sequence is not contiguous from 001")
    if any(not c for c in columns):
        problems.append("A template column has a blank header")
    for r in rows:
        if report_datetime(r) is None:
            problems.append(f"Unparseable date/time on {r.get('_url')}")
        for c in ("Incident_Name", "Report_Date", "Report_Time", "Containment"):
            if not r.get(c):
                problems.append(f"{c} empty on {r.get('_url')}")
        when = report_datetime(r)
        rid = r.get("Report_ID") or ""
        if when and not re.fullmatch(rf"[A-Z]+_{when:%Y%m%d_%H%M}(_\d+)?", rid):
            problems.append(f"Report_ID {rid!r} does not match {r.get('Report_Date')} "
                            f"{r.get('Report_Time')} on {r.get('_url')}")
        for c, v in r.items():   # Rule 3: blanks only, never placeholders
            if isinstance(v, str) and v.strip().upper() in ("N/A", "NONE", "UNKNOWN", "NULL"):
                problems.append(f"{c} holds placeholder {v!r} on {r.get('_url')} - check the page")
    ids = [r.get("Report_ID") for r in rows if r.get("Report_ID")]
    if len(ids) != len(set(ids)):
        problems.append("Report_ID values are not unique")
    return problems


def _style_header(ws) -> None:
    head = Font(bold=True, color="FFFFFF")
    fill = PatternFill("solid", fgColor="7F1D1D")
    for c in ws[1]:
        c.font, c.fill = head, fill
        c.alignment = Alignment(wrap_text=True, vertical="top")


def write_workbook(path: Path, sheet: str, columns: list[str], extra_cols: list[str],
                   rows: list[dict], template: Path | None = None) -> Path:
    """Main sheet = the template's columns in the template's own formatting,
    then any new columns (Rule 4) to the right of them, styled the same way."""
    from copy import copy

    all_cols = columns + extra_cols
    styles: dict[int, object] = {}
    if template:
        wb = openpyxl.load_workbook(template)
        ws = wb.worksheets[0]
        for other in wb.worksheets[1:]:
            wb.remove(other)
        if ws.max_row > 1:                     # template's pre-filled rows are replaced
            styles = {j: copy(ws.cell(2, j)._style) for j in range(1, len(columns) + 1)}
            ws.delete_rows(2, ws.max_row - 1)
        for j, c in enumerate(columns, 1):     # blank template header (column B) -> Report_ID
            if ws.cell(1, j).value is None:
                ws.cell(1, j).value = c
        head_style = copy(ws.cell(1, len(columns))._style)
        text_style = copy(styles.get(3)) if 3 in styles else None
        for j, c in enumerate(extra_cols, len(columns) + 1):
            h = ws.cell(1, j, c)
            h._style = copy(head_style)
            ws.column_dimensions[get_column_letter(j)].width = 40
            if text_style is not None:
                styles[j] = text_style
    else:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(all_cols)
        _style_header(ws)
        for i, col in enumerate(all_cols, 1):
            ws.column_dimensions[get_column_letter(i)].width = 14 if len(col) < 14 else min(40, len(col))
        ws.freeze_panes = "A2"
    ws.title = sheet
    for i, r in enumerate(rows, 2):
        for j, c in enumerate(all_cols, 1):
            cell = ws.cell(i, j, r.get(c))
            if j in styles:
                cell._style = copy(styles[j])  # the template's own cell format for this column

    src = wb.create_sheet("Sources")
    src.append(["Report_Sequence", "Update_Title", "Report_ID", "PDF_File_Name", "Source_URL"])
    for r in rows:
        src.append([r.get("Report_Sequence"), r.get(TITLE_COL), r.get("Report_ID"),
                    r.get("PDF_File_Name"), r.get("_url")])
    _style_header(src)
    for col, w in zip("ABCDE", (16, 40, 22, 70, 95)):
        src.column_dimensions[col].width = w
    return save_unlocked(wb, path)


def write_new_columns_note(path: Path, extra_cols: list[str], rows: list[dict],
                           template: Path | None, n_template_cols: int) -> Path:
    """Plain-text note for the supervisor (Rule 4: 'If you add a new column,
    please inform the supervisor')."""
    lines = [
        "NEW COLUMNS ADDED TO THE DATASET",
        "=" * 32,
        f"Created: {dt.datetime.now():%Y-%m-%d %H:%M}",
        f"Template: {template.name if template else '(none)'} ({n_template_cols} columns, A-"
        f"{get_column_letter(n_template_cols)})",
        "",
        "Rule 4 of the extraction instructions: when a report contains information that",
        "does not fit any existing template column, add a new column named after the",
        "section title and inform the supervisor. The columns below were added for that",
        "reason. They are on the main sheet, to the right of the template's last column",
        "(PDF_Page_Count). Text is copied verbatim; reports without the section are blank.",
        "",
    ]
    for k, col in enumerate(extra_cols, n_template_cols + 1):
        used = [r for r in rows if r.get(col) not in (None, "")]
        heads: dict[str, int] = {}
        for r in used:
            for h in dict.fromkeys(r.get("_headings", {}).get(col, [])):
                heads[h] = heads.get(h, 0) + 1
        lines.append(f"{get_column_letter(k)}. {col}")
        lines.append(f"   Reports with this section: {len(used)} of {len(rows)}")
        if used:
            lines.append(f"   First: Report_Sequence {used[0].get('Report_Sequence')} "
                         f"({used[0].get('Report_ID')}, {used[0].get('Report_Date')} {used[0].get('Report_Time')})")
            lines.append(f"   Last:  Report_Sequence {used[-1].get('Report_Sequence')} "
                         f"({used[-1].get('Report_ID')}, {used[-1].get('Report_Date')} {used[-1].get('Report_Time')})")
        if heads:
            lines.append("   Section title(s) on the report pages:")
            for h, n in sorted(heads.items(), key=lambda x: -x[1]):
                lines.append(f'     - "{h}" ({n} report{"s" if n != 1 else ""})')
        lines.append("")
    path.write_text("\n".join(lines), encoding="utf-8")
    return path


def read_compiled(path: Path) -> tuple[list[str], list[dict]]:
    """Read a compiled workbook: main sheet + Extra_Sections merged per row."""
    wb = openpyxl.load_workbook(path, read_only=True)
    ws = wb.worksheets[0]
    it = ws.iter_rows(values_only=True)
    hdr = list(next(it))
    if len(hdr) > 1 and hdr[1] is None:
        hdr[1] = TITLE_COL
    rows = [dict(zip(hdr, r)) for r in it if any(v is not None for v in r)]
    if EXTRA_SHEET in wb.sheetnames:
        eit = wb[EXTRA_SHEET].iter_rows(values_only=True)
        ehdr = list(next(eit))
        extra = {str(r[0]): dict(zip(ehdr[2:], r[2:])) for r in eit if r and r[0] is not None}
        for d in rows:
            d.update(extra.get(str(d.get("Report_Sequence")), {}))
        hdr += [h for h in ehdr[2:] if h not in hdr]
    return hdr, rows


def save_unlocked(wb, path: Path) -> Path:
    """Save; if the file is open in Excel (locked), save next to it under a timestamped name."""
    try:
        wb.save(path)
        return path
    except PermissionError:
        alt = path.with_name(f"{path.stem}_{dt.datetime.now():%Y%m%d_%H%M%S}{path.suffix}")
        wb.save(alt)
        print(f"! {path} is open in another program (Excel?) - saved to {alt} instead")
        return alt


# --------------------------------------------------------------------------
# 5. Check mode: compare an existing workbook with the website
# --------------------------------------------------------------------------
def squash(v) -> str:
    return re.sub(r"\s+", " ", "" if v is None else str(v)).strip()


def check_workbook(existing: Path, site_rows: list[dict], out: Path,
                   skip_cols: tuple[str, ...] = ()) -> dict:
    hdr, sheet_rows = read_compiled(existing)

    def key(r):  # PDF name is unique (it carries _part2 for same-minute posts)
        return squash(r.get("PDF_File_Name")) or f"{squash(r.get('Report_Date'))} {squash(r.get('Report_Time'))}"
    site = {key(r): r for r in site_rows}
    mine = {}
    dupes = []
    for r in sheet_rows:
        k = key(r)
        if k in mine:
            dupes.append(k)
        mine[k] = r

    compare_cols = [c for c in hdr if c and c not in ("Report_Sequence", *skip_cols)]
    diffs = []
    col_counts: dict[str, int] = {}
    for k, r in mine.items():
        s = site.get(k)
        if s is None:
            continue
        for c in compare_cols:
            a, b = squash(r.get(c)), squash(s.get(c))
            if a != b:
                diffs.append([squash(r.get("Report_Sequence")), k, c,
                              "" if r.get(c) is None else str(r.get(c)),
                              "" if s.get(c) is None else str(s.get(c)), s.get("_url")])
                col_counts[c] = col_counts.get(c, 0) + 1
    only_site = [k for k in site if k not in mine]
    only_sheet = [k for k in mine if k not in site]

    rep = openpyxl.Workbook()
    sm = rep.active
    sm.title = "Summary"
    sm.append(["Workbook checked", str(existing)])
    sm.append(["Reports on website", len(site)])
    sm.append(["Rows in workbook", len(sheet_rows)])
    sm.append(["Matched rows", len(set(site) & set(mine))])
    sm.append(["Reports missing from workbook", len(only_site)])
    sm.append(["Workbook rows not on website", len(only_sheet)])
    sm.append(["Duplicate keys in workbook", len(dupes)])
    sm.append(["Cells that differ", len(diffs)])
    sm.append([])
    sm.append(["Column", "Cells that differ"])
    for c, n in sorted(col_counts.items(), key=lambda x: -x[1]):
        sm.append([c, n])
    sm.column_dimensions["A"].width = 45
    d = rep.create_sheet("Differences")
    d.append(["Report_Sequence (workbook)", "PDF_File_Name / key", "Column",
              "In workbook", "On website", "Source_URL"])
    for row in diffs:
        d.append(row)
    for col, w in zip("ABCDEF", (12, 60, 32, 60, 60, 90)):
        d.column_dimensions[col].width = w
    m = rep.create_sheet("Missing")
    m.append(["Where", "Key"])
    for k in only_site:
        m.append(["On website, not in workbook", k])
    for k in only_sheet:
        m.append(["In workbook, not on website", k])
    for k in dupes:
        m.append(["Duplicate row in workbook", k])
    rep.save(out)
    return {"site": len(site), "sheet": len(sheet_rows), "diffs": len(diffs),
            "only_site": len(only_site), "only_sheet": len(only_sheet), "by_col": col_counts}


# --------------------------------------------------------------------------
# 6. Verify mode: compare every workbook cell with the saved report PDFs
# --------------------------------------------------------------------------
def _alnum(s) -> str:
    """Lower-case letters/digits only, so PDF icons, line wraps and quotes don't matter."""
    return re.sub(r"[^a-z0-9]+", "", str(s).lower())


def _words(s) -> list[str]:
    return re.findall(r"[a-z0-9]+", str(s).lower())


VERIFY_SKIP = {"Report_Sequence", "Report_ID", TITLE_COL, "PDF_File_Name", "PDF_Page_Count"}
_EXTRA_LABELS = ["unified command agency(s)", "unified command agency s", "incident update",
                 "incident facts", "current situation", "date", "time"]


def _label_strings(columns: list[str]) -> list[str]:
    """Headings / field labels that appear in the PDF but never inside a cell."""
    labels = set(FACT_LABELS) | set(GROUP_HEADINGS) | set(_EXTRA_LABELS)
    for al in HEADING_ALIASES.values():
        labels.update(al)
    labels.update(c.replace("_", " ") for c in columns if c)
    return sorted({_alnum(x) for x in labels if _alnum(x)}, key=len, reverse=True)


def verify_pdfs(workbook: Path, pdf_dir: Path, out: Path) -> dict:
    """Check each row of `workbook` against the PDF named in its PDF_File_Name column.

    1. every line of every filled cell must appear in the PDF
       (exact, else every word of it must be in the PDF - tables wrap differently);
    2. every empty Incident-Facts field must also be empty in the PDF;
    3. PDF_Page_Count must equal the real page count;
    4. every line of PDF text (headings/labels aside) must appear somewhere in the row.
    """
    from pypdf import PdfReader

    hdr, rows = read_compiled(workbook)

    labels = _label_strings(hdr)
    fact_cols: dict[str, list[str]] = {}
    for lab, col in FACT_LABELS.items():
        fact_cols.setdefault(col, []).append(lab)
    stop = "|".join(re.escape(x) for x in sorted(set(FACT_LABELS) | set(_EXTRA_LABELS[:1])
                                                  | {"assigned resources", "current situation"},
                                                  key=len, reverse=True))

    issues: list[list] = []          # [Report_ID, column, problem, detail, pdf]
    n_lines = n_exact = 0
    for d in rows:
        rid = d.get("Report_ID") or f"{d.get('Report_Sequence')} {d.get(TITLE_COL) or ''}".strip()
        name = d.get("PDF_File_Name")
        pdf = pdf_dir / str(name) if name else None
        if not pdf or not pdf.exists():
            issues.append([rid, "PDF_File_Name", "PDF not found", str(name), ""])
            continue
        reader = PdfReader(pdf)
        raw = "\n".join(p.extract_text() or "" for p in reader.pages)
        T, Tw = _alnum(raw), set(_words(raw))
        flat = re.sub(r"\s+", " ", raw)

        if d.get("PDF_Page_Count") not in (None, "") and str(d["PDF_Page_Count"]) != str(len(reader.pages)):
            issues.append([rid, "PDF_Page_Count", "page count differs",
                           f"sheet {d['PDF_Page_Count']} / PDF {len(reader.pages)}", pdf.name])

        # 1 + 2: sheet -> PDF
        for col, val in d.items():
            if not col or col in VERIFY_SKIP:
                continue
            if val not in (None, ""):
                for ln in str(val).split("\n"):
                    if not _words(ln):
                        continue
                    n_lines += 1
                    if _alnum(ln) in T:
                        n_exact += 1
                        continue
                    missing = [w for w in _words(ln) if w not in Tw]
                    if missing:
                        issues.append([rid, col, "cell text not in PDF",
                                       f"{ln[:200]}   [missing words: {' '.join(missing[:8])}]", pdf.name])
            elif col in fact_cols:
                for lab in fact_cols[col]:
                    m = re.search(r"(?i)(?<![a-z])" + re.escape(lab) + r"\s+(.*?)\s*(?=(?:" + stop
                                  + r")(?![a-z])|$)", flat)
                    if m and m.group(1).strip() and len(m.group(1)) < 80:
                        issues.append([rid, col, "empty in sheet, PDF has a value",
                                       m.group(1).strip(), pdf.name])
                        break

        # 4: PDF -> sheet
        S = _alnum(" ".join(str(v) for k, v in d.items() if v not in (None, "") and k != "PDF_File_Name"))
        for ln in raw.split("\n"):
            a = _alnum(ln)
            if len(a) < 25 or a in S or DROP_TEXT.match(ln):
                continue
            rest = a
            for lab in labels:
                rest = rest.replace(lab, "")
            if len(rest) < 8:                     # nothing but headings / field labels
                continue
            if len(a) <= 60 and rest in S:        # short "Label: value" line, value captured
                continue
            issues.append([rid, "", "PDF text not in sheet", ln.strip()[:200], pdf.name])

    by_kind: dict[str, int] = {}
    by_col: dict[str, int] = {}
    for i in issues:
        by_kind[i[2]] = by_kind.get(i[2], 0) + 1
        if i[1]:
            by_col[i[1]] = by_col.get(i[1], 0) + 1

    rep = openpyxl.Workbook()
    sm = rep.active
    sm.title = "Summary"
    for k, v in [("Workbook verified", str(workbook)), ("PDF folder", str(pdf_dir)),
                 ("Rows", len(rows)), ("Cell lines checked", n_lines),
                 ("Lines matching the PDF word for word", n_exact),
                 ("Lines with all words in the PDF (layout differs)",
                  n_lines - n_exact - by_kind.get("cell text not in PDF", 0)),
                 ("Issues", len(issues))]:
        sm.append([k, v])
    sm.append([])
    sm.append(["Problem", "Count"])
    for k, v in sorted(by_kind.items(), key=lambda x: -x[1]):
        sm.append([k, v])
    sm.append([])
    sm.append(["Column", "Issues"])
    for k, v in sorted(by_col.items(), key=lambda x: -x[1]):
        sm.append([k, v])
    sm.column_dimensions["A"].width = 50
    iw = rep.create_sheet("Issues")
    iw.append(["Report_ID", "Column", "Problem", "Detail", "PDF"])
    for i in issues:
        iw.append(i)
    for col, w in zip("ABCDE", (20, 34, 30, 110, 70)):
        iw.column_dimensions[col].width = w
    out = save_unlocked(rep, out)
    return {"rows": len(rows), "lines": n_lines, "exact": n_exact, "issues": len(issues),
            "by_kind": by_kind, "by_col": by_col, "out": out}


def print_verify(res: dict, out: Path) -> None:
    print(f"PDF verify: {res['rows']} rows | {res['lines']} cell lines checked | "
          f"{res['exact']} exact | issues: {res['issues']}")
    for k, n in sorted(res["by_kind"].items(), key=lambda x: -x[1]):
        print(f"  {n:4d}  {k}")
    print(f"Verify report: {res.get('out', out)}")


# --------------------------------------------------------------------------
# 7. Command line
# --------------------------------------------------------------------------
def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("mode", choices=["fill", "check", "verify"])
    ap.add_argument("--incident", default="eaton",
                    help="eaton | palisades | full CAL FIRE '.../updates' URL")
    ap.add_argument("-o", "--output", help="workbook to write (fill mode)")
    ap.add_argument("--workbook", help="existing workbook to check (check mode)")
    ap.add_argument("--report", help="where to write the check / verify report")
    ap.add_argument("--no-verify", action="store_true",
                    help="fill mode: skip the automatic PDF verify at the end")
    ap.add_argument("--template", help="take column order from this workbook's first row")
    ap.add_argument("--pdf-dir", help="folder for the per-report PDFs (default: <incident>_pdfs)")
    ap.add_argument("--no-pdf", action="store_true", help="skip print-to-PDF")
    ap.add_argument("--newest-first", action="store_true", help="001 = newest report")
    ap.add_argument("--limit", type=int, help="process only the first N reports on the index")
    ap.add_argument("--delay", type=float, default=0.5, help="pause between pages, seconds")
    ap.add_argument("--show-browser", action="store_true")
    args = ap.parse_args(argv)

    slug = args.incident.lower()
    index_url = INCIDENTS.get(slug, args.incident)
    if not index_url.startswith("http"):
        ap.error("--incident must be eaton, palisades, or a full URL")
    if slug not in INCIDENTS:
        m = re.search(r"/([a-z0-9-]+)-fire/updates", index_url)
        slug = m.group(1) if m else "incident"
    sheet = SHEET_NAMES.get(slug, f"{slug.capitalize()}_Updates")
    id_prefix = ID_PREFIX.get(slug, "".join(w[0] for w in slug.split("-")).upper() + "F")

    template = Path(args.template) if args.template else Path(DEFAULT_TEMPLATE)
    if not template.exists():
        if args.template:
            ap.error(f"template not found: {template}")
        template = None
    columns = list(COLUMNS)
    if template:
        hdr = [c.value for c in next(openpyxl.load_workbook(template, read_only=True)
                                     .worksheets[0].iter_rows(max_row=1))]
        columns = [h if h else ("Report_ID" if i == 1 else f"Column_{i + 1}")
                   for i, h in enumerate(hdr)]
    # every known column the template lacks goes to the Extra_Sections sheet
    extra_cols = [c for c in COLUMNS + EXTRA_COLUMNS if c not in columns]
    if args.mode in ("check", "verify") and not args.workbook:
        ap.error(f"{args.mode} mode needs --workbook")

    if args.mode == "verify":                     # offline: no browser needed
        pdf_dir = Path(args.pdf_dir or f"{slug}_pdfs")
        if not pdf_dir.is_dir():
            ap.error(f"PDF folder not found: {pdf_dir} (use --pdf-dir)")
        out = Path(args.report or f"verify_report_{slug}.xlsx")
        print_verify(verify_pdfs(Path(args.workbook), pdf_dir, out), out)
        return 0

    pdf_dir = None
    if not args.no_pdf and args.mode == "fill":
        pdf_dir = Path(args.pdf_dir or f"{slug}_pdfs")
        pdf_dir.mkdir(parents=True, exist_ok=True)

    print(f"Opening index: {index_url}")
    driver = make_driver(args.show_browser)
    try:
        reports = collect_index(driver, index_url)
        print(f"Found {len(reports)} reports on the index")
        if args.limit:
            reports = reports[: args.limit]
        for i, rep in enumerate(reports, 1):
            fetch_report(driver, rep, want_pdf=not args.no_pdf)
            print(f"  [{i}/{len(reports)}] {rep.title_on_index}")
            time.sleep(args.delay)
    finally:
        driver.quit()

    rows, new_cols = build_rows(reports, pdf_dir, args.newest_first, columns, id_prefix)
    for _, _, col in new_cols:
        if col not in columns and col not in extra_cols:
            extra_cols.append(col)
    # drop extra columns that no report uses
    extra_cols = [c for c in extra_cols if any(r.get(c) not in (None, "") for r in rows)]
    if new_cols:
        print(f"! {len(new_cols)} heading(s) had no mapping and became new columns")
    if extra_cols and args.mode == "fill":
        log = write_new_columns_note(Path(f"NEW_COLUMNS_{slug}.txt"), extra_cols, rows,
                                     template, len(columns))
        print(f"! {len(extra_cols)} new column(s) added after the template's columns - see {log}")

    problems = quality_checks(rows, columns)
    if problems:
        print("Quality-check warnings:")
        for p in problems[:30]:
            print("  -", p)

    if args.mode == "fill":
        out = Path(args.output or f"{slug}_fire_compiled.xlsx")
        if problems and any(k in p for p in problems
                            for k in ("Report_Sequence", "blank header", "Report_ID")):
            print("Stopping: structural check failed, workbook not written.")
            return 1
        out = write_workbook(out, sheet, columns, extra_cols, rows, template)
        print(f"Wrote {len(rows)} rows x {len(columns)} template columns"
              + (f" + {len(extra_cols)} new column(s)" if extra_cols else "")
              + f" to {out}" + (f" (layout from {template})" if template else ""))
        if pdf_dir and not args.no_verify:
            vout = Path(f"verify_report_{slug}.xlsx")
            print("Verifying every cell against the saved PDFs...")
            print_verify(verify_pdfs(out, pdf_dir, vout), vout)
    else:
        out = Path(args.report or f"check_report_{slug}.xlsx")
        res = check_workbook(Path(args.workbook), rows, out,
                             skip_cols=("PDF_Page_Count",) if args.no_pdf else ())
        print(f"Website: {res['site']} reports | workbook: {res['sheet']} rows | "
              f"cells that differ: {res['diffs']} | missing from workbook: {res['only_site']} | "
              f"not on website: {res['only_sheet']}")
        for c, n in sorted(res["by_col"].items(), key=lambda x: -x[1])[:15]:
            print(f"  {n:4d}  {c}")
        print(f"Full report: {out}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
