# rsna_scraper_us_paginated_github

import datetime
import json
import os
import re
import sys
import time
from urllib.parse import parse_qs, unquote, urlparse
import pandas as pd
from playwright.sync_api import sync_playwright
from rsna_city_queue_helper import RateLimitPacer, build_us_city_queue, run_city_queue_with_cap_handling

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DIRECTORY_URL = "https://payment.rsna.org/Membership/National-Members"

CHECKPOINT_FILE = os.path.join(BASE_DIR, "rsna_us_paginated_checkpoint.json")
OUTPUT_EXCEL = os.path.join(BASE_DIR, "RSNA_US_Members_All.xlsx")
USER_DATA_DIR = os.path.join(BASE_DIR, "rsna_browser_profile")

US_COUNTRY_VALUE = "USA"
STATE_CHUNK_SIZE = 5
MAX_PAGES_PER_SEARCH = 250

MAIN_SEARCH_INPUT = "#dnn_ctr2733_DNNWebControlContainer_ctl01_txtSearchBox"
SUBMIT_BUTTON = "#dnn_ctr2733_DNNWebControlContainer_ctl01_btnSubmitBtn"

BROAD_QUERIES = {"Radiology", "Imaging"}

SEARCH_QUERIES = [
    "Pediatric Radiology",
    "Radiology",
    "Imaging",
    "3D Printing",
    "Artificial Intelligence",
    "Biomarkers/Quantitative Imaging",
    "Breast (Imaging and Interventional)",
    "Cardiac Radiology",
    "Chest Radiology",
    "Computed Tomography",
    "Education",
    "Emergency Radiology",
    "Fluoroscopy",
    "Gastrointestinal Radiology",
    "Genitourinary Radiology",
    "Head & Neck",
    "Health Policy",
    "Informatics",
    "Interventional Radiology",
    "Leadership and Management",
    "Molecular Imaging",
    "Musculoskeletal Radiology",
    "Magnetic Resonance Imaging",
    "Nuclear Medicine",
    "Neuroradiology",
    "Obstetric/Gynecologic Radiology",
    "Oncologic Imaging",
    "Other",
    "Physics & Basic Science",
    "Professionalism (including Ethics)",
    "Radiation Oncology",
    "Research & Statistical Methods",
    "Safety & Quality",
    "Ultrasound",
    "Vascular Radiology",
]

ALL_US_STATES = [
    "AL", "AK", "AZ", "AR", "CA", "CO", "CT", "DE", "FL", "GA",
    "HI", "ID", "IL", "IN", "IA", "KS", "KY", "LA", "ME", "MD",
    "MA", "MI", "MN", "MS", "MO", "MT", "NE", "NV", "NH", "NJ",
    "NM", "NY", "NC", "ND", "OH", "OK", "OR", "PA", "RI", "SC",
    "SD", "TN", "TX", "UT", "VT", "VA", "WA", "WV", "WI", "WY", "DC",
]

ALL_JOB_FUNCTIONS = [
    ("ADMIN", "Administrator"),
    ("APP", "Advanced Practice Provider"),
    ("ARCH", "Architect"),
    ("DENT", "Dentist"),
    ("EDUC", "Educator"),
    ("ENG", "Engineer (Biomedical or Mechanical)"),
    ("HP", "Healthcare Professional"),
    ("MEDDOS", "Medical Dosimetrist"),
    ("NRP", "Non-Radiologist Physicians"),
    ("NP", "Nurse Practitioner"),
    ("PA", "Patient Advocate"),
    ("ASST-PHY", "Physician Assistant"),
    ("PHYSIC", "Physicist"),
    ("RT", "Radiation Therapist"),
    ("RAD", "Radiographer"),
    ("RS", "Radiologic Scientist"),
    ("ASST-RAD", "Radiologist Assistant"),
    ("R", "Radiologists"),
    ("RN", "Registered Nurse"),
    ("SON", "Sonographer"),
    ("TECH", "Technologist (Radiologic, Nuclear Medicine)"),
    ("VET", "Veterinarian"),
]

REQUIRED_COLUMNS = [
    "Person Name",
    "Title",
    "Email",
    "Email2",
    "Email3",
    "Phone",
    "Phone2",
    "Phone3",
    "Phone4",
    "Location",
    "City",
    "State",
    "Country",
    "Employer",
    "Address",
    "Job Function",
    "Speciality",
    "Speciality2",
    "Profile Link",
    "Member ID (MCID)",
    "Raw Card Text",
    "Raw Profile Text",
]

EMAIL_RE = re.compile(r"[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}")
PHONE_RE = re.compile(r"(?:\+?\d{1,3}[-.\s]?)?(?:\(?\d{2,4}\)?[-.\s]?)\d{3,4}[-.\s]?\d{4}(?:\s*(?:x|ext\.?)\s*\d+)?", re.IGNORECASE)
CITY_STATE_RE = re.compile(r"([A-Za-z .'\-]+),?\s+([A-Z]{2})(?:\s+\d{5}(?:-\d{4})?)?")
MCID_TEXT_RE = re.compile(r"\bMCID[:\s#-]*([A-Za-z0-9_-]+)", re.IGNORECASE)


def _get_arg_value(args, flag, default=None):
    if flag in args:
        idx = args.index(flag)
        if idx + 1 < len(args):
            return args[idx + 1]
    for a in args:
        if a.startswith(flag + "="):
            return a.split("=", 1)[1]
    return default


def load_checkpoint():
    if os.path.exists(CHECKPOINT_FILE):
        try:
            with open(CHECKPOINT_FILE, "r", encoding="utf-8") as f:
                raw = json.load(f)
            if isinstance(raw, dict) and "members" in raw:
                return raw.get("members", {}), set(raw.get("completed_searches", []))
        except Exception as exc:
            print(f"Checkpoint warning ({exc}). Starting fresh.")
    return {}, set()


def save_checkpoint(members_db, completed_searches):
    try:
        payload = {
            "members": members_db,
            "completed_searches": sorted(completed_searches),
        }
        tmp_path = CHECKPOINT_FILE + ".tmp"
        with open(tmp_path, "w", encoding="utf-8") as f:
            json.dump(payload, f, indent=2)
        os.replace(tmp_path, CHECKPOINT_FILE)
    except Exception as exc:
        print(f"Checkpoint save warning: {exc}")


def extract_title(full_name):
    if "," in full_name:
        return full_name.split(",", 1)[1].strip()
    return ""


def extract_mcid(profile_url, profile_text=""):
    if profile_url:
        decoded = unquote(profile_url)
        qs = parse_qs(urlparse(decoded).query)
        for key, vals in qs.items():
            if "MCID" in key.upper() and vals:
                return vals[0].strip()
        m = re.search(r"@IP_IDENTITY_MCID=([^&]+)", decoded, re.IGNORECASE)
        if m:
            return m.group(1).strip()
    m_txt = MCID_TEXT_RE.search(profile_text or "")
    return m_txt.group(1).strip() if m_txt else ""


def parse_location_parts(lines, person_name):
    city = ""
    state = ""
    country = "United States"
    address_parts = []
    location = ""

    for line in lines:
        if not line or line.strip().lower() == (person_name or "").strip().lower():
            continue
        if EMAIL_RE.search(line) or PHONE_RE.search(line):
            continue
        cleaned = re.sub(r"^(Location|Address|City|State|Country)\s*:\s*", "", line, flags=re.IGNORECASE).strip()
        m = re.search(r"([A-Za-z .'\-]+),?\s+([A-Za-z]{2})(?:\s+\d{5}(?:-\d{4})?)?", cleaned)
        if m:
            if not location:
                location = cleaned
            if not city:
                city = m.group(1).strip(" ,")
            if not state:
                state = m.group(2).strip().upper()
            address_parts.append(cleaned)
        elif re.search(r"\b\d{1,6}\s+[A-Za-z0-9]", cleaned) or re.search(
            r"\b(Ave|Avenue|St|Street|Rd|Road|Blvd|Boulevard|Dr|Drive|Ln|Lane|Way|Ct|Court|Pl|Place|Trce|Terrace|Pkwy|Parkway|Ste|Suite|Floor|Fl)\b",
            cleaned,
            re.IGNORECASE,
        ):
            address_parts.append(cleaned)
            if not location:
                location = cleaned

    return location, city, state, country, " | ".join(dict.fromkeys(address_parts))


def safe_goto(page, url, wait_selector=None, attempts=2, timeout=25000):
    last_exc = None
    for attempt in range(1, attempts + 1):
        try:
            page.goto(url, wait_until="domcontentloaded", timeout=timeout)
            body_snippet = ""
            try:
                body_snippet = (page.locator("body").inner_text(timeout=3000) or "")[:400]
            except Exception:
                pass
            if "Server Error in '/' Application" in body_snippet or "RSNA770PROD_SSO" in body_snippet:
                raise RuntimeError("RSNA SSO/SQL Server Error page returned")
            if wait_selector:
                page.locator(wait_selector).first.wait_for(state="attached", timeout=10000)
            page.wait_for_timeout(500)
            return
        except Exception as exc:
            last_exc = exc
            short_err = str(exc).splitlines()[0] if str(exc) else "unknown error"
            print(f"  Nav retry ({attempt}/{attempts}) for {url}: {short_err}")
            if "RSNA SSO/SQL Server Error" in str(exc):
                time.sleep(5)
            else:
                time.sleep(1.5 * attempt)
    raise RuntimeError(f"Failed to open {url}: {str(last_exc).splitlines()[0] if last_exc else ''}") from last_exc


def parse_profile_page(page, profile_url, card_meta=None):
    card_meta = card_meta or {}
    safe_goto(page, profile_url, wait_selector="#dnn_ctr2733_ModuleContent, main, body")
    page.wait_for_timeout(500)

    container = page.locator("#dnn_ctr2733_ModuleContent, main, body").first
    raw_text = container.inner_text()
    profile_block = (
        raw_text.split("<< Back To Results", 1)[1].strip()
        if "<< Back To Results" in raw_text
        else raw_text.strip()
    )
    lines = [line.strip() for line in profile_block.splitlines() if line.strip()]

    person_name = card_meta.get("name") or (lines[0] if lines else "")
    title = extract_title(person_name)

    mailto_emails = [
        a.get_attribute("href").replace("mailto:", "").strip()
        for a in page.locator("a[href^='mailto:']").all()
        if a.get_attribute("href")
    ]
    emails = list(dict.fromkeys(mailto_emails + EMAIL_RE.findall(profile_block)))
    phones = list(dict.fromkeys(PHONE_RE.findall(profile_block)))

    location, city, state, country, address = parse_location_parts(lines, person_name)
    if not location and card_meta.get("location"):
        location = card_meta["location"]
        m = CITY_STATE_RE.search(location)
        if m:
            city = city or m.group(1).strip()
            state = state or m.group(2).strip()

    employer = card_meta.get("employer", "")
    if not employer:
        for line in lines[1:]:
            if line == person_name or line in address or line == location:
                continue
            if EMAIL_RE.search(line) or PHONE_RE.search(line):
                continue
            if len(line) > 2:
                employer = line
                break

    job_func_val = ""
    spec_vals = []
    for line in lines:
        m_job = re.match(r"^(?:Job\s*Function|Role|Profession)\s*:\s*(.+)$", line, re.IGNORECASE)
        if m_job and not job_func_val:
            job_func_val = m_job.group(1).strip()
        m_spec = re.match(r"^(?:Specialt(?:y|ies)|Specialit(?:y|ies)|Subspecialt(?:y|ies))\s*:\s*(.+)$", line, re.IGNORECASE)
        if m_spec:
            for part in re.split(r"[,;/|]+", m_spec.group(1)):
                p_clean = part.strip()
                if p_clean and p_clean not in spec_vals:
                    spec_vals.append(p_clean)
        m_emp = re.match(r"^(?:Employer|Organization|Institution|Affiliation)\s*:\s*(.+)$", line, re.IGNORECASE)
        if m_emp and not employer:
            employer = m_emp.group(1).strip()

    mcid = extract_mcid(profile_url, profile_block)

    return {
        "Person Name": person_name,
        "Title": title,
        "Email": emails[0] if len(emails) > 0 else "",
        "Email2": emails[1] if len(emails) > 1 else "",
        "Email3": emails[2] if len(emails) > 2 else "",
        "Phone": phones[0] if len(phones) > 0 else "",
        "Phone2": phones[1] if len(phones) > 1 else "",
        "Phone3": phones[2] if len(phones) > 2 else "",
        "Phone4": phones[3] if len(phones) > 3 else "",
        "Location": location,
        "City": city,
        "State": state,
        "Country": country,
        "Employer": employer,
        "Address": address,
        "Job Function": job_func_val,
        "Speciality": spec_vals[0] if len(spec_vals) > 0 else "",
        "Speciality2": spec_vals[1] if len(spec_vals) > 1 else "",
        "Profile Link": profile_url,
        "Member ID (MCID)": mcid,
        "Raw Card Text": card_meta.get("raw_card", ""),
        "Raw Profile Text": " | ".join(lines),
        "Specialities": spec_vals,
        "Job Functions": [job_func_val] if job_func_val else [],
    }


def set_main_search_query(page, query_text):
    loc = page.locator(MAIN_SEARCH_INPUT).first
    loc.scroll_into_view_if_needed()
    loc.click(force=True)
    page.keyboard.press("Control+A")
    page.keyboard.press("Backspace")
    if query_text:
        page.keyboard.type(query_text, delay=15)
    page.evaluate(
        """
        ({ selector, val }) => {
            const el = document.querySelector(selector);
            if (!el) return;
            el.value = val;
            el.dispatchEvent(new Event("input", { bubbles: true }));
            el.dispatchEvent(new Event("change", { bubbles: true }));
        }
        """,
        {"selector": MAIN_SEARCH_INPUT, "val": query_text},
    )


def extract_current_page_cards(page):
    cards_data = page.evaluate(
        """
        () => {
            const items = [];
            const links = document.querySelectorAll("a[href*='NationalMembersInformation']");
            for (const a of links) {
                const href = a.getAttribute("href");
                if (!href) continue;
                const card = a.closest(".membership-dir-result-item") || a;
                const name = (card.querySelector(".LABEL_NAME")?.innerText || "").trim();
                const location = (card.querySelector(".DISPLAY_LINE_1")?.innerText || "").replace(/^Location:\s*/i, "").trim();
                const employer = (card.querySelector(".DISPLAY_LINE_2")?.innerText || "").replace(/^Employer:\s*/i, "").trim();
                const raw_card = (card.innerText || "").replace(/\s+/g, " ").trim();
                items.push({ href, name, location, employer, raw_card });
            }
            return items;
        }
    """
    )

    page_map = {}
    for item in cards_data:
        href = item["href"]
        full_url = href if href.startswith("http") else f"https://payment.rsna.org{href}"
        if full_url not in page_map:
            page_map[full_url] = {
                "name": item.get("name", ""),
                "location": item.get("location", ""),
                "employer": item.get("employer", ""),
                "raw_card": item.get("raw_card", ""),
            }
    return page_map


def find_and_click_next_page(page, prev_signature):
    next_locator = page.locator(
        "a, button, input[type='button'], input[type='submit']"
    ).filter(has_text=re.compile(r"^\s*Next\s*>?\s*$", re.IGNORECASE))

    count = next_locator.count()
    clicked = False
    for i in range(count):
        el = next_locator.nth(i)
        try:
            if not el.is_visible():
                continue
            disabled_attr = el.get_attribute("disabled")
            aria_disabled = (el.get_attribute("aria-disabled") or "").lower()
            cls_attr = (el.get_attribute("class") or "").lower()
            if disabled_attr is not None or aria_disabled == "true" or "disabled" in cls_attr:
                continue
            el.scroll_into_view_if_needed()
            el.click(force=True)
            clicked = True
            break
        except Exception:
            continue

    if not clicked:
        return False

    for _ in range(30):
        page.wait_for_timeout(400)
        curr_map = extract_current_page_cards(page)
        curr_sig = tuple(sorted(curr_map.keys()))
        if curr_sig and curr_sig != prev_signature:
            return True

    try:
        page.wait_for_load_state("networkidle", timeout=10000)
    except Exception:
        pass
    page.wait_for_timeout(900)
    curr_map = extract_current_page_cards(page)
    return tuple(sorted(curr_map.keys())) != prev_signature


def run_us_search_all_pages(page, query_text="", job_code="", state_code="", fresh_reload=False):
    if fresh_reload:
        page.goto("about:blank", wait_until="domcontentloaded", timeout=30000)
        page.wait_for_timeout(400)

    safe_goto(page, DIRECTORY_URL, wait_selector=MAIN_SEARCH_INPUT)

    page.evaluate(
        """
        () => {
            const arrow = document.querySelector(".expand-arrow");
            const countrySel = document.querySelector("select[name='@IP_COUNTRY']");
            if (arrow && countrySel && countrySel.offsetParent === null) {
                arrow.click();
            }
        }
    """
    )

    page.evaluate(
        """
        ({ countryVal, jobVal, stateVal }) => {
            const cSel = document.querySelector("select[name='@IP_COUNTRY']");
            if (cSel) {
                cSel.value = countryVal;
                cSel.dispatchEvent(new Event("change", { bubbles: true }));
            }
            const jSel = document.querySelector("select[name='@IP_JOB_FUNCTION']");
            if (jSel) {
                jSel.value = jobVal || "";
                jSel.dispatchEvent(new Event("change", { bubbles: true }));
            }
            const sSel = document.querySelector("select[name='@IP_STATE']");
            if (sSel) {
                if (stateVal) {
                    const matched = Array.from(sSel.options).find(
                        o => o.value.toUpperCase() === stateVal.toUpperCase() || o.text.trim().toUpperCase() === stateVal.toUpperCase()
                    );
                    if (matched) {
                        sSel.value = matched.value;
                        sSel.dispatchEvent(new Event("change", { bubbles: true }));
                    }
                } else if (sSel.value) {
                    sSel.value = "";
                    sSel.dispatchEvent(new Event("change", { bubbles: true }));
                }
            }
        }
        """,
        {"countryVal": US_COUNTRY_VALUE, "jobVal": job_code, "stateVal": state_code},
    )

    set_main_search_query(page, query_text)

    btn = page.locator(SUBMIT_BUTTON).first
    if btn.count() > 0:
        btn.click(force=True)
    else:
        page.keyboard.press("Enter")

    for _ in range(25):
        page.wait_for_timeout(400)
        if extract_current_page_cards(page):
            break

    try:
        page.wait_for_load_state("networkidle", timeout=12000)
    except Exception:
        pass
    page.wait_for_timeout(700)

    all_by_url = {}
    seen_page_sigs = set()
    page_num = 1

    while page_num <= MAX_PAGES_PER_SEARCH:
        page_cards = extract_current_page_cards(page)
        sig = tuple(sorted(page_cards.keys()))
        if not sig or sig in seen_page_sigs:
            break
        seen_page_sigs.add(sig)

        for full_url, meta in page_cards.items():
            if full_url not in all_by_url:
                all_by_url[full_url] = meta

        has_next = find_and_click_next_page(page, sig)
        if not has_next:
            break
        page_num += 1

    hit_cap = False
    if len(all_by_url) == 0:
        try:
            body_txt = (page.locator("#dnn_ctr2733_ModuleContent, main, body").first.inner_text() or "").lower()
            if any(phrase in body_txt for phrase in ["more than 300", "over 300", "exceeds 300", "refine your search", "narrow your search", "too many results"]):
                hit_cap = True
        except Exception:
            pass

    return all_by_url, page_num, hit_cap


def export_to_excel(members_db, output_path, label=""):
    rows = []
    extra_spec_cols = []

    for record in members_db.values():
        row = dict(record)
        specs = list(dict.fromkeys(row.pop("Specialities", []) or []))
        jobs = list(dict.fromkeys(row.pop("Job Functions", []) or []))

        if specs:
            row["Speciality"] = specs[0]
            if len(specs) > 1:
                row["Speciality2"] = specs[1]
            for i in range(2, len(specs)):
                col_name = f"Speciality{i + 1}"
                row[col_name] = specs[i]
                if col_name not in extra_spec_cols:
                    extra_spec_cols.append(col_name)
        row.setdefault("Speciality", "")
        row.setdefault("Speciality2", "")
        row["Job Function"] = ", ".join(jobs) if jobs else row.get("Job Function", "")

        if not row.get("Country"):
            row["Country"] = "United States"
        if not row.get("Title") and row.get("Person Name"):
            row["Title"] = extract_title(row["Person Name"])
        if not row.get("Member ID (MCID)") and row.get("Profile Link"):
            row["Member ID (MCID)"] = extract_mcid(row["Profile Link"], "")
        if (not row.get("City") or not row.get("State")) and row.get("Location"):
            m_loc = re.search(r"([A-Za-z .'\-]+),?\s+([A-Za-z]{2})(?:\s+\d{5}(?:-\d{4})?)?", str(row["Location"]))
            if m_loc:
                if not row.get("City"):
                    row["City"] = m_loc.group(1).strip(" ,")
                if not row.get("State"):
                    row["State"] = m_loc.group(2).strip().upper()

        for col in REQUIRED_COLUMNS:
            val = row.get(col, "")
            if isinstance(val, (list, dict)):
                val = ", ".join(str(x) for x in val) if isinstance(val, list) else str(val)
            row[col] = "" if val is None else val
        rows.append(row)

    ordered_columns = list(REQUIRED_COLUMNS)
    if extra_spec_cols:
        idx = ordered_columns.index("Speciality2") + 1
        ordered_columns = ordered_columns[:idx] + extra_spec_cols + ordered_columns[idx:]

    df = pd.DataFrame(rows)
    df = df[ordered_columns] if not df.empty else pd.DataFrame(columns=ordered_columns)

    target_path = output_path
    tmp_excel = target_path + ".tmp.xlsx"
    for attempt in range(1, 4):
        try:
            df.to_excel(tmp_excel, index=False, engine="openpyxl")
            os.replace(tmp_excel, target_path)
            tag = f" [{label}]" if label else ""
            print(f"Updated Excel{tag}: {len(df)} unique US records -> {target_path}")
            return target_path
        except KeyboardInterrupt:
            print("\n  Export interrupted by Ctrl+C; finishing atomic Excel save...")
            try:
                if os.path.exists(tmp_excel):
                    df.to_excel(tmp_excel, index=False, engine="openpyxl")
                    os.replace(tmp_excel, target_path)
            except Exception:
                pass
            raise
        except PermissionError:
            if attempt < 3:
                print(f"  Excel file locked ({target_path}). Close it if open; retrying ({attempt}/3)...")
                time.sleep(2)
            else:
                base, ext = os.path.splitext(output_path)
                stamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
                target_path = f"{base}_{stamp}{ext}"
                df.to_excel(target_path, index=False, engine="openpyxl")
                print(f"  Excel locked. Saved snapshot to: {target_path}")
                return target_path
        except Exception as exc:
            print(f"  Excel export warning: {exc}")
            return target_path


def main():
    args = sys.argv[1:]
    headless_mode = ("--headless" in args) or (os.environ.get("HEADLESS", "").strip() in ("1", "true", "yes"))
    unattended_mode = ("--no-prompt" in args) or ("--unattended" in args) or (os.environ.get("UNATTENDED", "").strip() in ("1", "true", "yes"))
    storage_state_path = _get_arg_value(args, "--storage-state", os.environ.get("RSNA_STORAGE_STATE", "").strip() or None)
    max_minutes_raw = _get_arg_value(args, "--max-minutes", os.environ.get("MAX_MINUTES", "").strip() or None)
    max_minutes = float(max_minutes_raw) if max_minutes_raw else None
    start_time = time.monotonic()

    def _time_expired():
        if max_minutes is None:
            return False
        return ((time.monotonic() - start_time) / 60.0) >= max_minutes

    members_db, completed_searches = load_checkpoint()
    if "--export-only" in args:
        export_to_excel(members_db, OUTPUT_EXCEL, label="Checkpoint Export")
        return

    pacer = RateLimitPacer(base_delay=1.5, jitter=0.6, max_backoff=60.0)

    city_queue = build_us_city_queue(
        states=ALL_US_STATES,
        queries=[""],
        job_functions=ALL_JOB_FUNCTIONS,
        include_state_wide_fallback=True,
    )

    def _record_results(task, results):
        st = task.get("state", "")
        city = task.get("city", "")
        q = task.get("query", "")
        job_label = task.get("job_label", "")
        new_count = 0
        dup_count = 0
        err_count = 0

        for url, meta in results.items():
            if _time_expired():
                print(f"  Batch time limit ({max_minutes}m) reached; saving checkpoint cleanly...")
                save_checkpoint(members_db, completed_searches)
                raise TimeoutError(f"Batch time limit ({max_minutes}m) reached")
            try:
                if url in members_db:
                    dup_count += 1
                    if q and q not in members_db[url].get("Specialities", []):
                        members_db[url].setdefault("Specialities", []).append(q)
                    if job_label and job_label not in members_db[url].get("Job Functions", []):
                        members_db[url].setdefault("Job Functions", []).append(job_label)
                    if st and not members_db[url].get("State"):
                        members_db[url]["State"] = st
                    if city and not members_db[url].get("City"):
                        members_db[url]["City"] = city
                else:
                    rec = parse_profile_page(page, url, card_meta=meta)
                    if q:
                        rec["Specialities"].append(q)
                    if job_label:
                        rec.setdefault("Job Functions", []).append(job_label)
                    if st and not rec.get("State"):
                        rec["State"] = st
                    if city and not rec.get("City"):
                        rec["City"] = city
                    members_db[url] = rec
                    new_count += 1
                    print(f"      Saved #{len(members_db)}: {rec.get('Person Name') or url}")
                    time.sleep(0.3)
            except TimeoutError:
                raise
            except Exception as prof_exc:
                err_count += 1
                print(f"      Profile error skipped ({url}): {prof_exc}")

        print(
            f"    [City={city or 'ALL'} | State={st} | Job={task.get('job_code') or 'ALL'} | Q={q or 'NONE'}] "
            f"+{new_count} new, {dup_count} dup, {err_count} err"
        )

    try:
        with sync_playwright() as p:
            launch_args = ["--no-sandbox", "--disable-dev-shm-usage"] if headless_mode else []
            if storage_state_path and os.path.exists(storage_state_path) and headless_mode:
                browser = p.chromium.launch(headless=True, args=launch_args)
                context = browser.new_context(storage_state=storage_state_path)
            else:
                context = p.chromium.launch_persistent_context(
                    user_data_dir=USER_DATA_DIR,
                    headless=headless_mode,
                    args=launch_args,
                )
            page = context.pages[0] if context.pages else context.new_page()
            page.set_default_timeout(60000)

            safe_goto(page, DIRECTORY_URL, wait_selector=MAIN_SEARCH_INPUT if not unattended_mode else None)
            if not unattended_mode:
                input(
                    "Log in to RSNA in the browser window (if prompted) and make sure you are on "
                    "the National Members directory page, then press ENTER here to start..."
                )
                if storage_state_path:
                    try:
                        context.storage_state(path=storage_state_path)
                        print(f"Saved session state to {storage_state_path}")
                    except Exception as st_exc:
                        print(f"Warning saving storage state: {st_exc}")

            if "--enrich-existing" in args:
                missing_urls = [
                    u for u, rec in members_db.items()
                    if not rec.get("Raw Profile Text") or not rec.get("Location") or not rec.get("Employer")
                ]
                print(f"\n=== [Enrich Existing] Re-fetching raw profile data for {len(missing_urls)} saved records ===")
                for idx_e, u in enumerate(missing_urls, 1):
                    if _time_expired():
                        print(f"  Batch time limit ({max_minutes}m) reached during enrichment...")
                        break
                    try:
                        old_rec = members_db[u]
                        fresh_rec = parse_profile_page(page, u, card_meta={
                            "name": old_rec.get("Person Name", ""),
                            "location": old_rec.get("Location", ""),
                            "employer": old_rec.get("Employer", ""),
                            "raw_card": old_rec.get("Raw Card Text", ""),
                        })
                        for k_f, v_f in fresh_rec.items():
                            if v_f and not old_rec.get(k_f):
                                old_rec[k_f] = v_f
                        if fresh_rec.get("Raw Profile Text"):
                            old_rec["Raw Profile Text"] = fresh_rec["Raw Profile Text"]
                        if idx_e % 25 == 0:
                            save_checkpoint(members_db, completed_searches)
                            print(f"  Enriched {idx_e}/{len(missing_urls)} records...")
                        time.sleep(0.25)
                    except Exception as exc_e:
                        print(f"  Enrich skip ({u}): {exc_e}")
                save_checkpoint(members_db, completed_searches)
                export_to_excel(members_db, OUTPUT_EXCEL, label="Enriched Existing")
                if "--stop-after-enrich" in args:
                    context.close()
                    return

            print("\n=== [Stage A] City-by-City US Collection with ~300-Record Cap Splitting ===")

            def _exec_city_task(task):
                if _time_expired():
                    raise TimeoutError(f"Batch time limit ({max_minutes}m) reached")
                search_text = task.get("city") or task.get("query") or ""
                last_exc = None
                for attempt in range(1, 3):
                    try:
                        res, pages, hit_cap = run_us_search_all_pages(
                            page,
                            query_text=search_text,
                            job_code=task.get("job_code", ""),
                            state_code=task.get("state", ""),
                            fresh_reload=(attempt > 1),
                        )
                        print(
                            f"    [Search] City={task.get('city') or 'ALL'} State={task.get('state')} "
                            f"Job={task.get('job_code') or 'ALL'} -> {len(res)} link(s) across {pages} page(s), hit_cap={hit_cap}"
                        )
                        return res, pages, hit_cap
                    except TimeoutError:
                        raise
                    except Exception as exc:
                        last_exc = exc
                        short_err = str(exc).splitlines()[0] if str(exc) else "error"
                        print(f"    Search retry ({attempt}/2) for City={task.get('city')} State={task.get('state')}: {short_err}")
                        time.sleep(2 * attempt)
                raise last_exc

            stats = run_city_queue_with_cap_handling(
                initial_queue=city_queue,
                completed_keys=completed_searches,
                execute_search_fn=_exec_city_task,
                on_results_fn=_record_results,
                on_task_done_fn=lambda k: save_checkpoint(members_db, completed_searches),
                job_functions=ALL_JOB_FUNCTIONS,
                sub_queries=SEARCH_QUERIES,
                cap_threshold=300,
                max_pages_per_search=MAX_PAGES_PER_SEARCH,
                pacer=pacer,
            )
            print(f"Stage A complete: {stats}")
            save_checkpoint(members_db, completed_searches)
            export_to_excel(members_db, OUTPUT_EXCEL, label="Stage A City-by-City")

            total_b = len(ALL_JOB_FUNCTIONS) * len(SEARCH_QUERIES)
            step_b = 0
            for job_code, job_label in ALL_JOB_FUNCTIONS:
                for q in SEARCH_QUERIES:
                    if _time_expired():
                        raise TimeoutError(f"Batch time limit ({max_minutes}m) reached")
                    step_b += 1
                    key = f"USA|JOB={job_code}|Q={q}|ALL_PAGES"
                    if key in completed_searches:
                        continue

                    print(f"[Stage B {step_b}/{total_b}] Country=USA | Job={job_label} | Query={q}")
                    for attempt in range(1, 4):
                        try:
                            pacer.wait_between_searches()
                            results, pages_visited, _ = run_us_search_all_pages(
                                page,
                                query_text=q,
                                job_code=job_code,
                                state_code="",
                                fresh_reload=(attempt > 1),
                            )
                            pacer.record_success()
                            tagged = 0
                            for url, meta in results.items():
                                if url in members_db:
                                    jobs = members_db[url].setdefault("Job Functions", [])
                                    if job_label not in jobs:
                                        jobs.append(job_label)
                                        tagged += 1
                            print(f"  Matched {len(results)} links ({pages_visited} page(s)), tagged {tagged} with '{job_label}'")
                            completed_searches.add(key)
                            save_checkpoint(members_db, completed_searches)
                            break
                        except Exception as exc:
                            print(f"  Job filter retry ({attempt}/3) on {key}: {exc}")
                            pacer.record_throttle()
                            save_checkpoint(members_db, completed_searches)

                save_checkpoint(members_db, completed_searches)
                export_to_excel(members_db, OUTPUT_EXCEL, label=f"Job {job_code}")

            context.close()
    except KeyboardInterrupt:
        print("\nInterrupted by user (Ctrl+C). Saving checkpoint and updating Excel...")
    except TimeoutError as batch_exc:
        print(f"\nBatch stop ({batch_exc}). Saving checkpoint and updating Excel...")
    except Exception as fatal_exc:
        print(f"\nUnexpected error ({fatal_exc}). Saving checkpoint and updating Excel...")
    finally:
        save_checkpoint(members_db, completed_searches)
        export_to_excel(members_db, OUTPUT_EXCEL, label="Final Save")


if __name__ == "__main__":
    main()
