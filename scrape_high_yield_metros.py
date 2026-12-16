import argparse
import asyncio
import itertools
import json
import re
import string
import time
from pathlib import Path
from typing import Any

import openpyxl
from playwright.async_api import Page, async_playwright

DIRECTORY_URL = "https://payment.rsna.org/Membership/National-Members"
EXCEL_FILE = Path("RSNA_US_Members_All.xlsx")
CHECKPOINT_FILE = Path("rsna_us_paginated_checkpoint.json")
STORAGE_STATE_FILE = Path("rsna_storage_state.json")
TARGET_RECORDS = 20000
MAX_RESULTS_CAP = 300

US_STATE_NAMES = {
    "AL": "Alabama", "AK": "Alaska", "AZ": "Arizona", "AR": "Arkansas",
    "CA": "California", "CO": "Colorado", "CT": "Connecticut", "DE": "Delaware",
    "FL": "Florida", "GA": "Georgia", "HI": "Hawaii", "ID": "Idaho",
    "IL": "Illinois", "IN": "Indiana", "IA": "Iowa", "KS": "Kansas",
    "KY": "Kentucky", "LA": "Louisiana", "ME": "Maine", "MD": "Maryland",
    "MA": "Massachusetts", "MI": "Michigan", "MN": "Minnesota", "MS": "Mississippi",
    "MO": "Missouri", "MT": "Montana", "NE": "Nebraska", "NV": "Nevada",
    "NH": "New Hampshire", "NJ": "New Jersey", "NM": "New Mexico", "NY": "New York",
    "NC": "North Carolina", "ND": "North Dakota", "OH": "Ohio", "OK": "Oklahoma",
    "OR": "Oregon", "PA": "Pennsylvania", "RI": "Rhode Island", "SC": "South Carolina",
    "SD": "South Dakota", "TN": "Tennessee", "TX": "Texas", "UT": "Utah",
    "VT": "Vermont", "VA": "Virginia", "WA": "Washington", "WV": "West Virginia",
    "WI": "Wisconsin", "WY": "Wyoming", "DC": "District of Columbia",
}
STATE_NAME_TO_CODE = {v.lower(): k for k, v in US_STATE_NAMES.items()}
ALL_US_STATES = list(US_STATE_NAMES.keys())

TOP_STATES_PRIORITY = [
    "CA", "NY", "TX", "FL", "IL", "PA", "MA", "OH", "MI", "NC",
    "NJ", "GA", "VA", "WA", "MD", "MN", "AZ", "TN", "WI", "IN",
    "MO", "CO", "SC", "AL", "LA", "KY", "OR", "OK", "CT", "IA",
    "UT", "AR", "KS", "NV", "MS", "NE", "NM", "WV", "ID", "NH",
    "ME", "HI", "RI", "MT", "DE", "SD", "ND", "AK", "VT", "WY", "DC",
]

HIGH_DENSITY_STATES = {
    "CA", "NY", "TX", "FL", "IL", "PA", "MA", "OH", "MI", "NC",
    "NJ", "GA", "VA", "WA", "MD", "MN", "AZ", "TN", "WI", "IN",
}

PREFIXES_3L = [
    f"{a}{b}{c}"
    for a, b, c in itertools.product(
        "abcdefghijklmnopqrstuvwxyz",
        "aeiouylmnrst",
        "abcdefghijklmnopqrstuvwxyz",
    )
]

ALL_2L_PREFIXES = [
    f"{a}{b}"
    for a, b in itertools.product(string.ascii_lowercase, string.ascii_lowercase)
]

MULTI_FILTER_JOBS = [
    "Diagnostic Radiologist",
    "Interventional Radiologist",
    "Neuroradiologist",
    "Pediatric Radiologist",
    "Resident / Fellow",
    "Medical Physicist",
    "Administrator",
    "Researcher / Scientist",
    "Technologist",
]

MULTI_FILTER_SPECS = [
    "Radiology",
    "Imaging",
    "Neuroradiology",
    "Musculoskeletal Radiology",
    "Interventional Radiology",
    "Breast (Imaging and Interventional)",
    "Abdominal Radiology",
    "Chest Radiology",
    "Pediatric Radiology",
    "Nuclear Medicine",
    "Oncologic Imaging",
    "Emergency Radiology",
    "Informatics",
    "Artificial Intelligence",
]

# Exact 20 columns in exact order from Sample_RSNA_DATA.xlsx
EXCEL_HEADERS = [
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
]

STREET_SUFFIXES = (
    r"(?:St|Street|Ave|Avenue|Rd|Road|Blvd|Boulevard|Dr|Drive|Ln|Lane|Ct|Court|Cir|Circle|"
    r"Pl|Place|Way|Pkwy|Prky|Parkway|Hwy|Highway|Ter|Terrace|Trce|Trace|Loop|Sq|Square|"
    r"Apt|Apartment|Unit|Ste|Suite|Rm|Slot|Box|#)"
)


def clean_cell_str(val: Any, strip_trailing_zero: bool = False) -> str:
    if val is None:
        return ""
    s = str(val).strip()
    if s.lower() in {"nan", "none", "null"}:
        return ""
    s = re.sub(r"\s+", " ", s).strip()
    if strip_trailing_zero and re.fullmatch(r"\d+\.0", s):
        s = s[:-2]
    return s


def normalize_state_code(raw_state: str) -> str:
    st = clean_cell_str(raw_state)
    if not st:
        return ""
    up = st.upper()
    if up in US_STATE_NAMES:
        return up
    low = st.lower()
    if low in STATE_NAME_TO_CODE:
        return STATE_NAME_TO_CODE[low]
    return ""


def split_multi_values(primary_val: str, extra_vals: list[str], max_items: int) -> list[str]:
    out: list[str] = []
    seen: set[str] = set()
    candidates: list[str] = []
    if primary_val:
        candidates.extend(re.split(r"[,\n;|]+", primary_val))
    for ev in extra_vals:
        if ev:
            candidates.extend(re.split(r"[,\n;|]+", ev))
    for item in candidates:
        cleaned = re.sub(r"\s+", " ", item).strip()
        if not cleaned or cleaned.lower() in {"nan", "none", "null"}:
            continue
        k = cleaned.lower()
        if k not in seen:
            seen.add(k)
            out.append(cleaned)
        if len(out) >= max_items:
            break
    while len(out) < max_items:
        out.append("")
    return out


def ordered_states(all_states: list[str]) -> list[str]:
    priority_set = set(TOP_STATES_PRIORITY)
    ordered = [s for s in TOP_STATES_PRIORITY if s in all_states]
    ordered.extend([s for s in all_states if s not in priority_set])
    return ordered


def build_search_slices(all_states: list[str]) -> list[dict[str, str]]:
    slices: list[dict[str, str]] = []
    states = ordered_states(all_states)

    for prefix in ALL_2L_PREFIXES:
        slices.append({"mode": "US_2L", "state": "", "job_fn": "", "spec": "", "query": prefix})

    for state in states:
        if state in HIGH_DENSITY_STATES:
            for prefix in PREFIXES_3L:
                slices.append({"mode": "STATE_3L", "state": state, "job_fn": "", "spec": "", "query": prefix})
        else:
            for prefix in ALL_2L_PREFIXES:
                slices.append({"mode": "STATE_2L", "state": state, "job_fn": "", "spec": "", "query": prefix})

    for state in states:
        for job_fn in MULTI_FILTER_JOBS:
            for spec in MULTI_FILTER_SPECS:
                for first_letter in string.ascii_lowercase:
                    slices.append({
                        "mode": "STATE_JOB_SPEC_1L",
                        "state": state,
                        "job_fn": job_fn,
                        "spec": spec,
                        "query": first_letter,
                    })

    return slices


def expand_capped_slice(s: dict[str, str]) -> list[dict[str, str]]:
    q = s.get("query", "")
    if len(q) >= 4:
        return []
    children: list[dict[str, str]] = []
    for ch in string.ascii_lowercase:
        child = dict(s)
        child["mode"] = f"{s['mode']}_SUB"
        child["query"] = f"{q}{ch}"
        children.append(child)
    return children


def make_slice_key(s: dict[str, str]) -> str:
    return f"{s['mode']}|{s['state']}|{s.get('job_fn', '')}|{s.get('spec', '')}|{s['query']}"


def normalize_key(rec: dict[str, Any]) -> str:
    mcid = clean_cell_str(rec.get("Member ID (MCID)"), strip_trailing_zero=True)
    if mcid:
        return f"id:{mcid}"
    profile = clean_cell_str(rec.get("Profile Link")).lower()
    if profile:
        return f"url:{profile}"
    name = clean_cell_str(rec.get("Person Name")).lower()
    city = clean_cell_str(rec.get("City")).lower()
    state = normalize_state_code(str(rec.get("State") or ""))
    return f"sig:{name}|{city}|{state}"


def extract_mcid_from_url(url: str) -> str:
    if not url:
        return ""
    m = re.search(r"[?&](?:%40)?IP_IDENTITY_MCID=([^&]+)", url, re.I)
    return m.group(1) if m else ""


def clean_city_name(raw_city: str) -> str:
    city = clean_cell_str(raw_city).strip(" ,.-")
    if not city:
        return ""
    if re.match(r"^(?:st|nd|rd|th)\s+[A-Za-z]", city, re.I):
        city = re.sub(r"^(?:st|nd|rd|th)\s+", "", city, flags=re.I).strip()
    matches = list(
        re.finditer(
            rf"\b{STREET_SUFFIXES}\.?(?:\s+[NSEW])?(?:\s+(?:Apt|Unit|Ste|Suite|Rm|Slot|Box|#)\s*[A-Za-z0-9/-]+)?",
            city,
            re.I,
        )
    )
    if matches:
        tail = city[matches[-1].end():].strip(" ,.-")
        if tail and not re.match(r"^(?:Apt|Unit|Ste|Suite|Rm|Slot|Box|#|[A-Z]{1,2}|[0-9/-]+)$", tail, re.I):
            city = tail
    if re.match(r"^\d+\s+", city):
        words = city.split(" ")
        if len(words) >= 2:
            city = words[-1].strip(" ,.")
    return city


def parse_address_or_location(raw_loc: str, raw_addr: str = "") -> dict[str, str]:
    primary_line = clean_cell_str(raw_loc)
    full_addr_joined = clean_cell_str(raw_addr)
    if not primary_line and full_addr_joined:
        primary_line = full_addr_joined.split(" | ")[0].strip()

    city = ""
    state = ""

    m_comma = re.search(r"([A-Za-z .'\-]+),\s*([A-Za-z]{2,20})(?:\s+\d{5}(?:-\d{4})?)?$", primary_line)
    if m_comma:
        st_candidate = normalize_state_code(m_comma.group(2))
        if st_candidate in US_STATE_NAMES:
            state = st_candidate
            city = clean_city_name(m_comma.group(1))
    else:
        m_nocomma = re.search(r"([A-Za-z .'\-]+)\s+([A-Z]{2})(?:\s+\d{5}(?:-\d{4})?)?$", primary_line)
        if m_nocomma and m_nocomma.group(2).upper() in US_STATE_NAMES:
            state = m_nocomma.group(2).upper()
            city = clean_city_name(m_nocomma.group(1))

    location_val = primary_line if primary_line else (", ".join([p for p in (city, state) if p]))
    address_val = full_addr_joined if full_addr_joined else (
        primary_line if (m_comma or re.search(rf"\b{STREET_SUFFIXES}\b", primary_line, re.I)) else ""
    )

    return {
        "Location": location_val,
        "City": city,
        "State": state,
        "Address": address_val,
    }


def extract_inline_fields_from_name(raw_name: str, title: str, loc: str, emp: str) -> tuple[str, str, str, str]:
    """Cleans inline 'Location: ...' and 'Employer: ...' inside Person Name while keeping Sample_RSNA_DATA.xlsx name+title style."""
    s = clean_cell_str(raw_name)
    loc_out = clean_cell_str(loc)
    emp_out = clean_cell_str(emp)
    title_out = clean_cell_str(title)

    m_emp = re.search(r"\bEmployer:\s*(.*)$", s, re.I)
    if m_emp:
        emp_candidate = m_emp.group(1).strip(" :-")
        if emp_candidate and not emp_out:
            emp_out = emp_candidate
        s = s[: m_emp.start()].strip()

    m_loc = re.search(r"\bLocation:\s*(.+)$", s, re.I)
    if m_loc:
        loc_candidate = m_loc.group(1).strip(" :-")
        if loc_candidate and not loc_out:
            loc_out = loc_candidate
        s = s[: m_loc.start()].strip()

    s = re.sub(r"\b(?:Location|Employer):?\s*$", "", s, flags=re.I).strip(" ,")

    if s and not title_out and "," in s:
        _, tail = s.split(",", 1)
        tail_clean = tail.strip()
        if tail_clean and len(tail_clean) <= 40 and not re.search(r"\b(?:Location|Employer)\b", tail_clean, re.I):
            title_out = tail_clean

    return s, title_out, loc_out, emp_out


def map_to_client_schema(raw_rec: dict[str, Any]) -> dict[str, Any]:
    mapped = {col: "" for col in EXCEL_HEADERS}
    for col in EXCEL_HEADERS:
        strip_zero = col in {"Phone", "Phone2", "Phone3", "Phone4", "Member ID (MCID)"}
        mapped[col] = clean_cell_str(raw_rec.get(col), strip_trailing_zero=strip_zero)

    cleaned_name, cleaned_title, cleaned_loc, cleaned_emp = extract_inline_fields_from_name(
        mapped["Person Name"],
        mapped["Title"],
        mapped["Location"],
        mapped["Employer"],
    )
    mapped["Person Name"] = cleaned_name
    mapped["Title"] = cleaned_title
    mapped["Location"] = cleaned_loc
    mapped["Employer"] = cleaned_emp

    emails = split_multi_values(mapped["Email"], [mapped["Email2"], mapped["Email3"]], 3)
    mapped["Email"], mapped["Email2"], mapped["Email3"] = emails

    phones = split_multi_values(
        mapped["Phone"],
        [mapped["Phone2"], mapped["Phone3"], mapped["Phone4"]],
        4,
    )
    mapped["Phone"], mapped["Phone2"], mapped["Phone3"], mapped["Phone4"] = phones

    if not mapped["Member ID (MCID)"] and mapped["Profile Link"]:
        mapped["Member ID (MCID)"] = extract_mcid_from_url(mapped["Profile Link"])

    if not mapped["Country"]:
        mapped["Country"] = "United States"

    parsed_loc = parse_address_or_location(mapped["Location"], mapped["Address"])
    if parsed_loc["Location"]:
        mapped["Location"] = parsed_loc["Location"]

    norm_st = normalize_state_code(mapped["State"])
    mapped["State"] = norm_st or parsed_loc["State"]

    cleaned_existing_city = clean_city_name(mapped["City"])
    mapped["City"] = parsed_loc["City"] or cleaned_existing_city

    if parsed_loc["Address"] and not mapped["Address"]:
        mapped["Address"] = parsed_loc["Address"]

    return mapped


def is_us_member_record(
    rec: dict[str, Any],
    allow_missing_state: bool = False,
    from_existing_file: bool = False,
) -> bool:
    country = re.sub(r"\s+", " ", str(rec.get("Country") or "")).strip().lower()
    us_countries = {"", "united states", "united states of america", "us", "usa", "u.s.", "u.s.a."}

    if from_existing_file:
        if country and country not in us_countries:
            return False
        return True

    if country not in us_countries:
        return False

    loc_city = f"{rec.get('Location') or ''} {rec.get('City') or ''}".lower()
    non_us_markers = (
        "abu dhabi", "united arab emirates", "uae", "dubai", "london", "united kingdom",
        "canada", "toronto", "vancouver", "india", "pakistan", "karachi", "lahore",
        "islamabad", "larkana", "germany", "france", "australia", "japan", "china", "brazil",
    )
    if any(re.search(rf"\b{re.escape(m)}\b", loc_city) for m in non_us_markers):
        return False

    state = normalize_state_code(str(rec.get("State") or ""))
    if state in US_STATE_NAMES:
        return True
    return allow_missing_state


def is_valid_member_record(
    rec: dict[str, Any],
    allow_missing_state: bool = False,
    from_existing_file: bool = False,
) -> bool:
    name = clean_cell_str(rec.get("Person Name"))
    if not name:
        return False
    low = name.lower()
    junk_names = {
        "membership",
        "rsna membership directory",
        "directory of current individual members",
        "more search options",
        "no results found",
        "search",
        "filter",
    }
    if low in junk_names or "membership directory" in low:
        return False
    if re.match(r"^\d+\s*[-–]\s*\d+\s+of\s+\d+\s+results?$", low):
        return False
    return is_us_member_record(
        rec,
        allow_missing_state=allow_missing_state,
        from_existing_file=from_existing_file,
    )


def seed_records_from_existing_excel(records: dict[str, dict[str, Any]]) -> dict[str, int]:
    stats = {"total_rows": 0, "seeded": 0, "skipped_invalid": 0, "skipped_duplicate": 0}
    if not EXCEL_FILE.exists():
        return stats
    try:
        wb = openpyxl.load_workbook(EXCEL_FILE, read_only=True, data_only=True)
        ws = wb.active
        rows_iter = ws.iter_rows(values_only=True)
        header_row = next(rows_iter, None)
        if not header_row:
            wb.close()
            return stats
        headers = [clean_cell_str(h) for h in header_row]
        for row in rows_iter:
            if row is None or all(v is None or clean_cell_str(v) == "" for v in row):
                continue
            stats["total_rows"] += 1
            raw_dict = {
                headers[i]: row[i]
                for i in range(min(len(headers), len(row)))
                if headers[i]
            }
            m = map_to_client_schema(raw_dict)
            if not is_valid_member_record(m, allow_missing_state=True, from_existing_file=True):
                stats["skipped_invalid"] += 1
                continue
            rk = normalize_key(m)
            if rk not in records:
                records[rk] = m
                stats["seeded"] += 1
            else:
                stats["skipped_duplicate"] += 1
        wb.close()
    except Exception as exc:
        print(f"Warning: could not seed from {EXCEL_FILE}: {exc}", flush=True)
    return stats


def load_checkpoint(fresh: bool = False) -> dict[str, Any]:
    records: dict[str, dict[str, Any]] = {}
    completed_slices: list[str] = []
    dead_zero_slices: list[str] = []

    if not fresh and CHECKPOINT_FILE.exists():
        try:
            data = json.loads(CHECKPOINT_FILE.read_text(encoding="utf-8"))
            raw_records = data.get("records", {})
            if isinstance(raw_records, dict):
                for _, v in raw_records.items():
                    if isinstance(v, dict):
                        m = map_to_client_schema(v)
                        if is_valid_member_record(m, allow_missing_state=True, from_existing_file=True):
                            records[normalize_key(m)] = m
            completed_slices = list(data.get("completed_slices", []))
            dead_zero_slices = list(data.get("dead_zero_slices", []))
        except Exception as exc:
            print(f"Warning: failed to parse {CHECKPOINT_FILE}: {exc}", flush=True)

    seed_stats = seed_records_from_existing_excel(records)
    if seed_stats["total_rows"] > 0:
        print(
            f"Excel seed summary ({EXCEL_FILE}): rows={seed_stats['total_rows']} | "
            f"seeded_new={seed_stats['seeded']} | skipped_dup={seed_stats['skipped_duplicate']} | "
            f"skipped_invalid={seed_stats['skipped_invalid']}",
            flush=True,
        )

    return {
        "records": records,
        "completed_slices": completed_slices,
        "dead_zero_slices": dead_zero_slices,
    }


def save_checkpoint(cp: dict[str, Any]) -> None:
    tmp = CHECKPOINT_FILE.with_suffix(".json.tmp")
    tmp.write_text(json.dumps(cp, indent=2, ensure_ascii=False), encoding="utf-8")
    tmp.replace(CHECKPOINT_FILE)


def export_excel(records: dict[str, dict[str, Any]], label: str) -> None:
    valid_records = [
        map_to_client_schema(r)
        for r in records.values()
        if is_valid_member_record(r, allow_missing_state=True, from_existing_file=True)
    ]
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws.append(EXCEL_HEADERS)

    for rec in valid_records:
        ws.append([rec.get(col, "") for col in EXCEL_HEADERS])

    tmp_xlsx = EXCEL_FILE.with_suffix(".xlsx.tmp")
    wb.save(tmp_xlsx)
    tmp_xlsx.replace(EXCEL_FILE)
    print(
        f"Updated Excel [{label}]: {len(valid_records)} records -> {EXCEL_FILE.resolve()}",
        flush=True,
    )


async def find_visible_search_input(page: Page) -> Any:
    selectors = [
        "main input[type='search'], main input[type='text'], main input:not([type])",
        "form input[type='search'], form input[type='text'], form input:not([type])",
        "input[placeholder*='Name' i], input[placeholder*='Keyword' i], input[placeholder*='Member' i]",
        "input[type='search'], input[name*='search' i], input[id*='search' i], input[placeholder*='Search' i]",
    ]
    for sel in selectors:
        loc = page.locator(sel)
        cnt = await loc.count()
        for idx in range(cnt):
            el = loc.nth(idx)
            try:
                if await el.is_visible() and await el.is_editable():
                    return el
            except asyncio.CancelledError:
                raise
            except Exception:
                continue
    return None


async def try_select_country_us(page: Page) -> bool:
    select_loc = page.locator("select").filter(
        has=page.locator("option", has_text=re.compile(r"united states", re.I))
    ).first
    if await select_loc.count() > 0:
        try:
            if await select_loc.is_visible():
                await select_loc.select_option(label=re.compile(r"united states", re.I), timeout=4000)
                return True
        except asyncio.CancelledError:
            raise
        except Exception:
            for val in ("US", "USA", "United States", "United States of America"):
                try:
                    await select_loc.select_option(value=val, timeout=2500)
                    return True
                except asyncio.CancelledError:
                    raise
                except Exception:
                    continue

    for sel in (
        "select[name*='country' i], select[id*='country' i]",
        "select[name*='nation' i], select[id*='nation' i]",
    ):
        loc = page.locator(sel).first
        if await loc.count() > 0:
            try:
                if await loc.is_visible():
                    await loc.select_option(label=re.compile(r"united states", re.I), timeout=3000)
                    return True
            except asyncio.CancelledError:
                raise
            except Exception:
                for val in ("US", "USA", "United States"):
                    try:
                        await loc.select_option(value=val, timeout=2500)
                        return True
                    except asyncio.CancelledError:
                        raise
                    except Exception:
                        continue

    for role_name in ("checkbox", "radio"):
        opt = page.get_by_role(role_name, name=re.compile(r"united states", re.I)).first
        if await opt.count() > 0:
            try:
                if await opt.is_visible() and not await opt.is_checked():
                    await opt.click(timeout=3000)
                    return True
            except asyncio.CancelledError:
                raise
            except Exception:
                pass

    return False


async def apply_filters_and_search(page: Page, s: dict[str, str]) -> None:
    await page.goto(DIRECTORY_URL, wait_until="domcontentloaded", timeout=60000)
    await page.wait_for_timeout(1500)

    for label in ["Accept", "Accept All", "I Agree", "Close", "Got it"]:
        btn = page.get_by_role("button", name=re.compile(rf"^{re.escape(label)}$", re.I)).first
        try:
            if await btn.count() > 0 and await btn.is_visible():
                await btn.click(timeout=2000)
                await page.wait_for_timeout(300)
                break
        except asyncio.CancelledError:
            raise
        except Exception:
            pass

    country_applied = await try_select_country_us(page)
    if not country_applied:
        print("  -> note: explicit Country=US control not found on page; relying on state/result filtering.", flush=True)

    if s.get("state"):
        state_select = page.locator("select[name*='state' i], select[id*='state' i]").first
        if await state_select.count() > 0:
            try:
                if await state_select.is_visible():
                    await state_select.select_option(value=s["state"], timeout=4000)
            except asyncio.CancelledError:
                raise
            except Exception:
                try:
                    if await state_select.is_visible():
                        await state_select.select_option(label=s["state"], timeout=4000)
                except asyncio.CancelledError:
                    raise
                except Exception:
                    pass

    if s.get("job_fn"):
        job_select = page.locator(
            "select[name*='job' i], select[id*='job' i], select[name*='function' i], select[id*='function' i]"
        ).first
        if await job_select.count() > 0:
            try:
                if await job_select.is_visible():
                    await job_select.select_option(label=s["job_fn"], timeout=4000)
            except asyncio.CancelledError:
                raise
            except Exception:
                pass

    if s.get("spec"):
        spec_select = page.locator(
            "select[name*='spec' i], select[id*='spec' i], select[name*='interest' i], select[id*='interest' i]"
        ).first
        if await spec_select.count() > 0:
            try:
                if await spec_select.is_visible():
                    await spec_select.select_option(label=s["spec"], timeout=4000)
            except asyncio.CancelledError:
                raise
            except Exception:
                pass

    search_input = await find_visible_search_input(page)
    if search_input is not None:
        await search_input.scroll_into_view_if_needed(timeout=4000)
        await search_input.fill("", timeout=4000)
        await search_input.fill(s["query"], timeout=4000)

    submit_btn = page.locator(
        "button[type='submit']:visible, input[type='submit']:visible, button:has-text('Search'):visible"
    ).first
    if await submit_btn.count() > 0:
        await submit_btn.click(timeout=6000)
    else:
        await page.keyboard.press("Enter")

    await page.wait_for_timeout(2000)


async def extract_cards_on_page(page: Page, s: dict[str, str]) -> list[dict[str, Any]]:
    raw_items = await page.evaluate(
        """() => {
            const resultsRoot =
                document.querySelector("[id*='DNNWebControlContainer'], .directory-results, .search-results, #results")
                || document.querySelector("main")
                || document.body;

            const profileLinks = Array.from(resultsRoot.querySelectorAll("a[href*='NationalMembersInformation']"));
            const entries = [];
            const seenBlocks = new Set();

            for (const link of profileLinks) {
                const nameText = (link.innerText || "").trim();
                if (!nameText) continue;

                let block = link.closest("tr, li, .member-row, .result-row, .card, article");
                if (!block) {
                    let cur = link.parentElement;
                    while (cur && cur !== resultsRoot && cur !== document.body) {
                        const linksInside = cur.querySelectorAll("a[href*='NationalMembersInformation']").length;
                        const txt = (cur.innerText || "").trim();
                        if (linksInside === 1 && txt.length > nameText.length && txt.length < 1500) {
                            block = cur;
                            break;
                        }
                        cur = cur.parentElement;
                    }
                }
                const targetEl = block || link.parentElement || link;
                if (seenBlocks.has(targetEl)) continue;
                seenBlocks.add(targetEl);

                const blockText = (targetEl.innerText || "").trim();
                const emails = Array.from(targetEl.querySelectorAll("a[href^='mailto:']"))
                    .map(el => (el.innerText || el.getAttribute("href") || "").replace(/^mailto:/i, "").trim())
                    .filter(Boolean);
                const phones = Array.from(targetEl.querySelectorAll("a[href^='tel:']"))
                    .map(el => (el.innerText || el.getAttribute("href") || "").replace(/^tel:/i, "").trim())
                    .filter(Boolean);

                entries.push({
                    name: nameText,
                    profileLink: link.href || link.getAttribute("href") || "",
                    emails,
                    phones,
                    text: blockText
                });
            }

            return entries;
        }"""
    )

    parsed: list[dict[str, Any]] = []
    for item in raw_items:
        raw_name = (item.get("name") or "").strip()
        if not raw_name:
            continue

        lines = [ln.strip() for ln in (item.get("text") or "").splitlines() if ln.strip()]
        location_line = ""
        employer_str = ""
        addr_candidates: list[str] = []

        for ln in lines:
            if ln == raw_name:
                continue
            m_loc = re.match(r"^Location:\s*(.+)$", ln, re.I)
            if m_loc:
                location_line = m_loc.group(1).strip()
                continue
            m_emp = re.match(r"^Employer:\s*(.*)$", ln, re.I)
            if m_emp:
                employer_str = m_emp.group(1).strip()
                continue
            m_addr = re.match(r"^Address:\s*(.+)$", ln, re.I)
            if m_addr:
                addr_candidates.append(m_addr.group(1).strip())
                continue
            if re.search(r"\b[A-Z]{2}\s+\d{5}(?:-\d{4})?\b", ln):
                addr_candidates.append(ln)

        joined_addr = " | ".join(dict.fromkeys(addr_candidates))
        primary_loc = location_line or (addr_candidates[0] if addr_candidates else "")
        loc_parsed = parse_address_or_location(primary_loc, joined_addr)

        emails = list(dict.fromkeys(item.get("emails") or []))
        phones = list(dict.fromkeys(item.get("phones") or []))

        rec: dict[str, Any] = {
            "Person Name": raw_name,
            "Title": "",
            "Email": emails[0] if len(emails) > 0 else "",
            "Email2": emails[1] if len(emails) > 1 else "",
            "Email3": emails[2] if len(emails) > 2 else "",
            "Phone": phones[0] if len(phones) > 0 else "",
            "Phone2": phones[1] if len(phones) > 1 else "",
            "Phone3": phones[2] if len(phones) > 2 else "",
            "Phone4": phones[3] if len(phones) > 3 else "",
            "Location": loc_parsed["Location"],
            "City": loc_parsed["City"],
            "State": loc_parsed["State"],
            "Country": "United States",
            "Employer": employer_str,
            "Address": loc_parsed["Address"],
            "Job Function": s.get("job_fn", ""),
            "Speciality": s.get("spec", ""),
            "Speciality2": "",
            "Profile Link": item.get("profileLink", ""),
            "Member ID (MCID)": extract_mcid_from_url(item.get("profileLink", "")),
        }
        mapped = map_to_client_schema(rec)
        if is_valid_member_record(mapped, allow_missing_state=False, from_existing_file=False):
            parsed.append(mapped)

    return parsed


def detect_over_300_cap(body_text: str, found_count: int) -> bool:
    if re.search(
        r"(more than 300|over 300|exceeds 300|maximum of 300|too many results|refine your search|narrow your search|maximum results|exceeded)",
        body_text,
        re.I,
    ):
        return True
    m = re.search(r"(\d[\d,]*)\s+(?:results|records|members)\s+(?:found|matched|of)", body_text, re.I)
    if m:
        total_reported = int(m.group(1).replace(",", ""))
        if total_reported > MAX_RESULTS_CAP and found_count == 0:
            return True
    return False


async def scrape_slice(page: Page, s: dict[str, str]) -> tuple[list[dict[str, Any]], int, bool]:
    await apply_filters_and_search(page, s)

    body_text = await page.inner_text("body")
    all_found: list[dict[str, Any]] = []
    pages_visited = 0
    max_pages = 35

    while pages_visited < max_pages:
        pages_visited += 1
        page_records = await extract_cards_on_page(page, s)
        all_found.extend(page_records)

        next_btn = page.locator(
            "input[type='submit'][value='Next']:visible, "
            "input[id$='_Next']:visible, "
            "input[name$='$Next']:visible, "
            "a[rel='next']:visible, "
            "button[aria-label*='Next' i]:visible, "
            "a:has-text('Next'):visible, "
            "button:has-text('Next'):visible"
        ).first
        if await next_btn.count() == 0:
            break
        disabled = await next_btn.get_attribute("disabled")
        aria_disabled = await next_btn.get_attribute("aria-disabled")
        cls = (await next_btn.get_attribute("class")) or ""
        if disabled is not None or aria_disabled == "true" or "disabled" in cls.lower():
            break

        prev_body_snapshot = await page.inner_text("body")
        await next_btn.click()
        try:
            await page.wait_for_load_state("networkidle", timeout=8000)
        except Exception:
            pass
        await page.wait_for_timeout(1500)
        new_body_snapshot = await page.inner_text("body")
        if new_body_snapshot == prev_body_snapshot:
            break

    hit_cap = detect_over_300_cap(body_text, len(all_found))
    return all_found, pages_visited, hit_cap


async def safe_close_browser(browser: Any) -> None:
    try:
        if browser is not None:
            await browser.close()
    except Exception:
        pass


async def run(
    headless: bool,
    max_minutes: int,
    target: int,
    fresh: bool = False,
    storage_state_path: Path = STORAGE_STATE_FILE,
) -> None:
    start_ts = time.time()
    deadline = start_ts + (max_minutes * 60)

    cp = load_checkpoint(fresh=fresh)
    records: dict[str, dict[str, Any]] = cp["records"]
    completed: set[str] = set(cp["completed_slices"])
    dead_zero: set[str] = set(cp["dead_zero_slices"])

    starting_count = len(records)
    queue: list[dict[str, str]] = build_search_slices(ALL_US_STATES)
    print(
        f"Loaded checkpoint: {starting_count} records | {len(completed)} completed | "
        f"{len(dead_zero)} capped(>300) | {len(queue)} 300-cap-safe slices queued",
        flush=True,
    )

    browser = None
    interrupted = False
    try:
        async with async_playwright() as p:
            browser = await p.chromium.launch(headless=headless)
            context_kwargs: dict[str, Any] = {}
            if storage_state_path.exists():
                context_kwargs["storage_state"] = str(storage_state_path)
            context = await browser.new_context(**context_kwargs)
            page = await context.new_page()

            slices_run = 0
            target_reached = False
            idx = 0
            while idx < len(queue):
                s = queue[idx]
                idx += 1

                if len(records) >= target:
                    print(f"Reached target of {target} unique records; stopping cleanly.", flush=True)
                    target_reached = True
                    break
                if time.time() >= deadline:
                    print("Reached max-minutes limit; stopping cleanly.", flush=True)
                    break

                key = make_slice_key(s)
                if key in completed or key in dead_zero:
                    continue

                state_label = s["state"] or "US"
                job_label = f" | job='{s['job_fn']}'" if s.get("job_fn") else ""
                spec_label = f" | spec='{s['spec']}'" if s.get("spec") else ""
                print(
                    f"[{s['mode']}] State={state_label}{job_label}{spec_label} | query='{s['query']}'",
                    flush=True,
                )

                try:
                    found_records, pages, hit_cap = await scrape_slice(page, s)
                except (asyncio.CancelledError, KeyboardInterrupt):
                    interrupted = True
                    break
                except Exception as exc:
                    print(f"  -> error: {exc} (will retry on next run)", flush=True)
                    try:
                        await page.wait_for_timeout(1500)
                    except (asyncio.CancelledError, KeyboardInterrupt):
                        interrupted = True
                        break
                    continue

                added = 0
                for rec in found_records:
                    clean_rec = map_to_client_schema(rec)
                    if not is_valid_member_record(clean_rec, allow_missing_state=False, from_existing_file=False):
                        continue
                    rk = normalize_key(clean_rec)
                    if rk not in records:
                        records[rk] = clean_rec
                        added += 1
                        if len(records) >= target:
                            target_reached = True
                            break

                if len(found_records) == 0 and hit_cap:
                    dead_zero.add(key)
                    sub_slices = expand_capped_slice(s)
                    if sub_slices:
                        queue[idx:idx] = sub_slices
                        print(
                            f"  -> >300 cap hit! Auto-subdivided '{s['query']}' into {len(sub_slices)} narrower slices.",
                            flush=True,
                        )
                else:
                    completed.add(key)

                slices_run += 1
                print(
                    f"  -> found={len(found_records)} (pages={pages}, hit_cap={hit_cap}) | "
                    f"+{added} new (unique total: {len(records)}/{target})",
                    flush=True,
                )

                cp["records"] = records
                cp["completed_slices"] = sorted(completed)
                cp["dead_zero_slices"] = sorted(dead_zero)
                save_checkpoint(cp)

                if added > 0 or slices_run % 10 == 0 or target_reached:
                    export_excel(records, "300-Cap Safe Sweep")

                if target_reached:
                    break
    except (asyncio.CancelledError, KeyboardInterrupt):
        interrupted = True
    finally:
        if interrupted:
            print("\nStopped cleanly via Ctrl+C. Saving checkpoint and Excel...", flush=True)
        cp["records"] = records
        cp["completed_slices"] = sorted(completed)
        cp["dead_zero_slices"] = sorted(dead_zero)
        save_checkpoint(cp)
        export_excel(records, "300-Cap Safe Sweep Final")
        await safe_close_browser(browser)

    print(
        f"Started with {starting_count} | Added {len(records) - starting_count} | Final total: {len(records)}",
        flush=True,
    )


def main() -> None:
    parser = argparse.ArgumentParser(description="RSNA US Member Directory High-Yield Scraper")
    parser.add_argument("--headless", action="store_true", help="Run Chromium in headless mode")
    parser.add_argument("--max-minutes", type=int, default=300, help="Clean stop budget in minutes")
    parser.add_argument("--target", type=int, default=TARGET_RECORDS, help="Target number of unique records")
    parser.add_argument("--fresh", action="store_true", default=False, help="Reset checkpoint and start from scratch")
    parser.add_argument("--resume", action="store_true", help="Resume from existing checkpoint instead of resetting")
    parser.add_argument("--no-prompt", action="store_true", help="Run unattended without prompts")
    parser.add_argument(
        "--storage-state",
        type=str,
        default=str(STORAGE_STATE_FILE),
        help="Path to Playwright storage state JSON",
    )
    args = parser.parse_args()
    use_fresh = bool(args.fresh) and not bool(args.resume)
    try:
        asyncio.run(
            run(
                headless=args.headless,
                max_minutes=args.max_minutes,
                target=args.target,
                fresh=use_fresh,
                storage_state_path=Path(args.storage_state),
            )
        )
    except (KeyboardInterrupt, asyncio.CancelledError):
        print("\nExited cleanly.", flush=True)


if __name__ == "__main__":
    main()