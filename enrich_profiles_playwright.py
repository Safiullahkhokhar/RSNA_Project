import argparse
import asyncio
import json
import re
import time
from pathlib import Path
from typing import Any

import openpyxl
import pandas as pd
from playwright.async_api import Page, async_playwright

INPUT_EXCEL = Path("RSNA_US_Merged_Cleaned.xlsx")
FALLBACK_EXCEL = Path("RSNA_US_Members_All.xlsx")
CHECKPOINT_JSON = Path("enrich_checkpoint.json")
STORAGE_STATE = Path("rsna_storage_state.json")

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

RSNA_SPECIALITIES = [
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
    "Pediatric Radiology",
    "Physics & Basic Science",
    "Professionalism (including Ethics)",
    "Radiation Oncology",
    "Research & Statistical Methods",
    "Safety & Quality",
    "Ultrasound",
    "Vascular Radiology",
]

RSNA_JOB_FUNCTIONS = [
    "Administrator",
    "Advanced Practice Provider",
    "Architect",
    "Dentist",
    "Educator",
    "Engineer (Biomedical or Mechanical)",
    "Healthcare Professional",
    "Medical Dosimetrist",
    "Non-Radiologist Physicians",
    "Nurse Practitioner",
    "Patient Advocate",
    "Physician Assistant",
    "Physicist",
    "Radiation Therapist",
    "Radiographer",
    "Radiologic Scientist",
    "Radiologist Assistant",
    "Radiologists",
    "Registered Nurse",
    "Sonographer",
    "Technologist(Radiologic, Nuclear Medicine)",
    "Veterinarian",
]


def _norm_key(s: str) -> str:
    return re.sub(r"\s+", " ", re.sub(r"\s*([/&(),\-])\s*", r"\1", s.strip().lower()))


SPEC_LOOKUP: dict[str, str] = {_norm_key(x): x for x in RSNA_SPECIALITIES}
JOB_LOOKUP: dict[str, str] = {_norm_key(x): x for x in RSNA_JOB_FUNCTIONS}
JOB_LOOKUP[_norm_key("Technologist (Radiologic, Nuclear Medicine)")] = "Technologist(Radiologic, Nuclear Medicine)"

EMAIL_RE = re.compile(r"[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}")
PHONE_RE = re.compile(r"(?<!\d)(?:\+?1[-.\s]?)?\(?\d{3}\)?[-.\s]?\d{3}[-.\s]?\d{4}(?!\d)")


def clean_str(val: Any, strip_zero: bool = False) -> str:
    if val is None:
        return ""
    try:
        if pd.isna(val):
            return ""
    except Exception:
        pass
    s = re.sub(r"\s+", " ", str(val).strip())
    if not s or s.lower() in {"nan", "none", "null"}:
        return ""
    if strip_zero and re.fullmatch(r"\d+\.0", s):
        s = s[:-2]
    return s


def canonical_speciality(val: Any) -> str:
    s = clean_str(val)
    if not s:
        return ""
    return SPEC_LOOKUP.get(_norm_key(s), "")


def canonical_job_function(val: Any) -> str:
    s = clean_str(val)
    if not s:
        return ""
    return JOB_LOOKUP.get(_norm_key(s), "")


def needs_enrichment(row: dict[str, str]) -> bool:
    if not clean_str(row.get("Profile Link")):
        return False
    return not (
        clean_str(row.get("Email"))
        and clean_str(row.get("Phone"))
        and clean_str(row.get("Employer"))
        and clean_str(row.get("Job Function"))
        and clean_str(row.get("Speciality"))
    )


def merge_list(existing: list[str], extra: list[str], limit: int) -> list[str]:
    out: list[str] = []
    seen: set[str] = set()
    for item in existing + extra:
        c = clean_str(item)
        if c and _norm_key(c) not in seen:
            seen.add(_norm_key(c))
            out.append(c)
        if len(out) >= limit:
            break
    while len(out) < limit:
        out.append("")
    return out


def load_source_rows(excel_path: Path) -> list[dict[str, str]]:
    src = excel_path if excel_path.exists() else FALLBACK_EXCEL
    if not src.exists():
        raise FileNotFoundError(f"Neither {excel_path} nor {FALLBACK_EXCEL} exists.")
    df = pd.read_excel(src, sheet_name="Sheet1")
    loaded: list[dict[str, str]] = []
    for rec in df.to_dict(orient="records"):
        item = {
            col: clean_str(
                rec.get(col),
                strip_zero=col in {"Phone", "Phone2", "Phone3", "Phone4", "Member ID (MCID)"},
            )
            for col in EXCEL_HEADERS
        }
        item["Job Function"] = canonical_job_function(item["Job Function"])
        s1, s2 = merge_list(
            [canonical_speciality(item["Speciality"]), canonical_speciality(item["Speciality2"])],
            [],
            2,
        )
        item["Speciality"] = s1
        item["Speciality2"] = s2
        loaded.append(item)
    return loaded


def save_outputs(
    rows: list[dict[str, str]],
    visited: set[str],
    excel_path: Path,
    checkpoint_path: Path,
) -> None:
    normalized_rows = []
    for r in rows:
        item = {
            col: clean_str(
                r.get(col),
                strip_zero=col in {"Phone", "Phone2", "Phone3", "Phone4", "Member ID (MCID)"},
            )
            for col in EXCEL_HEADERS
        }
        item["Job Function"] = canonical_job_function(item["Job Function"])
        s1, s2 = merge_list(
            [canonical_speciality(item["Speciality"]), canonical_speciality(item["Speciality2"])],
            [],
            2,
        )
        item["Speciality"] = s1
        item["Speciality2"] = s2
        normalized_rows.append(item)

    cp_tmp = checkpoint_path.with_suffix(".json.tmp")
    cp_tmp.write_text(
        json.dumps({"visited_links": sorted(visited), "rows": normalized_rows}, indent=2, ensure_ascii=False),
        encoding="utf-8",
    )
    cp_tmp.replace(checkpoint_path)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws.append(EXCEL_HEADERS)
    for r in normalized_rows:
        ws.append([r.get(col, "") for col in EXCEL_HEADERS])
    xlsx_tmp = excel_path.with_suffix(".xlsx.tmp")
    wb.save(xlsx_tmp)
    xlsx_tmp.replace(excel_path)


async def scrape_profile_details(page: Page, url: str) -> dict[str, Any]:
    await page.goto(url, wait_until="domcontentloaded", timeout=45000)
    await page.wait_for_timeout(1200)

    data = await page.evaluate(
        """() => {
            const root = document.querySelector("main") || document.body;
            const text = (root.innerText || "").trim();
            const mailtos = Array.from(root.querySelectorAll("a[href^='mailto:']"))
                .map(el => (el.innerText || el.getAttribute("href") || "").replace(/^mailto:/i, "").trim())
                .filter(Boolean);
            const tels = Array.from(root.querySelectorAll("a[href^='tel:']"))
                .map(el => (el.innerText || el.getAttribute("href") || "").replace(/^tel:/i, "").trim())
                .filter(Boolean);
            return { text, mailtos, tels };
        }"""
    )

    body_text = str(data.get("text") or "")
    emails = list(dict.fromkeys((data.get("mailtos") or []) + EMAIL_RE.findall(body_text)))
    phones = list(dict.fromkeys((data.get("tels") or []) + PHONE_RE.findall(body_text)))

    employer = ""
    job_fn = ""
    specialities: list[str] = []
    address = ""

    for line in [ln.strip() for ln in body_text.splitlines() if ln.strip()]:
        m_emp = re.match(r"^(?:Employer|Institution|Organization):\s*(.+)$", line, re.I)
        if m_emp and not employer:
            employer = clean_str(m_emp.group(1))

        m_job = re.match(r"^(?:Job Function|Role|Occupation):\s*(.+)$", line, re.I)
        if m_job and not job_fn:
            for part in re.split(r"[|;,]+", m_job.group(1)):
                cj = canonical_job_function(part)
                if cj:
                    job_fn = cj
                    break

        m_spec = re.match(r"^(?:Specialit(?:y|ies)|Subspecialit(?:y|ies)):\s*(.+)$", line, re.I)
        if m_spec:
            for part in re.split(r"[|;,]+", m_spec.group(1)):
                cs = canonical_speciality(part)
                if cs:
                    specialities.append(cs)

        m_addr = re.match(r"^(?:Address|Location):\s*(.+)$", line, re.I)
        if m_addr and not address:
            address = clean_str(m_addr.group(1))

        if not job_fn:
            cj_line = canonical_job_function(line)
            if cj_line:
                job_fn = cj_line
        cs_line = canonical_speciality(line)
        if cs_line:
            specialities.append(cs_line)

    valid_specs = merge_list([], specialities, 2)

    return {
        "emails": emails,
        "phones": phones,
        "employer": employer,
        "job_function": job_fn,
        "speciality": valid_specs[0],
        "speciality2": valid_specs[1],
        "address": address,
    }


async def run(
    headless: bool,
    limit: int,
    delay_ms: int,
    max_minutes: int,
    fresh: bool,
    excel_path: Path,
    checkpoint_path: Path,
    storage_state_path: Path,
) -> None:
    deadline = time.time() + (max_minutes * 60) if max_minutes > 0 else float("inf")

    if not fresh and checkpoint_path.exists():
        cp = json.loads(checkpoint_path.read_text(encoding="utf-8"))
        rows = [{col: clean_str(rec.get(col)) for col in EXCEL_HEADERS} for rec in cp.get("rows", [])]
        visited = set(clean_str(u) for u in cp.get("visited_links", []) if clean_str(u))
    else:
        if fresh and checkpoint_path.exists():
            checkpoint_path.unlink()
        rows = load_source_rows(excel_path)
        visited = set()

    pending_indices = [
        i for i, r in enumerate(rows)
        if needs_enrichment(r) and clean_str(r.get("Profile Link")) not in visited
    ]
    if limit > 0:
        pending_indices = pending_indices[:limit]

    print(
        f"Mode={'FRESH' if fresh else 'RESUME'} | Pending profiles to enrich: {len(pending_indices)} "
        f"| already visited: {len(visited)}"
    )
    processed_in_run = 0

    async with async_playwright() as p:
        browser = await p.chromium.launch(headless=headless)
        ctx_kwargs: dict[str, Any] = {}
        if storage_state_path.exists():
            ctx_kwargs["storage_state"] = str(storage_state_path)
        context = await browser.new_context(**ctx_kwargs)
        page = await context.new_page()

        try:
            for idx in pending_indices:
                if time.time() >= deadline:
                    print("Reached max-minutes limit; stopping cleanly.")
                    break
                r = rows[idx]
                url = clean_str(r.get("Profile Link"))
                if not url or url in visited:
                    continue
                try:
                    info = await scrape_profile_details(page, url)
                    r["Email"], r["Email2"], r["Email3"] = merge_list(
                        [r["Email"], r["Email2"], r["Email3"]], info["emails"], 3
                    )
                    r["Phone"], r["Phone2"], r["Phone3"], r["Phone4"] = merge_list(
                        [r["Phone"], r["Phone2"], r["Phone3"], r["Phone4"]], info["phones"], 4
                    )
                    if not r["Employer"] and info["employer"]:
                        r["Employer"] = info["employer"]
                    if not r["Job Function"] and info["job_function"]:
                        r["Job Function"] = info["job_function"]
                    r["Speciality"], r["Speciality2"] = merge_list(
                        [canonical_speciality(r["Speciality"]), canonical_speciality(r["Speciality2"])],
                        [info["speciality"], info["speciality2"]],
                        2,
                    )
                    if not r["Address"] and info["address"]:
                        r["Address"] = info["address"]
                    visited.add(url)
                    processed_in_run += 1
                    print(f"[{processed_in_run}/{len(pending_indices)}] Enriched: {r['Person Name']}")
                except Exception as exc:
                    print(f"  -> skip/error on {url}: {exc}")

                if delay_ms > 0:
                    await page.wait_for_timeout(delay_ms)

                if processed_in_run % 50 == 0:
                    save_outputs(rows, visited, excel_path, checkpoint_path)
                    print(f"Checkpoint saved at {processed_in_run} profiles (total visited: {len(visited)}).")
        finally:
            save_outputs(rows, visited, excel_path, checkpoint_path)
            await browser.close()
            print(f"Done. Enriched {processed_in_run} profiles in this run (total visited: {len(visited)}).")


def main() -> None:
    parser = argparse.ArgumentParser(description="Checkpointed RSNA Profile Enricher")
    parser.add_argument("--headless", action="store_true")
    parser.add_argument("--no-prompt", action="store_true", help="Run unattended without prompts")
    parser.add_argument("--fresh", action="store_true", default=False, help="Start from scratch ignoring old checkpoint")
    parser.add_argument("--limit", type=int, default=2000, help="Max profiles to enrich per run (0 = all pending)")
    parser.add_argument("--delay-ms", type=int, default=350, help="Delay between profile page loads in ms")
    parser.add_argument("--max-minutes", type=int, default=300, help="Clean stop budget in minutes (0 = unlimited)")
    parser.add_argument("--excel", type=str, default=str(INPUT_EXCEL), help="Path to target Excel file")
    parser.add_argument("--checkpoint", type=str, default=str(CHECKPOINT_JSON), help="Path to checkpoint JSON")
    parser.add_argument("--storage-state", type=str, default=str(STORAGE_STATE), help="Path to Playwright storage state")
    args = parser.parse_args()
    asyncio.run(
        run(
            headless=args.headless,
            limit=args.limit,
            delay_ms=args.delay_ms,
            max_minutes=args.max_minutes,
            fresh=args.fresh,
            excel_path=Path(args.excel),
            checkpoint_path=Path(args.checkpoint),
            storage_state_path=Path(args.storage_state),
        )
    )


if __name__ == "__main__":
    main()

