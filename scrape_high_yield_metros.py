import argparse
import os
import sys
import time
from typing import Any

from playwright.sync_api import sync_playwright

import rsna_scraper_us_paginated_github as rsna

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
EXCEL_PATH = os.path.join(BASE_DIR, "RSNA_US_Members_All.xlsx")
STORAGE_STATE_PATH = os.path.join(BASE_DIR, "rsna_storage_state.json")

CAPPED_METROS: list[tuple[str, str]] = [
    ("New York", "NY"),
    ("Chicago", "IL"),
    ("Houston", "TX"),
    ("Boston", "MA"),
    ("Atlanta", "GA"),
    ("Dallas", "TX"),
    ("Seattle", "WA"),
    ("Philadelphia", "PA"),
    ("Rochester", "MN"),
    ("Saint Louis", "MO"),
    ("Los Angeles", "CA"),
    ("San Francisco", "CA"),
]

EXTRA_US_CITIES: list[tuple[str, str]] = [
    ("Phoenix", "AZ"),
    ("Tucson", "AZ"),
    ("Denver", "CO"),
    ("Miami", "FL"),
    ("Orlando", "FL"),
    ("Tampa", "FL"),
    ("Jacksonville", "FL"),
    ("Baltimore", "MD"),
    ("Bethesda", "MD"),
    ("Ann Arbor", "MI"),
    ("Detroit", "MI"),
    ("Minneapolis", "MN"),
    ("Charlotte", "NC"),
    ("Durham", "NC"),
    ("Newark", "NJ"),
    ("Cleveland", "OH"),
    ("Columbus", "OH"),
    ("Cincinnati", "OH"),
    ("Portland", "OR"),
    ("Pittsburgh", "PA"),
    ("Nashville", "TN"),
    ("Austin", "TX"),
    ("San Antonio", "TX"),
    ("Salt Lake City", "UT"),
    ("Richmond", "VA"),
    ("Charlottesville", "VA"),
    ("Milwaukee", "WI"),
    ("Madison", "WI"),
]

COMMON_FIRST_CHARS = "abcdeflmnoprstuw"
COMMON_SECOND_CHARS = "aeioulnrst"

PRUNED_TWO_LETTER_PREFIXES: list[str] = [
    f"{a}{b}"
    for a in COMMON_FIRST_CHARS
    for b in COMMON_SECOND_CHARS
    if f"{a}{b}" not in {"qd", "qz", "xq", "xz"}
]

LEGACY_PREFIXES: list[str] = list(
    dict.fromkeys(
        [
            "ro", "sm", "Jo", "Dad", "sh", "br", "On", "ch", "ha", "Da", "wi",
            "Date", "the", "st", "be", "co", "Okay.", "for", "al", "An", "ar",
            "to", "ca", "de", "he", "yes", "li", "MC", "and", "Our", "N", "ne",
            "or", "ph", "re", "ri", "sc", "th", "Four", "When", "bo", "Mom",
            "cl", "cr", "do", "du", "fi", "fl", "Heart", "fr", "ge", "Gi", "go",
            "gr", "gu", "Hi", "ho", "huh", "I", "Mine", "lo", "Lu", "ly", "Wow",
            "my", "now", "od", "ol", "ow", "pr", "Whoa", "ru", "Ry", "OR",
            "yes.", "SK", "So", "sp", "sr", "", "SW", "tea", "tr", "S", "un",
            "ve", "vi", "vo", "we", "Wh", "wo", "wr", "Wu", "Yu", "Za",
        ]
    )
)


def is_error_record(rec: dict[str, Any]) -> bool:
    blob = " ".join(
        str(rec.get(k, ""))
        for k in ("City", "State", "Location", "Address", "Raw Profile Text")
    )
    return any(
        marker in blob
        for marker in ("Database Replica", "SoapException", "System.Web.Services")
    )


def build_member_record(
    page: Any,
    url: str,
    meta: dict[str, Any],
    city: str,
    state: str,
    query_str: str,
    job_label: str = "",
) -> dict[str, Any]:
    rec: dict[str, Any] = {}
    try:
        parsed = rsna.parse_profile_page(page, url, meta)
        if isinstance(parsed, dict):
            rec.update(parsed)
    except Exception:
        pass

    rec.setdefault("Person Name", meta.get("name", ""))
    rec.setdefault("Location", meta.get("location", ""))
    rec.setdefault("Employer", meta.get("employer", ""))
    rec.setdefault("Raw Profile Text", meta.get("raw_card", ""))
    rec.setdefault("Profile Link", url)
    if state and not rec.get("State"):
        rec["State"] = state
    if city and not rec.get("City"):
        rec["City"] = city
    if query_str:
        specs = rec.get("Specialities")
        if not isinstance(specs, list):
            specs = []
        if query_str not in specs:
            specs.append(query_str)
        rec["Specialities"] = specs
    if job_label:
        jobs = rec.get("Job Functions")
        if not isinstance(jobs, list):
            jobs = []
        if job_label not in jobs:
            jobs.append(job_label)
        rec["Job Functions"] = jobs
    return rec


def build_search_slices() -> list[dict[str, str]]:
    """Return prioritized slice dicts across State+Job, State+Specialty, and Metro/City queries."""
    slices: list[dict[str, str]] = []
    states = getattr(rsna, "ALL_US_STATES", [])
    job_functions = getattr(rsna, "ALL_JOB_FUNCTIONS", [])
    specialties = getattr(rsna, "SEARCH_QUERIES", [])

    # 1. State + Job Function slices
    for state in states:
        for job_code, job_label in job_functions:
            slices.append({
                "mode": "STATE_JOB",
                "state": state,
                "city": "",
                "query_text": "",
                "job_code": job_code,
                "job_label": job_label,
                "key_tag": f"JOB={job_code}|Q=",
            })

    # 2. State + Specialty/Query slices
    for state in states:
        for q in specialties:
            slices.append({
                "mode": "STATE_SPEC",
                "state": state,
                "city": "",
                "query_text": q,
                "job_code": "",
                "job_label": "",
                "key_tag": f"JOB=|Q={q}",
            })

    # 3. Extra US city base queries
    for city, state in EXTRA_US_CITIES:
        slices.append({
            "mode": "CITY_BASE",
            "state": state,
            "city": city,
            "query_text": city,
            "job_code": "",
            "job_label": "",
            "key_tag": f"City={city}|Q=",
        })

    # 4. Pruned 2-letter prefixes for capped metros and extra cities
    for city, state in CAPPED_METROS:
        for q in PRUNED_TWO_LETTER_PREFIXES:
            slices.append({
                "mode": "METRO_2L",
                "state": state,
                "city": city,
                "query_text": f"{city} {q}".strip(),
                "job_code": "",
                "job_label": "",
                "key_tag": f"City={city}|Q={q}",
            })

    for city, state in EXTRA_US_CITIES:
        for q in PRUNED_TWO_LETTER_PREFIXES:
            slices.append({
                "mode": "CITY_2L",
                "state": state,
                "city": city,
                "query_text": f"{city} {q}".strip(),
                "job_code": "",
                "job_label": "",
                "key_tag": f"City={city}|Q={q}",
            })

    # 5. Legacy prefixes for capped metros as fallback
    for city, state in CAPPED_METROS:
        for q in LEGACY_PREFIXES:
            slices.append({
                "mode": "METRO_HY",
                "state": state,
                "city": city,
                "query_text": f"{city} {q}".strip(),
                "job_code": "",
                "job_label": "",
                "key_tag": f"City={city}|Q={q}",
            })

    return slices


def main() -> None:
    parser = argparse.ArgumentParser(add_help=False)
    parser.add_argument("--headless", action="store_true")
    parser.add_argument("--no-prompt", "--unattended", action="store_true", dest="no_prompt")
    parser.add_argument("--storage-state", default=os.environ.get("RSNA_STORAGE_STATE", STORAGE_STATE_PATH))
    parser.add_argument("--max-minutes", type=float, default=float(os.environ.get("MAX_MINUTES") or 0) or None)
    opts, _ = parser.parse_known_args(sys.argv[1:])

    headless_mode = opts.headless or (
        os.environ.get("HEADLESS", "").strip().lower() in ("1", "true", "yes")
    )
    start_time = time.monotonic()

    def time_expired() -> bool:
        return opts.max_minutes is not None and (
            (time.monotonic() - start_time) / 60.0
        ) >= opts.max_minutes

    loaded = rsna.load_checkpoint()
    members_db: dict[str, dict[str, Any]] = (
        loaded[0]
        if isinstance(loaded, tuple)
        and len(loaded) >= 1
        and isinstance(loaded[0], dict)
        else {}
    )
    completed: set[str] = (
        set(loaded[1])
        if isinstance(loaded, tuple)
        and len(loaded) >= 2
        and loaded[1] is not None
        else set()
    )

    bad_keys = [
        k
        for k, v in members_db.items()
        if isinstance(v, dict) and is_error_record(v)
    ]
    for k in bad_keys:
        del members_db[k]
    if bad_keys:
        print(f"Removed {len(bad_keys)} error/replica records from checkpoint.")

    initial_count = len(members_db)
    added_count = 0
    slices_run = 0
    all_slices = build_search_slices()

    launch_args = ["--no-sandbox", "--disable-dev-shm-usage"] if headless_mode else []
    state_file = opts.storage_state or STORAGE_STATE_PATH

    with sync_playwright() as p:
        user_data_dir = getattr(rsna, "USER_DATA_DIR", None)
        if user_data_dir and not headless_mode:
            context = p.chromium.launch_persistent_context(
                user_data_dir=user_data_dir,
                headless=False,
                args=launch_args,
            )
            page = context.pages[0] if context.pages else context.new_page()
            browser = None
        else:
            browser = p.chromium.launch(headless=headless_mode, args=launch_args)
            context = (
                browser.new_context(storage_state=state_file)
                if state_file and os.path.exists(state_file)
                else browser.new_context()
            )
            page = context.new_page()

        try:
            rsna.safe_goto(
                page,
                rsna.DIRECTORY_URL,
                wait_selector=rsna.MAIN_SEARCH_INPUT,
            )
            for item in all_slices:
                if time_expired():
                    print("Reached max-minutes limit; stop cleanly.")
                    break

                mode_tag = item["mode"]
                state = item["state"]
                city = item["city"]
                query_str = item["query_text"]
                job_code = item["job_code"]
                job_label = item["job_label"]
                key_tag = item["key_tag"]

                search_key = f"{mode_tag}|State={state}|{key_tag}"
                dead_zero_key = f"DEAD_ZERO|State={state}|{key_tag}"
                if search_key in completed or dead_zero_key in completed:
                    continue

                slices_run += 1
                label_detail = query_str or job_label or job_code or "ALL"
                print(f"[{mode_tag}] State={state} | query='{label_detail}'")
                result = rsna.run_us_search_all_pages(
                    page,
                    query_text=query_str,
                    job_code=job_code,
                    state_code=state,
                    fresh_reload=False,
                )

                if isinstance(result, tuple) and len(result) >= 3:
                    all_by_url, pages_seen, hit_cap = result[0], result[1], result[2]
                else:
                    all_by_url, pages_seen, hit_cap = {}, 0, False

                new_in_slice = 0
                found_in_slice = len(all_by_url) if isinstance(all_by_url, dict) else 0

                if isinstance(all_by_url, dict):
                    for url, meta in all_by_url.items():
                        url_str = str(url).strip()
                        if not url_str:
                            continue
                        if url_str in members_db:
                            if state and not members_db[url_str].get("State"):
                                members_db[url_str]["State"] = state
                            if city and not members_db[url_str].get("City"):
                                members_db[url_str]["City"] = city
                            if job_label:
                                jobs = members_db[url_str].setdefault("Job Functions", [])
                                if job_label not in jobs:
                                    jobs.append(job_label)
                            if query_str:
                                specs = members_db[url_str].setdefault("Specialities", [])
                                if query_str not in specs:
                                    specs.append(query_str)
                            continue

                        rec = build_member_record(
                            page=page,
                            url=url_str,
                            meta=meta if isinstance(meta, dict) else {},
                            city=city,
                            state=state,
                            query_str=query_str,
                            job_label=job_label,
                        )
                        if is_error_record(rec):
                            continue

                        members_db[url_str] = rec
                        new_in_slice += 1
                        added_count += 1

                if not hit_cap:
                    completed.add(search_key)
                elif found_in_slice == 0 and new_in_slice == 0:
                    completed.add(dead_zero_key)

                print(
                    f"  -> found={found_in_slice} (pages={pages_seen}, hit_cap={hit_cap}) | "
                    f"+{new_in_slice} new (unique total: {len(members_db)})"
                )

                if new_in_slice > 0 or slices_run % 10 == 0:
                    rsna.save_checkpoint(members_db, completed)
                    rsna.export_to_excel(
                        members_db,
                        EXCEL_PATH,
                        label="Metro High-Yield",
                    )

                time.sleep(0.5)
        except KeyboardInterrupt:
            print("\nStopped by user (Ctrl+C). Saving checkpoint and final Excel...")
        finally:
            try:
                rsna.save_checkpoint(members_db, completed)
                rsna.export_to_excel(
                    members_db,
                    EXCEL_PATH,
                    label="Metro High-Yield Final",
                )
            except Exception as save_err:
                print(f"Warning during final save/export: {save_err}")
            print(
                f"Started with {initial_count} | Added {added_count} | "
                f"Final total: {len(members_db)}"
            )
            try:
                context.close()
            except Exception:
                pass
            if browser is not None:
                try:
                    browser.close()
                except Exception:
                    pass


if __name__ == "__main__":
    main()