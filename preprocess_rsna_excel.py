import json
import re
from pathlib import Path
import pandas as pd

US_STATES = {
    "AL", "AK", "AZ", "AR", "CA", "CO", "CT", "DE", "FL", "GA",
    "HI", "ID", "IL", "IN", "IA", "KS", "KY", "LA", "ME", "MD",
    "MA", "MI", "MN", "MS", "MO", "MT", "NE", "NV", "NH", "NJ",
    "NM", "NY", "NC", "ND", "OH", "OK", "OR", "PA", "RI", "SC",
    "SD", "TN", "TX", "UT", "VT", "VA", "WA", "WV", "WI", "WY", "DC"
}

NON_US_MARKERS = re.compile(
    r"\b(Lebanon|United Kingdom|Argentina|Brazil|India|Canada|Germany|France)\b",
    re.I,
)

# Matches "... <City>, <ST> <ZIP>" near the end of a US address
US_CSZ_RE = re.compile(
    r"(?:^|.*?\s)([A-Za-z][A-Za-z.\'\- ]{1,40}?),\s*([A-Z]{2})\s+(\d{5}(?:-\d{4})?)\s*$"
)
PHONE_RE = re.compile(r"(?<!\d)(?:\+?1[-.\s]?)?\(?\d{3}\)?[-.\s]?\d{3}[-.\s]?\d{4}(?!\d)")


def load_checkpoint_members(path: Path) -> dict:
    raw = path.read_text(encoding="utf-8", errors="replace")
    try:
        data = json.loads(raw)
        return data.get("members", data) if isinstance(data, dict) else {}
    except json.JSONDecodeError:
        # Recover complete member objects up to the last closed entry before truncation
        members = {}
        start = raw.find('"members"')
        if start == -1:
            return members
        obj_start = raw.find("{", start)
        if obj_start == -1:
            return members

        # Walk top-level entries inside "members": { "<url>": { ... }, ... }
        idx = obj_start + 1
        n = len(raw)
        while idx < n:
            key_start = raw.find('"', idx)
            if key_start == -1:
                break
            key_end = key_start + 1
            while key_end < n:
                if raw[key_end] == '"' and raw[key_end - 1] != "\\":
                    break
                key_end += 1
            if key_end >= n:
                break
            url_key = raw[key_start + 1 : key_end]

            val_brace = raw.find("{", key_end)
            if val_brace == -1:
                break

            depth = 0
            in_str = False
            escape = False
            pos = val_brace
            complete = False
            while pos < n:
                ch = raw[pos]
                if escape:
                    escape = False
                elif ch == "\\":
                    escape = True
                elif ch == '"':
                    in_str = not in_str
                elif not in_str:
                    if ch == "{":
                        depth += 1
                    elif ch == "}":
                        depth -= 1
                        if depth == 0:
                            complete = True
                            break
                pos += 1

            if not complete:
                break
            try:
                members[url_key] = json.loads(raw[val_brace : pos + 1])
            except json.JSONDecodeError:
                break
            idx = pos + 1
        return members


def parse_us_location(location: str, fallback_city: str, fallback_state: str):
    loc = (location or "").strip()
    m = US_CSZ_RE.search(loc)
    if m:
        city_part, state_code, zip_code = m.group(1).strip(), m.group(2), m.group(3)
        if state_code in US_STATES:
            # Remove leading street numbers/directions if glued to city
            city_clean = re.sub(
                r"^(?:\d+[A-Za-z\-]*\s+)?(?:[NSEW]\.?\s+)?", "", city_part
            ).strip(" ,.-")
            return city_clean or fallback_city, state_code, zip_code, True

    state_clean = fallback_state.strip() if fallback_state.strip() in US_STATES else ""
    is_us = bool(state_clean) and not NON_US_MARKERS.search(loc)
    return fallback_city.strip(), state_clean, "", is_us


def clean_phones(rec: dict) -> str:
    candidates = [
        str(rec.get(k, "") or "") for k in ("Phone", "Phone2", "Phone3", "Phone4")
    ]
    joined = " | ".join(candidates)
    found = []
    for match in PHONE_RE.findall(joined):
        digits = re.sub(r"\D", "", match)
        if len(digits) == 11 and digits.startswith("1"):
            digits = digits[1:]
        if len(digits) == 10:
            formatted = f"{digits[:3]}-{digits[3:6]}-{digits[6:]}"
            if formatted not in found:
                found.append(formatted)
    return "; ".join(found)


def dedup_pipe_or_list(val) -> str:
    if isinstance(val, list):
        items = [str(x).strip() for x in val if str(x).strip()]
    else:
        items = [x.strip() for x in str(val or "").split("|") if x.strip()]
    seen = []
    for item in items:
        low = item.lower()
        if low not in seen:
            seen.append(low)
    # Preserve original casing in order
    out = []
    seen_out = set()
    for item in items:
        if item.lower() not in seen_out:
            seen_out.add(item.lower())
            out.append(item)
    return "; ".join(out)


def main():
    in_path = Path("rsna_us_paginated_checkpoint.json")
    out_path = Path("RSNA_US_Members_Cleaned.xlsx")

    members = load_checkpoint_members(in_path)
    rows = []

    for url, rec in members.items():
        if not isinstance(rec, dict):
            continue
        raw_text = str(rec.get("Raw Profile Text", "") or "")
        fetch_status = "OK"
        if "503" in raw_text or "Service Unavailable" in raw_text:
            fetch_status = "HTTP_503"
        elif "502" in raw_text or "Bad Gateway" in raw_text:
            fetch_status = "HTTP_502"

        city, state, zip_code, is_us = parse_us_location(
            rec.get("Location", ""),
            rec.get("City", ""),
            rec.get("State", ""),
        )

        emails = []
        for k in ("Email", "Email2", "Email3"):
            em = str(rec.get(k, "") or "").strip()
            if em and em.lower() not in {e.lower() for e in emails}:
                emails.append(em)

        specialties = dedup_pipe_or_list(rec.get("Specialities") or rec.get("Speciality") or rec.get("Speciality2"))
        job_funcs = dedup_pipe_or_list(rec.get("Job Functions") or rec.get("Job Function"))

        rows.append({
            "Member ID (MCID)": rec.get("Member ID (MCID)", ""),
            "Person Name": rec.get("Person Name", ""),
            "Title": rec.get("Title", ""),
            "Emails": "; ".join(emails),
            "Phones": clean_phones(rec),
            "City": city,
            "State": state,
            "ZIP": zip_code,
            "Is US Address": is_us,
            "Employer": rec.get("Employer", ""),
            "Specialties": specialties,
            "Job Functions": job_funcs,
            "Location": rec.get("Location", ""),
            "Addresses": dedup_pipe_or_list(rec.get("Address", "")),
            "Fetch Status": fetch_status,
            "Profile Link": rec.get("Profile Link", url),
        })

    df = pd.DataFrame(rows)
    with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="All_Recovered", index=False)
        df[df["Is US Address"] & (df["Fetch Status"] == "OK")].to_excel(
            writer, sheet_name="Clean_US_OK", index=False
        )
        df[df["Fetch Status"] != "OK"].to_excel(
            writer, sheet_name="Retry_502_503", index=False
        )

    print(f"Recovered {len(df)} records -> {out_path}")


if __name__ == "__main__":
    main()