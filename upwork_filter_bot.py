import hashlib
import json
import os
import re
from pathlib import Path
from typing import Any

from google import genai
from google.genai import types

BASE_DIR = Path(__file__).resolve().parent
JOBS_FILE = BASE_DIR / "jobs.json"
FILTERS_FILE = BASE_DIR / "filters.json"
EXAMPLES_FILE = BASE_DIR / "proposal_examples.json"

ALLOWED_SORTS = {
    "posted_newest",
    "posted_oldest",
    "proposals_low",
    "proposals_high",
}

DEFAULT_FILTERS: dict[str, str] = {
    "include_keywords": "Presentation Design",
    "exclude_words": "",
    "min_hourly_rate": "",
    "max_hourly_rate": "",
    "min_budget": "",
    "max_budget": "",
    "min_client_spend": "",
    "client_locations": "",
    "min_connects": "0",
    "max_connects": "50",
    "sort_by": "posted_newest",
}


def make_job_id(job: dict[str, Any], index: int = 0) -> str:
    raw_id = str(job.get("id") or "").strip()
    if raw_id:
        return raw_id
    seed = f"{job.get('title', '')}|{str(job.get('description', ''))[:100]}|{index}"
    return hashlib.md5(seed.encode("utf-8")).hexdigest()[:12]


def parse_float(val: Any) -> float | None:
    if val is None or str(val).strip() == "":
        return None
    cleaned = re.sub(r"[^\d.]", "", str(val))
    if not cleaned or cleaned == ".":
        return None
    try:
        return float(cleaned)
    except ValueError:
        return None


def parse_int(val: Any) -> int | None:
    if val is None or str(val).strip() == "":
        return None
    cleaned = re.sub(r"[^\d]", "", str(val))
    if not cleaned:
        return None
    try:
        return int(cleaned)
    except ValueError:
        return None


def parse_spend_usd(val: Any) -> float:
    if val is None or str(val).strip() == "":
        return 0.0
    s = str(val).strip().lower().replace(",", "").replace("$", "")
    match = re.search(r"(\d+(?:\.\d+)?)\s*([km])?", s)
    if not match:
        return 0.0
    num = float(match.group(1))
    suffix = match.group(2)
    if suffix == "k":
        num *= 1_000.0
    elif suffix == "m":
        num *= 1_000_000.0
    return num


def parse_proposal_count(val: Any) -> int:
    if isinstance(val, (int, float)):
        return int(val)
    if isinstance(val, str):
        nums = [int(n) for n in re.findall(r"\d+", val.replace(",", ""))]
        if nums:
            return nums[0]
    return 0


def parse_posted_minutes(job: dict[str, Any]) -> int:
    if job.get("posted_minutes_ago") is not None:
        parsed = parse_int(job.get("posted_minutes_ago"))
        if parsed is not None:
            return parsed

    label = str(job.get("posted_label") or job.get("posted_ago") or "").lower().strip()
    if not label:
        return 999_999

    if "just now" in label or "moment" in label or "second" in label:
        return 1

    match = re.search(r"(\d+)\s*(minute|min|hour|hr|day|week|month)s?", label)
    if not match:
        return 999_999

    amount = int(match.group(1))
    unit = match.group(2)
    if unit.startswith("min"):
        return amount
    if unit.startswith("hour") or unit == "hr":
        return amount * 60
    if unit.startswith("day"):
        return amount * 60 * 24
    if unit.startswith("week"):
        return amount * 60 * 24 * 7
    if unit.startswith("month"):
        return amount * 60 * 24 * 30
    return 999_999


def load_jobs() -> list[dict[str, Any]]:
    if not JOBS_FILE.exists():
        return []
    try:
        with JOBS_FILE.open("r", encoding="utf-8") as f:
            data = json.load(f)
        items = data if isinstance(data, list) else (data.get("jobs", []) if isinstance(data, dict) else [])
        jobs: list[dict[str, Any]] = []
        changed = False
        for idx, item in enumerate(items):
            if not isinstance(item, dict):
                continue
            job = dict(item)
            if not str(job.get("id") or "").strip():
                job["id"] = make_job_id(job, idx)
                changed = True
            jobs.append(job)
        if changed:
            save_jobs(jobs)
        return jobs
    except (json.JSONDecodeError, OSError):
        return []


def save_jobs(jobs: list[dict[str, Any]]) -> None:
    with JOBS_FILE.open("w", encoding="utf-8") as f:
        json.dump(jobs, f, indent=2, ensure_ascii=False)


def load_filters() -> dict[str, str]:
    merged = dict(DEFAULT_FILTERS)
    if FILTERS_FILE.exists():
        try:
            with FILTERS_FILE.open("r", encoding="utf-8") as f:
                saved = json.load(f)
            if isinstance(saved, dict):
                for key in DEFAULT_FILTERS:
                    if key in saved and saved[key] is not None:
                        merged[key] = str(saved[key])
        except (json.JSONDecodeError, OSError):
            pass
    if merged["sort_by"] not in ALLOWED_SORTS:
        merged["sort_by"] = "posted_newest"
    return merged


def save_filters(filters_data: dict[str, Any]) -> dict[str, str]:
    clean = dict(DEFAULT_FILTERS)
    for key in DEFAULT_FILTERS:
        if key in filters_data and filters_data[key] is not None:
            clean[key] = str(filters_data[key]).strip()
    if clean["sort_by"] not in ALLOWED_SORTS:
        clean["sort_by"] = "posted_newest"
    with FILTERS_FILE.open("w", encoding="utf-8") as f:
        json.dump(clean, f, indent=2, ensure_ascii=False)
    return clean


def filter_and_sort_jobs(jobs: list[dict[str, Any]], cfg: dict[str, str]) -> list[dict[str, Any]]:
    inc_terms = [t.strip().lower() for t in cfg.get("include_keywords", "").split(",") if t.strip()]
    exc_terms = [t.strip().lower() for t in cfg.get("exclude_words", "").split(",") if t.strip()]

    min_rate = parse_float(cfg.get("min_hourly_rate"))
    max_rate = parse_float(cfg.get("max_hourly_rate"))
    min_budget = parse_float(cfg.get("min_budget"))
    max_budget = parse_float(cfg.get("max_budget"))
    min_spend = parse_float(cfg.get("min_client_spend"))

    allowed_locations = {
        loc.strip().lower()
        for loc in cfg.get("client_locations", "").split(",")
        if loc.strip()
    }

    min_connects = parse_int(cfg.get("min_connects"))
    max_connects = parse_int(cfg.get("max_connects"))

    sort_by = cfg.get("sort_by", "posted_newest")
    if sort_by not in ALLOWED_SORTS:
        sort_by = "posted_newest"

    matched: list[dict[str, Any]] = []
    for idx, job in enumerate(jobs):
        title = str(job.get("title") or "")
        desc = str(job.get("description") or "")
        skills = job.get("skills") or []
        skills_text = " ".join(str(s) for s in skills) if isinstance(skills, list) else str(skills)
        haystack = f"{title} {desc} {skills_text}".lower()

        # 1. Include / Exclude keywords
        if inc_terms and not any(term in haystack for term in inc_terms):
            continue
        if exc_terms and any(term in haystack for term in exc_terms):
            continue

        # 2. Mutually Exclusive Compensation Filter (Hourly vs. Fixed Budget)
        hourly_val = parse_float(job.get("hourly_rate"))
        budget_val = parse_float(job.get("budget"))
        is_hourly = hourly_val is not None or "hourly" in str(job.get("job_type", "")).lower()
        is_fixed = budget_val is not None and not is_hourly

        if is_hourly and (min_rate is not None or max_rate is not None):
            if hourly_val is not None:
                if min_rate is not None and hourly_val < min_rate:
                    continue
                if max_rate is not None and hourly_val > max_rate:
                    continue
        elif is_fixed and (min_budget is not None or max_budget is not None):
            if budget_val is not None:
                if min_budget is not None and budget_val < min_budget:
                    continue
                if max_budget is not None and budget_val > max_budget:
                    continue

        # 3. Client spendings filter
        spend_val = parse_spend_usd(job.get("client_spend"))
        if min_spend is not None and spend_val < min_spend:
            continue

        # 4. Client location filter (matches partial or country code if present)
        loc_val = str(job.get("location") or "").strip().lower()
        if allowed_locations and loc_val and loc_val not in ("n/a", "remote", "unknown"):
            if not any(allowed_loc in loc_val or loc_val in allowed_loc for allowed_loc in allowed_locations):
                continue

        # 5. Connects needed range filter
        connects_val = parse_int(job.get("connects"))
        if connects_val is not None:
            if min_connects is not None and connects_val < min_connects:
                continue
            if max_connects is not None and connects_val > max_connects:
                continue

        enriched = dict(job)
        enriched["id"] = make_job_id(job, idx)
        enriched["_posted_mins"] = parse_posted_minutes(job)
        enriched["_proposals_num"] = parse_proposal_count(job.get("proposals"))
        enriched["_spend_num"] = spend_val
        matched.append(enriched)

    # Sorting is strictly limited to Posted Time and Proposal Count
    if sort_by == "posted_newest":
        matched.sort(key=lambda j: j["_posted_mins"], reverse=False)
    elif sort_by == "posted_oldest":
        matched.sort(key=lambda j: j["_posted_mins"], reverse=True)
    elif sort_by == "proposals_low":
        matched.sort(key=lambda j: j["_proposals_num"], reverse=False)
    elif sort_by == "proposals_high":
        matched.sort(key=lambda j: j["_proposals_num"], reverse=True)

    return matched


def parse_bulk_jobs_text(bulk_text: str) -> list[dict[str, Any]]:
    """
    Parses raw copied Upwork search page text or separated job blocks.
    Splits automatically on 'Posted X ago' markers or blank-line separators.
    """
    raw = (bulk_text or "").strip()
    if not raw:
        return []

    # Split either before 'Posted <time> ago' (Upwork page copy-paste) or blank lines
    if re.search(r"Posted\s+\d+\s*(?:minute|min|hour|hr|day|week|month)s?\s+ago", raw, re.IGNORECASE):
        blocks = re.split(
            r"(?=Posted\s+\d+\s*(?:minute|min|hour|hr|day|week|month)s?\s+ago)",
            raw,
            flags=re.IGNORECASE,
        )
    else:
        blocks = re.split(r"\n\s*\n+|\n\s*-{3,}\s*\n", raw)

    noise_lines = {
        "apply now",
        "hiring now",
        "payment verified",
        "payment unverified",
        "save job",
        "dislike",
        "more",
    }

    parsed_jobs: list[dict[str, Any]] = []
    for idx, block in enumerate(blocks):
        block = block.strip()
        if not block or len(block) < 20:
            continue

        lines = [
            line.strip()
            for line in block.splitlines()
            if line.strip() and line.strip().lower() not in noise_lines
        ]
        if not lines:
            continue

        # Posted time
        posted_match = re.search(
            r"Posted\s+(\d+\s*(?:minute|min|hour|hr|day|week|month)s?\s+ago)",
            block,
            re.IGNORECASE,
        )
        posted_label = posted_match.group(1) if posted_match else "just now"
        posted_mins = parse_posted_minutes({"posted_label": posted_label})

        # Pick title: skip metadata lines like 'Posted ...', 'Proposals: ...', 'Fixed price ...'
        title = ""
        desc_lines: list[str] = []
        for line in lines:
            low = line.lower()
            if (
                low.startswith("posted ")
                or low.startswith("proposals:")
                or low.startswith("fixed price")
                or low.startswith("fixed-price")
                or low.startswith("hourly")
                or low.startswith("est. budget")
                or low.startswith("est. time")
                or "payment verified" in low
                or "out of 5" in low
            ):
                continue
            if not title:
                title = re.sub(r"^Job Title:\s*", "", line, flags=re.IGNORECASE)[:160]
            else:
                desc_lines.append(line)

        if not title:
            continue

        description = " ".join(desc_lines) if desc_lines else title

        # Hourly rate ($25/hr or Hourly: $15.00 - $30.00)
        hourly_rate = None
        hourly_match = re.search(
            r"(?:Hourly\s*:\s*\$\s*(\d+(?:\.\d+)?))|(?:\$\s*(\d+(?:\.\d+)?)\s*/\s*hr)",
            block,
            re.IGNORECASE,
        )
        if hourly_match:
            hourly_rate = parse_float(hourly_match.group(1) or hourly_match.group(2))

        # Fixed budget (Est. budget: $40.00 or Budget: $250)
        budget = None
        if hourly_rate is None:
            budget_match = re.search(
                r"(?:Est\.\s*budget|Budget|Fixed(?:-|\s)price)[^\d$]*\$\s*(\d+(?:,\d{3})*(?:\.\d+)?)",
                block,
                re.IGNORECASE,
            )
            if budget_match:
                budget = parse_float(budget_match.group(1))

        # Client spend ($400+ spent, $10K+ spent, $0 spent)
        spend_match = re.search(
            r"\$\s*([\d,]+(?:\.\d+)?\s*[km]?\+?)\s*(?:spent|total spent)",
            block,
            re.IGNORECASE,
        )
        client_spend = parse_spend_usd(spend_match.group(1)) if spend_match else 0.0

        # Proposals (Proposals: 15 to 20 or Proposals: 8)
        prop_match = re.search(
            r"Proposals?\s*[:\-]?\s*(\d+(?:\s*(?:to|-)\s*\d+)?)",
            block,
            re.IGNORECASE,
        )
        proposals = prop_match.group(1) if prop_match else "0"

        # Location (looks for 'Location: X' or Upwork 3-letter country code after '$X spent')
        loc_match = re.search(r"(?:Location|Client location)\s*[:\-]?\s*([A-Za-z ,]+)", block, re.IGNORECASE)
        if not loc_match:
            loc_match = re.search(r"spent\s+([A-Z]{3}|United States|United Kingdom|India|Canada|Australia)\b", block)
        location = loc_match.group(1).strip() if loc_match else "Unknown"

        # Connects
        conn_match = re.search(r"(\d+)\s*connects?", block, re.IGNORECASE)
        connects = int(conn_match.group(1)) if conn_match else 8

        job_type = "hourly" if (hourly_rate is not None or re.search(r"\bhourly\b", block, re.IGNORECASE)) else "fixed"
        job_id = hashlib.md5(f"{title}|{description[:80]}".encode("utf-8")).hexdigest()[:12]

        parsed_jobs.append(
            {
                "id": job_id,
                "title": title,
                "description": description,
                "job_type": job_type,
                "budget": budget,
                "hourly_rate": hourly_rate,
                "client_spend": client_spend,
                "proposals": proposals,
                "location": location,
                "connects": connects,
                "posted_minutes_ago": posted_mins,
                "posted_label": posted_label,
                "skills": ["Presentation Design"],
            }
        )

    return parsed_jobs


def append_bulk_jobs(bulk_text: str) -> int:
    new_jobs = parse_bulk_jobs_text(bulk_text)
    if not new_jobs:
        return 0
    existing = load_jobs()
    existing_ids = {str(j.get("id")) for j in existing}
    added = 0
    for job in new_jobs:
        if str(job.get("id")) not in existing_ids:
            existing.append(job)
            existing_ids.add(str(job.get("id")))
            added += 1
    save_jobs(existing)
    return added


def load_proposal_examples() -> str:
    if not EXAMPLES_FILE.exists():
        return ""
    try:
        with EXAMPLES_FILE.open("r", encoding="utf-8") as f:
            data = json.load(f)
        return json.dumps(data, indent=2, ensure_ascii=False)[:3000]
    except (json.JSONDecodeError, OSError):
        return ""


def generate_proposal_with_gemini(job: dict[str, Any]) -> str:
    api_key = (os.environ.get("GEMINI_API_KEY") or "").strip()
    if not api_key:
        raise RuntimeError(
            'GEMINI_API_KEY is not set. Run: $env:GEMINI_API_KEY="your_key" in PowerShell and restart app.py.'
        )

    examples_context = load_proposal_examples()
    job_summary = (
        f"Title: {job.get('title', 'N/A')}\n"
        f"Location: {job.get('location', 'N/A')}\n"
        f"Budget: {job.get('budget', 'N/A')}\n"
        f"Hourly Rate: {job.get('hourly_rate', 'N/A')}\n"
        f"Client Spend: {job.get('client_spend', 'N/A')}\n"
        f"Proposals: {job.get('proposals', 'N/A')}\n"
        f"Description: {job.get('description', '')}"
    )

    prompt = (
        "Write a concise, high-converting Upwork proposal for this job.\n"
        "Focus on clear structure, slide clarity, visual hierarchy, and fast turnaround.\n"
        "Include a brief 2-bullet approach and a clear call to action.\n\n"
        f"Job Details:\n{job_summary}\n"
    )
    if examples_context:
        prompt += f"\nReference Style Examples:\n{examples_context}\n"

    client = genai.Client(api_key=api_key)
    response = client.models.generate_content(
        model="gemini-3.5-flash-lite",
        contents=prompt,
        config=types.GenerateContentConfig(
            system_instruction="You are an experienced presentation design freelancer writing tailored Upwork proposals.",
            temperature=0.5,
        ),
    )
    return (response.text or "").strip()