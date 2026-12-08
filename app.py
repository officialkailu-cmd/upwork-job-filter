import hashlib
import json
import os
import re
from pathlib import Path
from typing import Any

from flask import Flask, redirect, render_template_string, request, send_file, url_for

try:
    import openpyxl
except ImportError:
    openpyxl = None

try:
    from google import genai
    from google.genai import types
except ImportError:
    genai = None
    types = None

app = Flask(__name__)

BASE_DIR = Path(__file__).resolve().parent
EXCEL_FILE = BASE_DIR / "upwork_jobs.xlsx"
JOBS_JSON_FILE = BASE_DIR / "jobs.json"
FILTERS_FILE = BASE_DIR / "filters.json"
EXAMPLES_FILE = BASE_DIR / "proposal_examples.json"
BATCH_FILE = BASE_DIR / "latest_batch.json"

EXCEL_HEADERS = [
    "id",
    "title",
    "description",
    "job_type",
    "budget",
    "hourly_rate",
    "client_spend",
    "proposals",
    "location",
    "connects",
    "posted_minutes_ago",
    "posted_label",
    "skills",
    "accepted",
    "prospect_score",
    "prospect_tier",
    "prospect_reason",
    "proposal_draft",
]

ALLOWED_SORTS = {
    "posted_newest",
    "posted_oldest",
    "proposals_low",
    "proposals_high",
}

ALLOWED_TABS = {"all", "high_prospect", "low_prospect"}

EMPTY_FILTERS: dict[str, str] = {
    "include_keywords": "",
    "exclude_words": "",
    "min_hourly_rate": "",
    "max_hourly_rate": "",
    "min_budget": "",
    "max_budget": "",
    "min_client_spend": "",
    "client_locations": "",
    "min_connects": "",
    "max_connects": "",
    "sort_by": "posted_newest",
}


def _stringify_value(val: Any) -> str:
    if val is None:
        return ""
    if isinstance(val, list):
        return ", ".join(str(x).strip() for x in val if str(x).strip())
    return str(val).strip()


def _parse_float(val: Any) -> float | None:
    if val is None or str(val).strip() == "":
        return None
    cleaned = re.sub(r"[^\d.]", "", str(val))
    if not cleaned or cleaned == ".":
        return None
    try:
        return float(cleaned)
    except ValueError:
        return None


def _parse_int(val: Any) -> int | None:
    if val is None or str(val).strip() == "":
        return None
    cleaned = re.sub(r"[^\d]", "", str(val))
    if not cleaned:
        return None
    try:
        return int(float(cleaned))
    except ValueError:
        return None


def _parse_bool(val: Any) -> bool:
    if isinstance(val, bool):
        return val
    if isinstance(val, (int, float)):
        return bool(val)
    if isinstance(val, str):
        return val.strip().lower() in {"true", "yes", "1", "accepted"}
    return False


def _parse_spend_usd(val: Any) -> float:
    if val is None or str(val).strip() == "":
        return 0.0
    s = str(val).strip().lower().replace(",", "").replace("$", "")
    match = re.search(r"(\d+(?:\.\d+)?)\s*([km])?", s)
    if not match:
        return 0.0
    amount = float(match.group(1))
    suffix = match.group(2)
    if suffix == "k":
        amount *= 1_000.0
    elif suffix == "m":
        amount *= 1_000_000.0
    return amount


def _parse_proposal_count(val: Any) -> int:
    if isinstance(val, (int, float)):
        return int(val)
    if isinstance(val, str):
        nums = [int(n) for n in re.findall(r"\d+", val.replace(",", ""))]
        if nums:
            return nums[0]
    return 0


def _parse_posted_minutes(job: dict[str, Any]) -> int:
    if job.get("posted_minutes_ago") is not None and str(job.get("posted_minutes_ago")).strip() != "":
        parsed = _parse_int(job.get("posted_minutes_ago"))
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

    qty = int(match.group(1))
    unit = match.group(2)
    if unit.startswith("min"):
        return qty
    if unit.startswith("hour") or unit == "hr":
        return qty * 60
    if unit.startswith("day"):
        return qty * 60 * 24
    if unit.startswith("week"):
        return qty * 60 * 24 * 7
    if unit.startswith("month"):
        return qty * 60 * 24 * 30
    return 999_999


def _make_job_id(job: dict[str, Any], index: int = 0) -> str:
    existing = str(job.get("id") or "").strip()
    if existing:
        return existing
    norm_title = re.sub(r"\s+", " ", str(job.get("title") or "").strip().lower())
    norm_desc = re.sub(r"\s+", " ", str(job.get("description") or "").strip().lower())[:140]
    seed = f"{norm_title}|{norm_desc}"
    if not seed.strip("|"):
        seed = f"job-{index}"
    return hashlib.md5(seed.encode("utf-8")).hexdigest()[:12]


def _normalize_job_record(raw: dict[str, Any], idx: int = 0) -> dict[str, Any]:
    skills_raw = raw.get("skills")
    if isinstance(skills_raw, list):
        skills_list = [str(s).strip() for s in skills_raw if str(s).strip()]
    elif isinstance(skills_raw, str) and skills_raw.strip():
        skills_list = [s.strip() for s in skills_raw.split(",") if s.strip()]
    else:
        skills_list = []

    hourly_val = _parse_float(raw.get("hourly_rate"))
    budget_val = _parse_float(raw.get("budget"))
    job_type = str(raw.get("job_type") or "").strip().lower()
    if job_type not in {"hourly", "fixed"}:
        job_type = "hourly" if hourly_val is not None else "fixed"

    posted_label = str(raw.get("posted_label") or raw.get("posted_ago") or "").strip() or "just now"
    posted_mins = _parse_posted_minutes({**raw, "posted_label": posted_label})

    return {
        "id": _make_job_id(raw, idx),
        "title": str(raw.get("title") or "").strip(),
        "description": str(raw.get("description") or "").strip(),
        "job_type": job_type,
        "budget": budget_val,
        "hourly_rate": hourly_val,
        "client_spend": _parse_spend_usd(raw.get("client_spend")),
        "proposals": str(raw.get("proposals") if raw.get("proposals") is not None else "0").strip(),
        "location": str(raw.get("location") or "Unknown").strip() or "Unknown",
        "connects": _parse_int(raw.get("connects")),
        "posted_minutes_ago": posted_mins,
        "posted_label": posted_label,
        "skills": skills_list,
        "accepted": _parse_bool(raw.get("accepted")),
        "prospect_score": _parse_int(raw.get("prospect_score")),
        "prospect_tier": str(raw.get("prospect_tier") or "").strip().lower(),
        "prospect_reason": str(raw.get("prospect_reason") or "").strip(),
        "proposal_draft": str(raw.get("proposal_draft") or "").strip(),
    }


def _read_legacy_json_jobs() -> list[dict[str, Any]]:
    if not JOBS_JSON_FILE.exists():
        return []
    try:
        with JOBS_JSON_FILE.open("r", encoding="utf-8") as f:
            data = json.load(f)
        items = data if isinstance(data, list) else (data.get("jobs", []) if isinstance(data, dict) else [])
        return [_normalize_job_record(item, i) for i, item in enumerate(items) if isinstance(item, dict)]
    except (json.JSONDecodeError, OSError):
        return []


def load_jobs() -> list[dict[str, Any]]:
    if openpyxl is None:
        return _read_legacy_json_jobs()

    if not EXCEL_FILE.exists():
        save_jobs([])
        return []

    try:
        wb = openpyxl.load_workbook(EXCEL_FILE)
        ws = wb.active
        rows = list(ws.iter_rows(values_only=True))
        if not rows:
            return []

        headers = [str(h or "").strip() for h in rows[0]]
        jobs: list[dict[str, Any]] = []
        for idx, row in enumerate(rows[1:]):
            if not row or all(cell is None or str(cell).strip() == "" for cell in row):
                continue
            item: dict[str, Any] = {}
            for col_i, header in enumerate(headers):
                if header and col_i < len(row):
                    item[header] = row[col_i]
            jobs.append(_normalize_job_record(item, idx))
        return jobs
    except Exception:
        return []


def save_jobs(jobs: list[dict[str, Any]]) -> None:
    normalized = [_normalize_job_record(j, i) for i, j in enumerate(jobs)]
    if openpyxl is None:
        with JOBS_JSON_FILE.open("w", encoding="utf-8") as f:
            json.dump(normalized, f, indent=2, ensure_ascii=False)
        return

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Jobs"
    ws.append(EXCEL_HEADERS)

    for job in normalized:
        row_values = [
            job.get("id", ""),
            job.get("title", ""),
            job.get("description", ""),
            job.get("job_type", ""),
            job.get("budget") if job.get("budget") is not None else "",
            job.get("hourly_rate") if job.get("hourly_rate") is not None else "",
            job.get("client_spend", 0.0),
            job.get("proposals", "0"),
            job.get("location", "Unknown"),
            job.get("connects") if job.get("connects") is not None else "",
            job.get("posted_minutes_ago", 999999),
            job.get("posted_label", "just now"),
            ", ".join(job.get("skills") or []),
            "TRUE" if job.get("accepted") else "FALSE",
            job.get("prospect_score") if job.get("prospect_score") is not None else "",
            job.get("prospect_tier", ""),
            job.get("prospect_reason", ""),
            job.get("proposal_draft", ""),
        ]
        ws.append(row_values)

    wb.save(EXCEL_FILE)


def load_batch_ids() -> list[str] | None:
    """Returns list of job IDs from the most recent bulk paste, or None if no batch has been set."""
    if not BATCH_FILE.exists():
        return None
    try:
        with BATCH_FILE.open("r", encoding="utf-8") as f:
            data = json.load(f)
        if isinstance(data, dict) and isinstance(data.get("job_ids"), list):
            return [str(x).strip() for x in data["job_ids"] if str(x).strip()]
    except (json.JSONDecodeError, OSError):
        pass
    return None


def save_batch_ids(job_ids: list[str]) -> None:
    with BATCH_FILE.open("w", encoding="utf-8") as f:
        json.dump({"job_ids": list(dict.fromkeys(str(x).strip() for x in job_ids if str(x).strip()))}, f, indent=2)


def get_active_batch_jobs(all_jobs: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Returns only the jobs from the most recent bulk paste so prior pastes do not re-appear."""
    batch_ids = load_batch_ids()
    if batch_ids is None:
        return []
    id_set = set(batch_ids)
    by_id = {str(j.get("id")): j for j in all_jobs}
    return [by_id[jid] for jid in batch_ids if jid in id_set and jid in by_id]


def load_filters() -> dict[str, str]:
    cfg = dict(EMPTY_FILTERS)
    if FILTERS_FILE.exists():
        try:
            with FILTERS_FILE.open("r", encoding="utf-8") as f:
                saved = json.load(f)
            if isinstance(saved, dict):
                key_map = {
                    "include_keywords": "include_keywords",
                    "exclude_words": "exclude_words",
                    "min_hourly_rate": "min_hourly_rate",
                    "hourly_min": "min_hourly_rate",
                    "max_hourly_rate": "max_hourly_rate",
                    "hourly_max": "max_hourly_rate",
                    "min_budget": "min_budget",
                    "fixed_min": "min_budget",
                    "max_budget": "max_budget",
                    "fixed_max": "max_budget",
                    "min_client_spend": "min_client_spend",
                    "client_locations": "client_locations",
                    "min_connects": "min_connects",
                    "connects_min": "min_connects",
                    "max_connects": "max_connects",
                    "connects_max": "max_connects",
                    "sort_by": "sort_by",
                }
                for src_key, target_key in key_map.items():
                    if src_key in saved and saved[src_key] is not None:
                        cfg[target_key] = _stringify_value(saved[src_key])
        except (json.JSONDecodeError, OSError):
            pass

    if cfg["sort_by"] not in ALLOWED_SORTS:
        cfg["sort_by"] = "posted_newest"
    return cfg


def save_filters(form_data: dict[str, Any]) -> dict[str, str]:
    cfg = dict(EMPTY_FILTERS)
    for key in EMPTY_FILTERS:
        if key in form_data and form_data[key] is not None:
            cfg[key] = _stringify_value(form_data[key])
    if cfg["sort_by"] not in ALLOWED_SORTS:
        cfg["sort_by"] = "posted_newest"

    with FILTERS_FILE.open("w", encoding="utf-8") as f:
        json.dump(cfg, f, indent=2, ensure_ascii=False)
    return cfg


def filter_and_sort_jobs(jobs: list[dict[str, Any]], cfg: dict[str, str]) -> list[dict[str, Any]]:
    inc_terms = [t.strip().lower() for t in cfg.get("include_keywords", "").split(",") if t.strip()]
    exc_terms = [t.strip().lower() for t in cfg.get("exclude_words", "").split(",") if t.strip()]

    min_rate = _parse_float(cfg.get("min_hourly_rate"))
    max_rate = _parse_float(cfg.get("max_hourly_rate"))
    min_budget = _parse_float(cfg.get("min_budget"))
    max_budget = _parse_float(cfg.get("max_budget"))
    min_spend = _parse_float(cfg.get("min_client_spend"))

    allowed_locations = {
        loc.strip().lower()
        for loc in cfg.get("client_locations", "").split(",")
        if loc.strip()
    }

    min_connects = _parse_int(cfg.get("min_connects"))
    max_connects = _parse_int(cfg.get("max_connects"))

    sort_by = cfg.get("sort_by", "posted_newest")
    if sort_by not in ALLOWED_SORTS:
        sort_by = "posted_newest"

    matched: list[dict[str, Any]] = []
    for idx, job in enumerate(jobs):
        norm = _normalize_job_record(job, idx)
        title = norm["title"]
        desc = norm["description"]
        skills_text = " ".join(norm["skills"])
        haystack = f"{title} {desc} {skills_text}".lower()

        if inc_terms and not any(term in haystack for term in inc_terms):
            continue
        if exc_terms and any(term in haystack for term in exc_terms):
            continue

        hourly_val = norm["hourly_rate"]
        budget_val = norm["budget"]
        is_hourly = hourly_val is not None or norm["job_type"] == "hourly"
        is_fixed = budget_val is not None and not is_hourly

        if is_hourly:
            if min_rate is not None or max_rate is not None:
                if hourly_val is None:
                    continue
                if min_rate is not None and hourly_val < min_rate:
                    continue
                if max_rate is not None and hourly_val > max_rate:
                    continue
        elif is_fixed:
            if min_budget is not None or max_budget is not None:
                if budget_val is None:
                    continue
                if min_budget is not None and budget_val < min_budget:
                    continue
                if max_budget is not None and budget_val > max_budget:
                    continue

        spend_val = norm["client_spend"]
        if min_spend is not None and spend_val < min_spend:
            continue

        loc_val = norm["location"].strip().lower()
        if allowed_locations:
            if not loc_val or loc_val in ("n/a", "remote", "unknown"):
                continue
            if not any(loc in loc_val or loc_val in loc for loc in allowed_locations):
                continue

        connects_val = norm["connects"]
        if min_connects is not None or max_connects is not None:
            if connects_val is None:
                continue
            if min_connects is not None and connects_val < min_connects:
                continue
            if max_connects is not None and connects_val > max_connects:
                continue

        enriched = dict(norm)
        enriched["_posted_mins"] = _parse_posted_minutes(norm)
        enriched["_proposals_num"] = _parse_proposal_count(norm.get("proposals"))
        enriched["_spend_num"] = spend_val
        matched.append(enriched)

    if sort_by == "posted_newest":
        matched.sort(key=lambda j: j["_posted_mins"], reverse=False)
    elif sort_by == "posted_oldest":
        matched.sort(key=lambda j: j["_posted_mins"], reverse=True)
    elif sort_by == "proposals_low":
        matched.sort(key=lambda j: j["_proposals_num"], reverse=False)
    elif sort_by == "proposals_high":
        matched.sort(key=lambda j: j["_proposals_num"], reverse=True)

    return matched


def _split_pasted_job_blocks(raw: str) -> list[str]:
    text = raw.replace("\r\n", "\n").strip()
    if not text:
        return []

    header_pattern = re.compile(
        r"(?m)^(?:Featured\s+)?Posted\s+\d+\s*(?:minute|min|hour|hr|day|week|month)s?\s+ago\b",
        re.IGNORECASE,
    )
    matches = list(header_pattern.finditer(text))
    if len(matches) >= 2:
        blocks: list[str] = []
        for i, m in enumerate(matches):
            start = m.start()
            end = matches[i + 1].start() if i + 1 < len(matches) else len(text)
            chunk = text[start:end].strip()
            if len(chunk) >= 25:
                blocks.append(chunk)
        if blocks:
            return blocks

    return [b.strip() for b in re.split(r"\n\s*\n+|\n\s*[-=]{3,}\s*\n", text) if len(b.strip()) >= 25]


def parse_bulk_jobs_text(bulk_text: str) -> list[dict[str, Any]]:
    blocks = _split_pasted_job_blocks(bulk_text or "")
    if not blocks:
        return []

    noise_lines = {
        "apply now",
        "hiring now",
        "payment verified",
        "payment unverified",
        "save job",
        "dislike",
        "more",
        "less",
    }

    parsed_jobs: list[dict[str, Any]] = []
    for block in blocks:
        lines = [
            line.strip()
            for line in block.splitlines()
            if line.strip() and line.strip().lower() not in noise_lines
        ]
        if not lines:
            continue

        posted_match = re.search(
            r"Posted\s+(\d+\s*(?:minute|min|hour|hr|day|week|month)s?\s+ago)",
            block,
            re.IGNORECASE,
        )
        posted_label = posted_match.group(1) if posted_match else "just now"
        posted_mins = _parse_posted_minutes({"posted_label": posted_label})

        title = ""
        desc_lines: list[str] = []
        for line in lines:
            low = line.lower()
            if (
                low.startswith("posted ")
                or low.startswith("featured posted ")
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
            title = lines[0][:160]

        description = " ".join(desc_lines) if desc_lines else title

        hourly_rate = None
        hourly_match = re.search(
            r"(?:Hourly\s*:\s*\$\s*(\d+(?:\.\d+)?))|(?:\$\s*(\d+(?:\.\d+)?)\s*/\s*hr)",
            block,
            re.IGNORECASE,
        )
        if hourly_match:
            hourly_rate = _parse_float(hourly_match.group(1) or hourly_match.group(2))

        budget = None
        if hourly_rate is None:
            budget_match = re.search(
                r"(?:Est\.\s*budget|Budget|Fixed(?:-|\s)price)[^\d$]*\$\s*(\d+(?:,\d{3})*(?:\.\d+)?)",
                block,
                re.IGNORECASE,
            )
            if budget_match:
                budget = _parse_float(budget_match.group(1))

        spend_match = re.search(
            r"\$\s*([\d,]+(?:\.\d+)?\s*[km]?\+?)\s*(?:spent|total spent)",
            block,
            re.IGNORECASE,
        )
        client_spend = _parse_spend_usd(spend_match.group(1)) if spend_match else 0.0

        prop_match = re.search(
            r"Proposals?\s*[:\-]?\s*(\d+(?:\s*(?:to|-)\s*\d+)?)",
            block,
            re.IGNORECASE,
        )
        proposals = prop_match.group(1) if prop_match else "0"

        loc_match = re.search(r"(?:Location|Client location)\s*[:\-]?\s*([A-Za-z ,]+)", block, re.IGNORECASE)
        if not loc_match:
            loc_match = re.search(r"spent\s+([A-Z]{3}|United States|United Kingdom|India|Canada|Australia)\b", block)
        location = loc_match.group(1).strip() if loc_match else "Unknown"

        conn_match = re.search(r"(\d+)\s*connects?", block, re.IGNORECASE)
        connects = int(conn_match.group(1)) if conn_match else None

        job_type = "hourly" if (hourly_rate is not None or re.search(r"\bhourly\b", block, re.IGNORECASE)) else "fixed"
        candidate = {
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
            "skills": [],
            "accepted": False,
        }
        candidate["id"] = _make_job_id(candidate, len(parsed_jobs))
        parsed_jobs.append(candidate)

    unique_batch: list[dict[str, Any]] = []
    seen_ids: set[str] = set()
    for item in parsed_jobs:
        jid = str(item["id"])
        if jid not in seen_ids:
            seen_ids.add(jid)
            unique_batch.append(item)

    return unique_batch


def replace_active_batch_jobs(bulk_text: str) -> tuple[int, list[str]]:
    """
    Parses the newly pasted jobs, merges unique records into upwork_jobs.xlsx for history,
    and sets latest_batch.json to ONLY this pasted batch so previous jobs do not re-display.
    """
    parsed_jobs = parse_bulk_jobs_text(bulk_text)
    if not parsed_jobs:
        save_batch_ids([])
        return (0, [])

    existing = load_jobs()
    existing_by_id = {str(j.get("id")): dict(j) for j in existing}
    batch_ids: list[str] = []

    for idx, job in enumerate(parsed_jobs):
        norm = _normalize_job_record(job, idx)
        jid = str(norm["id"])
        batch_ids.append(jid)
        if jid not in existing_by_id:
            existing_by_id[jid] = norm

    save_jobs(list(existing_by_id.values()))
    save_batch_ids(batch_ids)
    return (len(batch_ids), batch_ids)


def _heuristic_prospect_score(job: dict[str, Any], accepted_jobs: list[dict[str, Any]]) -> tuple[int, str]:
    score = 50
    reasons: list[str] = []

    spend = _parse_spend_usd(job.get("client_spend"))
    props = _parse_proposal_count(job.get("proposals"))
    title_desc = f"{job.get('title', '')} {job.get('description', '')}".lower()

    if spend >= 1000:
        score += 15
        reasons.append("Strong client spend")
    elif spend >= 100:
        score += 8
        reasons.append("Verified client spend")
    else:
        score -= 10
        reasons.append("Low/unverified client spend")

    if props <= 10:
        score += 12
        reasons.append("Low competition")
    elif props >= 50:
        score -= 12
        reasons.append("High proposal count")

    if accepted_jobs:
        accepted_tokens: set[str] = set()
        for acc in accepted_jobs:
            words = re.findall(r"[a-zA-Z]{4,}", f"{acc.get('title', '')} {acc.get('description', '')}".lower())
            accepted_tokens.update(words)
        job_words = set(re.findall(r"[a-zA-Z]{4,}", title_desc))
        overlap = len(accepted_tokens.intersection(job_words))
        if overlap >= 5:
            score += 20
            reasons.append("Matches accepted job keywords")
        elif overlap >= 2:
            score += 10
            reasons.append("Partial match with accepted jobs")
        else:
            score -= 10
            reasons.append("Weak overlap with accepted jobs")

    score = max(0, min(100, score))
    tier = "high_prospect" if score >= 60 else "low_prospect"
    reason_text = "; ".join(reasons) if reasons else "Standard fit evaluation"
    return score, f"{tier}|{reason_text}"


def score_jobs_with_gemini(
    all_jobs: list[dict[str, Any]],
    target_ids: set[str] | None = None,
) -> tuple[list[dict[str, Any]], str]:
    accepted_jobs = [j for j in all_jobs if _parse_bool(j.get("accepted"))]
    candidates = (
        [j for j in all_jobs if str(j.get("id")) in target_ids]
        if target_ids is not None
        else all_jobs
    )
    api_key = (os.environ.get("GEMINI_API_KEY") or "").strip()

    if api_key and genai is not None and types is not None and candidates:
        try:
            accepted_summaries = [
                {
                    "title": j.get("title", ""),
                    "job_type": j.get("job_type", ""),
                    "budget": j.get("budget"),
                    "hourly_rate": j.get("hourly_rate"),
                    "client_spend": j.get("client_spend"),
                    "location": j.get("location", ""),
                    "connects": j.get("connects"),
                    "description": str(j.get("description", ""))[:260],
                }
                for j in accepted_jobs[:15]
            ]

            candidate_summaries = [
                {
                    "id": j.get("id", ""),
                    "title": j.get("title", ""),
                    "job_type": j.get("job_type", ""),
                    "budget": j.get("budget"),
                    "hourly_rate": j.get("hourly_rate"),
                    "client_spend": j.get("client_spend"),
                    "proposals": j.get("proposals", "0"),
                    "location": j.get("location", ""),
                    "connects": j.get("connects"),
                    "posted_label": j.get("posted_label", ""),
                    "description": str(j.get("description", ""))[:260],
                }
                for j in candidates[:60]
            ]

            prompt = (
                "Analyze the user's ACCEPTED jobs to learn what makes a job a strong fit (topics, keywords, budgets/rates, "
                "client spend, locations, connects). Then score each candidate job from 0 to 100 for prospect fit.\n"
                "Classify score >= 60 as 'high_prospect' and score < 60 as 'low_prospect'.\n"
                "Return ONLY a valid JSON array of objects with keys: id, score, tier, reason.\n\n"
                f"Accepted Jobs ({len(accepted_summaries)}):\n{json.dumps(accepted_summaries, ensure_ascii=False)}\n\n"
                f"Candidate Jobs:\n{json.dumps(candidate_summaries, ensure_ascii=False)}"
            )

            client = genai.Client(api_key=api_key)
            response = client.models.generate_content(
                model="gemini-3.5-flash-lite",
                contents=prompt,
                config=types.GenerateContentConfig(
                    system_instruction="You are a job-matching analyst. Respond strictly with a JSON array.",
                    temperature=0.2,
                ),
            )
            raw_text = (response.text or "").strip()
            json_match = re.search(r"\[[\s\S]*\]", raw_text)
            if json_match:
                scored_items = json.loads(json_match.group(0))
                score_map: dict[str, dict[str, Any]] = {}
                for entry in scored_items:
                    if isinstance(entry, dict) and entry.get("id"):
                        jid = str(entry["id"]).strip()
                        sc = max(0, min(100, _parse_int(entry.get("score")) or 50))
                        tier = str(entry.get("tier") or "").strip().lower()
                        if tier not in {"high_prospect", "low_prospect"}:
                            tier = "high_prospect" if sc >= 60 else "low_prospect"
                        reason = str(entry.get("reason") or "Evaluated by Gemini").strip()
                        score_map[jid] = {"score": sc, "tier": tier, "reason": reason}

                updated: list[dict[str, Any]] = []
                for job in all_jobs:
                    item = dict(job)
                    jid = str(item.get("id"))
                    if jid in score_map:
                        item["prospect_score"] = score_map[jid]["score"]
                        item["prospect_tier"] = score_map[jid]["tier"]
                        item["prospect_reason"] = score_map[jid]["reason"]
                    elif target_ids is None or jid in target_ids:
                        sc, packed = _heuristic_prospect_score(item, accepted_jobs)
                        tier, reason = packed.split("|", 1)
                        item["prospect_score"] = sc
                        item["prospect_tier"] = tier
                        item["prospect_reason"] = reason
                    updated.append(item)

                save_jobs(updated)
                return updated, f"Gemini scored {len(score_map)} job(s) using {len(accepted_jobs)} accepted reference job(s)."
        except Exception as exc:
            fallback_msg = f"Gemini scoring fallback used ({exc})."
        else:
            fallback_msg = "Gemini returned non-JSON format; heuristic scoring applied."
    else:
        fallback_msg = "Heuristic prospect scoring applied (set GEMINI_API_KEY for AI scoring)."

    updated_fallback: list[dict[str, Any]] = []
    for job in all_jobs:
        item = dict(job)
        jid = str(item.get("id"))
        if target_ids is None or jid in target_ids:
            sc, packed = _heuristic_prospect_score(item, accepted_jobs)
            tier, reason = packed.split("|", 1)
            item["prospect_score"] = sc
            item["prospect_tier"] = tier
            item["prospect_reason"] = reason
        updated_fallback.append(item)
    save_jobs(updated_fallback)
    return updated_fallback, fallback_msg


def _load_proposal_examples() -> str:
    if not EXAMPLES_FILE.exists():
        return ""
    try:
        with EXAMPLES_FILE.open("r", encoding="utf-8") as f:
            data = json.load(f)
        return json.dumps(data, indent=2, ensure_ascii=False)[:3000]
    except (json.JSONDecodeError, OSError):
        return ""


def generate_proposal_text(job: dict[str, Any]) -> str:
    api_key = (os.environ.get("GEMINI_API_KEY") or "").strip()
    if not api_key:
        raise RuntimeError(
            "GEMINI_API_KEY is not set. Configure GEMINI_API_KEY in your environment variables."
        )
    if genai is None or types is None:
        raise RuntimeError("google-genai is not installed. Run: pip install --upgrade google-genai")

    examples_text = _load_proposal_examples()
    job_details = (
        f"Title: {job.get('title', 'N/A')}\n"
        f"Location: {job.get('location', 'N/A')}\n"
        f"Fixed Budget: {job.get('budget', 'N/A')}\n"
        f"Hourly Rate: {job.get('hourly_rate', 'N/A')}\n"
        f"Client Spend: {job.get('client_spend', 'N/A')}\n"
        f"Proposals: {job.get('proposals', 'N/A')}\n"
        f"Description: {job.get('description', '')}"
    )

    prompt = (
        "Write a concise, tailored Upwork proposal for this job.\n"
        "Focus on structure, visual clarity, and practical deliverables.\n"
        "Include 2 short bullet points on approach and a clear call to action.\n\n"
        f"Job Details:\n{job_details}\n"
    )
    if examples_text:
        prompt += f"\nReference Examples:\n{examples_text}\n"

    client = genai.Client(api_key=api_key)
    response = client.models.generate_content(
        model="gemini-3.5-flash-lite",
        contents=prompt,
        config=types.GenerateContentConfig(
            system_instruction="You are a skilled presentation and visual designer writing clear, concise Upwork proposals.",
            temperature=0.5,
        ),
    )
    return (response.text or "").strip()


FEED_TEMPLATE = """
<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8" />
  <title>Upwork Team Job Filter &amp; Gemini Proposal Studio</title>
  <style>
    body { font-family: Arial, sans-serif; margin: 24px; background: #0b1120; color: #e2e8f0; }
    .header { max-width: 1360px; margin: 0 auto 20px auto; display: flex; justify-content: space-between; align-items: center; gap: 12px; flex-wrap: wrap; }
    .badge { background: #14532d; color: #86efac; font-size: 12px; padding: 4px 10px; border-radius: 999px; margin-left: 10px; }
    .nav-actions { display: flex; gap: 10px; align-items: center; flex-wrap: wrap; }
    .btn-nav {
      background: #1e293b; color: #f8fafc; border: 1px solid #334155; padding: 8px 14px;
      border-radius: 8px; text-decoration: none; font-weight: 600; font-size: 13px; cursor: pointer;
    }
    .btn-nav:hover { background: #334155; }
    .layout { display: grid; grid-template-columns: 340px 1fr; gap: 24px; max-width: 1360px; margin: 0 auto; align-items: start; }
    .panel { background: #111827; border: 1px solid #1f2937; border-radius: 12px; padding: 16px; margin-bottom: 16px; }
    h3, h4 { margin-top: 0; color: #f8fafc; }
    .field { margin-bottom: 12px; }
    .field label { display: block; font-size: 12px; font-weight: 600; color: #cbd5e1; margin-bottom: 4px; }
    .range-row { display: flex; gap: 8px; align-items: center; }
    input, select, textarea {
      width: 100%; padding: 8px 10px; border: 1px solid #374151;
      background: #0b1120; color: #f8fafc; border-radius: 8px; box-sizing: border-box; font-size: 13px;
    }
    textarea { min-height: 110px; resize: vertical; }
    .btn-green {
      background: #16a34a; color: #fff; border: none; padding: 10px 14px;
      border-radius: 8px; cursor: pointer; font-weight: 600; width: 100%;
    }
    .btn-blue {
      background: #2563eb; color: #fff; border: none; padding: 8px 14px;
      border-radius: 8px; cursor: pointer; font-weight: 600; font-size: 13px;
    }
    .btn-accept {
      background: #0d9488; color: #fff; border: none; padding: 8px 12px;
      border-radius: 8px; cursor: pointer; font-weight: 600; font-size: 13px;
    }
    .btn-accepted {
      background: #15803d; color: #dcfce7; border: 1px solid #4ade80; padding: 8px 12px;
      border-radius: 8px; cursor: pointer; font-weight: 600; font-size: 13px;
    }
    .btn-clear {
      background: #334155; color: #f8fafc; border: none; padding: 8px 12px;
      border-radius: 8px; cursor: pointer; font-weight: 600; width: 100%; margin-top: 8px;
    }
    .top-bar { display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 12px; }
    .tabs { display: flex; gap: 8px; margin-bottom: 14px; flex-wrap: wrap; }
    .tab-link {
      padding: 8px 14px; border-radius: 8px; text-decoration: none; font-size: 13px; font-weight: 600;
      background: #111827; color: #cbd5e1; border: 1px solid #1f2937;
    }
    .tab-link.active { background: #2563eb; color: #ffffff; border-color: #3b82f6; }
    .sort-box { display: flex; align-items: center; gap: 8px; }
    .sort-box select { width: auto; min-width: 220px; }
    .job-card { background: #111827; border: 1px solid #1f2937; border-radius: 12px; padding: 16px; margin-bottom: 14px; }
    .job-top { display: flex; justify-content: space-between; align-items: flex-start; gap: 12px; }
    .card-actions { display: flex; gap: 8px; flex-wrap: wrap; }
    .meta { font-size: 13px; color: #94a3b8; margin: 8px 0; display: flex; flex-wrap: wrap; gap: 14px; }
    .desc { font-size: 13px; color: #cbd5e1; line-height: 1.45; margin: 10px 0; }
    .tag { display: inline-block; background: #1e3a8a; color: #bfdbfe; font-size: 12px; padding: 3px 8px; border-radius: 999px; margin-right: 6px; margin-top: 4px; }
    .fit-pill { display: inline-block; font-size: 12px; padding: 3px 9px; border-radius: 999px; font-weight: 600; }
    .fit-high { background: #14532d; color: #86efac; }
    .fit-low { background: #422006; color: #fde047; }
    .status { font-size: 12px; color: #4ade80; margin-top: 8px; }
    .err { font-size: 12px; color: #fca5a5; background: #450a0a; border: 1px solid #991b1b; padding: 10px; border-radius: 8px; margin-bottom: 12px; }
    .proposal-box {
      margin-top: 12px; background: #0b1120; border: 1px solid #334155;
      border-radius: 8px; padding: 12px; white-space: pre-wrap; font-size: 13px; color: #e2e8f0;
    }
    .hint { font-size: 11px; color: #94a3b8; margin-top: 4px; }
  </style>
</head>
<body>
  <div class="header">
    <div>
      <h2 style="margin:0; display:inline-block;">Upwork Filtered Job Feed</h2>
      <span class="badge">Current Paste Only + Excel History + Gemini Prospect Tabs</span>
    </div>
    <div class="nav-actions">
      <a class="btn-nav" href="{{ url_for('dashboard_page') }}">Dashboard</a>
      <a class="btn-nav" href="{{ url_for('download_excel_route') }}">Download Excel</a>
      <form method="post" action="{{ url_for('analyze_prospects_route') }}" style="margin:0;">
        <input type="hidden" name="tab" value="{{ active_tab }}" />
        <button class="btn-nav" type="submit">Refresh Gemini Fit Scores</button>
      </form>
    </div>
  </div>

  <div class="layout">
    <div>
      <form class="panel" method="post" action="{{ url_for('save_filters_route') }}">
        <h3>1. Your Filters</h3>

        <div class="field">
          <label for="include_keywords">Include Keywords (comma-separated)</label>
          <input id="include_keywords" name="include_keywords" type="text" value="{{ cfg.include_keywords }}" placeholder="Enter keywords..." />
        </div>

        <div class="field">
          <label for="exclude_words">Exclude Words (comma-separated)</label>
          <input id="exclude_words" name="exclude_words" type="text" value="{{ cfg.exclude_words }}" placeholder="Enter words to exclude..." />
        </div>

        <div class="field">
          <label>Hourly Rate ($/hr) — applies to Hourly jobs</label>
          <div class="range-row">
            <input name="min_hourly_rate" type="number" step="1" min="0" value="{{ cfg.min_hourly_rate }}" placeholder="Min $/hr" />
            <span>-</span>
            <input name="max_hourly_rate" type="number" step="1" min="0" value="{{ cfg.max_hourly_rate }}" placeholder="Max $/hr" />
          </div>
        </div>

        <div class="field">
          <label>Fixed Budget ($ USD) — applies to Fixed jobs</label>
          <div class="range-row">
            <input name="min_budget" type="number" step="1" min="0" value="{{ cfg.min_budget }}" placeholder="Min $" />
            <span>-</span>
            <input name="max_budget" type="number" step="1" min="0" value="{{ cfg.max_budget }}" placeholder="Max $" />
          </div>
          <div class="hint">Hourly and fixed budget filters are evaluated separately by job payment type.</div>
        </div>

        <div class="field">
          <label for="min_client_spend">Min Client Spendings ($ USD)</label>
          <input id="min_client_spend" name="min_client_spend" type="number" step="1" min="0" value="{{ cfg.min_client_spend }}" placeholder="Enter min spend..." />
        </div>

        <div class="field">
          <label for="client_locations">Client Locations (comma-separated)</label>
          <input id="client_locations" name="client_locations" type="text" value="{{ cfg.client_locations }}" placeholder="Enter locations..." />
        </div>

        <div class="field">
          <label>Connects Needed (Range)</label>
          <div class="range-row">
            <input name="min_connects" type="number" step="1" min="0" value="{{ cfg.min_connects }}" placeholder="Min" />
            <span>-</span>
            <input name="max_connects" type="number" step="1" min="0" value="{{ cfg.max_connects }}" placeholder="Max" />
          </div>
        </div>

        <input type="hidden" name="sort_by" value="{{ cfg.sort_by }}" />
        <input type="hidden" name="tab" value="{{ active_tab }}" />
        <button class="btn-green" type="submit">Save Filters &amp; Apply</button>
        <button class="btn-clear" type="submit" name="clear_filters" value="1">Clear All Filters</button>
        {% if saved_msg %}
          <div class="status">{{ saved_msg }}</div>
        {% endif %}
      </form>

      <form class="panel" method="post" action="{{ url_for('bulk_paste_route') }}">
        <h3>2. Bulk Paste Jobs</h3>
        <div class="field">
          <label for="bulk_text">Paste copied Upwork job listings here</label>
          <textarea id="bulk_text" name="bulk_text" placeholder="Paste job postings here..."></textarea>
        </div>
        <button class="btn-blue" type="submit" style="width:100%;">Import Bulk Pasted Jobs</button>
        {% if bulk_msg %}
          <div class="status">{{ bulk_msg }}</div>
        {% endif %}
      </form>
    </div>

    <div>
      {% if not api_key_set %}
        <div class="err">
          GEMINI_API_KEY is not set. Configure GEMINI_API_KEY in environment variables before running app.py.
        </div>
      {% endif %}
      {% if error_msg %}
        <div class="err">{{ error_msg }}</div>
      {% endif %}
      {% if ai_msg %}
        <div class="status" style="margin-bottom:12px;">{{ ai_msg }}</div>
      {% endif %}

      <div class="tabs">
        <a class="tab-link {% if active_tab == 'all' %}active{% endif %}" href="{{ url_for('index', tab='all') }}">
          All Filtered ({{ all_filtered_count }})
        </a>
        <a class="tab-link {% if active_tab == 'high_prospect' %}active{% endif %}" href="{{ url_for('index', tab='high_prospect') }}">
          High Prospect ({{ high_count }})
        </a>
        <a class="tab-link {% if active_tab == 'low_prospect' %}active{% endif %}" href="{{ url_for('index', tab='low_prospect') }}">
          Low Prospect — Don't Miss ({{ low_count }})
        </a>
      </div>

      <div class="panel top-bar">
        <div>
          <strong>{{ jobs|length }}</strong> shown in tab
          <span style="color:#94a3b8; font-size:13px;">
            ({{ all_filtered_count }} filtered from {{ current_batch_count }} in current paste | {{ accepted_count }} accepted in Excel)
          </span>
        </div>

        <form class="sort-box" method="post" action="{{ url_for('save_filters_route') }}">
          {% for k, v in cfg.items() %}
            {% if k != 'sort_by' %}
              <input type="hidden" name="{{ k }}" value="{{ v }}" />
            {% endif %}
          {% endfor %}
          <input type="hidden" name="tab" value="{{ active_tab }}" />
          <label for="sort_by"><strong>Sort by:</strong></label>
          <select id="sort_by" name="sort_by" onchange="this.form.submit()">
            <option value="posted_newest" {% if cfg.sort_by == 'posted_newest' %}selected{% endif %}>Posted Time: Newest First</option>
            <option value="posted_oldest" {% if cfg.sort_by == 'posted_oldest' %}selected{% endif %}>Posted Time: Oldest First</option>
            <option value="proposals_low" {% if cfg.sort_by == 'proposals_low' %}selected{% endif %}>Proposals: Low to High</option>
            <option value="proposals_high" {% if cfg.sort_by == 'proposals_high' %}selected{% endif %}>Proposals: High to Low</option>
          </select>
        </form>
      </div>

      {% for job in jobs %}
        <div class="job-card">
          <div class="job-top">
            <div>
              <h4>{{ job.title }}</h4>
              {% if job.get('prospect_score') is not none %}
                <span class="fit-pill {% if job.get('prospect_tier') == 'high_prospect' %}fit-high{% else %}fit-low{% endif %}">
                  Fit Score: {{ job.get('prospect_score') }}/100 ({{ 'High Prospect' if job.get('prospect_tier') == 'high_prospect' else 'Low Prospect' }})
                </span>
                {% if job.get('prospect_reason') %}
                  <span style="font-size:12px; color:#94a3b8; margin-left:6px;">{{ job.get('prospect_reason') }}</span>
                {% endif %}
              {% endif %}
            </div>

            <div class="card-actions">
              <form method="post" action="{{ url_for('toggle_accept_job_route') }}" style="margin:0;">
                <input type="hidden" name="job_id" value="{{ job.id }}" />
                <input type="hidden" name="tab" value="{{ active_tab }}" />
                <button class="{% if job.get('accepted') %}btn-accepted{% else %}btn-accept{% endif %}" type="submit">
                  {% if job.get('accepted') %}Accepted (Perfect Fit){% else %}Accept Job{% endif %}
                </button>
              </form>

              <form method="post" action="{{ url_for('generate_proposal_route') }}" style="margin:0;">
                <input type="hidden" name="job_id" value="{{ job.id }}" />
                <input type="hidden" name="tab" value="{{ active_tab }}" />
                <button class="btn-blue" type="submit">Generate Proposal with Gemini</button>
              </form>
            </div>
          </div>

          <div class="meta">
            <span><strong>Posted:</strong> {{ job.get('posted_label') or (job._posted_mins ~ ' mins ago') }}</span>
            {% if job.get('budget') is not none %}
              <span><strong>Fixed Budget:</strong> ${{ job.budget }}</span>
            {% endif %}
            {% if job.get('hourly_rate') is not none %}
              <span><strong>Hourly:</strong> ${{ job.hourly_rate }}/hr</span>
            {% endif %}
            <span><strong>Client Spend:</strong> ${{ "{:,.0f}".format(job._spend_num) }}</span>
            <span><strong>Proposals:</strong> {{ job.get('proposals', 0) }}</span>
            <span><strong>Location:</strong> {{ job.get('location', 'Unknown') }}</span>
            <span><strong>Connects:</strong> {{ job.get('connects') if job.get('connects') is not none else 'N/A' }}</span>
          </div>

          {% if job.get('description') %}
            <div class="desc">{{ job.description }}</div>
          {% endif %}

          {% if job.get('skills') %}
            <div>
              {% for skill in job.skills %}
                <span class="tag">{{ skill }}</span>
              {% endfor %}
            </div>
          {% endif %}

          {% if (generated_job_id == job.id and proposal_text) or job.get('proposal_draft') %}
            <div class="proposal-box">{{ proposal_text if generated_job_id == job.id and proposal_text else job.get('proposal_draft') }}</div>
          {% endif %}
        </div>
      {% else %}
        <div class="panel">No jobs in the current paste match your filters and tab selection. Paste jobs on the left to begin.</div>
      {% endfor %}
    </div>
  </div>
</body>
</html>
"""


DASHBOARD_TEMPLATE = """
<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8" />
  <title>Team Pipeline Dashboard</title>
  <style>
    body { font-family: Arial, sans-serif; margin: 24px; background: #0b1120; color: #e2e8f0; }
    .container { max-width: 1200px; margin: 0 auto; }
    .header { display: flex; justify-content: space-between; align-items: center; margin-bottom: 24px; flex-wrap: wrap; gap: 12px; }
    .nav-actions { display: flex; gap: 10px; flex-wrap: wrap; }
    .btn-nav {
      background: #2563eb; color: #fff; border: none; padding: 9px 15px;
      border-radius: 8px; text-decoration: none; font-weight: 600; font-size: 13px;
    }
    .btn-secondary {
      background: #1e293b; color: #f8fafc; border: 1px solid #334155; padding: 9px 15px;
      border-radius: 8px; text-decoration: none; font-weight: 600; font-size: 13px;
    }
    .stats-grid { display: grid; grid-template-columns: repeat(3, 1fr); gap: 18px; margin-bottom: 24px; }
    .stat-card { background: #111827; border: 1px solid #1f2937; border-radius: 12px; padding: 20px; }
    .stat-label { font-size: 13px; color: #94a3b8; margin-bottom: 8px; }
    .stat-value { font-size: 32px; font-weight: 700; color: #f8fafc; }
    .panel { background: #111827; border: 1px solid #1f2937; border-radius: 12px; padding: 18px; }
    table { width: 100%; border-collapse: collapse; margin-top: 10px; font-size: 13px; }
    th, td { text-align: left; padding: 10px; border-bottom: 1px solid #1f2937; }
    th { color: #94a3b8; }
  </style>
</head>
<body>
  <div class="container">
    <div class="header">
      <h2 style="margin:0;">Upwork Pipeline Dashboard</h2>
      <div class="nav-actions">
        <a class="btn-secondary" href="{{ url_for('download_excel_route') }}">Download Excel</a>
        <a class="btn-nav" href="{{ url_for('index') }}">Back to Job Feed</a>
      </div>
    </div>

    <div class="stats-grid">
      <div class="stat-card">
        <div class="stat-label">Jobs in Current Paste</div>
        <div class="stat-value">{{ current_batch_count }}</div>
      </div>
      <div class="stat-card">
        <div class="stat-label">Jobs Filtered (Current Paste)</div>
        <div class="stat-value">{{ total_filtered }}</div>
      </div>
      <div class="stat-card">
        <div class="stat-label">Jobs Accepted (Total in Excel)</div>
        <div class="stat-value">{{ total_accepted }}</div>
      </div>
    </div>

    <div class="panel">
      <h3 style="margin-top:0;">Accepted Jobs ({{ accepted_jobs|length }})</h3>
      {% if accepted_jobs %}
        <table>
          <thead>
            <tr>
              <th>Title</th>
              <th>Location</th>
              <th>Type / Rate or Budget</th>
              <th>Client Spend</th>
              <th>Fit Score</th>
            </tr>
          </thead>
          <tbody>
            {% for j in accepted_jobs %}
              <tr>
                <td><strong>{{ j.title }}</strong></td>
                <td>{{ j.location }}</td>
                <td>
                  {% if j.hourly_rate is not none %}
                    Hourly: ${{ j.hourly_rate }}/hr
                  {% elif j.budget is not none %}
                    Fixed: ${{ j.budget }}
                  {% else %}
                    N/A
                  {% endif %}
                </td>
                <td>${{ "{:,.0f}".format(j.client_spend or 0) }}</td>
                <td>{{ j.prospect_score if j.prospect_score is not none else 'N/A' }}</td>
              </tr>
            {% endfor %}
          </tbody>
        </table>
      {% else %}
        <p style="color:#94a3b8; margin-bottom:0;">No jobs marked as accepted yet. Click "Accept Job" on any job in the feed.</p>
      {% endif %}
    </div>
  </div>
</body>
</html>
"""


def _render_feed(
    *,
    active_tab: str = "all",
    saved_msg: str = "",
    bulk_msg: str = "",
    error_msg: str = "",
    ai_msg: str = "",
    generated_job_id: str | None = None,
    proposal_text: str | None = None,
):
    if active_tab not in ALLOWED_TABS:
        active_tab = "all"

    cfg = load_filters()
    all_jobs = load_jobs()
    batch_jobs = get_active_batch_jobs(all_jobs)
    filtered_jobs = filter_and_sort_jobs(batch_jobs, cfg)

    high_jobs = [j for j in filtered_jobs if (j.get("prospect_tier") == "high_prospect") or ((j.get("prospect_score") or 0) >= 60)]
    low_jobs = [j for j in filtered_jobs if j not in high_jobs]

    if active_tab == "high_prospect":
        displayed_jobs = sorted(high_jobs, key=lambda j: (j.get("prospect_score") or 0), reverse=True)
    elif active_tab == "low_prospect":
        displayed_jobs = sorted(low_jobs, key=lambda j: (j.get("prospect_score") or 0), reverse=False)
    else:
        displayed_jobs = filtered_jobs

    accepted_count = sum(1 for j in all_jobs if _parse_bool(j.get("accepted")))
    api_key_set = bool((os.environ.get("GEMINI_API_KEY") or "").strip())

    return render_template_string(
        FEED_TEMPLATE,
        cfg=cfg,
        jobs=displayed_jobs,
        current_batch_count=len(batch_jobs),
        all_filtered_count=len(filtered_jobs),
        high_count=len(high_jobs),
        low_count=len(low_jobs),
        accepted_count=accepted_count,
        active_tab=active_tab,
        saved_msg=saved_msg,
        bulk_msg=bulk_msg,
        error_msg=error_msg,
        ai_msg=ai_msg,
        api_key_set=api_key_set,
        generated_job_id=generated_job_id,
        proposal_text=proposal_text,
    )


@app.route("/", methods=["GET"])
def index():
    tab = (request.args.get("tab") or "all").strip().lower()
    saved_msg = "Filters & sort order saved." if request.args.get("saved") == "1" else ""
    batch_cnt = request.args.get("batch_cnt")
    bulk_msg = f"Loaded {batch_cnt} job(s) from your current paste (previous jobs hidden from feed)." if batch_cnt is not None else ""
    error_msg = request.args.get("error") or ""
    ai_msg = request.args.get("ai_msg") or ""
    return _render_feed(active_tab=tab, saved_msg=saved_msg, bulk_msg=bulk_msg, error_msg=error_msg, ai_msg=ai_msg)


@app.route("/dashboard", methods=["GET"])
def dashboard_page():
    cfg = load_filters()
    all_jobs = load_jobs()
    batch_jobs = get_active_batch_jobs(all_jobs)
    filtered_jobs = filter_and_sort_jobs(batch_jobs, cfg)
    accepted_jobs = [j for j in all_jobs if _parse_bool(j.get("accepted"))]
    return render_template_string(
        DASHBOARD_TEMPLATE,
        current_batch_count=len(batch_jobs),
        total_filtered=len(filtered_jobs),
        total_accepted=len(accepted_jobs),
        accepted_jobs=accepted_jobs,
    )


@app.route("/download-excel", methods=["GET"])
def download_excel_route():
    jobs = load_jobs()
    save_jobs(jobs)
    if EXCEL_FILE.exists():
        return send_file(
            EXCEL_FILE,
            as_attachment=True,
            download_name="upwork_jobs.xlsx",
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    return redirect(url_for("index", error="Excel file is not available."))


@app.route("/save-filters", methods=["POST"])
def save_filters_route():
    tab = (request.form.get("tab") or "all").strip().lower()
    if request.form.get("clear_filters") == "1":
        current_sort = load_filters().get("sort_by", "posted_newest")
        cleared = dict(EMPTY_FILTERS)
        cleared["sort_by"] = current_sort
        save_filters(cleared)
        return redirect(url_for("index", saved="1", tab=tab))

    current = load_filters()
    for key in EMPTY_FILTERS:
        if key in request.form:
            current[key] = request.form.get(key, "")
    save_filters(current)
    return redirect(url_for("index", saved="1", tab=tab))


@app.route("/bulk-paste", methods=["POST"])
def bulk_paste_route():
    bulk_text = request.form.get("bulk_text", "")
    batch_cnt, batch_ids = replace_active_batch_jobs(bulk_text)
    if batch_ids:
        all_jobs = load_jobs()
        score_jobs_with_gemini(all_jobs, target_ids=set(batch_ids))
    return redirect(url_for("index", batch_cnt=str(batch_cnt)))


@app.route("/accept-job", methods=["POST"])
def toggle_accept_job_route():
    job_id = (request.form.get("job_id") or "").strip()
    tab = (request.form.get("tab") or "all").strip().lower()
    all_jobs = load_jobs()
    for job in all_jobs:
        if str(job.get("id")) == job_id:
            job["accepted"] = not _parse_bool(job.get("accepted"))
            break
    save_jobs(all_jobs)
    batch_ids = set(load_batch_ids() or [])
    updated_jobs, ai_msg = score_jobs_with_gemini(all_jobs, target_ids=batch_ids if batch_ids else None)
    save_jobs(updated_jobs)
    return redirect(url_for("index", tab=tab, ai_msg=ai_msg))


@app.route("/analyze-prospects", methods=["POST"])
def analyze_prospects_route():
    tab = (request.form.get("tab") or "all").strip().lower()
    all_jobs = load_jobs()
    batch_ids = set(load_batch_ids() or [])
    updated_jobs, ai_msg = score_jobs_with_gemini(all_jobs, target_ids=batch_ids if batch_ids else None)
    save_jobs(updated_jobs)
    return redirect(url_for("index", tab=tab, ai_msg=ai_msg))


@app.route("/generate-proposal", methods=["POST"])
@app.route("/generate-proposal/<job_id>", methods=["POST"])
def generate_proposal_route(job_id=None):
    target_id = (job_id or request.form.get("job_id") or "").strip()
    tab = (request.form.get("tab") or "all").strip().lower()
    all_jobs = load_jobs()

    target_job = next((j for j in all_jobs if str(j.get("id")) == target_id), None)
    proposal_text = None
    error_msg = ""

    if target_job is None:
        error_msg = "Selected job was not found."
    else:
        try:
            proposal_text = generate_proposal_text(target_job)
            target_job["proposal_draft"] = proposal_text
            save_jobs(all_jobs)
        except Exception as exc:
            error_msg = str(exc)

    return _render_feed(
        active_tab=tab,
        error_msg=error_msg,
        generated_job_id=target_id,
        proposal_text=proposal_text,
    )


if __name__ == "__main__":
    port = int(os.environ.get("PORT", 8000))
    print(f"Team Dashboard running at http://127.0.0.1:{port}")
    app.run(host="0.0.0.0", port=port, debug=False)
