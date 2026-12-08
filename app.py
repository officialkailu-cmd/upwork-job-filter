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
                r"(?:Est\.\s*budget|Budget|Fixed(?:-|\s)price)[^\d\$]*\$\s*(\d+(?:,\d{3})*(?:\.\d+)?)",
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
