import hashlib
import html
import io
import json
import os
import re
import zipfile
from html.parser import HTMLParser
from pathlib import Path
from typing import Any
from urllib.parse import quote_plus, urljoin
from urllib.request import Request, urlopen

from flask import Flask, jsonify, redirect, render_template_string, request, send_file, url_for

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


APP_DIR = Path(__file__).resolve().parent
DATA_DIR = Path(os.environ.get("DATA_DIR", str(APP_DIR / "data")))
DATA_DIR.mkdir(parents=True, exist_ok=True)

EXCEL_FILE = DATA_DIR / "upwork_jobs.xlsx"
JOBS_JSON_FILE = DATA_DIR / "upwork_jobs.json"
FILTERS_FILE = DATA_DIR / "filters.json"
EXAMPLES_FILE = APP_DIR / "proposal_examples.json"
BATCH_FILE = DATA_DIR / "current_batch.json"

GEMINI_MODEL_ID = "gemini-3.5-flash-lite"

CATEGORY_PRESETS: dict[str, dict[str, str]] = {
    "presentation": {
        "label": "Presentation Design",
        "include_keywords": "presentation, powerpoint, ppt, pptx, pitch deck, keynote, google slides, slide deck, deck design",
        "exclude_words": "cheap, low budget, $5, $10, $15, data entry only, copy paste",
        "min_hourly_rate": "8",
        "max_hourly_rate": "",
        "min_budget": "150",
        "max_budget": "",
        "min_client_spend": "500",
        "client_locations": "",
        "min_connects": "",
        "max_connects": "",
        "sort_by": "posted_newest",
    },
    "graphic": {
        "label": "Graphic Design",
        "include_keywords": "logo design, brand identity, branding, visual identity, graphic design, packaging, banner, brochure, poster, illustrator, photoshop, figma",
        "exclude_words": "cheap, low budget, $5, $10, $20, $50, data entry, copy paste",
        "min_hourly_rate": "8",
        "max_hourly_rate": "",
        "min_budget": "400",
        "max_budget": "",
        "min_client_spend": "500",
        "client_locations": "",
        "min_connects": "",
        "max_connects": "",
        "sort_by": "posted_newest",
    },
    "word": {
        "label": "Word Document Design",
        "include_keywords": "word document, microsoft word, ms word, word template, docx, document design, report design, proposal design, formatting, layout",
        "exclude_words": "cheap, low budget, $5, $10, data entry only, copy paste",
        "min_hourly_rate": "8",
        "max_hourly_rate": "",
        "min_budget": "120",
        "max_budget": "",
        "min_client_spend": "250",
        "client_locations": "",
        "min_connects": "",
        "max_connects": "",
        "sort_by": "posted_newest",
    },
}

DEFAULT_CATEGORY = "presentation"

EMPTY_FILTERS: dict[str, str] = {
    "active_category": DEFAULT_CATEGORY,
    "include_keywords": CATEGORY_PRESETS[DEFAULT_CATEGORY]["include_keywords"],
    "exclude_words": CATEGORY_PRESETS[DEFAULT_CATEGORY]["exclude_words"],
    "min_hourly_rate": CATEGORY_PRESETS[DEFAULT_CATEGORY]["min_hourly_rate"],
    "max_hourly_rate": "",
    "min_budget": CATEGORY_PRESETS[DEFAULT_CATEGORY]["min_budget"],
    "max_budget": "",
    "min_client_spend": CATEGORY_PRESETS[DEFAULT_CATEGORY]["min_client_spend"],
    "client_locations": "",
    "min_connects": "",
    "max_connects": "",
    "sort_by": "posted_newest",
}

ALLOWED_SORTS = {
    "posted_newest",
    "posted_oldest",
    "proposals_low",
    "proposals_high",
}

EXCEL_HEADERS = [
    "id",
    "category",
    "title",
    "description",
    "budget_display",
    "weekly_hours",
    "attachments",
    "job_url",
    "job_type",
    "budget",
    "hourly_rate",
    "hourly_rate_max",
    "client_spend",
    "proposals",
    "location",
    "client_country",
    "posted_minutes_ago",
    "posted_label",
    "proposal_draft",
]


app = Flask(__name__)


def _add_cors_headers(response):
    response.headers["Access-Control-Allow-Origin"] = "*"
    response.headers["Access-Control-Allow-Methods"] = "GET, POST, OPTIONS"
    response.headers["Access-Control-Allow-Headers"] = "Content-Type, Authorization"
    return response


@app.after_request
def after_request_cors(response):
    if request.path.startswith("/api/"):
        return _add_cors_headers(response)
    return response


class _LinkAndTextParser(HTMLParser):
    def __init__(self) -> None:
        super().__init__()
        self.job_links: list[dict[str, str]] = []
        self.all_links: list[dict[str, str]] = []
        self._current_href: str | None = None
        self._text_parts: list[str] = []

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        if tag.lower() == "a":
            href = ""
            for k, v in attrs:
                if k.lower() == "href" and v:
                    href = v.strip()
                    break
            if href:
                self._current_href = href
                self._text_parts = []

    def handle_data(self, data: str) -> None:
        if self._current_href is not None:
            self._text_parts.append(data)

    def handle_endtag(self, tag: str) -> None:
        if tag.lower() == "a" and self._current_href is not None:
            text = re.sub(r"\s+", " ", "".join(self._text_parts)).strip()
            href = self._current_href
            if href.startswith("/"):
                href = f"https://www.upwork.com{href}"
            entry = {"href": href, "text": text}
            self.all_links.append(entry)
            if "upwork.com" in href.lower() and ("/jobs/" in href.lower() or "~0" in href.lower()):
                self.job_links.append(entry)
            self._current_href = None
            self._text_parts = []


def _extract_html_links(bulk_html: str) -> tuple[list[dict[str, str]], list[dict[str, str]]]:
    if not bulk_html or "<a" not in bulk_html.lower():
        return [], []
    parser = _LinkAndTextParser()
    try:
        parser.feed(bulk_html)
        parser.close()
    except Exception:
        return [], []

    def _dedup(items: list[dict[str, str]]) -> list[dict[str, str]]:
        out: list[dict[str, str]] = []
        seen: set[str] = set()
        for item in items:
            href = item.get("href", "").strip()
            if href and href not in seen:
                seen.add(href)
                out.append({"href": href, "text": item.get("text", "").strip()})
        return out

    return _dedup(parser.job_links), _dedup(parser.all_links)


def _match_url_from_html_links(
    title: str,
    html_links: list[dict[str, str]],
    used_urls: set[str],
) -> str:
    title_low = re.sub(r"\s+", " ", (title or "").strip().lower())
    title_words = {
        w for w in re.findall(r"[a-z0-9]{3,}", title_low)
        if w not in {"the", "and", "for", "with", "from"}
    }

    for link in html_links:
        href = link["href"]
        if href in used_urls:
            continue
        ltext = link["text"].lower()
        if ltext and (title_low in ltext or ltext in title_low):
            used_urls.add(href)
            return href
        if title_words and ltext:
            lwords = set(re.findall(r"[a-z0-9]{3,}", ltext))
            if len(title_words.intersection(lwords)) >= max(1, min(3, len(title_words))):
                used_urls.add(href)
                return href

    for link in html_links:
        href = link["href"]
        if href not in used_urls:
            used_urls.add(href)
            return href

    return ""


def _parse_float(val: Any) -> float | None:
    if val is None or val == "":
        return None
    if isinstance(val, (int, float)):
        return float(val)
    cleaned = re.sub(r"[^0-9.]", "", str(val))
    if not cleaned:
        return None
    try:
        return float(cleaned)
    except ValueError:
        return None


def _parse_int(val: Any) -> int | None:
    if val is None or val == "":
        return None
    if isinstance(val, int):
        return val
    if isinstance(val, float):
        return int(val)
    cleaned = re.sub(r"[^0-9-]", "", str(val))
    if not cleaned or cleaned == "-":
        return None
    try:
        return int(cleaned)
    except ValueError:
        return None


def _parse_spend_usd(val: Any) -> float:
    if val is None or val == "":
        return 0.0
    if isinstance(val, (int, float)):
        return float(val)
    raw = str(val).strip().lower().replace(",", "")
    mult = 1.0
    if "m" in raw:
        mult = 1_000_000.0
    elif "k" in raw:
        mult = 1_000.0
    num = _parse_float(raw)
    return (num * mult) if num is not None else 0.0


def _stringify_value(val: Any) -> str:
    if val is None:
        return ""
    if isinstance(val, list):
        return ", ".join(str(x).strip() for x in val if str(x).strip())
    return str(val).strip()


def _extract_weekly_hours(text: str) -> str:
    if not text:
        return ""
    m = re.search(
        r"\b((?:Less\s+than|More\s+than|At\s+least|Up\s+to)\s+\d+\s*(?:hrs?|hours?)\s*/\s*week"
        r"|(?:Less\s+than|More\s+than|At\s+least|Up\s+to)\s+\d+\s*(?:hrs?|hours?)\s+per\s+week"
        r"|\d+\s*(?:to|-)\s*\d+\s*(?:hrs?|hours?)\s*(?:/\s*week|per\s+week))\b",
        text,
        re.IGNORECASE,
    )
    if m:
        return re.sub(r"\s+", " ", m.group(1)).strip()
    return ""


def _extract_hourly_range(text: str) -> tuple[float | None, float | None]:
    if not text:
        return None, None

    # Pattern 1: "$8 to $20" or "$8 - $20/hr" or "$8.00 to $20.00 per hour"
    range_match = re.search(
        r"(?:Hourly(?:\s+rate)?\s*[:\-]?\s*)?\$\s*(\d+(?:\.\d+)?)\s*(?:to|-|–|—)\s*\$?\s*(\d+(?:\.\d+)?)(?:\s*(?:/\s*hr|per\s+hour|hourly))?",
        text,
        re.IGNORECASE,
    )
    if range_match:
        low_v = _parse_float(range_match.group(1))
        high_v = _parse_float(range_match.group(2))
        if low_v is not None and high_v is not None:
            return (min(low_v, high_v), max(low_v, high_v))

    # Pattern 2: "8 to 20 dollars/hr" or "8 to 20 $/hr"
    words_range = re.search(
        r"\b(\d+(?:\.\d+)?)\s*(?:to|-|–|—)\s*(\d+(?:\.\d+)?)\s*(?:dollars?|usd|\$)\s*(?:/\s*hr|per\s+hour|hourly)?",
        text,
        re.IGNORECASE,
    )
    if words_range:
        low_v = _parse_float(words_range.group(1))
        high_v = _parse_float(words_range.group(2))
        if low_v is not None and high_v is not None:
            return (min(low_v, high_v), max(low_v, high_v))

    # Pattern 3: Single hourly rate "$15/hr" or "Hourly: $15"
    single_match = re.search(
        r"(?:Hourly(?:\s+rate)?\s*[:\-]?\s*\$\s*(\d+(?:\.\d+)?))|(?:\$\s*(\d+(?:\.\d+)?)\s*(?:/\s*hr|per\s+hour))",
        text,
        re.IGNORECASE,
    )
    if single_match:
        val = _parse_float(single_match.group(1) or single_match.group(2))
        if val is not None:
            return (val, None)

    return (None, None)


def _format_budget_display(
    job_type: str,
    budget: float | None,
    hourly_min: float | None,
    hourly_max: float | None,
    weekly_hours: str = "",
) -> str:
    parts: list[str] = []
    if weekly_hours:
        parts.append(weekly_hours)

    if hourly_min is not None and hourly_max is not None:
        parts.append(f"${hourly_min:g} to ${hourly_max:g}/hr")
    elif hourly_min is not None:
        parts.append(f"${hourly_min:g}/hr")
    elif budget is not None:
        parts.append(f"${budget:g} Fixed")
    elif job_type == "hourly":
        parts.append("Hourly")

    if not parts:
        return "Not specified"
    return " • ".join(parts)


def _extract_attachments_info(text: str, html_links: list[dict[str, str]] | None = None) -> list[str]:
    found: list[str] = []
    seen: set[str] = set()

    def _add(item: str) -> None:
        clean = re.sub(r"\s+", " ", (item or "")).strip(" ,;)")
        if clean and clean.lower() not in seen:
            seen.add(clean.lower())
            found.append(clean)

    for link in html_links or []:
        href = (link.get("href") or "").strip()
        ltext = (link.get("text") or "").strip()
        low_href = href.lower()
        low_text = ltext.lower()
        if (
            any(ext in low_href or ext in low_text for ext in (".pdf", ".doc", ".docx", ".ppt", ".pptx", ".xls", ".xlsx", ".zip", ".fig", ".ai", ".psd"))
            or any(k in low_href or k in low_text for k in ("attachment", "brief", "deck", "drive.google.com", "docs.google.com", "dropbox.com", "figma.com"))
        ):
            _add(f"{ltext or 'Attachment'}: {href}" if href else ltext)

    for m in re.finditer(
        r"https?://[^\s)\]>]+?\.(?:pdf|docx?|pptx?|xlsx?|zip|fig|ai|psd)(?:\?[^\s)\]>]*)?",
        text or "",
        re.IGNORECASE,
    ):
        _add(m.group(0))

    for m in re.finditer(
        r"https?://(?:drive\.google\.com|docs\.google\.com|dropbox\.com|www\.dropbox\.com|figma\.com|www\.figma\.com)/[^\s)\]>]+",
        text or "",
        re.IGNORECASE,
    ):
        _add(m.group(0))

    for m in re.finditer(
        r"\b([A-Za-z0-9_\- .()]+\.(?:pdf|docx?|pptx?|xlsx?|zip|fig|ai|psd))\b",
        text or "",
        re.IGNORECASE,
    ):
        _add(m.group(1))

    if re.search(r"\b(?:attachments?|attached\s+file|see\s+attached|reference\s+file)\b", text or "", re.IGNORECASE) and not found:
        _add("Attachment mentioned in job post (link/file not listed in pasted text)")

    return found


def _extract_attachment_context_for_gemini(attachments_raw: str, description: str) -> str:
    combined = f"{attachments_raw}\n{description}"
    urls = re.findall(r"https?://[^\s)\]>'\"]+", combined)
    notes: list[str] = []
    if attachments_raw.strip():
        notes.append(f"Listed Attachments: {attachments_raw.strip()}")

    for raw_url in urls[:4]:
        clean_url = raw_url.rstrip(".,;)")
        try:
            req = Request(clean_url, headers={"User-Agent": "Mozilla/5.0"})
            with urlopen(req, timeout=8) as resp:
                ctype = (resp.headers.get("Content-Type") or "").lower()
                raw_bytes = resp.read(300_000)

            if "text/plain" in ctype or "text/csv" in ctype or "application/json" in ctype:
                snippet = raw_bytes.decode("utf-8", errors="ignore").strip()[:2500]
                if snippet:
                    notes.append(f"Content from {clean_url}:\n{snippet}")
            elif "text/html" in ctype:
                html_str = raw_bytes.decode("utf-8", errors="ignore")
                plain = re.sub(r"<[^>]+>", " ", html_str)
                plain = re.sub(r"\s+", " ", html.unescape(plain)).strip()[:2000]
                if plain:
                    notes.append(f"Page text from {clean_url}:\n{plain}")
            elif clean_url.lower().endswith(".docx") or "wordprocessingml" in ctype:
                with zipfile.ZipFile(io.BytesIO(raw_bytes)) as zf:
                    if "word/document.xml" in zf.namelist():
                        xml_data = zf.read("word/document.xml").decode("utf-8", errors="ignore")
                        doc_txt = re.sub(r"<[^>]+>", " ", xml_data)
                        doc_txt = re.sub(r"\s+", " ", html.unescape(doc_txt)).strip()[:2500]
                        if doc_txt:
                            notes.append(f"DOCX text from {clean_url}:\n{doc_txt}")
        except Exception:
            notes.append(f"Attachment reference to review carefully: {clean_url}")

    return "\n\n".join(notes)


def _extract_job_url(block: str, title: str) -> str:
    url_match = re.search(r"https?://(?:www\.)?upwork\.com/jobs/[^\s)\]>]+", block, re.IGNORECASE)
    if url_match:
        return url_match.group(0).rstrip(".,;")

    key_match = re.search(r"(~0[12]\d{14,22})", block)
    if key_match:
        return f"https://www.upwork.com/jobs/{key_match.group(1)}"

    query = quote_plus((title or "Upwork job").strip()[:120])
    return f"https://www.upwork.com/nx/search/jobs/?q={query}"


def _parse_posted_minutes(job: dict[str, Any]) -> int:
    if job.get("posted_minutes_ago") is not None and str(job.get("posted_minutes_ago")).strip() != "":
        parsed = _parse_int(job.get("posted_minutes_ago"))
        if parsed is not None:
            return parsed

    label = str(job.get("posted_label") or "").lower().strip()
    if not label or label == "not specified":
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


def _proposal_sort_rank(val: Any) -> tuple[int, int]:
    raw = str(val or "").strip().lower().replace(",", "")
    if not raw or raw in {"0", "none", "n/a", "not specified"}:
        return (1, 0)
    if "less than 5" in raw or "< 5" in raw or "<5" in raw:
        return (1, 1)
    range_match = re.search(r"(\d+)\s*(?:to|-)\s*(\d+)", raw)
    if range_match:
        return (2, int(range_match.group(1)))
    nums = [int(n) for n in re.findall(r"\d+", raw)]
    return (3, nums[0]) if nums else (1, 0)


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
    title = str(raw.get("title") or "").strip()
    desc = re.sub(r"\s+", " ", html.unescape(str(raw.get("description") or ""))).strip()
    combined_text = f"{title} {desc}"

    hourly_val = _parse_float(raw.get("hourly_rate"))
    hourly_max_val = _parse_float(raw.get("hourly_rate_max"))
    if hourly_val is None or (hourly_max_val is None and re.search(r"\$\s*\d+(?:\.\d+)?\s*(?:to|-|–|—)\s*\$?\s*\d+", combined_text)):
        parsed_min, parsed_max = _extract_hourly_range(combined_text)
        if hourly_val is None:
            hourly_val = parsed_min
        if hourly_max_val is None:
            hourly_max_val = parsed_max

    budget_val = _parse_float(raw.get("budget"))
    job_type = str(raw.get("job_type") or "").strip().lower()
    if job_type not in {"hourly", "fixed"}:
        job_type = "hourly" if hourly_val is not None else "fixed"

    weekly_hours = str(raw.get("weekly_hours") or "").strip() or _extract_weekly_hours(combined_text)
    attachments_str = _stringify_value(raw.get("attachments")) or " | ".join(_extract_attachments_info(combined_text))

    posted_label = str(raw.get("posted_label") or "").strip() or "Not specified"
    posted_mins = _parse_posted_minutes({**raw, "posted_label": posted_label})

    job_url = str(raw.get("job_url") or "").strip() or _extract_job_url(combined_text, title)
    budget_display = str(raw.get("budget_display") or "").strip()
    if not budget_display or budget_display == "Not specified":
        budget_display = _format_budget_display(job_type, budget_val, hourly_val, hourly_max_val, weekly_hours)

    return {
        "id": _make_job_id(raw, idx),
        "category": str(raw.get("category") or "").strip(),
        "title": title,
        "description": desc,
        "budget_display": budget_display,
        "weekly_hours": weekly_hours,
        "attachments": attachments_str,
        "job_url": job_url,
        "job_type": job_type,
        "budget": budget_val,
        "hourly_rate": hourly_val,
        "hourly_rate_max": hourly_max_val,
        "client_spend": _parse_spend_usd(raw.get("client_spend")),
        "proposals": str(raw.get("proposals") or "Not specified").strip(),
        "location": str(raw.get("location") or "Not specified").strip(),
        "client_country": str(raw.get("client_country") or raw.get("location") or "Not specified").strip(),
        "posted_minutes_ago": posted_mins,
        "posted_label": posted_label,
        "proposal_draft": str(raw.get("proposal_draft") or "").strip(),
    }


def load_jobs() -> list[dict[str, Any]]:
    if openpyxl is None:
        return []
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
        ws.append([
            job.get("id", ""),
            job.get("category", ""),
            job.get("title", ""),
            job.get("description", ""),
            job.get("budget_display", ""),
            job.get("weekly_hours", ""),
            job.get("attachments", ""),
            job.get("job_url", ""),
            job.get("job_type", ""),
            job.get("budget") if job.get("budget") is not None else "",
            job.get("hourly_rate") if job.get("hourly_rate") is not None else "",
            job.get("hourly_rate_max") if job.get("hourly_rate_max") is not None else "",
            job.get("client_spend", 0.0),
            job.get("proposals", "Not specified"),
            job.get("location", "Not specified"),
            job.get("client_country", "Not specified"),
            job.get("posted_minutes_ago", 999999),
            job.get("posted_label", "Not specified"),
            job.get("proposal_draft", ""),
        ])

    wb.save(EXCEL_FILE)


def load_batch_ids() -> list[str] | None:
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
        json.dump(
            {"job_ids": list(dict.fromkeys(str(x).strip() for x in job_ids if str(x).strip()))},
            f,
            indent=2,
        )


def get_active_batch_jobs(all_jobs: list[dict[str, Any]]) -> list[dict[str, Any]]:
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
                for key in EMPTY_FILTERS:
                    if key in saved and saved[key] is not None:
                        cfg[key] = _stringify_value(saved[key])
        except (json.JSONDecodeError, OSError):
            pass

    if cfg["active_category"] not in CATEGORY_PRESETS:
        cfg["active_category"] = DEFAULT_CATEGORY
    if not cfg["include_keywords"].strip():
        cfg["include_keywords"] = CATEGORY_PRESETS[cfg["active_category"]]["include_keywords"]
    if cfg["sort_by"] not in ALLOWED_SORTS:
        cfg["sort_by"] = "posted_newest"
    return cfg


def save_filters(form_data: dict[str, Any]) -> dict[str, str]:
    cfg = dict(EMPTY_FILTERS)
    for key in EMPTY_FILTERS:
        if key in form_data and form_data[key] is not None:
            cfg[key] = _stringify_value(form_data[key])
    if cfg["active_category"] not in CATEGORY_PRESETS:
        cfg["active_category"] = DEFAULT_CATEGORY
    if cfg["sort_by"] not in ALLOWED_SORTS:
        cfg["sort_by"] = "posted_newest"

    with FILTERS_FILE.open("w", encoding="utf-8") as f:
        json.dump(cfg, f, indent=2, ensure_ascii=False)
    return cfg


def apply_category_preset(category_key: str) -> dict[str, str]:
    key = category_key if category_key in CATEGORY_PRESETS else DEFAULT_CATEGORY
    current = load_filters()
    preset = CATEGORY_PRESETS[key]
    updated = {
        "active_category": key,
        "include_keywords": preset["include_keywords"],
        "exclude_words": preset["exclude_words"],
        "min_hourly_rate": preset["min_hourly_rate"],
        "max_hourly_rate": preset["max_hourly_rate"],
        "min_budget": preset["min_budget"],
        "max_budget": preset["max_budget"],
        "min_client_spend": preset["min_client_spend"],
        "client_locations": preset["client_locations"],
        "min_connects": preset["min_connects"],
        "max_connects": preset["max_connects"],
        "sort_by": current.get("sort_by") if current.get("sort_by") in ALLOWED_SORTS else "posted_newest",
    }
    return save_filters(updated)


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
    sort_by = cfg.get("sort_by", "posted_newest")
    if sort_by not in ALLOWED_SORTS:
        sort_by = "posted_newest"

    matched: list[dict[str, Any]] = []
    for idx, job in enumerate(jobs):
        norm = _normalize_job_record(job, idx)
        haystack = f"{norm['title']} {norm['description']} {norm['attachments']}".lower()

        if inc_terms and not any(term in haystack for term in inc_terms):
            continue
        if exc_terms and any(term in haystack for term in exc_terms):
            continue

        hourly_low = norm["hourly_rate"]
        hourly_high = norm["hourly_rate_max"] if norm["hourly_rate_max"] is not None else hourly_low
        budget_val = norm["budget"]
        is_hourly = hourly_low is not None or norm["job_type"] == "hourly"
        is_fixed = budget_val is not None and not is_hourly

        if is_hourly and (min_rate is not None or max_rate is not None):
            if hourly_low is not None and hourly_high is not None:
                if min_rate is not None and hourly_high < min_rate:
                    continue
                if max_rate is not None and hourly_low > max_rate:
                    continue
        elif is_fixed and (min_budget is not None or max_budget is not None):
            if budget_val is not None:
                if min_budget is not None and budget_val < min_budget:
                    continue
                if max_budget is not None and budget_val > max_budget:
                    continue

        if min_spend is not None and norm["client_spend"] > 0 and norm["client_spend"] < min_spend:
            continue

        loc_hay = f"{norm['location']} {norm['client_country']}".lower()
        if allowed_locations and not any(loc in loc_hay for loc in allowed_locations):
            continue

        enriched = dict(norm)
        enriched["_posted_mins"] = _parse_posted_minutes(norm)
        enriched["_proposal_rank"] = _proposal_sort_rank(norm.get("proposals"))
        matched.append(enriched)

    if sort_by == "posted_newest":
        matched.sort(key=lambda j: j["_posted_mins"], reverse=False)
    elif sort_by == "posted_oldest":
        matched.sort(key=lambda j: j["_posted_mins"], reverse=True)
    elif sort_by == "proposals_low":
        matched.sort(key=lambda j: j["_proposal_rank"], reverse=False)
    elif sort_by == "proposals_high":
        matched.sort(key=lambda j: j["_proposal_rank"], reverse=True)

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


def parse_bulk_jobs_text(bulk_text: str, bulk_html: str = "", category: str = "") -> list[dict[str, Any]]:
    blocks = _split_pasted_job_blocks(bulk_text or "")
    if not blocks:
        return []

    job_links, all_links = _extract_html_links(bulk_html)
    used_job_urls: set[str] = set()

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
        posted_label = posted_match.group(1) if posted_match else "Not specified"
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

        desc = re.sub(r"\s+", " ", " ".join(desc_lines) if desc_lines else title).strip()
        job_url = _match_url_from_html_links(title, job_links, used_job_urls) or _extract_job_url(block, title)

        weekly_hours = _extract_weekly_hours(block)
        hourly_rate, hourly_rate_max = _extract_hourly_range(block)

        budget = None
        if hourly_rate is None:
            budget_match = re.search(
                r"(?:Est\.\s*budget|Budget|Fixed(?:-|\s)price)[^\d$]*\$\s*(\d+(?:,\d{3})*(?:\.\d+)?)",
                block,
                re.IGNORECASE,
            )
            if not budget_match:
                budget_match = re.search(
                    r"\b(?:Entry[\s-]?Level|Intermediate|Expert)\s+\$\s*(\d+(?:,\d{3})*(?:\.\d+)?)\b",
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
            r"Proposals?\s*[:\-]?\s*(Less\s+than\s+5|\d+\s*(?:to|-)\s*\d+|\d+\+?)",
            block,
            re.IGNORECASE,
        )
        proposals = prop_match.group(1).strip() if prop_match else "Not specified"

        loc_match = re.search(
            r"\bLocation\s+([A-Za-z ,]+?)(?=\s+(?:Entry[\s-]?Level|Intermediate|Expert|\$|[A-Z]))",
            block,
            re.IGNORECASE,
        )
        location = loc_match.group(1).strip() if loc_match else "Not specified"

        job_type = "hourly" if (hourly_rate is not None or bool(weekly_hours) or re.search(r"\bhourly\b", block, re.IGNORECASE)) else "fixed"
        budget_display = _format_budget_display(job_type, budget, hourly_rate, hourly_rate_max, weekly_hours)
        attachments_list = _extract_attachments_info(block, html_links=all_links)

        candidate = {
            "category": category,
            "title": title,
            "description": desc,
            "budget_display": budget_display,
            "weekly_hours": weekly_hours,
            "attachments": " | ".join(attachments_list),
            "job_url": job_url,
            "job_type": job_type,
            "budget": budget,
            "hourly_rate": hourly_rate,
            "hourly_rate_max": hourly_rate_max,
            "client_spend": client_spend,
            "proposals": proposals,
            "location": location,
            "client_country": location,
            "posted_minutes_ago": posted_mins,
            "posted_label": posted_label,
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


def replace_active_batch_jobs(bulk_text: str, bulk_html: str = "", category: str = "") -> tuple[int, list[str]]:
    parsed_jobs = parse_bulk_jobs_text(bulk_text, bulk_html=bulk_html, category=category)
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
        else:
            for field in (
                "category",
                "title",
                "description",
                "budget_display",
                "weekly_hours",
                "attachments",
                "job_url",
                "job_type",
                "budget",
                "hourly_rate",
                "hourly_rate_max",
            ):
                if norm.get(field) not in (None, ""):
                    existing_by_id[jid][field] = norm[field]

    save_jobs(list(existing_by_id.values()))
    save_batch_ids(batch_ids)
    return (len(batch_ids), batch_ids)


def _load_proposal_examples() -> str:
    if not EXAMPLES_FILE.exists():
        return ""
    try:
        with EXAMPLES_FILE.open("r", encoding="utf-8") as f:
            data = json.load(f)
        return json.dumps(data, indent=2, ensure_ascii=False)[:3000]
    except (json.JSONDecodeError, OSError):
        return ""


def generate_proposal_text(job: dict[str, Any], category_label: str = "") -> str:
    api_key = (os.environ.get("GEMINI_API_KEY") or "").strip()
    if not api_key:
        raise RuntimeError("GEMINI_API_KEY is not set. Configure GEMINI_API_KEY in environment variables.")
    if genai is None or types is None:
        raise RuntimeError("google-genai is not installed. Run: pip install --upgrade google-genai")

    examples_text = _load_proposal_examples()
    attachment_context = _extract_attachment_context_for_gemini(
        str(job.get("attachments") or ""),
        str(job.get("description") or ""),
    )

    prompt = (
        f"Category Focus: {category_label or job.get('category') or 'Design'}\n"
        f"Job Title: {job.get('title', 'Not specified')}\n"
        f"Budget / Rate & Weekly Commitment: {job.get('budget_display', 'Not specified')}\n"
        f"Job Link: {job.get('job_url', '')}\n"
        f"Job Description: {job.get('description', '')}\n"
    )
    if attachment_context:
        prompt += f"\nAttachments & Reference Details:\n{attachment_context}\n"

    prompt += (
        "\nCarefully review the job description AND any attachments/reference details above so your response addresses what the client is asking for. "
        "Write a concise, client-ready Upwork proposal tailored to this exact job and design category. "
        "Include 2 short bullet points on execution approach and a clear call to action."
    )
    if examples_text:
        prompt += f"\n\nReference Examples:\n{examples_text}"

    client = genai.Client(api_key=api_key)
    response = client.models.generate_content(
        model=GEMINI_MODEL_ID,
        contents=prompt,
        config=types.GenerateContentConfig(
            system_instruction="You are a senior designer reviewing job scopes and attachments to write clear, concise, high-converting Upwork proposals.",
        ),
    )
    return (response.text or "").strip()


# --- JSON API Routes (Web UI + Chrome Extension) ---

@app.route("/api/health", methods=["GET", "OPTIONS"])
def api_health():
    if request.method == "OPTIONS":
        return _add_cors_headers(app.make_response(("", 204)))
    return jsonify({"ok": True, "service": "upwork-job-filter", "model": GEMINI_MODEL_ID})


@app.route("/api/feed", methods=["GET", "OPTIONS"])
def api_feed():
    if request.method == "OPTIONS":
        return _add_cors_headers(app.make_response(("", 204)))
    cfg = load_filters()
    all_jobs = load_jobs()
    batch_jobs = get_active_batch_jobs(all_jobs)
    filtered = filter_and_sort_jobs(batch_jobs, cfg)
    return jsonify({
        "ok": True,
        "filters": cfg,
        "counts": {
            "batch": len(batch_jobs),
            "all": len(filtered),
        },
        "jobs": filtered,
    })


@app.route("/api/filters", methods=["POST", "OPTIONS"])
def api_save_filters():
    if request.method == "OPTIONS":
        return _add_cors_headers(app.make_response(("", 204)))
    data = request.get_json(silent=True) or {}
    current = load_filters()
    for k in EMPTY_FILTERS:
        if k in data:
            current[k] = _stringify_value(data.get(k))
    cfg = save_filters(current)
    return jsonify({"ok": True, "filters": cfg})


@app.route("/api/select-category", methods=["POST", "OPTIONS"])
def api_select_category():
    if request.method == "OPTIONS":
        return _add_cors_headers(app.make_response(("", 204)))
    cat = str((request.get_json(silent=True) or {}).get("category") or DEFAULT_CATEGORY).strip().lower()
    cfg = apply_category_preset(cat)
    jobs = filter_and_sort_jobs(get_active_batch_jobs(load_jobs()), cfg)
    return jsonify({"ok": True, "filters": cfg, "jobs": jobs})


@app.route("/api/sync-jobs", methods=["POST", "OPTIONS"])
def api_sync_jobs():
    if request.method == "OPTIONS":
        return _add_cors_headers(app.make_response(("", 204)))
    payload = request.get_json(silent=True) or {}
    cfg = load_filters()
    incoming_jobs = payload.get("jobs")
    if isinstance(incoming_jobs, list) and incoming_jobs:
        existing = load_jobs()
        existing_by_id = {str(j.get("id")): dict(j) for j in existing}
        batch_ids: list[str] = []
        for idx, raw in enumerate(incoming_jobs):
            if not isinstance(raw, dict):
                continue
            raw_with_cat = {**raw, "category": cfg.get("active_category", "")}
            norm = _normalize_job_record(raw_with_cat, idx)
            jid = str(norm["id"])
            batch_ids.append(jid)
            existing_by_id[jid] = norm
        save_jobs(list(existing_by_id.values()))
        save_batch_ids(batch_ids)
        batch_cnt = len(batch_ids)
    else:
        batch_cnt, _ = replace_active_batch_jobs(
            str(payload.get("bulk_text") or ""),
            bulk_html=str(payload.get("bulk_html") or ""),
            category=cfg.get("active_category", ""),
        )
    filtered = filter_and_sort_jobs(get_active_batch_jobs(load_jobs()), cfg)
    return jsonify({"ok": True, "batch_count": batch_cnt, "filtered_count": len(filtered), "jobs": filtered})


@app.route("/api/generate-proposal", methods=["POST", "OPTIONS"])
def api_generate_proposal():
    if request.method == "OPTIONS":
        return _add_cors_headers(app.make_response(("", 204)))
    job_id = str((request.get_json(silent=True) or {}).get("job_id") or "").strip()
    all_jobs = load_jobs()
    target = next((j for j in all_jobs if str(j.get("id")) == job_id), None)
    if not target:
        return jsonify({"ok": False, "error": "Job not found"}), 404
    cfg = load_filters()
    cat_label = CATEGORY_PRESETS.get(cfg.get("active_category", ""), {}).get("label", "")
    try:
        proposal = generate_proposal_text(target, category_label=cat_label)
        target["proposal_draft"] = proposal
        save_jobs(all_jobs)
        return jsonify({"ok": True, "job_id": job_id, "proposal": proposal})
    except Exception as exc:
        return jsonify({"ok": False, "error": str(exc)}), 500


# --- Homepage UI ---

HOME_TEMPLATE = """
<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8" />
  <title>Upwork Design Studio Filter</title>
  <style>
    :root {
      --bg-page: #FFFFFF;
      --bg-surface: #F8FAFC;
      --bg-muted: #F1F5F9;
      --border-subtle: #E2E8F0;
      --border-strong: #CBD5E1;
      --text-primary: #0F172A;
      --text-secondary: #475569;
      --text-muted: #64748B;
      --btn-dark: #0F172A;
      --btn-dark-hover: #1E293B;
      --accent-sage-bg: #ECFDF5;
      --accent-sage-text: #065F46;
      --accent-sage-border: #A7F3D0;
      --accent-rose-bg: #FEF2F2;
      --accent-rose-text: #991B1B;
      --accent-rose-border: #FECACA;
    }
    * { box-sizing: border-box; }
    body {
      font-family: "Segoe UI", Inter, Arial, sans-serif;
      margin: 0;
      padding: 24px 20px 48px;
      background: var(--bg-page);
      color: var(--text-primary);
      line-height: 1.5;
    }
    .page-shell { max-width: 1400px; margin: 0 auto; }
    .header {
      display: flex; justify-content: space-between; align-items: center; gap: 16px; flex-wrap: wrap;
      background: var(--bg-surface); border: 1px solid var(--border-subtle); border-radius: 14px;
      padding: 16px 22px; margin-bottom: 22px;
    }
    .header h2 { margin: 0; font-size: 20px; font-weight: 700; }
    .header p { margin: 2px 0 0; font-size: 13px; color: var(--text-muted); }
    .btn-nav {
      background: var(--bg-page); color: var(--text-primary); border: 1px solid var(--border-strong);
      padding: 8px 14px; border-radius: 8px; text-decoration: none; font-weight: 600; font-size: 13px;
    }
    .btn-nav:hover { background: var(--bg-muted); }
    .layout { display: grid; grid-template-columns: 325px minmax(0, 1fr); gap: 22px; align-items: start; }
    .panel {
      background: var(--bg-surface); border: 1px solid var(--border-subtle); border-radius: 14px;
      padding: 18px; margin-bottom: 18px;
    }
    h3 { margin: 0 0 12px; font-size: 15px; font-weight: 700; }
    .cat-btn-group { display: flex; flex-direction: column; gap: 10px; }
    .cat-btn {
      width: 100%; text-align: left; padding: 12px 14px; border-radius: 10px;
      border: 1px solid var(--border-strong); background: var(--bg-page); color: var(--text-primary);
      font-weight: 700; font-size: 13.5px; cursor: pointer; transition: all 0.15s ease;
    }
    .cat-btn:hover { background: var(--bg-muted); }
    .cat-btn.active {
      background: var(--btn-dark); color: #FFFFFF; border-color: var(--btn-dark);
    }
    .field { margin-bottom: 12px; }
    .field label { display: block; font-size: 12px; font-weight: 600; color: var(--text-secondary); margin-bottom: 4px; }
    .range-row { display: flex; gap: 8px; align-items: center; color: var(--text-muted); }
    input, select, .rich-paste-box {
      width: 100%; padding: 8px 10px; border: 1px solid var(--border-strong); background: var(--bg-page);
      color: var(--text-primary); border-radius: 8px; font-size: 13px;
    }
    .rich-paste-box {
      min-height: 110px; max-height: 190px; overflow-y: auto; white-space: pre-wrap; word-break: break-word; cursor: text;
    }
    .rich-paste-box:empty::before { content: attr(data-placeholder); color: var(--text-muted); pointer-events: none; }
    .btn-dark-full {
      background: var(--btn-dark); color: #FFFFFF; border: 1px solid var(--btn-dark); padding: 9px 14px;
      border-radius: 8px; cursor: pointer; font-weight: 600; font-size: 13px; width: 100%;
    }
    .btn-dark-full:hover { background: var(--btn-dark-hover); }
    .btn-outline-full {
      background: var(--bg-page); color: var(--text-primary); border: 1px solid var(--border-strong); padding: 8px 12px;
      border-radius: 8px; cursor: pointer; font-weight: 600; font-size: 12.5px; width: 100%; margin-top: 8px;
    }
    .btn-outline-full:hover { background: var(--bg-muted); }
    .btn-dark {
      background: var(--btn-dark); color: #FFFFFF; border: 1px solid var(--btn-dark); padding: 7px 12px;
      border-radius: 8px; cursor: pointer; font-weight: 600; font-size: 12px; white-space: nowrap;
    }
    .btn-dark:hover { background: var(--btn-dark-hover); }
    .link-btn {
      display: inline-block; background: var(--bg-page); color: var(--text-primary); border: 1px solid var(--border-strong);
      padding: 6px 11px; border-radius: 7px; text-decoration: none; font-weight: 600; font-size: 12px; white-space: nowrap;
    }
    .link-btn:hover { background: var(--bg-muted); }
    .top-bar {
      display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 12px;
      background: var(--bg-surface); border: 1px solid var(--border-subtle); border-radius: 14px;
      padding: 14px 18px; margin-bottom: 16px;
    }
    .table-wrap {
      background: var(--bg-surface); border: 1px solid var(--border-subtle); border-radius: 14px;
      overflow-x: auto;
    }
    table.jobs-table {
      width: 100%; border-collapse: collapse; background: var(--bg-page); font-size: 13px;
    }
    table.jobs-table th {
      text-align: left; padding: 12px 14px; background: var(--bg-muted); color: var(--text-secondary);
      font-size: 12px; font-weight: 700; border-bottom: 1px solid var(--border-subtle);
    }
    table.jobs-table td {
      padding: 14px; border-bottom: 1px solid var(--border-subtle); vertical-align: top;
    }
    .col-desc { min-width: 340px; max-width: 560px; }
    .col-budget { min-width: 170px; font-weight: 600; }
    .col-link { min-width: 105px; white-space: nowrap; }
    .col-proposal { min-width: 190px; }
    .job-title { font-weight: 700; font-size: 14px; color: var(--text-primary); margin-bottom: 4px; }
    .job-desc { color: var(--text-secondary); font-size: 13px; line-height: 1.5; }
    .attach-note { margin-top: 6px; font-size: 11.5px; color: var(--text-muted); word-break: break-all; }
    .proposal-box {
      margin-top: 10px; background: var(--bg-surface); border: 1px solid var(--border-strong);
      border-radius: 8px; padding: 10px 12px; white-space: pre-wrap; font-size: 12.5px; color: var(--text-primary);
    }
    .status {
      font-size: 12px; color: var(--accent-sage-text); background: var(--accent-sage-bg);
      border: 1px solid var(--accent-sage-border); padding: 8px 12px; border-radius: 8px; margin-top: 10px; font-weight: 500;
    }
    .err {
      font-size: 12.5px; color: var(--accent-rose-text); background: var(--accent-rose-bg);
      border: 1px solid var(--accent-rose-border); padding: 10px 14px; border-radius: 8px; margin-bottom: 12px; font-weight: 500;
    }
    .hint { font-size: 11.5px; color: var(--text-muted); margin-top: 5px; }
    @media (max-width: 960px) { .layout { grid-template-columns: 1fr; } }
  </style>
</head>
<body>
  <div class="page-shell">
    <div class="header">
      <div>
        <h2>Upwork Design Studio Filter — {{ active_category_label }}</h2>
        <p>Select a category on the left, review hourly ranges &amp; weekly hours, and generate proposals using job scope + attachments.</p>
      </div>
      <div>
        <a class="btn-nav" href="{{ url_for('download_excel_route') }}">Download Excel</a>
      </div>
    </div>

    <div class="layout">
      <div>
        <div class="panel">
          <h3>1. Select Design Category</h3>
          <div class="cat-btn-group">
            <form method="post" action="{{ url_for('select_category_route') }}" style="margin:0;">
              <input type="hidden" name="category" value="presentation" />
              <button class="cat-btn {% if cfg.active_category == 'presentation' %}active{% endif %}" type="submit">
                Presentation Design
              </button>
            </form>
            <form method="post" action="{{ url_for('select_category_route') }}" style="margin:0;">
              <input type="hidden" name="category" value="graphic" />
              <button class="cat-btn {% if cfg.active_category == 'graphic' %}active{% endif %}" type="submit">
                Graphic Design
              </button>
            </form>
            <form method="post" action="{{ url_for('select_category_route') }}" style="margin:0;">
              <input type="hidden" name="category" value="word" />
              <button class="cat-btn {% if cfg.active_category == 'word' %}active{% endif %}" type="submit">
                Word Document Design
              </button>
            </form>
          </div>
          {% if category_msg %}
            <div class="status">{{ category_msg }}</div>
          {% endif %}
        </div>

        <form class="panel" method="post" action="{{ url_for('save_filters_route') }}">
          <h3>{{ active_category_label }} Filters</h3>
          <input type="hidden" name="active_category" value="{{ cfg.active_category }}" />

          <div class="field">
            <label for="include_keywords">Include Keywords (comma-separated)</label>
            <input id="include_keywords" name="include_keywords" type="text" value="{{ cfg.include_keywords }}" />
          </div>

          <div class="field">
            <label for="exclude_words">Exclude Words (comma-separated)</label>
            <input id="exclude_words" name="exclude_words" type="text" value="{{ cfg.exclude_words }}" placeholder="Optional exclude words..." />
          </div>

          <div class="field">
            <label>Hourly Rate ($/hr)</label>
            <div class="range-row">
              <input name="min_hourly_rate" type="number" step="1" min="0" value="{{ cfg.min_hourly_rate }}" placeholder="Min $/hr" />
              <span>–</span>
              <input name="max_hourly_rate" type="number" step="1" min="0" value="{{ cfg.max_hourly_rate }}" placeholder="Max $/hr" />
            </div>
          </div>

          <div class="field">
            <label>Fixed Budget ($ USD)</label>
            <div class="range-row">
              <input name="min_budget" type="number" step="1" min="0" value="{{ cfg.min_budget }}" placeholder="Min $" />
              <span>–</span>
              <input name="max_budget" type="number" step="1" min="0" value="{{ cfg.max_budget }}" placeholder="Max $" />
            </div>
          </div>

          <div class="field">
            <label for="min_client_spend">Min Client Spendings ($ USD)</label>
            <input id="min_client_spend" name="min_client_spend" type="number" step="1" min="0" value="{{ cfg.min_client_spend }}" placeholder="Any" />
          </div>

          <div class="field">
            <label for="client_locations">Client Locations / Countries</label>
            <input id="client_locations" name="client_locations" type="text" value="{{ cfg.client_locations }}" placeholder="Any country" />
          </div>

          <input type="hidden" name="sort_by" value="{{ cfg.sort_by }}" />
          <button class="btn-dark-full" type="submit" name="overwrite_action" value="1">Overwrite Filters</button>
          <button class="btn-outline-full" type="submit" name="reset_preset" value="1">Reset to Default {{ active_category_label }} Preset</button>
          {% if saved_msg %}
            <div class="status">{{ saved_msg }}</div>
          {% endif %}
        </form>

        <form id="bulk_paste_form" class="panel" method="post" action="{{ url_for('bulk_paste_route') }}">
          <h3>2. Bulk Paste Jobs</h3>
          <div class="field">
            <label for="bulk_rich_box">Paste copied Upwork job listings here</label>
            <div
              id="bulk_rich_box"
              class="rich-paste-box"
              contenteditable="true"
              role="textbox"
              aria-multiline="true"
              data-placeholder="Paste copied Upwork job listings here..."
            ></div>
            <input type="hidden" id="bulk_text_input" name="bulk_text" />
            <input type="hidden" id="bulk_html_input" name="bulk_html" />
            <div id="link_detect_hint" class="hint">Hyperlinks and attachment links are preserved automatically when pasted from Chrome.</div>
          </div>
          <button class="btn-dark-full" type="submit">Load &amp; Filter Jobs</button>
          {% if bulk_msg %}
            <div class="status">{{ bulk_msg }}</div>
          {% endif %}
        </form>
      </div>

      <div>
        {% if not api_key_set %}
          <div class="err">
            GEMINI_API_KEY is not set. Add GEMINI_API_KEY in your environment variables to generate proposals.
          </div>
        {% endif %}
        {% if error_msg %}
          <div class="err">{{ error_msg }}</div>
        {% endif %}

        <div class="top-bar">
          <div>
            <strong>{{ active_category_label }}</strong> —
            <strong>{{ jobs|length }}</strong> matching job(s)
            <span style="color:var(--text-muted); font-size:12.5px;">({{ current_batch_count }} in current paste)</span>
          </div>

          <form method="post" action="{{ url_for('save_filters_route') }}" style="display:flex; align-items:center; gap:8px; margin:0;">
            {% for k, v in cfg.items() %}
              {% if k != 'sort_by' %}
                <input type="hidden" name="{{ k }}" value="{{ v }}" />
              {% endif %}
            {% endfor %}
            <label for="sort_by" style="font-size:13px; font-weight:600;">Sort:</label>
            <select id="sort_by" name="sort_by" onchange="this.form.submit()" style="width:auto;">
              <option value="posted_newest" {% if cfg.sort_by == 'posted_newest' %}selected{% endif %}>Newest First</option>
              <option value="posted_oldest" {% if cfg.sort_by == 'posted_oldest' %}selected{% endif %}>Oldest First</option>
              <option value="proposals_low" {% if cfg.sort_by == 'proposals_low' %}selected{% endif %}>Proposals: Low to High</option>
              <option value="proposals_high" {% if cfg.sort_by == 'proposals_high' %}selected{% endif %}>Proposals: High to Low</option>
            </select>
          </form>
        </div>

        <div class="table-wrap">
          <table class="jobs-table">
            <thead>
              <tr>
                <th>Job Description</th>
                <th>Budget</th>
                <th>Post Link</th>
                <th>Proposal</th>
              </tr>
            </thead>
            <tbody>
              {% for job in jobs %}
                <tr>
                  <td class="col-desc">
                    <div class="job-title">{{ job.title }}</div>
                    <div class="job-desc">{{ job.description }}</div>
                    {% if job.attachments %}
                      <div class="attach-note"><strong>Attachments:</strong> {{ job.attachments }}</div>
                    {% endif %}
                  </td>
                  <td class="col-budget">{{ job.budget_display }}</td>
                  <td class="col-link">
                    <a class="link-btn" href="{{ job.job_url }}" target="_blank" rel="noopener noreferrer">Open Job</a>
                  </td>
                  <td class="col-proposal">
                    <form method="post" action="{{ url_for('generate_proposal_route') }}" style="margin:0;">
                      <input type="hidden" name="job_id" value="{{ job.id }}" />
                      <button class="btn-dark" type="submit">Generate Proposal</button>
                    </form>
                    {% set active_draft = proposal_text if (generated_job_id == job.id and proposal_text) else job.proposal_draft %}
                    {% if active_draft %}
                      <div class="proposal-box">{{ active_draft }}</div>
                    {% endif %}
                  </td>
                </tr>
              {% else %}
                <tr>
                  <td colspan="4" style="text-align:center; padding:24px; color:var(--text-muted);">
                    No jobs match <strong>{{ active_category_label }}</strong> with current filters. Click <strong>Overwrite Filters</strong> to adjust or select another category on the left.
                  </td>
                </tr>
              {% endfor %}
            </tbody>
          </table>
        </div>
      </div>
    </div>
  </div>

  <script>
    (function () {
      const box = document.getElementById("bulk_rich_box");
      const form = document.getElementById("bulk_paste_form");
      const textInput = document.getElementById("bulk_text_input");
      const htmlInput = document.getElementById("bulk_html_input");
      const hint = document.getElementById("link_detect_hint");

      function updateLinkHint() {
        const anchors = box.querySelectorAll('a[href*="/jobs/"]');
        if (anchors.length > 0) {
          hint.textContent = "Detected " + anchors.length + " direct job hyperlink(s) in pasted content.";
        }
      }

      box.addEventListener("paste", function () {
        setTimeout(updateLinkHint, 30);
      });

      form.addEventListener("submit", function () {
        textInput.value = box.innerText || "";
        htmlInput.value = box.innerHTML || "";
      });
    })();
  </script>
</body>
</html>
"""


def _render_home(
    *,
    saved_msg: str = "",
    category_msg: str = "",
    bulk_msg: str = "",
    error_msg: str = "",
    generated_job_id: str | None = None,
    proposal_text: str | None = None,
):
    cfg = load_filters()
    cat_key = cfg.get("active_category") if cfg.get("active_category") in CATEGORY_PRESETS else DEFAULT_CATEGORY
    cat_label = CATEGORY_PRESETS[cat_key]["label"]
    all_jobs = load_jobs()
    batch_jobs = get_active_batch_jobs(all_jobs)
    matched_jobs = filter_and_sort_jobs(batch_jobs, cfg)

    return render_template_string(
        HOME_TEMPLATE,
        cfg=cfg,
        active_category_label=cat_label,
        jobs=matched_jobs,
        current_batch_count=len(batch_jobs),
        saved_msg=saved_msg,
        category_msg=category_msg,
        bulk_msg=bulk_msg,
        error_msg=error_msg,
        api_key_set=bool((os.environ.get("GEMINI_API_KEY") or "").strip()),
        generated_job_id=generated_job_id,
        proposal_text=proposal_text,
    )


@app.route("/", methods=["GET"])
def index():
    cat_key = (request.args.get("cat") or "").strip().lower()
    category_msg = ""
    if cat_key in CATEGORY_PRESETS:
        apply_category_preset(cat_key)
        category_msg = f"Switched to {CATEGORY_PRESETS[cat_key]['label']} with budget filters applied."
    saved_msg = ""
    if request.args.get("saved") == "1":
        saved_msg = "Filters overwritten and applied."
    elif request.args.get("saved") == "reset":
        saved_msg = "Reset to category default filters."
    batch_cnt = request.args.get("batch_cnt")
    bulk_msg = f"Loaded {batch_cnt} job(s) from paste." if batch_cnt is not None else ""
    error_msg = request.args.get("error") or ""
    return _render_home(
        saved_msg=saved_msg,
        category_msg=category_msg,
        bulk_msg=bulk_msg,
        error_msg=error_msg,
    )


@app.route("/select-category", methods=["POST"])
def select_category_route():
    cat = (request.form.get("category") or DEFAULT_CATEGORY).strip().lower()
    cfg = apply_category_preset(cat)
    return redirect(url_for("index", cat=cfg["active_category"]))


@app.route("/save-filters", methods=["POST"])
def save_filters_route():
    current = load_filters()
    active_cat = (request.form.get("active_category") or current.get("active_category") or DEFAULT_CATEGORY).strip().lower()
    if active_cat not in CATEGORY_PRESETS:
        active_cat = DEFAULT_CATEGORY

    if request.form.get("reset_preset") == "1":
        apply_category_preset(active_cat)
        return redirect(url_for("index", saved="reset"))

    current["active_category"] = active_cat
    for key in EMPTY_FILTERS:
        if key != "active_category" and key in request.form:
            current[key] = request.form.get(key, "")
    save_filters(current)
    return redirect(url_for("index", saved="1"))


@app.route("/bulk-paste", methods=["POST"])
def bulk_paste_route():
    cfg = load_filters()
    bulk_text = request.form.get("bulk_text", "")
    bulk_html = request.form.get("bulk_html", "")
    batch_cnt, _ = replace_active_batch_jobs(
        bulk_text,
        bulk_html=bulk_html,
        category=cfg.get("active_category", ""),
    )
    return redirect(url_for("index", batch_cnt=str(batch_cnt)))


@app.route("/generate-proposal", methods=["POST"])
@app.route("/generate-proposal/<job_id>", methods=["POST"])
def generate_proposal_route(job_id=None):
    target_id = (job_id or request.form.get("job_id") or "").strip()
    all_jobs = load_jobs()
    target_job = next((j for j in all_jobs if str(j.get("id")) == target_id), None)
    cfg = load_filters()
    cat_label = CATEGORY_PRESETS.get(cfg.get("active_category", ""), {}).get("label", "")

    proposal_text = None
    error_msg = ""
    if target_job is None:
        error_msg = "Selected job was not found."
    else:
        try:
            proposal_text = generate_proposal_text(target_job, category_label=cat_label)
            target_job["proposal_draft"] = proposal_text
            save_jobs(all_jobs)
        except Exception as exc:
            error_msg = str(exc)

    return _render_home(
        error_msg=error_msg,
        generated_job_id=target_id,
        proposal_text=proposal_text,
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


if __name__ == "__main__":
    port = int(os.environ.get("PORT", 8000))
    print(f"Studio Filter running at http://127.0.0.1:{port}")
    app.run(host="0.0.0.0", port=port, debug=False)
