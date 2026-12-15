import hashlib
import html
import json
import os
import re
import urllib.parse
import urllib.request
from html.parser import HTMLParser
from pathlib import Path
from typing import Any
from urllib.parse import quote_plus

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
SUBSCRIBERS_FILE = DATA_DIR / "alert_subscribers.json"

GEMINI_MODEL_ID = "gemini-3.5-flash-lite"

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

ALLOWED_SORTS = {
    "posted_newest",
    "posted_oldest",
    "proposals_low",
    "proposals_high",
}

ALLOWED_TABS = {
    "all",
    "high_prospect",
    "low_prospect",
    "hired",
    "disregarded",
}

EXCEL_HEADERS = [
    "id",
    "title",
    "description",
    "summary",
    "job_url",
    "hires_info",
    "has_hires",
    "job_type",
    "budget",
    "hourly_rate",
    "avg_hourly_rate",
    "client_spend",
    "client_rating",
    "payment_verified",
    "member_since",
    "proposals",
    "location",
    "client_country",
    "experience_level",
    "project_type",
    "connects",
    "posted_minutes_ago",
    "posted_label",
    "skills",
    "accepted",
    "disregarded",
    "prospect_score",
    "prospect_tier",
    "prospect_reason",
    "proposal_draft",
    "client_expectation_summary",
    "alert_sent",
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


# --- Alert Subscribers Storage & Dispatch (WhatsApp CallMeBot + Telegram Bot) ---

def load_subscribers() -> list[dict[str, Any]]:
    if not SUBSCRIBERS_FILE.exists():
        return []
    try:
        with SUBSCRIBERS_FILE.open("r", encoding="utf-8") as f:
            data = json.load(f)
        if isinstance(data, list):
            cleaned: list[dict[str, Any]] = []
            for item in data:
                if isinstance(item, dict) and item.get("target"):
                    cleaned.append({
                        "id": str(item.get("id") or hashlib.md5(str(item.get("target")).encode("utf-8")).hexdigest()[:10]),
                        "name": str(item.get("name") or "Team Member").strip(),
                        "channel": str(item.get("channel") or "whatsapp").strip().lower(),
                        "target": str(item.get("target") or "").strip(),
                        "credential": str(item.get("credential") or "").strip(),
                        "active": bool(item.get("active", True)),
                    })
            return cleaned
    except (json.JSONDecodeError, OSError):
        pass
    return []


def save_subscribers(subscribers: list[dict[str, Any]]) -> None:
    with SUBSCRIBERS_FILE.open("w", encoding="utf-8") as f:
        json.dump(subscribers, f, indent=2, ensure_ascii=False)


def _send_single_whatsapp(phone: str, apikey: str, message: str) -> tuple[bool, str]:
    clean_phone = re.sub(r"[^0-9+]", "", phone or "")
    effective_key = (apikey or os.environ.get("WHATSAPP_APIKEY") or "").strip()
    if not clean_phone or not effective_key:
        return False, "Missing WhatsApp phone or CallMeBot API key."
    encoded_msg = urllib.parse.quote(message[:1000])
    url = (
        f"https://api.callmebot.com/whatsapp.php"
        f"?phone={urllib.parse.quote(clean_phone)}&text={encoded_msg}&apikey={urllib.parse.quote(effective_key)}"
    )
    try:
        with urllib.request.urlopen(url, timeout=12) as resp:
            body = resp.read().decode("utf-8", errors="ignore")
        return True, body[:120] or "Sent"
    except Exception as exc:
        return False, str(exc)


def _send_single_telegram(chat_id: str, bot_token: str, message: str) -> tuple[bool, str]:
    clean_chat = (chat_id or "").strip()
    effective_token = (bot_token or os.environ.get("TELEGRAM_BOT_TOKEN") or "").strip()
    if not clean_chat or not effective_token:
        return False, "Missing Telegram Chat ID or Bot Token."
    api_url = f"https://api.telegram.org/bot{effective_token}/sendMessage"
    payload = urllib.parse.urlencode({
        "chat_id": clean_chat,
        "text": message[:3500],
        "disable_web_page_preview": "true",
    }).encode("utf-8")
    req = urllib.request.Request(api_url, data=payload, method="POST")
    try:
        with urllib.request.urlopen(req, timeout=12) as resp:
            resp.read()
        return True, "Sent"
    except Exception as exc:
        return False, str(exc)


def broadcast_alert_message(message: str) -> tuple[int, int]:
    subscribers = [s for s in load_subscribers() if s.get("active", True)]
    env_phone = (os.environ.get("WHATSAPP_PHONE") or "").strip()
    env_key = (os.environ.get("WHATSAPP_APIKEY") or "").strip()
    if env_phone and env_key and not any(s.get("target") == env_phone for s in subscribers):
        subscribers.append({
            "id": "env-default",
            "name": "Env Default",
            "channel": "whatsapp",
            "target": env_phone,
            "credential": env_key,
            "active": True,
        })

    sent_ok = 0
    sent_fail = 0
    for sub in subscribers:
        ch = sub.get("channel", "whatsapp")
        if ch == "telegram":
            ok, _ = _send_single_telegram(sub.get("target", ""), sub.get("credential", ""), message)
        else:
            ok, _ = _send_single_whatsapp(sub.get("target", ""), sub.get("credential", ""), message)
        if ok:
            sent_ok += 1
        else:
            sent_fail += 1
    return sent_ok, sent_fail


def notify_prospective_jobs(all_jobs: list[dict[str, Any]], target_ids: set[str] | None = None) -> tuple[list[dict[str, Any]], int]:
    active_subs = [s for s in load_subscribers() if s.get("active", True)]
    has_env = bool((os.environ.get("WHATSAPP_PHONE") or "").strip() and (os.environ.get("WHATSAPP_APIKEY") or "").strip())
    if not active_subs and not has_env:
        return all_jobs, 0

    alerts_sent_count = 0
    updated_jobs: list[dict[str, Any]] = []
    for job in all_jobs:
        item = dict(job)
        jid = str(item.get("id"))
        in_scope = (target_ids is None) or (jid in target_ids)
        is_high = (item.get("prospect_tier") == "high_prospect") or ((_parse_int(item.get("prospect_score")) or 0) >= 60)
        already_alerted = _parse_bool(item.get("alert_sent"))
        is_disregarded = _parse_bool(item.get("disregarded"))

        if in_scope and is_high and not already_alerted and not is_disregarded:
            rate_part = (
                f"${item.get('hourly_rate')}/hr"
                if item.get("hourly_rate") is not None
                else (f"${item.get('budget')} Fixed" if item.get("budget") is not None else "Rate N/A")
            )
            msg = (
                f"New High-Prospect Upwork Job (Fit: {item.get('prospect_score')}/100)\n"
                f"Title: {item.get('title')}\n"
                f"Budget: {rate_part} | Client Spend: ${_parse_spend_usd(item.get('client_spend')):,.0f}\n"
                f"Country: {item.get('client_country') or 'Not specified'} | Proposals: {item.get('proposals') or 'N/A'}\n"
                f"Link: {item.get('job_url') or 'https://www.upwork.com/nx/search/jobs/'}"
            )
            ok_cnt, _ = broadcast_alert_message(msg)
            if ok_cnt > 0:
                item["alert_sent"] = True
                alerts_sent_count += 1
        updated_jobs.append(item)

    if alerts_sent_count > 0:
        save_jobs(updated_jobs)
    return updated_jobs, alerts_sent_count


class _AnchorExtractor(HTMLParser):
    def __init__(self) -> None:
        super().__init__()
        self.links: list[dict[str, str]] = []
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
            if "upwork.com" in href.lower() and ("/jobs/" in href.lower() or "~0" in href.lower()):
                self.links.append({"href": href, "text": text})
            self._current_href = None
            self._text_parts = []


def _extract_html_job_links(bulk_html: str) -> list[dict[str, str]]:
    if not bulk_html or "<a" not in bulk_html.lower():
        return []
    parser = _AnchorExtractor()
    try:
        parser.feed(bulk_html)
        parser.close()
    except Exception:
        return []
    deduped: list[dict[str, str]] = []
    seen: set[str] = set()
    for item in parser.links:
        href = item.get("href", "").strip()
        if href and href not in seen:
            seen.add(href)
            deduped.append({"href": href, "text": item.get("text", "").strip()})
    return deduped


def _match_url_from_html_links(
    title: str,
    block: str,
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


def _parse_bool(val: Any) -> bool:
    if isinstance(val, bool):
        return val
    if val is None:
        return False
    return str(val).strip().lower() in {"true", "1", "yes", "y"}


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


def _normalize_country(location_raw: str) -> str:
    loc = re.sub(r"\s+", " ", (location_raw or "").strip())
    if not loc or loc.lower() in {"not specified", "n/a", "remote", "unknown"}:
        return "Not specified"

    country_map = {
        "us": "United States",
        "u.s.": "United States",
        "u.s.a.": "United States",
        "usa": "United States",
        "united states": "United States",
        "uk": "United Kingdom",
        "u.k.": "United Kingdom",
        "united kingdom": "United Kingdom",
        "ca": "Canada",
        "canada": "Canada",
        "au": "Australia",
        "australia": "Australia",
        "in": "India",
        "india": "India",
        "de": "Germany",
        "germany": "Germany",
        "fr": "France",
        "france": "France",
        "ae": "United Arab Emirates",
        "uae": "United Arab Emirates",
        "united arab emirates": "United Arab Emirates",
        "sa": "Saudi Arabia",
        "saudi arabia": "Saudi Arabia",
        "sg": "Singapore",
        "singapore": "Singapore",
        "nl": "Netherlands",
        "netherlands": "Netherlands",
        "ph": "Philippines",
        "philippines": "Philippines",
        "pk": "Pakistan",
        "pakistan": "Pakistan",
    }

    low = loc.lower()
    if low in country_map:
        return country_map[low]

    parts = [p.strip() for p in loc.split(",") if p.strip()]
    if len(parts) >= 2:
        last_low = parts[-1].lower()
        if last_low in country_map:
            return country_map[last_low]
        return parts[-1].title()

    return loc.title()


def _extract_client_rating(text: str) -> str:
    if not text:
        return "Not specified"
    m1 = re.search(r"([0-5](?:\.\d+)?)\s*(?:out\s+of\s+5|/5|★|stars?)", text, re.IGNORECASE)
    if m1:
        return f"{m1.group(1)} / 5"
    m2 = re.search(r"\b(?:Rating|Client\s+rating)\s*[:\-]?\s*([0-5](?:\.\d+)?)\b", text, re.IGNORECASE)
    if m2:
        return f"{m2.group(1)} / 5"
    return "Not specified"


def _extract_payment_verification(text: str) -> tuple[bool, str]:
    low = (text or "").lower()
    verified = ("payment verified" in low) and ("unverified" not in low) and ("not verified" not in low)
    since_match = re.search(
        r"Member\s+since\s+([A-Za-z]{3,9}\s+\d{1,2},\s+\d{4}|[A-Za-z]{3,9}\s+\d{4}|\d{4})",
        text or "",
        re.IGNORECASE,
    )
    member_since = since_match.group(1).strip() if since_match else "Not specified"
    return verified, member_since


def _extract_experience_level(text: str) -> str:
    low = (text or "").lower()
    if re.search(r"\bentry[\s-]?level\b", low):
        return "Entry Level"
    if re.search(r"\bintermediate\b", low):
        return "Intermediate"
    if re.search(r"\bexpert\b", low):
        return "Expert"
    return "Not specified"


def _extract_project_type(text: str, job_type: str) -> str:
    low = (text or "").lower()
    if "presentation" in low or "pitch deck" in low or "powerpoint" in low or "google slides" in low:
        return "Presentation Design"
    if "ongoing" in low or "long term" in low or "long-term" in low:
        return "Ongoing Project"
    if "one-time" in low or "one time" in low or "single" in low:
        return "One-time Project"
    return "Hourly Contract" if job_type == "hourly" else "Fixed-price Project"


def _strip_metadata_from_scope(raw_text: str) -> str:
    text = html.unescape(raw_text or "")
    text = re.sub(r"\s+", " ", text).strip()
    if not text:
        return ""

    patterns_to_remove = [
        r"\b(?:Featured\s+)?Posted\s+\d+\s*(?:minute|min|hour|hr|day|week|month)s?\s+ago\b",
        r"\bPayment\s+(?:unverified|verified|not\s+verified)\b",
        r"\bMember\s+since\s+[A-Za-z]{3,9}\s+\d{1,2},\s+\d{4}\b",
        r"\bMember\s+since\s+[A-Za-z]{3,9}\s+\d{4}\b",
        r"\b\d+(?:\.\d+)?\s*(?:out\s+of\s+5|/5)\s*(?:of\s+\d+\s+reviews?)?\b",
        r"\b\d+\s+reviews?\b",
        r"\b\$\s*[\d,]+(?:\.\d+)?\s*[km]?\+?\s*(?:total\s+spent|spent)\b",
        r"\bEst\.\s*budget\s*:\s*\$[\d,]+(?:\.\d+)?\b",
        r"\bFixed(?:-|\s)price\b",
        r"\bHourly\s*:\s*\$[\d,.]+(?:\s*-\s*\$[\d,.]+)?(?:/hr)?\b",
        r"\bEst\.\s*time\s*:\s*[^.,;]+",
        r"\b(?:Less\s+than\s+5|\d+\s*(?:to|-)\s*\d+|\d+\+?)\s+proposals?\b",
        r"\bProposals?\s*:\s*(?:Less\s+than\s+5|\d+\s*(?:to|-)\s*\d+|\d+\+?)\b",
        r"\b\d+\s+connects?\b",
        r"\bLocation\s+[A-Za-z ,]+?(?=\s+(?:Entry[\s-]?Level|Intermediate|Expert|\$|[A-Z][a-z]+|\Z))",
        r"\b(?:Entry[\s-]?Level|Intermediate|Expert)\b",
    ]

    cleaned = text
    for pat in patterns_to_remove:
        cleaned = re.sub(pat, " ", cleaned, flags=re.IGNORECASE)

    cleaned = re.sub(r"\s*[|•·]\s*", " ", cleaned)
    cleaned = re.sub(r"\s{2,}", " ", cleaned).strip(" ,.-")
    return cleaned


def _build_bullet_summary_fallback(title: str, clean_scope: str) -> str:
    source = clean_scope.strip() or (title or "").strip()
    if not source:
        return "• Scope details not provided in listing."

    parts = [
        p.strip(" •●▪▸-")
        for p in re.split(r"(?<=[.!?])\s+|\s*[•●▪▸]\s*|\s*;\s*", source)
        if len(p.strip(" •●▪▸-")) >= 12
    ]
    if not parts:
        parts = [source[:180].strip()]

    bullets: list[str] = []
    for part in parts[:5]:
        clipped = part if len(part) <= 155 else part[:152].rsplit(" ", 1)[0] + "..."
        bullets.append(f"• {clipped}")
    return "\n".join(bullets)


def condense_scope_into_pointers(title: str, clean_scope: str) -> str:
    fallback = _build_bullet_summary_fallback(title, clean_scope)
    api_key = (os.environ.get("GEMINI_API_KEY") or "").strip()
    if not clean_scope.strip() or not api_key or genai is None or types is None:
        return fallback

    prompt = (
        "Summarize what the client wants in 3 to 5 crisp, scannable bullet points.\n"
        "Rules:\n"
        "- Focus strictly on deliverables, goals, requirements, and client expectations.\n"
        "- Do NOT include payment verification, member since, rating, spend, proposals, connects, or budget numbers.\n"
        "- Start each line with '• '.\n\n"
        f"Job Title: {title}\n"
        f"Full Scope:\n{clean_scope}"
    )

    try:
        client = genai.Client(api_key=api_key)
        response = client.models.generate_content(
            model=GEMINI_MODEL_ID,
            contents=prompt,
            config=types.GenerateContentConfig(
                system_instruction="Condense job scopes into crisp bullet points starting with '• '. No metadata or money amounts.",
            ),
        )
        raw_out = (response.text or "").strip()
        if raw_out:
            bullets: list[str] = []
            for line in raw_out.splitlines():
                cleaned = re.sub(r"^(?:•|-|\*|\d+[.)])\s*", "", line.strip()).strip()
                if cleaned:
                    bullets.append(f"• {cleaned}")
            if bullets:
                return "\n".join(bullets[:6])
    except Exception:
        pass

    return fallback


def _compute_avg_hourly_rate(job: dict[str, Any]) -> str:
    explicit_avg = str(job.get("avg_hourly_rate") or "").strip()
    if explicit_avg:
        return explicit_avg

    hourly_val = _parse_float(job.get("hourly_rate"))
    if hourly_val is not None and hourly_val > 0:
        return f"${hourly_val:.2f}/hr (Client expected rate)"

    budget_val = _parse_float(job.get("budget"))
    if budget_val is not None and budget_val > 0:
        est_hours = 4.0 if budget_val <= 150 else (10.0 if budget_val <= 500 else 20.0)
        est_rate = budget_val / est_hours
        return f"~${est_rate:.2f}/hr est. (from ${budget_val:.0f} fixed budget / ~{est_hours:.0f}h)"

    return "Not specified"


def _proposal_sort_rank(val: Any) -> tuple[int, int]:
    raw = str(val or "").strip().lower().replace(",", "")
    if not raw or raw in {"0", "none", "n/a", "not specified"}:
        return (1, 0)

    if "less than 5" in raw or "< 5" in raw or "<5" in raw:
        return (1, 1)

    range_match = re.search(r"(\d+)\s*(?:to|-)\s*(\d+)", raw)
    if range_match:
        low_n = int(range_match.group(1))
        high_n = int(range_match.group(2))
        if high_n <= 5:
            return (1, low_n)
        if low_n >= 5 and high_n <= 10:
            return (2, low_n)
        if low_n >= 10 and high_n <= 15:
            return (3, low_n)
        if low_n >= 15 and high_n <= 20:
            return (4, low_n)
        if low_n >= 20 and high_n <= 50:
            return (5, low_n)
        if low_n >= 50:
            return (6, low_n)
        return (3, low_n)

    if "+" in raw or "50+" in raw:
        nums = [int(n) for n in re.findall(r"\d+", raw)]
        top_n = nums[0] if nums else 50
        if top_n >= 50:
            return (6, top_n)
        if top_n >= 20:
            return (5, top_n)
        if top_n >= 15:
            return (4, top_n)
        if top_n >= 10:
            return (3, top_n)
        if top_n >= 5:
            return (2, top_n)
        return (1, top_n)

    nums = [int(n) for n in re.findall(r"\d+", raw)]
    if nums:
        n = nums[0]
        if n < 5:
            return (1, n)
        if n <= 10:
            return (2, n)
        if n <= 15:
            return (3, n)
        if n <= 20:
            return (4, n)
        if n <= 50:
            return (5, n)
        return (6, n)

    return (1, 0)


def _extract_job_url(block: str, title: str) -> str:
    url_match = re.search(r"https?://(?:www\.)?upwork\.com/jobs/[^\s)\]>]+", block, re.IGNORECASE)
    if url_match:
        return url_match.group(0).rstrip(".,;")

    key_match = re.search(r"(~0[12]\d{14,22})", block)
    if key_match:
        return f"https://www.upwork.com/jobs/{key_match.group(1)}"

    query = quote_plus((title or "Upwork job").strip()[:120])
    return f"https://www.upwork.com/nx/search/jobs/?q={query}"


def _extract_hires_info(block: str) -> tuple[bool, str]:
    hire_num_match = re.search(r"\b(?:Hires?)\s*[:\-]?\s*(\d+)\b", block, re.IGNORECASE)
    if hire_num_match:
        count = int(hire_num_match.group(1))
        if count > 0:
            label = f"{count} {'hire' if count == 1 else 'hires'}"
            return True, label

    rev_hire_match = re.search(r"\b(\d+)\s+hires?\b", block, re.IGNORECASE)
    if rev_hire_match:
        count = int(rev_hire_match.group(1))
        if count > 0:
            label = f"{count} {'hire' if count == 1 else 'hires'}"
            return True, label

    if re.search(r"\b(?:Hired|Client\s+hired|Freelancer\s+hired)\b", block, re.IGNORECASE):
        return True, "Hired"

    return False, ""


def _parse_posted_minutes(job: dict[str, Any]) -> int:
    if job.get("posted_minutes_ago") is not None and str(job.get("posted_minutes_ago")).strip() != "":
        parsed = _parse_int(job.get("posted_minutes_ago"))
        if parsed is not None:
            return parsed

    label = str(job.get("posted_label") or job.get("posted_ago") or "").lower().strip()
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

    posted_label = str(raw.get("posted_label") or raw.get("posted_ago") or "").strip() or "Not specified"
    posted_mins = _parse_posted_minutes({**raw, "posted_label": posted_label})

    title = str(raw.get("title") or "").strip()
    raw_desc = str(raw.get("description") or "").strip()
    clean_scope = _strip_metadata_from_scope(raw_desc) or raw_desc
    combined_for_meta = f"{title} {raw_desc} {' '.join(skills_list)}"

    job_url = str(raw.get("job_url") or "").strip()
    if not job_url:
        job_url = _extract_job_url(combined_for_meta, title)

    inferred_hired, inferred_label = _extract_hires_info(combined_for_meta)
    has_hires = _parse_bool(raw.get("has_hires")) or inferred_hired
    hires_info = str(raw.get("hires_info") or "").strip() or (inferred_label if has_hires else "")

    location = str(raw.get("location") or "Not specified").strip() or "Not specified"
    client_country = str(raw.get("client_country") or "").strip() or _normalize_country(location)
    experience_level = str(raw.get("experience_level") or "").strip() or _extract_experience_level(combined_for_meta)
    project_type = str(raw.get("project_type") or "").strip() or _extract_project_type(combined_for_meta, job_type)

    existing_summary = str(raw.get("summary") or "").strip()
    cleaned_existing = _strip_metadata_from_scope(existing_summary)
    if existing_summary and "•" in existing_summary and cleaned_existing:
        summary = existing_summary
    else:
        summary = _build_bullet_summary_fallback(title, clean_scope)

    inferred_verified, inferred_since = _extract_payment_verification(combined_for_meta)
    payment_verified = _parse_bool(raw.get("payment_verified")) or inferred_verified
    raw_since = str(raw.get("member_since") or "").strip()
    member_since = raw_since if raw_since else inferred_since

    raw_rating = str(raw.get("client_rating") or "").strip()
    client_rating = raw_rating if raw_rating else _extract_client_rating(combined_for_meta)

    accepted = _parse_bool(raw.get("accepted"))
    disregarded = False if accepted else _parse_bool(raw.get("disregarded"))

    normalized = {
        "id": _make_job_id(raw, idx),
        "title": title,
        "description": clean_scope,
        "summary": summary,
        "job_url": job_url,
        "hires_info": hires_info,
        "has_hires": has_hires,
        "job_type": job_type,
        "budget": budget_val,
        "hourly_rate": hourly_val,
        "avg_hourly_rate": "",
        "client_spend": _parse_spend_usd(raw.get("client_spend")),
        "client_rating": client_rating,
        "payment_verified": payment_verified,
        "member_since": member_since,
        "proposals": str(raw.get("proposals") if raw.get("proposals") is not None else "Not specified").strip(),
        "location": location,
        "client_country": client_country,
        "experience_level": experience_level,
        "project_type": project_type,
        "connects": _parse_int(raw.get("connects")),
        "posted_minutes_ago": posted_mins,
        "posted_label": posted_label,
        "skills": skills_list,
        "accepted": accepted,
        "disregarded": disregarded,
        "prospect_score": _parse_int(raw.get("prospect_score")),
        "prospect_tier": str(raw.get("prospect_tier") or "").strip().lower(),
        "prospect_reason": str(raw.get("prospect_reason") or "").strip(),
        "proposal_draft": str(raw.get("proposal_draft") or "").strip(),
        "client_expectation_summary": str(raw.get("client_expectation_summary") or "").strip(),
        "alert_sent": _parse_bool(raw.get("alert_sent")),
    }
    normalized["avg_hourly_rate"] = str(raw.get("avg_hourly_rate") or "").strip() or _compute_avg_hourly_rate(normalized)
    return normalized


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
        row_values = [
            job.get("id", ""),
            job.get("title", ""),
            job.get("description", ""),
            job.get("summary", ""),
            job.get("job_url", ""),
            job.get("hires_info", ""),
            "TRUE" if job.get("has_hires") else "FALSE",
            job.get("job_type", ""),
            job.get("budget") if job.get("budget") is not None else "",
            job.get("hourly_rate") if job.get("hourly_rate") is not None else "",
            job.get("avg_hourly_rate", ""),
            job.get("client_spend", 0.0),
            job.get("client_rating", "Not specified"),
            "TRUE" if job.get("payment_verified") else "FALSE",
            job.get("member_since", "Not specified"),
            job.get("proposals", "Not specified"),
            job.get("location", "Not specified"),
            job.get("client_country", "Not specified"),
            job.get("experience_level", "Not specified"),
            job.get("project_type", "Not specified"),
            job.get("connects") if job.get("connects") is not None else "",
            job.get("posted_minutes_ago", 999999),
            job.get("posted_label", "Not specified"),
            ", ".join(job.get("skills") or []),
            "TRUE" if job.get("accepted") else "FALSE",
            "TRUE" if job.get("disregarded") else "FALSE",
            job.get("prospect_score") if job.get("prospect_score") is not None else "",
            job.get("prospect_tier", ""),
            job.get("prospect_reason", ""),
            job.get("proposal_draft", ""),
            job.get("client_expectation_summary", ""),
            "TRUE" if job.get("alert_sent") else "FALSE",
        ]
        ws.append(row_values)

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
        json.dump({"job_ids": list(dict.fromkeys(str(x).strip() for x in job_ids if str(x).strip()))}, f, indent=2)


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
        country_val = norm["client_country"].strip().lower()
        if allowed_locations:
            if (not loc_val or loc_val in ("n/a", "remote", "unknown", "not specified")) and (
                not country_val or country_val == "not specified"
            ):
                continue
            if not any(
                (loc in loc_val or loc_val in loc) or (loc in country_val or country_val in loc)
                for loc in allowed_locations
            ):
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
        enriched["_proposal_rank"] = _proposal_sort_rank(norm.get("proposals"))
        enriched["_spend_num"] = spend_val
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


def _extract_skills_from_block(block: str) -> list[str]:
    known_skills = [
        "PowerPoint",
        "Google Slides",
        "Keynote",
        "Presentation Design",
        "Pitch Deck",
        "Graphic Design",
        "Brand Identity",
        "Logo Design",
        "Canva",
        "Figma",
        "Adobe Illustrator",
        "Adobe Photoshop",
        "InDesign",
        "Infographics",
        "Data Visualization",
    ]
    found: list[str] = []
    for skill in known_skills:
        if re.search(rf"\b{re.escape(skill)}\b", block, re.IGNORECASE):
            found.append(skill)
    return found


def parse_bulk_jobs_text(bulk_text: str, bulk_html: str = "") -> list[dict[str, Any]]:
    blocks = _split_pasted_job_blocks(bulk_text or "")
    if not blocks:
        return []

    html_links = _extract_html_job_links(bulk_html)
    used_html_urls: set[str] = set()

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

        raw_desc = " ".join(desc_lines) if desc_lines else title
        clean_scope = _strip_metadata_from_scope(raw_desc) or raw_desc

        matched_html_url = _match_url_from_html_links(title, block, html_links, used_html_urls)
        job_url = matched_html_url or _extract_job_url(block, title)
        has_hires, hires_info = _extract_hires_info(block)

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

        client_rating = _extract_client_rating(block)
        payment_verified, member_since = _extract_payment_verification(block)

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
        if not loc_match:
            loc_match = re.search(r"(?:Location|Client location|Country)\s*[:\-]?\s*([A-Za-z ,]+)", block, re.IGNORECASE)
        if not loc_match:
            loc_match = re.search(
                r"spent\s+([A-Z]{2,3}|United States|United Kingdom|India|Canada|Australia|Saudi Arabia)\b",
                block,
                re.IGNORECASE,
            )
        location = loc_match.group(1).strip() if loc_match else "Not specified"
        client_country = _normalize_country(location)

        conn_match = re.search(r"(\d+)\s*connects?", block, re.IGNORECASE)
        connects = int(conn_match.group(1)) if conn_match else None

        job_type = "hourly" if (hourly_rate is not None or re.search(r"\bhourly\b", block, re.IGNORECASE)) else "fixed"
        skills = _extract_skills_from_block(f"{title} {clean_scope}")
        experience_level = _extract_experience_level(f"{title} {raw_desc}")
        project_type = _extract_project_type(f"{title} {clean_scope}", job_type)
        summary = _build_bullet_summary_fallback(title, clean_scope)

        candidate = {
            "title": title,
            "description": clean_scope,
            "summary": summary,
            "job_url": job_url,
            "hires_info": hires_info,
            "has_hires": has_hires,
            "job_type": job_type,
            "budget": budget,
            "hourly_rate": hourly_rate,
            "client_spend": client_spend,
            "client_rating": client_rating,
            "payment_verified": payment_verified,
            "member_since": member_since,
            "proposals": proposals,
            "location": location,
            "client_country": client_country,
            "experience_level": experience_level,
            "project_type": project_type,
            "connects": connects,
            "posted_minutes_ago": posted_mins,
            "posted_label": posted_label,
            "skills": skills,
            "accepted": False,
            "disregarded": False,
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


def replace_active_batch_jobs(bulk_text: str, bulk_html: str = "") -> tuple[int, list[str]]:
    parsed_jobs = parse_bulk_jobs_text(bulk_text, bulk_html=bulk_html)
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
                "job_url",
                "has_hires",
                "hires_info",
                "client_country",
                "location",
                "experience_level",
                "project_type",
                "summary",
                "description",
                "client_rating",
                "payment_verified",
                "member_since",
                "client_spend",
            ):
                existing_by_id[jid][field] = norm[field]

    save_jobs(list(existing_by_id.values()))
    save_batch_ids(batch_ids)
    return (len(batch_ids), batch_ids)


def _heuristic_prospect_score(job: dict[str, Any], accepted_jobs: list[dict[str, Any]]) -> tuple[int, str]:
    score = 50
    reasons: list[str] = []

    spend = _parse_spend_usd(job.get("client_spend"))
    rank = _proposal_sort_rank(job.get("proposals"))[0]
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

    if rank <= 2:
        score += 12
        reasons.append("Low competition")
    elif rank >= 6:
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
                    "client_country": j.get("client_country", ""),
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
                    "proposals": j.get("proposals", "Not specified"),
                    "client_country": j.get("client_country", "Not specified"),
                    "connects": j.get("connects"),
                    "posted_label": j.get("posted_label", "Not specified"),
                    "description": str(j.get("description", ""))[:260],
                }
                for j in candidates[:40]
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
                model=GEMINI_MODEL_ID,
                contents=prompt,
                config=types.GenerateContentConfig(
                    system_instruction="You are a job-matching analyst. Respond strictly with a JSON array.",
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
                updated, alerted = notify_prospective_jobs(updated, target_ids=target_ids)
                msg = f"Gemini scored {len(score_map)} job(s) using {len(accepted_jobs)} accepted reference job(s)."
                if alerted > 0:
                    msg += f" Sent {alerted} high-prospect alert(s)."
                return updated, msg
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
    updated_fallback, alerted = notify_prospective_jobs(updated_fallback, target_ids=target_ids)
    if alerted > 0:
        fallback_msg += f" Sent {alerted} high-prospect alert(s)."
    return updated_fallback, fallback_msg


def generate_client_expectation_summary(job: dict[str, Any]) -> str:
    clean_scope = _strip_metadata_from_scope(str(job.get("description") or job.get("summary") or ""))
    title = str(job.get("title") or "").strip()
    return condense_scope_into_pointers(title, clean_scope)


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
        f"Title: {job.get('title', 'Not specified')}\n"
        f"Client Country: {job.get('client_country', 'Not specified')}\n"
        f"Fixed Budget: {job.get('budget', 'Not specified')}\n"
        f"Hourly Rate: {job.get('hourly_rate', 'Not specified')}\n"
        f"Average Hourly Rate: {job.get('avg_hourly_rate', 'Not specified')}\n"
        f"Client Spend: {job.get('client_spend', 'Not specified')}\n"
        f"Proposals: {job.get('proposals', 'Not specified')}\n"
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
        model=GEMINI_MODEL_ID,
        contents=prompt,
        config=types.GenerateContentConfig(
            system_instruction="You are a skilled presentation and visual designer writing clear, concise Upwork proposals.",
        ),
    )
    return (response.text or "").strip()


# --- Team Extension JSON API Routes ---

@app.route("/api/health", methods=["GET", "OPTIONS"])
def api_health():
    if request.method == "OPTIONS":
        return _add_cors_headers(app.make_response(("", 204)))
    return jsonify({"ok": True, "service": "upwork-job-filter", "model": GEMINI_MODEL_ID})


@app.route("/api/sync-jobs", methods=["POST", "OPTIONS"])
def api_sync_jobs():
    if request.method == "OPTIONS":
        return _add_cors_headers(app.make_response(("", 204)))

    payload = request.get_json(silent=True) or {}
    bulk_text = str(payload.get("bulk_text") or "")
    bulk_html = str(payload.get("bulk_html") or "")
    incoming_jobs = payload.get("jobs")

    if isinstance(incoming_jobs, list) and incoming_jobs:
        existing = load_jobs()
        existing_by_id = {str(j.get("id")): dict(j) for j in existing}
        batch_ids: list[str] = []

        for idx, raw in enumerate(incoming_jobs):
            if not isinstance(raw, dict):
                continue
            norm = _normalize_job_record(raw, idx)
            jid = str(norm["id"])
            batch_ids.append(jid)
            if jid not in existing_by_id:
                existing_by_id[jid] = norm
            else:
                for field in (
                    "title",
                    "description",
                    "summary",
                    "job_url",
                    "has_hires",
                    "hires_info",
                    "job_type",
                    "budget",
                    "hourly_rate",
                    "client_spend",
                    "client_rating",
                    "payment_verified",
                    "member_since",
                    "proposals",
                    "location",
                    "client_country",
                    "experience_level",
                    "project_type",
                    "connects",
                    "posted_minutes_ago",
                    "posted_label",
                    "skills",
                ):
                    if norm.get(field) not in (None, "", []):
                        existing_by_id[jid][field] = norm[field]

        save_jobs(list(existing_by_id.values()))
        save_batch_ids(batch_ids)
        batch_cnt = len(batch_ids)
    else:
        batch_cnt, batch_ids = replace_active_batch_jobs(bulk_text, bulk_html=bulk_html)

    if batch_ids:
        score_jobs_with_gemini(load_jobs(), target_ids=set(batch_ids))

    cfg = load_filters()
    all_jobs = load_jobs()
    batch_jobs = get_active_batch_jobs(all_jobs)
    filtered = filter_and_sort_jobs(batch_jobs, cfg)
    return jsonify({"ok": True, "batch_count": batch_cnt, "filtered_count": len(filtered), "jobs": filtered})


@app.route("/api/feed", methods=["GET", "OPTIONS"])
def api_feed():
    if request.method == "OPTIONS":
        return _add_cors_headers(app.make_response(("", 204)))
    tab = (request.args.get("tab") or "all").strip().lower()
    if tab not in ALLOWED_TABS:
        tab = "all"

    cfg = load_filters()
    all_jobs = load_jobs()
    batch_jobs = get_active_batch_jobs(all_jobs)
    filtered_all = filter_and_sort_jobs(batch_jobs, cfg)

    active_filtered = [j for j in filtered_all if not _parse_bool(j.get("disregarded"))]
    disregarded_filtered = [j for j in filtered_all if _parse_bool(j.get("disregarded"))]
    disregarded_all = [j for j in all_jobs if _parse_bool(j.get("disregarded"))]
    high_jobs = [
        j for j in active_filtered
        if (j.get("prospect_tier") == "high_prospect") or ((j.get("prospect_score") or 0) >= 60)
    ]
    low_jobs = [j for j in active_filtered if j not in high_jobs]
    hired_jobs = [j for j in filtered_all if _parse_bool(j.get("has_hires"))]

    if tab == "high_prospect":
        shown = sorted(high_jobs, key=lambda j: (j.get("prospect_score") or 0), reverse=True)
    elif tab == "low_prospect":
        shown = sorted(low_jobs, key=lambda j: (j.get("prospect_score") or 0), reverse=False)
    elif tab == "hired":
        shown = hired_jobs
    elif tab == "disregarded":
        shown = disregarded_filtered if disregarded_filtered else disregarded_all
    else:
        shown = active_filtered

    return jsonify({
        "ok": True,
        "tab": tab,
        "filters": cfg,
        "counts": {
            "batch": len(batch_jobs),
            "all": len(active_filtered),
            "high_prospect": len(high_jobs),
            "low_prospect": len(low_jobs),
            "hired": len(hired_jobs),
            "disregarded": len(disregarded_filtered) if disregarded_filtered else len(disregarded_all),
            "accepted_total": sum(1 for j in all_jobs if _parse_bool(j.get("accepted"))),
            "disregarded_total": len(disregarded_all),
        },
        "jobs": shown,
    })


@app.route("/api/filters", methods=["POST", "OPTIONS"])
def api_save_filters():
    if request.method == "OPTIONS":
        return _add_cors_headers(app.make_response(("", 204)))
    data = request.get_json(silent=True) or {}
    if data.get("clear_filters"):
        current_sort = load_filters().get("sort_by", "posted_newest")
        cleared = dict(EMPTY_FILTERS)
        cleared["sort_by"] = current_sort
        cfg = save_filters(cleared)
    else:
        current = load_filters()
        for k in EMPTY_FILTERS:
            if k in data:
                current[k] = _stringify_value(data.get(k))
        cfg = save_filters(current)
    return jsonify({"ok": True, "filters": cfg})


@app.route("/api/toggle-accept", methods=["POST", "OPTIONS"])
def api_toggle_accept():
    if request.method == "OPTIONS":
        return _add_cors_headers(app.make_response(("", 204)))
    job_id = str((request.get_json(silent=True) or {}).get("job_id") or "").strip()
    all_jobs = load_jobs()
    updated_job = None
    for j in all_jobs:
        if str(j.get("id")) == job_id:
            nxt = not _parse_bool(j.get("accepted"))
            j["accepted"] = nxt
            if nxt:
                j["disregarded"] = False
            updated_job = j
            break
    save_jobs(all_jobs)
    return jsonify({"ok": True, "job": updated_job})


@app.route("/api/toggle-disregard", methods=["POST", "OPTIONS"])
def api_toggle_disregard():
    if request.method == "OPTIONS":
        return _add_cors_headers(app.make_response(("", 204)))
    job_id = str((request.get_json(silent=True) or {}).get("job_id") or "").strip()
    all_jobs = load_jobs()
    updated_job = None
    for j in all_jobs:
        if str(j.get("id")) == job_id:
            nxt = not _parse_bool(j.get("disregarded"))
            j["disregarded"] = nxt
            if nxt:
                j["accepted"] = False
            updated_job = j
            break
    save_jobs(all_jobs)
    return jsonify({"ok": True, "job": updated_job})


@app.route("/api/summarize", methods=["POST", "OPTIONS"])
def api_summarize():
    if request.method == "OPTIONS":
        return _add_cors_headers(app.make_response(("", 204)))
    job_id = str((request.get_json(silent=True) or {}).get("job_id") or "").strip()
    all_jobs = load_jobs()
    target = next((j for j in all_jobs if str(j.get("id")) == job_id), None)
    if not target:
        return jsonify({"ok": False, "error": "Job not found"}), 404
    summary = generate_client_expectation_summary(target)
    target["summary"] = summary
    target["client_expectation_summary"] = summary
    save_jobs(all_jobs)
    return jsonify({"ok": True, "job_id": job_id, "summary": summary})


@app.route("/api/generate-proposal", methods=["POST", "OPTIONS"])
def api_generate_proposal():
    if request.method == "OPTIONS":
        return _add_cors_headers(app.make_response(("", 204)))
    job_id = str((request.get_json(silent=True) or {}).get("job_id") or "").strip()
    all_jobs = load_jobs()
    target = next((j for j in all_jobs if str(j.get("id")) == job_id), None)
    if not target:
        return jsonify({"ok": False, "error": "Job not found"}), 404
    try:
        proposal = generate_proposal_text(target)
        target["proposal_draft"] = proposal
        save_jobs(all_jobs)
        return jsonify({"ok": True, "job_id": job_id, "proposal": proposal})
    except Exception as exc:
        return jsonify({"ok": False, "error": str(exc)}), 500


@app.route("/api/score-prospects", methods=["POST", "OPTIONS"])
def api_score_prospects():
    if request.method == "OPTIONS":
        return _add_cors_headers(app.make_response(("", 204)))
    all_jobs = load_jobs()
    batch_ids = set(load_batch_ids() or [])
    _, msg = score_jobs_with_gemini(all_jobs, target_ids=batch_ids if batch_ids else None)
    return jsonify({"ok": True, "message": msg})


# --- Web UI ---

FEED_TEMPLATE = """
<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8" />
  <title>Upwork Team Job Filter &amp; Gemini Proposal Studio</title>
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
      --accent-amber-bg: #FFFBEB;
      --accent-amber-text: #92400E;
      --accent-amber-border: #FDE68A;
      --accent-rose-bg: #FEF2F2;
      --accent-rose-text: #991B1B;
      --accent-rose-border: #FECACA;
      --accent-blue-bg: #EFF6FF;
      --accent-blue-text: #1E40AF;
      --accent-blue-border: #BFDBFE;
    }
    * { box-sizing: border-box; }
    body {
      font-family: "Segoe UI", Inter, Arial, sans-serif;
      margin: 0;
      padding: 28px 20px 48px;
      background: var(--bg-page);
      color: var(--text-primary);
      line-height: 1.5;
    }
    .page-shell { max-width: 1380px; margin: 0 auto; }
    .header {
      display: flex; justify-content: space-between; align-items: center; gap: 16px; flex-wrap: wrap;
      background: var(--bg-surface); border: 1px solid var(--border-subtle); border-radius: 14px;
      padding: 18px 24px; margin-bottom: 24px; box-shadow: 0 1px 2px rgba(15, 23, 42, 0.04);
    }
    .header-title-row { display: flex; align-items: center; gap: 12px; flex-wrap: wrap; }
    .header h2 { margin: 0; font-size: 20px; font-weight: 700; letter-spacing: -0.015em; color: var(--text-primary); }
    .header-subtitle { margin: 3px 0 0; font-size: 13px; color: var(--text-muted); }
    .badge {
      background: var(--bg-muted); color: var(--text-secondary); border: 1px solid var(--border-subtle);
      font-size: 11.5px; padding: 4px 10px; border-radius: 999px; font-weight: 600;
    }
    .nav-actions { display: flex; gap: 10px; align-items: center; flex-wrap: wrap; }
    .btn-nav {
      background: var(--bg-page); color: var(--text-primary); border: 1px solid var(--border-strong);
      padding: 8px 14px; border-radius: 8px; text-decoration: none; font-weight: 600; font-size: 13px; cursor: pointer;
    }
    .btn-nav:hover { background: var(--bg-muted); border-color: var(--text-secondary); }
    .btn-nav-dark {
      background: var(--btn-dark); color: #FFFFFF; border: 1px solid var(--btn-dark);
      padding: 8px 14px; border-radius: 8px; text-decoration: none; font-weight: 600; font-size: 13px; cursor: pointer;
    }
    .btn-nav-dark:hover { background: var(--btn-dark-hover); }
    .layout { display: grid; grid-template-columns: 350px minmax(0, 1fr); gap: 24px; align-items: start; }
    .panel {
      background: var(--bg-surface); border: 1px solid var(--border-subtle); border-radius: 14px;
      padding: 20px; margin-bottom: 18px; box-shadow: 0 1px 2px rgba(15, 23, 42, 0.03);
    }
    h3 { margin: 0 0 14px; font-size: 15px; font-weight: 700; color: var(--text-primary); }
    h4 { margin: 0 0 8px; font-size: 17px; font-weight: 700; color: var(--text-primary); }
    .field { margin-bottom: 14px; }
    .field label { display: block; font-size: 12px; font-weight: 600; color: var(--text-secondary); margin-bottom: 5px; }
    .range-row { display: flex; gap: 8px; align-items: center; color: var(--text-muted); }
    input, select, textarea, .rich-paste-box {
      width: 100%; padding: 8px 11px; border: 1px solid var(--border-strong); background: var(--bg-page);
      color: var(--text-primary); border-radius: 8px; font-size: 13px;
    }
    .rich-paste-box {
      min-height: 120px; max-height: 210px; overflow-y: auto; white-space: pre-wrap; word-break: break-word; cursor: text;
    }
    .rich-paste-box:empty::before { content: attr(data-placeholder); color: var(--text-muted); pointer-events: none; }
    .btn-dark-full {
      background: var(--btn-dark); color: #FFFFFF; border: 1px solid var(--btn-dark); padding: 10px 14px;
      border-radius: 8px; cursor: pointer; font-weight: 600; font-size: 13px; width: 100%;
    }
    .btn-dark-full:hover { background: var(--btn-dark-hover); }
    .btn-dark {
      background: var(--btn-dark); color: #FFFFFF; border: 1px solid var(--btn-dark); padding: 8px 13px;
      border-radius: 8px; cursor: pointer; font-weight: 600; font-size: 12.5px;
    }
    .btn-dark:hover { background: var(--btn-dark-hover); }
    .btn-outline {
      background: var(--bg-page); color: var(--text-primary); border: 1px solid var(--border-strong); padding: 7px 12px;
      border-radius: 8px; cursor: pointer; font-weight: 600; font-size: 12.5px; text-decoration: none; display: inline-flex; align-items: center;
    }
    .btn-outline:hover { background: var(--bg-muted); border-color: var(--text-secondary); }
    .btn-mini {
      background: var(--bg-page); color: var(--text-primary); border: 1px solid var(--border-strong); padding: 4px 8px;
      border-radius: 6px; cursor: pointer; font-weight: 600; font-size: 11px;
    }
    .btn-mini:hover { background: var(--bg-muted); }
    .btn-mini-danger {
      background: var(--accent-rose-bg); color: var(--accent-rose-text); border: 1px solid var(--accent-rose-border);
      padding: 4px 8px; border-radius: 6px; cursor: pointer; font-weight: 600; font-size: 11px;
    }
    .btn-accept-active {
      background: var(--accent-sage-bg); color: var(--accent-sage-text); border: 1px solid var(--accent-sage-border);
      padding: 8px 12px; border-radius: 8px; cursor: pointer; font-weight: 600; font-size: 12.5px;
    }
    .btn-disregard-active {
      background: var(--accent-rose-bg); color: var(--accent-rose-text); border: 1px solid var(--accent-rose-border);
      padding: 8px 12px; border-radius: 8px; cursor: pointer; font-weight: 600; font-size: 12.5px;
    }
    .btn-clear {
      background: var(--bg-page); color: var(--text-secondary); border: 1px solid var(--border-subtle); padding: 8px 12px;
      border-radius: 8px; cursor: pointer; font-weight: 600; font-size: 12.5px; width: 100%; margin-top: 8px;
    }
    .sub-list { margin-top: 12px; display: flex; flex-direction: column; gap: 8px; }
    .sub-item {
      background: var(--bg-page); border: 1px solid var(--border-subtle); border-radius: 8px;
      padding: 9px 10px; font-size: 12px;
    }
    .sub-top { display: flex; justify-content: space-between; align-items: center; gap: 6px; font-weight: 700; }
    .sub-meta { color: var(--text-muted); font-size: 11px; margin: 2px 0 6px; word-break: break-all; }
    .sub-actions { display: flex; gap: 6px; flex-wrap: wrap; }
    .top-bar { display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 12px; padding: 14px 18px; }
    .tabs { display: flex; gap: 8px; margin-bottom: 14px; flex-wrap: wrap; }
    .tab-link {
      padding: 8px 14px; border-radius: 8px; text-decoration: none; font-size: 13px; font-weight: 600;
      background: var(--bg-surface); color: var(--text-secondary); border: 1px solid var(--border-subtle);
    }
    .tab-link.active { background: var(--btn-dark); color: #FFFFFF; border-color: var(--btn-dark); }
    .sort-box { display: flex; align-items: center; gap: 8px; }
    .sort-box select { width: auto; min-width: 225px; }
    .job-card {
      background: var(--bg-surface); border: 1px solid var(--border-subtle); border-radius: 14px;
      padding: 20px 22px; margin-bottom: 16px; box-shadow: 0 1px 2px rgba(15, 23, 42, 0.03);
    }
    .job-top { display: flex; justify-content: space-between; align-items: flex-start; gap: 14px; flex-wrap: wrap; }
    .pill-row { display: flex; align-items: center; flex-wrap: wrap; gap: 6px; }
    .card-actions { display: flex; gap: 8px; flex-wrap: wrap; align-items: center; }
    .payment-strip {
      display: flex; flex-wrap: wrap; align-items: center; gap: 10px; background: var(--bg-page);
      border: 1px solid var(--border-subtle); border-radius: 8px; padding: 8px 12px; margin: 12px 0; font-size: 12.5px; color: var(--text-secondary);
    }
    .pay-verified {
      color: var(--accent-sage-text); background: var(--accent-sage-bg); border: 1px solid var(--accent-sage-border);
      padding: 2px 8px; border-radius: 999px; font-weight: 600; font-size: 11.5px;
    }
    .pay-unverified {
      color: var(--accent-rose-text); background: var(--accent-rose-bg); border: 1px solid var(--accent-rose-border);
      padding: 2px 8px; border-radius: 999px; font-weight: 600; font-size: 11.5px;
    }
    .details-grid {
      display: grid; grid-template-columns: repeat(3, minmax(170px, 1fr)); gap: 12px 16px;
      background: var(--bg-page); border: 1px solid var(--border-subtle); border-radius: 10px; padding: 14px; margin: 12px 0; font-size: 13px;
    }
    .detail-item strong {
      color: var(--text-muted); display: block; font-size: 11px; font-weight: 600; text-transform: uppercase; letter-spacing: 0.04em; margin-bottom: 2px;
    }
    .detail-item span { color: var(--text-primary); font-weight: 600; }
    .summary-box {
      background: var(--bg-page); border: 1px solid var(--border-subtle); border-left: 3px solid var(--text-secondary);
      border-radius: 10px; padding: 12px 14px; margin: 12px 0; font-size: 13.5px; color: var(--text-primary);
    }
    .summary-header { display: flex; justify-content: space-between; align-items: center; gap: 8px; margin-bottom: 6px; flex-wrap: wrap; }
    .summary-title { font-weight: 700; color: var(--text-secondary); font-size: 11.5px; text-transform: uppercase; letter-spacing: 0.04em; }
    .summary-pointers { white-space: pre-line; line-height: 1.6; color: var(--text-primary); }
    .scope-section { margin-top: 12px; padding-top: 10px; border-top: 1px solid var(--border-subtle); }
    .scope-label { font-size: 11.5px; font-weight: 700; color: var(--text-secondary); text-transform: uppercase; letter-spacing: 0.04em; display: block; margin-bottom: 6px; }
    .desc { font-size: 13.5px; color: var(--text-secondary); line-height: 1.6; margin: 8px 0 0; }
    .tag {
      display: inline-block; background: var(--bg-page); color: var(--text-secondary); border: 1px solid var(--border-subtle);
      font-size: 11.5px; font-weight: 500; padding: 3px 9px; border-radius: 999px; margin-right: 6px; margin-top: 4px;
    }
    .fit-pill { display: inline-block; font-size: 11.5px; padding: 3px 9px; border-radius: 999px; font-weight: 600; }
    .fit-high { background: var(--accent-blue-bg); color: var(--accent-blue-text); border: 1px solid var(--accent-blue-border); }
    .fit-low { background: var(--accent-amber-bg); color: var(--accent-amber-text); border: 1px solid var(--accent-amber-border); }
    .hired-pill { display: inline-block; font-size: 11.5px; padding: 3px 9px; border-radius: 999px; font-weight: 600; background: var(--accent-sage-bg); color: var(--accent-sage-text); border: 1px solid var(--accent-sage-border); }
    .disregarded-pill { display: inline-block; font-size: 11.5px; padding: 3px 9px; border-radius: 999px; font-weight: 600; background: var(--accent-rose-bg); color: var(--accent-rose-text); border: 1px solid var(--accent-rose-border); }
    .status { font-size: 12px; color: var(--accent-sage-text); background: var(--accent-sage-bg); border: 1px solid var(--accent-sage-border); padding: 8px 12px; border-radius: 8px; margin-top: 10px; font-weight: 500; }
    .err { font-size: 12.5px; color: var(--accent-rose-text); background: var(--accent-rose-bg); border: 1px solid var(--accent-rose-border); padding: 10px 14px; border-radius: 8px; margin-bottom: 12px; font-weight: 500; }
    .proposal-box { margin-top: 12px; background: var(--bg-page); border: 1px solid var(--border-strong); border-radius: 10px; padding: 14px; white-space: pre-wrap; font-size: 13px; color: var(--text-primary); }
    .hint { font-size: 11.5px; color: var(--text-muted); margin-top: 5px; }
    .meta-caption { color: var(--text-muted); font-size: 12.5px; }
    @media (max-width: 960px) { .layout { grid-template-columns: 1fr; } .details-grid { grid-template-columns: 1fr; } }
  </style>
</head>
<body>
  <div class="page-shell">
    <div class="header">
      <div>
        <div class="header-title-row">
          <h2>Upwork Filtered Job Feed</h2>
          <span class="badge">Clean Workspace</span>
        </div>
        <p class="header-subtitle">Filter listings, review work scope, send WhatsApp/Telegram alerts for high-prospect jobs, and draft Gemini proposals.</p>
      </div>
      <div class="nav-actions">
        <a class="btn-nav" href="{{ url_for('dashboard_page') }}">Dashboard</a>
        <a class="btn-nav" href="{{ url_for('download_excel_route') }}">Download Excel</a>
        <form method="post" action="{{ url_for('analyze_prospects_route') }}" style="margin:0;">
          <input type="hidden" name="tab" value="{{ active_tab }}" />
          <button class="btn-nav-dark" type="submit">Refresh Gemini Fit Scores</button>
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
              <span>–</span>
              <input name="max_hourly_rate" type="number" step="1" min="0" value="{{ cfg.max_hourly_rate }}" placeholder="Max $/hr" />
            </div>
          </div>

          <div class="field">
            <label>Fixed Budget ($ USD) — applies to Fixed jobs</label>
            <div class="range-row">
              <input name="min_budget" type="number" step="1" min="0" value="{{ cfg.min_budget }}" placeholder="Min $" />
              <span>–</span>
              <input name="max_budget" type="number" step="1" min="0" value="{{ cfg.max_budget }}" placeholder="Max $" />
            </div>
            <div class="hint">Hourly and fixed budget filters are evaluated separately by job payment type.</div>
          </div>

          <div class="field">
            <label for="min_client_spend">Min Client Spendings ($ USD)</label>
            <input id="min_client_spend" name="min_client_spend" type="number" step="1" min="0" value="{{ cfg.min_client_spend }}" placeholder="Enter min spend..." />
          </div>

          <div class="field">
            <label for="client_locations">Client Locations / Countries (comma-separated)</label>
            <input id="client_locations" name="client_locations" type="text" value="{{ cfg.client_locations }}" placeholder="Enter countries or locations..." />
          </div>

          <div class="field">
            <label>Connects Needed (Range)</label>
            <div class="range-row">
              <input name="min_connects" type="number" step="1" min="0" value="{{ cfg.min_connects }}" placeholder="Min" />
              <span>–</span>
              <input name="max_connects" type="number" step="1" min="0" value="{{ cfg.max_connects }}" placeholder="Max" />
            </div>
          </div>

          <input type="hidden" name="sort_by" value="{{ cfg.sort_by }}" />
          <input type="hidden" name="tab" value="{{ active_tab }}" />
          <button class="btn-dark-full" type="submit">Save Filters &amp; Apply</button>
          <button class="btn-clear" type="submit" name="clear_filters" value="1">Clear All Filters</button>
          {% if saved_msg %}
            <div class="status">{{ saved_msg }}</div>
          {% endif %}
        </form>

        <form id="bulk_paste_form" class="panel" method="post" action="{{ url_for('bulk_paste_route') }}">
          <h3>2. Bulk Paste Jobs</h3>
          <div class="field">
            <label for="bulk_rich_box">Paste copied Upwork job listings here (hyperlinks preserved automatically)</label>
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
            <div id="link_detect_hint" class="hint">Hyperlinks from your Upwork selection will be extracted automatically on paste.</div>
          </div>
          <button class="btn-dark-full" type="submit">Import Bulk Pasted Jobs</button>
          {% if bulk_msg %}
            <div class="status">{{ bulk_msg }}</div>
          {% endif %}
        </form>

        <div class="panel">
          <h3>3. Team WhatsApp / Telegram Alerts</h3>
          <form method="post" action="{{ url_for('add_subscriber_route') }}">
            <input type="hidden" name="tab" value="{{ active_tab }}" />
            <div class="field">
              <label for="sub_name">Team Member Name</label>
              <input id="sub_name" name="name" type="text" placeholder="e.g. Kailash / Designer 1" required />
            </div>
            <div class="field">
              <label for="sub_channel">Alert Channel</label>
              <select id="sub_channel" name="channel">
                <option value="whatsapp">WhatsApp (CallMeBot Free)</option>
                <option value="telegram">Telegram Bot (Free)</option>
              </select>
            </div>
            <div class="field">
              <label for="sub_target">Mobile Number (+91...) or Telegram Chat ID</label>
              <input id="sub_target" name="target" type="text" placeholder="+919876543210 or 123456789" required />
            </div>
            <div class="field">
              <label for="sub_cred">CallMeBot API Key or Telegram Bot Token</label>
              <input id="sub_cred" name="credential" type="text" placeholder="Paste API key or Bot token..." />
              <div class="hint">Free setup: Message CallMeBot on WhatsApp for an API key, or use @BotFather on Telegram.</div>
            </div>
            <button class="btn-dark-full" type="submit">+ Add Mobile / Alert Recipient</button>
          </form>

          {% if alert_msg %}
            <div class="status">{{ alert_msg }}</div>
          {% endif %}

          {% if subscribers %}
            <div class="sub-list">
              {% for sub in subscribers %}
                <div class="sub-item">
                  <div class="sub-top">
                    <span>{{ sub.name }} ({{ 'WhatsApp' if sub.channel == 'whatsapp' else 'Telegram' }})</span>
                    <span class="badge">{{ 'Active' if sub.active else 'Paused' }}</span>
                  </div>
                  <div class="sub-meta">{{ sub.target }}</div>
                  <div class="sub-actions">
                    <form method="post" action="{{ url_for('test_subscriber_route') }}" style="margin:0;">
                      <input type="hidden" name="sub_id" value="{{ sub.id }}" />
                      <input type="hidden" name="tab" value="{{ active_tab }}" />
                      <button class="btn-mini" type="submit">Test Alert</button>
                    </form>
                    <form method="post" action="{{ url_for('toggle_subscriber_route') }}" style="margin:0;">
                      <input type="hidden" name="sub_id" value="{{ sub.id }}" />
                      <input type="hidden" name="tab" value="{{ active_tab }}" />
                      <button class="btn-mini" type="submit">{{ 'Pause' if sub.active else 'Enable' }}</button>
                    </form>
                    <form method="post" action="{{ url_for('delete_subscriber_route') }}" style="margin:0;">
                      <input type="hidden" name="sub_id" value="{{ sub.id }}" />
                      <input type="hidden" name="tab" value="{{ active_tab }}" />
                      <button class="btn-mini-danger" type="submit">Remove</button>
                    </form>
                  </div>
                </div>
              {% endfor %}
            </div>
          {% else %}
            <div class="hint" style="margin-top:10px;">No mobile numbers or Telegram IDs added yet.</div>
          {% endif %}
        </div>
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
          <div class="status" style="margin-top:0; margin-bottom:14px;">{{ ai_msg }}</div>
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
          <a class="tab-link {% if active_tab == 'hired' %}active{% endif %}" href="{{ url_for('index', tab='hired') }}">
            Hired ({{ hired_count }})
          </a>
          <a class="tab-link {% if active_tab == 'disregarded' %}active{% endif %}" href="{{ url_for('index', tab='disregarded') }}">
            Disregarded ({{ disregarded_count }})
          </a>
        </div>

        <div class="panel top-bar">
          <div>
            <strong>{{ jobs|length }}</strong> shown in tab
            <span class="meta-caption">
              ({{ all_filtered_count }} filtered from {{ current_batch_count }} in current paste | {{ accepted_count }} accepted &amp; {{ disregarded_total_count }} disregarded in Excel)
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
              <option value="proposals_low" {% if cfg.sort_by == 'proposals_low' %}selected{% endif %}>Proposals: Low to High (&lt;5 to 50+)</option>
              <option value="proposals_high" {% if cfg.sort_by == 'proposals_high' %}selected{% endif %}>Proposals: High to Low (50+ to &lt;5)</option>
            </select>
          </form>
        </div>

        {% for job in jobs %}
          <div class="job-card">
            <div class="job-top">
              <div>
                <h4>{{ job.title }}</h4>
                <div class="pill-row">
                  {% if job.get('prospect_score') is not none %}
                    <span class="fit-pill {% if job.get('prospect_tier') == 'high_prospect' %}fit-high{% else %}fit-low{% endif %}">
                      Fit Score: {{ job.get('prospect_score') }}/100 ({{ 'High Prospect' if job.get('prospect_tier') == 'high_prospect' else 'Low Prospect' }})
                    </span>
                    {% if job.get('prospect_reason') %}
                      <span class="meta-caption">{{ job.get('prospect_reason') }}</span>
                    {% endif %}
                  {% endif %}
                  {% if job.get('has_hires') %}
                    <span class="hired-pill">{{ job.get('hires_info') or 'Hired' }}</span>
                  {% endif %}
                  {% if job.get('disregarded') %}
                    <span class="disregarded-pill">Disregarded</span>
                  {% endif %}
                </div>
              </div>

              <div class="card-actions">
                <a class="btn-outline" href="{{ job.get('job_url') or 'https://www.upwork.com/nx/search/jobs/' }}" target="_blank" rel="noopener noreferrer">
                  Link
                </a>

                <form method="post" action="{{ url_for('toggle_accept_job_route') }}" style="margin:0;">
                  <input type="hidden" name="job_id" value="{{ job.id }}" />
                  <input type="hidden" name="tab" value="{{ active_tab }}" />
                  <button class="{% if job.get('accepted') %}btn-accept-active{% else %}btn-outline{% endif %}" type="submit">
                    {% if job.get('accepted') %}Accepted (Perfect Fit){% else %}Accept Job{% endif %}
                  </button>
                </form>

                <form method="post" action="{{ url_for('toggle_disregard_job_route') }}" style="margin:0;">
                  <input type="hidden" name="job_id" value="{{ job.id }}" />
                  <input type="hidden" name="tab" value="{{ active_tab }}" />
                  <button class="{% if job.get('disregarded') %}btn-disregard-active{% else %}btn-outline{% endif %}" type="submit">
                    {% if job.get('disregarded') %}Restore Job{% else %}Disregard Job{% endif %}
                  </button>
                </form>

                <form method="post" action="{{ url_for('generate_proposal_route') }}" style="margin:0;">
                  <input type="hidden" name="job_id" value="{{ job.id }}" />
                  <input type="hidden" name="tab" value="{{ active_tab }}" />
                  <button class="btn-dark" type="submit">Generate Proposal with Gemini</button>
                </form>
              </div>
            </div>

            <div class="payment-strip">
              {% if job.get('payment_verified') %}
                <span class="pay-verified">Payment Verified</span>
              {% else %}
                <span class="pay-unverified">Payment Not Verified</span>
              {% endif %}
              <span>• Member since: <strong>{{ job.get('member_since') or 'Not specified' }}</strong></span>
              <span>• Client Rating: <strong>{{ job.get('client_rating') or 'Not specified' }}</strong></span>
            </div>

            <div class="details-grid">
              <div class="detail-item">
                <strong>Client Country</strong>
                <span>{{ job.get('client_country') or 'Not specified' }}</span>
              </div>
              <div class="detail-item">
                <strong>Client Spendings</strong>
                <span>${{ "{:,.0f}".format(job._spend_num) }}</span>
              </div>
              <div class="detail-item">
                <strong>Budget Type &amp; Rate</strong>
                <span>
                  {% if job.get('job_type') == 'hourly' or job.get('hourly_rate') is not none %}
                    Hourly — Expected Rate: {{ ('$' ~ job.get('hourly_rate') ~ '/hr') if job.get('hourly_rate') is not none else 'Not specified' }}
                  {% else %}
                    Fixed Budget — {{ ('$' ~ job.get('budget')) if job.get('budget') is not none else 'Not specified' }}
                  {% endif %}
                </span>
              </div>
              <div class="detail-item">
                <strong>Project Type</strong>
                <span>{{ job.get('project_type') or 'Not specified' }}</span>
              </div>
              <div class="detail-item">
                <strong>Experience Level</strong>
                <span>{{ job.get('experience_level') or 'Not specified' }}</span>
              </div>
              <div class="detail-item">
                <strong>Posted / Proposals / Connects</strong>
                <span>{{ job.get('posted_label') or 'Not specified' }} | {{ job.get('proposals') or 'Not specified' }} | {{ job.get('connects') if job.get('connects') is not none else 'Not specified' }}</span>
              </div>
            </div>

            <div class="summary-box">
              <div class="summary-header">
                <span class="summary-title">Work Summary</span>
                <form method="post" action="{{ url_for('summarize_job_route') }}" style="margin:0;">
                  <input type="hidden" name="job_id" value="{{ job.id }}" />
                  <input type="hidden" name="tab" value="{{ active_tab }}" />
                  <button class="btn-outline" type="submit">Client Summary</button>
                </form>
              </div>
              <div class="summary-pointers">{{ job.get('summary') or '• Not specified' }}</div>

              {% if (summarized_job_id == job.id and expectation_summary) or job.get('client_expectation_summary') %}
                <div class="summary-pointers" style="margin-top:8px; padding-top:8px; border-top:1px dashed var(--border-subtle);">{{ expectation_summary if summarized_job_id == job.id and expectation_summary else job.get('client_expectation_summary') }}</div>
              {% endif %}
            </div>

            <div class="scope-section">
              <span class="scope-label">Skills &amp; Full Scope</span>
              {% if job.get('skills') %}
                <div style="margin-bottom:6px;">
                  {% for skill in job.skills %}
                    <span class="tag">{{ skill }}</span>
                  {% endfor %}
                </div>
              {% endif %}
              <div class="desc">{{ job.get('description') or 'Not specified' }}</div>
            </div>

            {% if (generated_job_id == job.id and proposal_text) or job.get('proposal_draft') %}
              <div class="proposal-box">{{ proposal_text if generated_job_id == job.id and proposal_text else job.get('proposal_draft') }}</div>
            {% endif %}
          </div>
        {% else %}
          <div class="panel">
            {% if active_tab == 'disregarded' %}
              No disregarded jobs match your current view. Click "Disregard Job" on any job card to move it here and save it to Excel.
            {% else %}
              No jobs in the current paste match your filters and tab selection. Paste jobs on the left or auto-read from the Chrome extension.
            {% endif %}
          </div>
        {% endfor %}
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


DASHBOARD_TEMPLATE = """
<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8" />
  <title>Team Pipeline Dashboard</title>
  <style>
    :root {
      --bg-page: #FFFFFF; --bg-surface: #F8FAFC; --bg-muted: #F1F5F9;
      --border-subtle: #E2E8F0; --border-strong: #CBD5E1;
      --text-primary: #0F172A; --text-secondary: #475569; --text-muted: #64748B;
      --btn-dark: #0F172A; --btn-dark-hover: #1E293B;
    }
    * { box-sizing: border-box; }
    body { font-family: "Segoe UI", Inter, Arial, sans-serif; margin: 0; padding: 28px 20px 48px; background: var(--bg-page); color: var(--text-primary); line-height: 1.5; }
    .container { max-width: 1200px; margin: 0 auto; }
    .header {
      display: flex; justify-content: space-between; align-items: center; margin-bottom: 24px; flex-wrap: wrap; gap: 12px;
      background: var(--bg-surface); border: 1px solid var(--border-subtle); border-radius: 14px; padding: 18px 24px; box-shadow: 0 1px 2px rgba(15, 23, 42, 0.04);
    }
    .header h2 { margin: 0; font-size: 20px; font-weight: 700; color: var(--text-primary); }
    .nav-actions { display: flex; gap: 10px; flex-wrap: wrap; }
    .btn-dark { background: var(--btn-dark); color: #FFFFFF; border: 1px solid var(--btn-dark); padding: 9px 15px; border-radius: 8px; text-decoration: none; font-weight: 600; font-size: 13px; }
    .btn-outline { background: var(--bg-page); color: var(--text-primary); border: 1px solid var(--border-strong); padding: 9px 15px; border-radius: 8px; text-decoration: none; font-weight: 600; font-size: 13px; }
    .stats-grid { display: grid; grid-template-columns: repeat(4, 1fr); gap: 18px; margin-bottom: 24px; }
    .stat-card { background: var(--bg-surface); border: 1px solid var(--border-subtle); border-radius: 14px; padding: 20px; box-shadow: 0 1px 2px rgba(15, 23, 42, 0.03); }
    .stat-label { font-size: 12.5px; font-weight: 600; color: var(--text-muted); margin-bottom: 8px; }
    .stat-value { font-size: 30px; font-weight: 700; color: var(--text-primary); }
    .panel { background: var(--bg-surface); border: 1px solid var(--border-subtle); border-radius: 14px; padding: 20px 22px; box-shadow: 0 1px 2px rgba(15, 23, 42, 0.03); }
    table { width: 100%; border-collapse: collapse; margin-top: 12px; font-size: 13px; background: var(--bg-page); border-radius: 10px; overflow: hidden; }
    th, td { text-align: left; padding: 12px 14px; border-bottom: 1px solid var(--border-subtle); }
    th { color: var(--text-secondary); background: var(--bg-muted); font-weight: 600; }
    @media (max-width: 900px) { .stats-grid { grid-template-columns: 1fr 1fr; } }
  </style>
</head>
<body>
  <div class="container">
    <div class="header">
      <h2>Upwork Pipeline Dashboard</h2>
      <div class="nav-actions">
        <a class="btn-outline" href="{{ url_for('download_excel_route') }}">Download Excel</a>
        <a class="btn-dark" href="{{ url_for('index') }}">Back to Job Feed</a>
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
      <div class="stat-card">
        <div class="stat-label">Jobs Disregarded (Total in Excel)</div>
        <div class="stat-value">{{ total_disregarded }}</div>
      </div>
    </div>

    <div class="panel">
      <h3 style="margin-top:0;">Accepted Jobs ({{ accepted_jobs|length }})</h3>
      {% if accepted_jobs %}
        <table>
          <thead>
            <tr>
              <th>Title</th>
              <th>Client Country</th>
              <th>Type / Rate or Budget</th>
              <th>Client Spend</th>
              <th>Fit Score</th>
            </tr>
          </thead>
          <tbody>
            {% for j in accepted_jobs %}
              <tr>
                <td><strong>{{ j.title }}</strong></td>
                <td>{{ j.client_country or j.location }}</td>
                <td>
                  {% if j.hourly_rate is not none %}
                    Hourly: ${{ j.hourly_rate }}/hr
                  {% elif j.budget is not none %}
                    Fixed: ${{ j.budget }}
                  {% else %}
                    Not specified
                  {% endif %}
                </td>
                <td>${{ "{:,.0f}".format(j.client_spend or 0) }}</td>
                <td>{{ j.prospect_score if j.prospect_score is not none else 'Not specified' }}</td>
              </tr>
            {% endfor %}
          </tbody>
        </table>
      {% else %}
        <p style="color:var(--text-muted); margin-bottom:0;">No jobs marked as accepted yet. Click "Accept Job" on any job in the feed.</p>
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
    alert_msg: str = "",
    error_msg: str = "",
    ai_msg: str = "",
    generated_job_id: str | None = None,
    proposal_text: str | None = None,
    summarized_job_id: str | None = None,
    expectation_summary: str | None = None,
):
    if active_tab not in ALLOWED_TABS:
        active_tab = "all"

    cfg = load_filters()
    all_jobs = load_jobs()
    subscribers = load_subscribers()
    batch_jobs = get_active_batch_jobs(all_jobs)
    filtered_all = filter_and_sort_jobs(batch_jobs, cfg)

    active_filtered_jobs = [j for j in filtered_all if not _parse_bool(j.get("disregarded"))]
    disregarded_filtered_jobs = [j for j in filtered_all if _parse_bool(j.get("disregarded"))]
    disregarded_all_jobs = [j for j in all_jobs if _parse_bool(j.get("disregarded"))]

    high_jobs = [
        j for j in active_filtered_jobs
        if (j.get("prospect_tier") == "high_prospect") or ((j.get("prospect_score") or 0) >= 60)
    ]
    low_jobs = [j for j in active_filtered_jobs if j not in high_jobs]
    hired_jobs = [j for j in filtered_all if _parse_bool(j.get("has_hires"))]

    if active_tab == "high_prospect":
        displayed_jobs = sorted(high_jobs, key=lambda j: (j.get("prospect_score") or 0), reverse=True)
    elif active_tab == "low_prospect":
        displayed_jobs = sorted(low_jobs, key=lambda j: (j.get("prospect_score") or 0), reverse=False)
    elif active_tab == "hired":
        displayed_jobs = hired_jobs
    elif active_tab == "disregarded":
        displayed_jobs = disregarded_filtered_jobs if disregarded_filtered_jobs else disregarded_all_jobs
    else:
        displayed_jobs = active_filtered_jobs

    accepted_count = sum(1 for j in all_jobs if _parse_bool(j.get("accepted")))
    disregarded_total_count = len(disregarded_all_jobs)
    disregarded_tab_count = len(disregarded_filtered_jobs) if disregarded_filtered_jobs else disregarded_total_count
    api_key_set = bool((os.environ.get("GEMINI_API_KEY") or "").strip())

    return render_template_string(
        FEED_TEMPLATE,
        cfg=cfg,
        jobs=displayed_jobs,
        subscribers=subscribers,
        current_batch_count=len(batch_jobs),
        all_filtered_count=len(active_filtered_jobs),
        high_count=len(high_jobs),
        low_count=len(low_jobs),
        hired_count=len(hired_jobs),
        disregarded_count=disregarded_tab_count,
        disregarded_total_count=disregarded_total_count,
        accepted_count=accepted_count,
        active_tab=active_tab,
        saved_msg=saved_msg,
        bulk_msg=bulk_msg,
        alert_msg=alert_msg,
        error_msg=error_msg,
        ai_msg=ai_msg,
        api_key_set=api_key_set,
        generated_job_id=generated_job_id,
        proposal_text=proposal_text,
        summarized_job_id=summarized_job_id,
        expectation_summary=expectation_summary,
    )


@app.route("/", methods=["GET"])
def index():
    tab = (request.args.get("tab") or "all").strip().lower()
    saved_msg = "Filters & sort order saved." if request.args.get("saved") == "1" else ""
    batch_cnt = request.args.get("batch_cnt")
    bulk_msg = f"Loaded {batch_cnt} job(s) from your current paste (previous jobs hidden from feed)." if batch_cnt is not None else ""
    alert_msg = request.args.get("alert_msg") or ""
    error_msg = request.args.get("error") or ""
    ai_msg = request.args.get("ai_msg") or ""
    return _render_feed(
        active_tab=tab,
        saved_msg=saved_msg,
        bulk_msg=bulk_msg,
        alert_msg=alert_msg,
        error_msg=error_msg,
        ai_msg=ai_msg,
    )


@app.route("/subscribers/add", methods=["POST"])
def add_subscriber_route():
    tab = (request.form.get("tab") or "all").strip().lower()
    name = (request.form.get("name") or "Team Member").strip()
    channel = (request.form.get("channel") or "whatsapp").strip().lower()
    if channel not in {"whatsapp", "telegram"}:
        channel = "whatsapp"
    target = (request.form.get("target") or "").strip()
    credential = (request.form.get("credential") or "").strip()

    if not target:
        return redirect(url_for("index", tab=tab, error="Please enter a mobile number (+91...) or Telegram Chat ID."))

    subs = load_subscribers()
    existing = next((s for s in subs if s.get("target") == target and s.get("channel") == channel), None)
    if existing:
        existing["name"] = name
        if credential:
            existing["credential"] = credential
        existing["active"] = True
        msg = f"Updated {name} ({target}) in alert list."
    else:
        sub_id = hashlib.md5(f"{channel}:{target}".encode("utf-8")).hexdigest()[:10]
        subs.append({
            "id": sub_id,
            "name": name,
            "channel": channel,
            "target": target,
            "credential": credential,
            "active": True,
        })
        msg = f"Added {name} ({target}) to alert list."

    save_subscribers(subs)
    return redirect(url_for("index", tab=tab, alert_msg=msg))


@app.route("/subscribers/toggle", methods=["POST"])
def toggle_subscriber_route():
    tab = (request.form.get("tab") or "all").strip().lower()
    sub_id = (request.form.get("sub_id") or "").strip()
    subs = load_subscribers()
    for s in subs:
        if s.get("id") == sub_id:
            s["active"] = not bool(s.get("active", True))
            break
    save_subscribers(subs)
    return redirect(url_for("index", tab=tab, alert_msg="Updated recipient alert status."))


@app.route("/subscribers/delete", methods=["POST"])
def delete_subscriber_route():
    tab = (request.form.get("tab") or "all").strip().lower()
    sub_id = (request.form.get("sub_id") or "").strip()
    subs = [s for s in load_subscribers() if s.get("id") != sub_id]
    save_subscribers(subs)
    return redirect(url_for("index", tab=tab, alert_msg="Removed recipient from alert list."))


@app.route("/subscribers/test", methods=["POST"])
def test_subscriber_route():
    tab = (request.form.get("tab") or "all").strip().lower()
    sub_id = (request.form.get("sub_id") or "").strip()
    sub = next((s for s in load_subscribers() if s.get("id") == sub_id), None)
    if not sub:
        return redirect(url_for("index", tab=tab, error="Alert recipient not found."))

    test_text = f"Test alert for {sub.get('name')}: Upwork Job Filter notifications are active!"
    if sub.get("channel") == "telegram":
        ok, info = _send_single_telegram(sub.get("target", ""), sub.get("credential", ""), test_text)
    else:
        ok, info = _send_single_whatsapp(sub.get("target", ""), sub.get("credential", ""), test_text)

    if ok:
        return redirect(url_for("index", tab=tab, alert_msg=f"Test alert sent to {sub.get('name')} ({sub.get('target')})."))
    return redirect(url_for("index", tab=tab, error=f"Alert failed for {sub.get('name')}: {info}"))


@app.route("/dashboard", methods=["GET"])
def dashboard_page():
    cfg = load_filters()
    all_jobs = load_jobs()
    batch_jobs = get_active_batch_jobs(all_jobs)
    filtered_jobs = [j for j in filter_and_sort_jobs(batch_jobs, cfg) if not _parse_bool(j.get("disregarded"))]
    accepted_jobs = [j for j in all_jobs if _parse_bool(j.get("accepted"))]
    disregarded_jobs = [j for j in all_jobs if _parse_bool(j.get("disregarded"))]
    return render_template_string(
        DASHBOARD_TEMPLATE,
        current_batch_count=len(batch_jobs),
        total_filtered=len(filtered_jobs),
        total_accepted=len(accepted_jobs),
        total_disregarded=len(disregarded_jobs),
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
    bulk_html = request.form.get("bulk_html", "")
    batch_cnt, batch_ids = replace_active_batch_jobs(bulk_text, bulk_html=bulk_html)
    ai_msg = ""
    if batch_ids:
        all_jobs = load_jobs()
        batch_set = set(batch_ids)
        for job in all_jobs:
            if str(job.get("id")) in batch_set:
                job["summary"] = _build_bullet_summary_fallback(
                    str(job.get("title") or ""),
                    str(job.get("description") or ""),
                )
        save_jobs(all_jobs)
        _, ai_msg = score_jobs_with_gemini(load_jobs(), target_ids=batch_set)
    return redirect(url_for("index", batch_cnt=str(batch_cnt), ai_msg=ai_msg))


@app.route("/accept-job", methods=["POST"])
def toggle_accept_job_route():
    job_id = (request.form.get("job_id") or "").strip()
    tab = (request.form.get("tab") or "all").strip().lower()
    all_jobs = load_jobs()
    for job in all_jobs:
        if str(job.get("id")) == job_id:
            next_acc = not _parse_bool(job.get("accepted"))
            job["accepted"] = next_acc
            if next_acc:
                job["disregarded"] = False
            break
    save_jobs(all_jobs)
    batch_ids = set(load_batch_ids() or [])
    updated_jobs, ai_msg = score_jobs_with_gemini(all_jobs, target_ids=batch_ids if batch_ids else None)
    save_jobs(updated_jobs)
    return redirect(url_for("index", tab=tab, ai_msg=ai_msg))


@app.route("/disregard-job", methods=["POST"])
def toggle_disregard_job_route():
    job_id = (request.form.get("job_id") or "").strip()
    tab = (request.form.get("tab") or "all").strip().lower()
    all_jobs = load_jobs()
    next_state = False
    for job in all_jobs:
        if str(job.get("id")) == job_id:
            next_state = not _parse_bool(job.get("disregarded"))
            job["disregarded"] = next_state
            if next_state:
                job["accepted"] = False
            break
    save_jobs(all_jobs)
    status_msg = "Job marked as disregarded and saved to Excel." if next_state else "Job restored from disregarded and saved to Excel."
    return redirect(url_for("index", tab=tab, ai_msg=status_msg))


@app.route("/analyze-prospects", methods=["POST"])
def analyze_prospects_route():
    tab = (request.form.get("tab") or "all").strip().lower()
    all_jobs = load_jobs()
    batch_ids = set(load_batch_ids() or [])
    updated_jobs, ai_msg = score_jobs_with_gemini(all_jobs, target_ids=batch_ids if batch_ids else None)
    save_jobs(updated_jobs)
    return redirect(url_for("index", tab=tab, ai_msg=ai_msg))


@app.route("/summarize-job", methods=["POST"])
def summarize_job_route():
    target_id = (request.form.get("job_id") or "").strip()
    tab = (request.form.get("tab") or "all").strip().lower()
    all_jobs = load_jobs()

    target_job = next((j for j in all_jobs if str(j.get("id")) == target_id), None)
    expectation_summary = None
    error_msg = ""

    if target_job is None:
        error_msg = "Selected job was not found."
    else:
        expectation_summary = generate_client_expectation_summary(target_job)
        target_job["summary"] = expectation_summary
        target_job["client_expectation_summary"] = expectation_summary
        save_jobs(all_jobs)

    return _render_feed(
        active_tab=tab,
        error_msg=error_msg,
        summarized_job_id=target_id,
        expectation_summary=expectation_summary,
    )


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
