from __future__ import annotations
import argparse
import csv
from collections import Counter
import hashlib
import html
import ipaddress
import json
import logging
import os
import re
import smtplib
import socket
import tempfile
import time
import uuid
from datetime import datetime, timedelta, timezone
from email.message import EmailMessage
from pathlib import Path
from urllib.parse import urljoin, urlparse
from zoneinfo import ZoneInfo
import requests
from bs4 import BeautifulSoup
from dotenv import load_dotenv
from openpyxl import load_workbook
from io import BytesIO
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry
from gemini_enrichment import (
    GeminiEnricher,
    extract_candidate_links,
    merge_enrichment,
    resolve_application_url,
    save_discovered,
    discover_sitemap_links,
)
from report_csv import read_records, write_records
from opportunity_report import write_markdown
from quality_gate import (
    ANNOUNCEMENT_TERMS,
    detect_access_issue,
    detect_login_only_page,
    email_url_block_reason,
    verify_opportunity,
)
from postgres_store import persist_output_files, persist_run

try:
    from playwright.sync_api import sync_playwright
except ImportError:
    sync_playwright = None

ROOT = Path(__file__).resolve().parent
load_dotenv(ROOT / ".env")
UTC = timezone.utc
INPUT_XLSX = Path(os.getenv(
    "INPUT_XLSX",
    str(ROOT / "input" / "Pharma_URLs_Login_Classification.xlsx"),
))
OUTPUT_DIR = ROOT / "output"
LOG_DIR = ROOT / "logs"
STATE_FILE = OUTPUT_DIR / "monitor_state.json"
MATCHES_FILE = OUTPUT_DIR / "rfp_grant_matches.csv"
RUN_REPORT = OUTPUT_DIR / "last_run_report.csv"
ALERT_REPORT = OUTPUT_DIR / "last_alert_candidates.csv"
REVIEW_ALERT_REPORT = OUTPUT_DIR / "last_review_candidates.csv"
FAILED_URL_REPORT = OUTPUT_DIR / "failed_urls_for_retry.csv"
SOURCE_HEALTH_REPORT = OUTPUT_DIR / "source_health.csv"
NOT_FOUND_SUPPRESSION_FILE = OUTPUT_DIR / "not_found_suppressions.json"
DAILY_RUN_LOG_DIR = OUTPUT_DIR / "daily_run_logs"
MARKDOWN_REPORT = OUTPUT_DIR / "opportunities.md"
try:
    NOT_FOUND_COOLDOWN_DAYS = max(1, int(os.getenv("NOT_FOUND_COOLDOWN_DAYS", "7")))
except ValueError:
    NOT_FOUND_COOLDOWN_DAYS = 7
REPORT_COLUMNS = [
    "company", "source_url", "final_url", "discovered_from", "http_status",
    "extraction_method", "page_title", "rfp_title", "title_source", "opportunity_type", "opportunity_title",
    "opportunity_status", "status_reason", "opportunity_id", "published_date",
    "published_date_text", "deadline_text", "deadline_date", "eligibility",
    "application_url", "evidence", "evidence_quote", "field_evidence", "funding_terms", "funding_amount",
    "sponsor", "sponsor_type", "therapeutic_areas", "target_topics", "focus", "geography", "reference_id",
    "contact_email", "source_type", "source_authority", "priority", "relevance_score", "change_type",
    "changed_fields", "flag", "gemini_relevance", "gemini_confidence",
    "gemini_summary", "document_status", "confidence_score", "verification_reason",
    "review_level", "candidate_type", "gemini_second_review", "gemini_second_relevant",
    "gemini_second_confidence", "gemini_second_summary", "gemini_second_evidence",
    "email_eligible", "email_block_reason", "access_issue", "checked_at", "error",
]
DAILY_RUN_LOG_COLUMNS = [
    "run_date", "run_id", "checked_at", "company", "source_url", "final_url",
    "discovery_stage", "discovery_method",
    "page_title", "rfp_title", "title_source", "opportunity_type", "opportunity_title", "candidate_type", "opportunity_status",
    "target_topics", "deadline_date", "deadline_text", "change_type", "finding_status",
    "finding_reason", "alert_candidate", "alert_status", "alert_reason", "alert_sent_at", "email_configured",
    "email_attempted", "review_email_sent", "alert_level", "review_candidate", "http_status", "extraction_method", "evidence", "error",
]

# Tune these lists to reduce or increase alert sensitivity.
FUNDING_TERMS = list(ANNOUNCEMENT_TERMS)
TOPIC_TERMS = [
    "oncology", "cancer", "tumor", "tumour", "hematology", "haematology",
    "pulmonary fibrosis", "hemophilia", "haemophilia", "gene therapy",
    "mucopolysaccharidosis", "fatty acid oxidation", "glycogen storage disease",
    "neuroscience", "neurology", "neurologic", "neurological", "parkinson",
    "migraine", "epilepsy", "multiple sclerosis", "alzheimer", "dementia",
    "brain", "neurodegenerative", "immuno-oncology", "precision oncology",
    "breast cancer", "lung cancer", "colorectal cancer", "prostate cancer",
    "pancreatic cancer", "ovarian cancer", "lymphoma", "leukemia", "leukaemia",
    "multiple myeloma", "solid tumor", "solid tumour", "tumor microenvironment",
    "car t", "cell therapy", "radiotherapy", "stroke", "cerebrovascular",
    "movement disorder", "alzheimer's disease", "seizure", "headache",
    "neuromuscular", "neuroimmunology", "motor neuron disease", "amyotrophic lateral sclerosis",
    "spinal muscular atrophy", "huntington's disease", "neuropathy", "cognitive impairment",
]
TARGET_TOPIC_TERMS = [
    "oncology", "cancer", "tumor", "tumour", "hematology", "haematology",
    "immuno-oncology", "precision oncology", "breast cancer", "lung cancer",
    "colorectal cancer", "prostate cancer", "pancreatic cancer", "ovarian cancer",
    "lymphoma", "leukemia", "leukaemia", "multiple myeloma", "solid tumor",
    "solid tumour", "tumor microenvironment", "car t", "neuroscience", "neurology",
    "neurologic", "neurological", "parkinson", "migraine", "epilepsy",
    "multiple sclerosis", "alzheimer", "dementia", "neurodegenerative", "brain",
    "stroke", "cerebrovascular", "movement disorder", "seizure", "headache",
    "neuromuscular", "neuroimmunology", "motor neuron disease",
    "amyotrophic lateral sclerosis", "spinal muscular atrophy", "huntington's disease",
    "neuropathy", "cognitive impairment",
]
SPECIALTY_FILTER_ENABLED = os.getenv("SPECIALTY_FILTER_ENABLED", "false").lower() in {"1", "true", "yes"}
IME_FOCUS_ENABLED = os.getenv("IME_FOCUS_ENABLED", "true").lower() in {"1", "true", "yes"}
GEMINI_REVIEW_MAX_RECORDS = int(os.getenv("GEMINI_REVIEW_MAX_RECORDS", "50"))
GEMINI_SECOND_REVIEW_MAX_RECORDS = int(os.getenv("GEMINI_SECOND_REVIEW_MAX_RECORDS", "200"))
GEMINI_ALTERNATIVE_LOOKUP = os.getenv("GEMINI_ALTERNATIVE_LOOKUP", "false").lower() in {"1", "true", "yes"}
OPEN_TERMS = [
    "now accepting", "accepting applications", "currently accepting",
    "application deadline", "due date", "submit by", "deadline",
    "open for applications", "applications are open", "proposal deadline",
]
CLOSED_TERMS = [
    "closed", "expired", "deadline has passed", "no longer accepting",
    "applications are no longer being accepted",
]
RFP_TERMS = ["request for proposal", "requests for proposals", "rfp", "call for proposals", "calls for proposals"]
FELLOWSHIP_TERMS = ("fellowship", "fellowships")
IME_TERMS = (
    "independent medical education", "medical education grant", "medical education grants",
    "medical education funding", "ime grant", "ime grants", "\bime\b",
)
EMAIL_CATEGORY_PATTERNS = {
    "RFP": re.compile(r"\b(?:RFP|requests? for proposals?|calls? for proposals?)\b", re.I),
    "CGA": re.compile(r"\bCGA\b|\bcall for grant applications?\b", re.I),
    "IME": re.compile(r"\bIME\b|\bindependent medical education\b", re.I),
}
MAX_TEXT_CHARS = int(os.getenv("MAX_TEXT_CHARS", "1500000"))
MAX_RESPONSE_BYTES = int(os.getenv("MAX_RESPONSE_BYTES", "15000000"))
MAX_REDIRECTS = int(os.getenv("MAX_REDIRECTS", "5"))
REQUEST_TIMEOUT = int(os.getenv("REQUEST_TIMEOUT", "25"))
APPLICATION_LINK_TIMEOUT = int(os.getenv("APPLICATION_LINK_TIMEOUT", "10"))
DELAY_SECONDS = float(os.getenv("DELAY_SECONDS", "1.0"))
USE_PLAYWRIGHT_FALLBACK = os.getenv("USE_PLAYWRIGHT_FALLBACK", "true").lower() in {"1", "true", "yes"}
PLAYWRIGHT_STORAGE_STATE = os.getenv("PLAYWRIGHT_STORAGE_STATE", "").strip()
USER_AGENT = os.getenv("USER_AGENT", "PharmaRFPMonitor/1.0 (polite public-page monitoring)")
GEMINI_DISCOVERY = os.getenv("GEMINI_DISCOVERY", "false").lower() in {"1", "true", "yes"}
GEMINI_MAX_RESULTS = int(os.getenv("GEMINI_MAX_RESULTS", "50"))
GEMINI_DISCOVERED_FILE = OUTPUT_DIR / "gemini_discovered_urls.json"
URL_CLASSIFICATION_FILE = OUTPUT_DIR / "url_access_classification.csv"
GEMINI_REVIEW = os.getenv("GEMINI_REVIEW", "false").lower() in {"1", "true", "yes"}
GEMINI_MODEL = os.getenv("GEMINI_MODEL", "gemini-2.5-flash")
LOGIN_CLASSIFICATION_XLSX = os.getenv("LOGIN_CLASSIFICATION_XLSX", "").strip()
PHARMA_NAMES_XLSX = os.getenv("PHARMA_NAMES_XLSX", "").strip()
PHARMA_NAMES_MAX = int(os.getenv("PHARMA_NAMES_MAX", "500"))
MAX_LINKS_PER_SEED = int(os.getenv("MAX_LINKS_PER_SEED", "20"))
LINK_DISCOVERY_DEPTH = int(os.getenv("LINK_DISCOVERY_DEPTH", "2"))
MAX_DISCOVERED_URLS = int(os.getenv("MAX_DISCOVERED_URLS", "200"))
MAX_FAILURE_RATIO = float(os.getenv("MAX_FAILURE_RATIO", "0.50"))
ALERT_MIN_LEAD_DAYS = int(os.getenv("ALERT_MIN_LEAD_DAYS", "20"))
REQUIRE_VERIFIABLE_ALERT_DEADLINE = os.getenv("REQUIRE_VERIFIABLE_ALERT_DEADLINE", "true").lower() in {"1", "true", "yes"}
REVIEW_EMAIL_ENABLED = os.getenv("REVIEW_EMAIL_ENABLED", "true").lower() in {"1", "true", "yes"}
MONITOR_TIMEZONE = ZoneInfo("Asia/Kolkata")
HEALTH_FILE = OUTPUT_DIR / "health.json"
RUN_ID = uuid.uuid4().hex[:12]

class JsonFormatter(logging.Formatter):
    """Emit machine-readable logs while retaining the human message."""

    def format(self, record):
        payload = {
            "timestamp": datetime.fromtimestamp(record.created, UTC).isoformat(),
            "level": record.levelname,
            "logger": record.name,
            "run_id": RUN_ID,
            "message": record.getMessage(),
        }
        if record.exc_info:
            payload["exception"] = self.formatException(record.exc_info)
        return json.dumps(payload, ensure_ascii=False)

def setup_logging():
    LOG_DIR.mkdir(parents=True, exist_ok=True)
    formatter = JsonFormatter()
    file_handler = logging.FileHandler(LOG_DIR / "monitor.log", encoding="utf-8")
    stream_handler = logging.StreamHandler()
    file_handler.setFormatter(formatter)
    stream_handler.setFormatter(formatter)
    logging.basicConfig(
        level=logging.INFO,
        handlers=[file_handler, stream_handler],
        force=True,
    )

def atomic_write_json(path: Path, value: object) -> None:
    """Write JSON durably so an interrupted run cannot corrupt the target."""
    path.parent.mkdir(parents=True, exist_ok=True)
    fd, temporary_name = tempfile.mkstemp(prefix=f".{path.name}.", suffix=".tmp", dir=path.parent)
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as handle:
            json.dump(value, handle, indent=2, ensure_ascii=False)
            handle.write("\n")
            handle.flush()
            os.fsync(handle.fileno())
        os.replace(temporary_name, path)
    except Exception:
        try:
            os.unlink(temporary_name)
        except FileNotFoundError:
            pass
        raise

def normalize_url(url):
    if not isinstance(url, str):
        return ""
    url = url.strip()
    if not url:
        return ""
    if url.startswith("//"):
        url = "https:" + url
    if not re.match(r"^https?://", url, re.I):
        return ""
    return url


def is_safe_public_url(url: str) -> bool:
    """Allow only public HTTP(S) URLs; prevent SSRF through redirects and inputs."""
    try:
        parsed = urlparse(url)
        if parsed.scheme.lower() not in {"http", "https"} or not parsed.hostname:
            return False
        if parsed.username or parsed.password:
            return False
        hostname = parsed.hostname.rstrip(".").casefold()
        if hostname in {"localhost", "localhost.localdomain", "ip6-localhost"} or hostname.endswith(".local"):
            return False
        addresses = socket.getaddrinfo(hostname, parsed.port or (443 if parsed.scheme.lower() == "https" else 80), type=socket.SOCK_STREAM)
        if not addresses:
            return False
        for address in addresses:
            ip = ipaddress.ip_address(address[4][0])
            if not ip.is_global:
                return False
        return True
    except (ValueError, socket.gaierror, OSError):
        return False


def safe_get(session, url: str, *, timeout: int = REQUEST_TIMEOUT):
    """Fetch with bounded, validated redirects instead of following arbitrary URLs."""
    current = normalize_url(url)
    for _ in range(MAX_REDIRECTS + 1):
        if not is_safe_public_url(current):
            raise ValueError(f"Blocked non-public or invalid URL: {current}")
        response = session.get(current, timeout=timeout, allow_redirects=False, stream=True)
        if response.is_redirect or response.is_permanent_redirect:
            location = response.headers.get("Location", "")
            response.close()
            current = normalize_url(urljoin(current, location))
            if not current:
                raise ValueError("Redirect did not provide a valid HTTP(S) location")
            continue
        response.url = current
        return response
    raise ValueError(f"Too many redirects for URL: {url}")


def read_response_bytes(response) -> bytes:
    """Read at most MAX_RESPONSE_BYTES to prevent oversized-response exhaustion."""
    try:
        declared = int(response.headers.get("Content-Length", "0") or 0)
    except ValueError:
        declared = 0
    if declared > MAX_RESPONSE_BYTES:
        response.close()
        raise ValueError(f"Response exceeds MAX_RESPONSE_BYTES ({MAX_RESPONSE_BYTES})")
    data = bytearray()
    try:
        for chunk in response.iter_content(chunk_size=65536):
            if not chunk:
                continue
            data.extend(chunk)
            if len(data) > MAX_RESPONSE_BYTES:
                raise ValueError(f"Response exceeds MAX_RESPONSE_BYTES ({MAX_RESPONSE_BYTES})")
        return bytes(data)
    finally:
        response.close()

def load_input(path: Path):
    if not path.exists():
        raise FileNotFoundError(
            f"Input workbook not found: {path}\n"
            "Place the workbook in input/ or set INPUT_XLSX in .env."
        )
    # Read actual cell hyperlinks, because the uploaded workbook's URL cells display
    # friendly labels while the real URLs are stored as hyperlink targets.
    wb = load_workbook(path, data_only=True)
    records = []
    for ws in wb.worksheets:
        headers = [str(c.value).strip() if c.value is not None else "" for c in ws[1]]
        header_map = {h.lower(): i for i, h in enumerate(headers)}
        company_idx = header_map.get("company")
        url_idx = header_map.get("url")
        desc_idx = header_map.get("description")
        if company_idx is None or url_idx is None:
            logging.warning("Skipping worksheet %s: missing Company or URL columns", ws.title)
            continue
        sheet_label = ws.title.casefold()
        access_class = (
            "login_required" if "login" in sheet_label and "required" in sheet_label
            else "public" if "no login" in sheet_label or "public" in sheet_label
            else "unknown"
        )
        for row_idx in range(2, ws.max_row + 1):
            company_cell = ws.cell(row_idx, company_idx + 1)
            url_cell = ws.cell(row_idx, url_idx + 1)
            desc_cell = ws.cell(row_idx, desc_idx + 1) if desc_idx is not None else None
            company = str(company_cell.value or "").strip()
            # URL cells contain friendly labels; use the hyperlink target.
            url = normalize_url(url_cell.hyperlink.target if url_cell.hyperlink else url_cell.value)
            description = str(desc_cell.value or "").strip() if desc_cell else ""
            if company and url and is_safe_public_url(url):
                records.append({
                    "company": company, "url": url, "description": description,
                    "access_class": access_class, "source_sheet": ws.title,
                })
            elif company or url:
                logging.warning("Skipping %s row %s: missing company or usable URL", ws.title, row_idx)
    # Deduplicate by company+URL
    unique, seen = [], set()
    for r in records:
        key = (r["company"].casefold(), r["url"].rstrip("/").casefold())
        if key not in seen:
            seen.add(key)
            unique.append(r)
    logging.info(
        "Input classification: public=%d, login_required=%d, unknown=%d.",
        sum(r.get("access_class") == "public" for r in unique),
        sum(r.get("access_class") == "login_required" for r in unique),
        sum(r.get("access_class") == "unknown" for r in unique),
    )
    return unique

def load_failed_url_retries() -> list[dict]:
    """Load the previous run's failed URLs and place them first in the queue."""
    if not FAILED_URL_REPORT.exists():
        return []
    records = []
    try:
        with FAILED_URL_REPORT.open("r", newline="", encoding="utf-8-sig") as handle:
            for row in csv.DictReader(handle):
                company = str(row.get("company", "")).strip()
                url = normalize_url(row.get("source_url", ""))
                if company and url and is_safe_public_url(url):
                    records.append({
                        "company": company,
                        "url": url,
                        "description": str(row.get("focus", "")).strip(),
                        "access_class": "public",
                        "discovered_from": "failed_url_retry",
                    })
    except Exception:
        logging.exception("Could not load failed URL retry report: %s", FAILED_URL_REPORT)
        return []
    unique = []
    seen = set()
    for record in records:
        key = (record["company"].casefold(), record["url"].casefold())
        if key not in seen:
            seen.add(key)
            unique.append(record)
    logging.info("Loaded %d failed URL(s) for priority retry.", len(unique))
    return unique


def not_found_suppression_key(company: str, url: str) -> str:
    """Return a stable company+URL key for the not-found cooldown store."""
    return f"{str(company or '').strip().casefold()}|{normalize_url(url).rstrip('/').casefold()}"


def load_not_found_suppressions() -> dict[str, str]:
    """Load active page-not-found suppressions and discard expired entries."""
    if not NOT_FOUND_SUPPRESSION_FILE.exists():
        return {}
    try:
        with NOT_FOUND_SUPPRESSION_FILE.open("r", encoding="utf-8") as handle:
            raw = json.load(handle)
    except Exception:
        logging.exception("Could not load not-found suppression state: %s", NOT_FOUND_SUPPRESSION_FILE)
        return {}
    if not isinstance(raw, dict):
        return {}
    now = datetime.now(UTC)
    active = {}
    for key, value in raw.items():
        try:
            expiry = datetime.fromisoformat(str(value).replace("Z", "+00:00"))
            if expiry.tzinfo is None:
                expiry = expiry.replace(tzinfo=UTC)
            if expiry > now:
                active[str(key)] = expiry.astimezone(UTC).isoformat(timespec="seconds")
        except (TypeError, ValueError):
            continue
    if active != raw:
        try:
            atomic_write_json(NOT_FOUND_SUPPRESSION_FILE, active)
        except Exception:
            logging.exception("Could not clean expired not-found suppressions.")
    return active


def is_not_found_suppressed(record: dict, suppressions: dict[str, str], now: datetime | None = None) -> bool:
    """Return True while a source is inside its configured not-found cooldown."""
    expiry_text = suppressions.get(not_found_suppression_key(record.get("company", ""), record.get("url", record.get("source_url", ""))))
    if not expiry_text:
        return False
    try:
        expiry = datetime.fromisoformat(str(expiry_text).replace("Z", "+00:00"))
        if expiry.tzinfo is None:
            expiry = expiry.replace(tzinfo=UTC)
        return expiry > (now or datetime.now(UTC))
    except (TypeError, ValueError):
        return False


def update_not_found_suppressions(suppressions: dict[str, str], results: list[dict]) -> int:
    """Start/refresh cooldowns for genuine HTTP 404 or page-not-found results."""
    now = datetime.now(UTC)
    expiry = (now + timedelta(days=NOT_FOUND_COOLDOWN_DAYS)).isoformat(timespec="seconds")
    updated = 0
    for result in results:
        status = int(result.get("http_status") or 0)
        searchable = " ".join(
            str(result.get(field, ""))
            for field in ("error", "page_title", "verification_reason", "status_reason")
        ).casefold()
        if status != 404 and "page not found" not in searchable and not re.search(r"\b404\b", searchable):
            continue
        key = not_found_suppression_key(result.get("company", ""), result.get("source_url", ""))
        if key and key != "|":
            suppressions[key] = expiry
            updated += 1
    atomic_write_json(NOT_FOUND_SUPPRESSION_FILE, suppressions)
    return updated

def load_pharma_names(path: Path, limit: int = 500) -> list[str]:
    """Read a one-column company-name workbook such as the Drugs.com export."""
    if not path.exists():
        raise FileNotFoundError(f"Pharma names workbook not found: {path}")
    wb = load_workbook(path, data_only=True, read_only=True)
    names = []
    for ws in wb.worksheets:
        for row in ws.iter_rows(values_only=True):
            value = next((str(cell).strip() for cell in row if cell is not None and str(cell).strip()), "")
            if value and value.casefold() not in {"company", "company name", "pharma name", "pharmaceutical company"}:
                names.append(value)
    names = list(dict.fromkeys(names))[:limit]
    logging.info("Loaded %d supplemental pharma name(s) from %s.", len(names), path)
    return names

def load_pharma_workbook_urls(path: Path) -> list[dict]:
    """Load URLs already discovered into the pharma-name workbook."""
    # Use normal mode because repeated cell access on a read-only worksheet can
    # rescan the XML for every row and become extremely slow on formatted files.
    wb = load_workbook(path, data_only=True, read_only=False)
    records = []
    for ws in wb.worksheets:
        headers = {str(cell.value or "").strip().casefold(): index for index, cell in enumerate(next(ws.iter_rows(max_row=1)), start=1)}
        name_col = headers.get("company name") or headers.get("company")
        url_col = headers.get("grant/rfp urls") or headers.get("grant/rfp url(s)")
        description_col = headers.get("grant/rfp descriptions")
        if not name_col or not url_col:
            continue
        for row_number in range(2, ws.max_row + 1):
            company = str(ws.cell(row_number, name_col).value or "").strip()
            raw_urls = str(ws.cell(row_number, url_col).value or "").strip()
            description = str(ws.cell(row_number, description_col).value or "").strip() if description_col else ""
            for url in re.split(r"\s*\n\s*", raw_urls):
                url = normalize_url(url)
                # These URLs were already validated when Gemini populated the
                # workbook. Defer DNS/IP safety checks to safe_get so loading
                # the workbook does not perform a slow network lookup per URL.
                parsed = urlparse(url)
                if company and url and parsed.scheme in {"http", "https"} and parsed.netloc:
                    records.append({
                        "company": company,
                        "url": url,
                        "description": description,
                        "access_class": "public",
                        "source_sheet": ws.title,
                        "discovered_from": "pharma_names_workbook",
                    })
    unique = []
    seen = set()
    for record in records:
        key = (record["company"].casefold(), record["url"].casefold())
        if key not in seen:
            seen.add(key)
            unique.append(record)
    logging.info("Loaded %d stored public grant/RFP URL(s) from %s.", len(unique), path)
    return unique

def write_url_classification(records):
    """Persist the access classification used for the current scrape."""
    fields = ["company", "url", "access_class", "source_sheet", "discovered_from", "description"]
    URL_CLASSIFICATION_FILE.parent.mkdir(parents=True, exist_ok=True)
    with URL_CLASSIFICATION_FILE.open("w", newline="", encoding="utf-8-sig") as handle:
        writer = csv.DictWriter(handle, fieldnames=fields)
        writer.writeheader()
        for record in records:
            writer.writerow({field: record.get(field, "") for field in fields})

def populate_pharma_names_workbook(path: Path, gemini: GeminiEnricher, batch_size: int = 50) -> tuple[int, int]:
    """Use Gemini Search to add public grant/RFP URLs beside each company name."""
    wb = load_workbook(path)
    ws = wb.active
    header_row = 1
    name_col = 1
    headers = [str(cell.value or "").strip().casefold() for cell in ws[header_row]]
    for index, header in enumerate(headers, start=1):
        if header in {"company", "company name", "pharma name", "pharmaceutical company"}:
            name_col = index
            break
    output_headers = [
        "Grant/RFP URLs", "Grant/RFP Descriptions", "Gemini Discovery Status", "Gemini Discovered At"
    ]
    start_col = ws.max_column + 1
    for offset, header in enumerate(output_headers):
        ws.cell(header_row, start_col + offset).value = header

    names = []
    row_by_name = {}
    for row_number in range(header_row + 1, ws.max_row + 1):
        name = str(ws.cell(row_number, name_col).value or "").strip()
        if name:
            names.append(name)
            row_by_name.setdefault(name.casefold(), []).append(row_number)

    candidates = []
    for start in range(0, len(names), batch_size):
        batch = names[start:start + batch_size]
        logging.info("Gemini pharma URL discovery batch %d/%d: %d company name(s).",
                     start // batch_size + 1, (len(names) + batch_size - 1) // batch_size, len(batch))
        candidates.extend(gemini.discover_company_sources(batch, max_results=max(GEMINI_MAX_RESULTS, 100)))

    by_company = {}
    for candidate in candidates:
        by_company.setdefault(candidate.company.casefold(), []).append(candidate)
    discovered_at = datetime.now(MONITOR_TIMEZONE).strftime("%d/%m/%y %H:%M:%S")
    matched = 0
    for name, row_numbers in row_by_name.items():
        matches = by_company.get(name, [])
        values = [candidate.url for candidate in matches]
        descriptions = [candidate.description for candidate in matches if candidate.description]
        status = "FOUND" if values else "NOT_FOUND"
        for row_number in row_numbers:
            ws.cell(row_number, start_col).value = "\n".join(dict.fromkeys(values))
            ws.cell(row_number, start_col + 1).value = "\n".join(dict.fromkeys(descriptions))
            ws.cell(row_number, start_col + 2).value = status
            ws.cell(row_number, start_col + 3).value = discovered_at
        if values:
            matched += 1

    temporary = path.with_suffix(path.suffix + ".tmp")
    wb.save(temporary)
    os.replace(temporary, path)
    logging.info("Gemini pharma URL discovery wrote %d URL(s) for %d/%d company name(s) to %s.",
                 len(candidates), matched, len(row_by_name), path)
    return len(candidates), matched

def organize_pharma_names_workbook(path: Path) -> int:
    """Create a front-of-workbook, easy-to-find sheet from discovered columns."""
    wb = load_workbook(path)
    source = wb.active
    headers = {str(cell.value or "").strip().casefold(): cell.column for cell in source[1]}
    name_col = headers.get("company name") or headers.get("company") or 1
    url_col = headers.get("grant/rfp urls")
    description_col = headers.get("grant/rfp descriptions")
    status_col = headers.get("gemini discovery status")
    discovered_col = headers.get("gemini discovered at")
    if not url_col:
        raise ValueError("The workbook does not contain a 'Grant/RFP URLs' column yet.")

    if "Grant_RFP_URLs" in wb.sheetnames:
        del wb["Grant_RFP_URLs"]
    target = wb.create_sheet("Grant_RFP_URLs", 0)
    target.append(["Company name", "Grant/RFP URL(s)", "Description", "Status", "Discovered At"])
    for row_number in range(2, source.max_row + 1):
        company = str(source.cell(row_number, name_col).value or "").strip()
        if not company:
            continue
        urls = str(source.cell(row_number, url_col).value or "").strip()
        description = str(source.cell(row_number, description_col).value or "").strip() if description_col else ""
        status = str(source.cell(row_number, status_col).value or "").strip() if status_col else ""
        discovered_at = str(source.cell(row_number, discovered_col).value or "").strip() if discovered_col else ""
        target.append([company, urls, description, status, discovered_at])
    target.freeze_panes = "A2"
    target.auto_filter.ref = target.dimensions
    for column, width in {"A": 32, "B": 70, "C": 70, "D": 18, "E": 22}.items():
        target.column_dimensions[column].width = width
    temporary = path.with_suffix(path.suffix + ".tmp")
    wb.save(temporary)
    os.replace(temporary, path)
    logging.info("Created Grant_RFP_URLs sheet with %d company row(s) in %s.", target.max_row - 1, path)
    return target.max_row - 1

def make_session():
    session = requests.Session()
    session.headers.update({"User-Agent": USER_AGENT, "Accept": "text/html,application/xhtml+xml"})
    retry = Retry(total=2, connect=2, read=2, backoff_factor=0.7,
                  status_forcelist=[429, 500, 502, 503, 504],
                  allowed_methods=["GET"], raise_on_status=False)
    adapter = HTTPAdapter(max_retries=retry)
    session.mount("http://", adapter)
    session.mount("https://", adapter)
    return session

def discover_page_links(session, records):
    """Add bounded relevant links through the configured number of layers."""
    seeds = list(records)
    existing = {(r["company"].casefold(), r["url"].casefold()) for r in records}
    added = 0
    for seed in seeds:
        if added >= MAX_DISCOVERED_URLS:
            break
        try:
            response = safe_get(session, seed["url"])
            content_type = response.headers.get("Content-Type", "").lower()
            body = read_response_bytes(response)
            if response.status_code >= 400 or "html" not in content_type:
                continue
            candidate_links = discover_sitemap_links(session, response.url, MAX_LINKS_PER_SEED, REQUEST_TIMEOUT)
            page_html = body.decode(response.encoding or "utf-8", errors="replace")
            candidate_links += extract_candidate_links(response.url, page_html, MAX_LINKS_PER_SEED, allow_external=True)
            for link in dict.fromkeys(candidate_links):
                if not is_safe_public_url(link):
                    continue
                key = (seed["company"].casefold(), link.casefold())
                if key in existing:
                    continue
                linked_record = {
                    "company": seed["company"], "url": link,
                    "description": seed.get("description", ""),
                    "discovered_from": "page_link",
                    "_link_depth": int(seed.get("_link_depth", 0)) + 1,
                }
                records.append(linked_record)
                if linked_record["_link_depth"] < LINK_DISCOVERY_DEPTH:
                    seeds.append(linked_record)
                existing.add(key)
                added += 1
                if added >= MAX_DISCOVERED_URLS:
                    break
        except Exception as exc:
            logging.warning("Link discovery failed for %s: %s", seed["url"], exc)
    logging.info("Page-link discovery added %d URL(s).", added)
    return records

def looks_like_pdf(url, content_type, content):
    return (
        "application/pdf" in (content_type or "").lower()
        or urlparse(url).path.lower().endswith(".pdf")
        or (content or b"").lstrip().startswith(b"%PDF-")
    )

def extract_pdf_text(pdf_bytes):
    """
    Extract text from both ordinary PDFs and many scanned PDFs.
    PyMuPDF is the primary extractor. If the PDF has no usable text,
    optional OCR can be attempted with pytesseract + a local Tesseract install.
    """
    try:
        import fitz  # PyMuPDF
    except ImportError as exc:
        raise RuntimeError("PDF support requires PyMuPDF. Install with: pip install pymupdf") from exc

    pages_text = []
    with fitz.open(stream=pdf_bytes, filetype="pdf") as doc:
        for page_number, page in enumerate(doc, start=1):
            try:
                page_text = page.get_text("text", sort=True) or ""
            except Exception:
                page_text = ""
            if page_text.strip():
                pages_text.append(f"\n[PDF page {page_number}]\n{page_text.strip()}")

    text = "\n".join(pages_text).strip()
    if len(text) >= 80:
        return text[:MAX_TEXT_CHARS], "pymupdf"

    # OCR is optional because it requires a separate Tesseract installation.
    try:
        import pytesseract
        from PIL import Image
        import fitz
        ocr_pages = []
        with fitz.open(stream=pdf_bytes, filetype="pdf") as doc:
            for page_number, page in enumerate(doc, start=1):
                pix = page.get_pixmap(matrix=fitz.Matrix(2, 2), alpha=False)
                image = Image.open(BytesIO(pix.tobytes("png")))
                page_text = pytesseract.image_to_string(image) or ""
                if page_text.strip():
                    ocr_pages.append(f"\n[PDF page {page_number} - OCR]\n{page_text.strip()}")
        ocr_text = "\n".join(ocr_pages).strip()
        if len(ocr_text) > len(text):
            return ocr_text[:MAX_TEXT_CHARS], "ocr"
    except Exception:
        pass

    if text:
        return text[:MAX_TEXT_CHARS], "pymupdf_low_text"
    return "", "no_extractable_text; scanned PDF may require OCR"

def extract_with_requests(session, url):
    response = safe_get(session, url)
    body = read_response_bytes(response)
    if response.status_code >= 400:
        raise requests.HTTPError(f"HTTP {response.status_code} for {response.url}")
    content_type = response.headers.get("Content-Type", "").lower()
    if looks_like_pdf(response.url, content_type, body):
        pdf_text, pdf_method = extract_pdf_text(body)
        pdf_note = "" if pdf_text.strip() else "No text extracted from PDF; scanned PDF may need OCR or manual review"
        return response.url, Path(urlparse(response.url).path).name or "PDF document", pdf_text, response.status_code, pdf_note, pdf_method
    page_html = body.decode(response.encoding or "utf-8", errors="replace")
    soup = BeautifulSoup(page_html, "html.parser")
    for tag in soup(["script", "style", "noscript", "svg", "nav", "footer", "header"]):
        tag.decompose()
    title = soup.title.get_text(" ", strip=True) if soup.title else ""
    text = re.sub(r"\s+", " ", soup.get_text(" ", strip=True))[:MAX_TEXT_CHARS]
    return response.url, title, text, response.status_code, "", "requests"

def extract_with_playwright(url):
    if sync_playwright is None:
        raise RuntimeError("Playwright is not installed.")
    if not is_safe_public_url(url):
        raise ValueError(f"Blocked non-public or invalid URL: {url}")
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)
        context_options = {"user_agent": USER_AGENT}
        if PLAYWRIGHT_STORAGE_STATE and Path(PLAYWRIGHT_STORAGE_STATE).exists():
            context_options["storage_state"] = PLAYWRIGHT_STORAGE_STATE
        context = browser.new_context(**context_options)
        def route_handler(route):
            if is_safe_public_url(route.request.url):
                route.continue_()
            else:
                route.abort()
        context.route("**/*", route_handler)
        page = context.new_page()
        try:
            page.goto(url, wait_until="domcontentloaded", timeout=45000)
            page.wait_for_timeout(1800)
            final_url = page.url
            if not is_safe_public_url(final_url):
                raise ValueError(f"Blocked redirect to non-public URL: {final_url}")
            title = page.title()
            text = page.locator("body").inner_text(timeout=10000)
            return final_url, title, re.sub(r"\s+", " ", text)[:MAX_TEXT_CHARS], 200, "", "playwright"
        finally:
            context.close()
            browser.close()

def resolve_application_url_from_page(session, source_url, final_url, page_text=""):
    """Resolve the direct RFP/grant document link from a public landing page."""
    if is_safe_public_url(final_url) and urlparse(final_url).path.casefold().endswith((".pdf", ".doc", ".docx", ".xls", ".xlsx")):
        return final_url
    response = None
    try:
        response = safe_get(
            session,
            final_url or source_url,
            timeout=APPLICATION_LINK_TIMEOUT,
        )
        body = read_response_bytes(response)
        if response.status_code >= 400:
            raise requests.HTTPError(f"HTTP {response.status_code} for {response.url}")
        deterministic = resolve_application_url(response.url, body.decode(response.encoding or "utf-8", errors="replace"))
        if deterministic and is_safe_public_url(deterministic):
            return deterministic
    except Exception as exc:
        logging.warning("Could not resolve application link from %s: %s", source_url, exc)

    # A number of company grant pages block requests but expose the RFP link in
    # the rendered DOM. Use the existing Playwright fallback when available.
    if sync_playwright is not None:
        try:
            with sync_playwright() as p:
                browser = p.chromium.launch(headless=True)
                context_options = {"user_agent": USER_AGENT}
                if PLAYWRIGHT_STORAGE_STATE and Path(PLAYWRIGHT_STORAGE_STATE).exists():
                    context_options["storage_state"] = PLAYWRIGHT_STORAGE_STATE
                context = browser.new_context(**context_options)
                def route_handler(route):
                    if is_safe_public_url(route.request.url):
                        route.continue_()
                    else:
                        route.abort()
                page = context.new_page()
                try:
                    if not is_safe_public_url(source_url):
                        raise ValueError(f"Blocked non-public or invalid URL: {source_url}")
                    context.route("**/*", route_handler)
                    page.goto(source_url, wait_until="domcontentloaded", timeout=45000)
                    page.wait_for_timeout(1800)
                    rendered_url = page.url
                    if not is_safe_public_url(rendered_url):
                        raise ValueError(f"Blocked redirect to non-public URL: {rendered_url}")
                    rendered_html = page.content()
                    deterministic = resolve_application_url(rendered_url, rendered_html)
                    if deterministic and is_safe_public_url(deterministic):
                        return deterministic
                finally:
                    context.close()
                    browser.close()
        except Exception as exc:
            logging.warning("Rendered link resolution failed for %s: %s", source_url, exc)

    return ""

def find_terms(text, terms):
    low = text.casefold()
    return [term for term in terms if re.search(r"(?<!\w)" + re.escape(term.casefold()) + r"(?!\w)", low)]

def classify(company, url, description, text):
    combined = " ".join([company, url, description, text])
    funding = find_terms(combined, FUNDING_TERMS)
    topics = find_terms(combined, TOPIC_TERMS)
    target_topics = find_terms(combined, TARGET_TOPIC_TERMS if SPECIALTY_FILTER_ENABLED else TOPIC_TERMS)
    rfp_terms = find_terms(combined, RFP_TERMS)
    open_signals = find_terms(combined, OPEN_TERMS)
    closed_signals = find_terms(combined, CLOSED_TERMS)
    target_rfp = bool(funding and rfp_terms and (target_topics if SPECIALTY_FILTER_ENABLED else True))
    return {
        "funding_terms": funding,
        "topic_terms": topics,
        "target_topics": target_topics,
        "rfp_terms": rfp_terms,
        "open_signals": open_signals,
        "closed_signals": closed_signals,
        "is_target_rfp": target_rfp,
        "flag": target_rfp,
        "priority": "HIGH" if target_rfp and open_signals and not closed_signals
                    else "MEDIUM" if target_rfp
                    else "NONE",
    }

def opportunity_fingerprint(final_url, application_url, title, deadline_text, evidence_quote, target_topics):
    """Fingerprint opportunity fields, excluding volatile page-wide navigation text."""
    payload = json.dumps({
        "final_url": final_url or "",
        "application_url": application_url or "",
        "title": re.sub(r"\s+", " ", title or "").strip(),
        "deadline": re.sub(r"\s+", " ", deadline_text or "").strip(),
        "evidence": re.sub(r"\s+", " ", evidence_quote or "").strip(),
        "target_topics": sorted(target_topics or []),
    }, sort_keys=True, ensure_ascii=False)
    return hashlib.sha256(payload.encode("utf-8")).hexdigest()

def is_target_rfp_record(record, update=None):
    """Require explicit RFP/proposal language, optionally scoped by specialty."""
    update = update or {}
    text = " ".join(str(record.get(field, "")) for field in (
        "company", "page_title", "opportunity_title", "evidence", "evidence_quote",
        "focus", "therapeutic_areas", "funding_terms",
    )) + " " + " ".join(str(update.get(field, "")) for field in (
        "opportunity_title", "evidence", "evidence_quote", "focus", "therapeutic_areas", "funding_terms",
    ))
    topic_match = find_terms(text, TARGET_TOPIC_TERMS) if SPECIALTY_FILTER_ENABLED else True
    opportunity_text = " ".join(str(record.get(field, "")) for field in (
        "opportunity_title", "evidence", "evidence_quote", "focus", "therapeutic_areas", "funding_terms",
    )) + " " + " ".join(str(update.get(field, "")) for field in (
        "opportunity_title", "evidence", "evidence_quote", "focus", "therapeutic_areas", "funding_terms",
    ))
    fellowship_only = bool(find_terms(opportunity_text, FELLOWSHIP_TERMS))
    ime_match = any(re.search(term, opportunity_text, re.I) for term in IME_TERMS)
    announcement_match = bool(find_terms(text, RFP_TERMS) or ime_match)
    return bool(
        topic_match
        and announcement_match
        and not fellowship_only
        and (not IME_FOCUS_ENABLED or ime_match)
    )


def is_expired_opportunity(record, today=None) -> bool:
    """Reject closed, stale, or past-deadline findings before manual review."""
    if deadline_is_expired(record, today):
        return True
    status_text = " ".join(str(record.get(field, "")) for field in (
        "opportunity_status", "status_reason", "verification_reason", "document_status",
        "opportunity_title", "evidence", "evidence_quote", "deadline_text",
    )).casefold()
    return (
        str(record.get("opportunity_status", "")).upper() in {"CLOSED", "EXPIRED", "ENDED"}
        or str(record.get("document_status", "")).upper() in {"STALE_DOCUMENT", "EXPIRED"}
        or any(term in status_text for term in (
            "deadline has passed", "no longer accepting", "applications are closed",
            "applications closed", "expired opportunity", "expired rfp", "closed for applications",
            "no active rfp", "no active request for proposals", "no active opportunities",
            "not currently available", "currently unavailable", "programs are closed",
        ))
    )


def is_page_not_found_result(record) -> bool:
    """Identify HTTP or rendered page-not-found responses, including soft 404s."""
    status = int(record.get("http_status") or 0)
    searchable = " ".join(str(record.get(field, "")) for field in (
        "page_title", "evidence", "evidence_quote", "error", "verification_reason",
    )).casefold()
    return status == 404 or bool(re.search(
        r"\b(?:404|page not found|page could not be found|dead link|does not exist|no longer available)\b",
        searchable,
    ))

GENERIC_PAGE_TITLE_TERMS = (
    "homepage", "home", "page not found", "404", "attention required", "access denied",
    "cloudflare", "medical grants", "medical education grants", "medical affairs",
    "external funding", "funding opportunities", "login", "sign in", "portal",
)
BLOCKED_PAGE_TERMS = (
    "sorry, you have been blocked", "checking your browser", "verify you are human",
    "security challenge", "enable javascript and cookies", "request unsuccessful",
)

def is_generic_page_title(title: str) -> bool:
    value = re.sub(r"\s+", " ", str(title or "")).strip().casefold()
    return not value or any(term in value for term in GENERIC_PAGE_TITLE_TERMS)

def is_blocked_page_result(record) -> bool:
    searchable = " ".join(str(record.get(field, "")) for field in (
        "page_title", "evidence", "evidence_quote", "error", "verification_reason",
        "gemini_summary", "gemini_second_summary",
    )).casefold()
    return bool(record.get("access_issue")) or any(term in searchable for term in BLOCKED_PAGE_TERMS)

def is_login_only_result(record) -> bool:
    return bool(detect_login_only_page(
        str(record.get("source_url", "")),
        str(record.get("page_title", "")),
        " ".join(str(record.get(field, "")) for field in ("evidence", "evidence_quote", "gemini_summary")),
    )) or bool(email_url_block_reason(str(record.get("final_url") or record.get("source_url") or "")))

def get_rfp_mail_title(record) -> str:
    """Return a title that is safe to label as an RFP title in outbound mail."""
    for field in ("rfp_title", "opportunity_title"):
        value = re.sub(r"\s+", " ", str(record.get(field, ""))).strip()
        if value and not is_generic_page_title(value):
            return value
    return "RFP title not identified"

def classify_candidate_type(record) -> str:
    text = " ".join(str(record.get(field, "")) for field in (
        "rfp_title", "opportunity_title", "evidence", "evidence_quote", "gemini_summary",
        "gemini_second_summary", "funding_terms", "verification_reason",
    )).casefold()
    if str(record.get("document_status", "")).upper() == "PORTAL_ONLY" or is_login_only_result(record):
        return "PORTAL_ONLY"
    if re.search(r"\b(?:rfp|request for proposal|call for proposal|call for applications)\b", text) and (
        record.get("deadline_date") or re.search(r"\b(?:open|accepting|submit|deadline|due date)\b", text)
    ):
        return "ACTIVE_RFP"
    if re.search(r"\b(?:independent medical education|ime)\b", text):
        return "ONGOING_IME_PROGRAM"
    return "FURTHER_REVIEW"

def select_gemini_review_records(records):
    """Limit Gemini review to the most ambiguous, potentially relevant pages."""
    candidates = [
        record for record in records
        if not record.get("error")
        and int(record.get("http_status") or 0) < 400
        and record.get("change_type") != "UNCHANGED"
        and (
            record.get("flag")
            or record.get("evidence")
            or record.get("document_status") in {"GENERAL_PROGRAM_INFORMATION", "REVIEW_REQUIRED", "PORTAL_ONLY"}
        )
    ]
    candidates.sort(
        key=lambda record: (
            bool(record.get("flag")),
            bool(record.get("evidence")),
            record.get("change_type") == "NEW_OR_CHANGED",
        ),
        reverse=True,
    )
    return candidates[:GEMINI_REVIEW_MAX_RECORDS]

SOURCE_HEALTH_COLUMNS = [
    "company", "source_url", "health_category", "http_status", "last_checked", "error",
]

def write_source_health(results):
    """Maintain a compact health classification for every checked source."""
    previous = read_records(SOURCE_HEALTH_REPORT) if SOURCE_HEALTH_REPORT.exists() else []
    by_key = {
        (str(row.get("company", "")).casefold(), str(row.get("source_url", "")).casefold()): row
        for row in previous
    }
    for result in results:
        status = int(result.get("http_status") or 0)
        error = str(result.get("error", ""))
        low_error = error.casefold()
        if not error and 200 <= status < 400:
            category = "healthy"
        elif status in {401, 403, 429} or "access denied" in low_error or "captcha" in low_error:
            category = "restricted"
        elif status == 404 or "404" in low_error:
            category = "not_found"
        elif "ssl" in low_error or "certificate" in low_error:
            category = "tls_error"
        elif status >= 500 or any(term in low_error for term in ("timeout", "connection", "dns", "max retries")):
            category = "transient_failure"
        else:
            category = "other_failure"
        key = (str(result.get("company", "")).casefold(), str(result.get("source_url", "")).casefold())
        by_key[key] = {
            "company": result.get("company", ""),
            "source_url": result.get("source_url", ""),
            "health_category": category,
            "http_status": status,
            "last_checked": result.get("checked_at", ""),
            "error": error,
        }
    rows = sorted(by_key.values(), key=lambda row: (str(row.get("company", "")).casefold(), str(row.get("source_url", "")).casefold()))
    write_records(SOURCE_HEALTH_REPORT, rows, SOURCE_HEALTH_COLUMNS)
    counts = Counter(row.get("health_category", "") for row in rows)
    logging.info("Source health summary: %s", dict(counts))

def opportunity_evidence(text):
    """Return concise funding-related sentences used for positive-change detection."""
    sentences = re.split(r"(?<=[.!?])\s+|\s*[•▪\n]+\s*", text)
    evidence = []
    seen = set()
    for sentence in sentences:
        clean = re.sub(r"\s+", " ", sentence).strip(" -:;•")
        low = clean.casefold()
        has_funding = any(term.casefold() in low for term in FUNDING_TERMS)
        has_positive = any(term.casefold() in low for term in OPEN_TERMS)
        has_rfp = any(term.casefold() in low for term in RFP_TERMS)
        has_opportunity = any(term in low for term in ("opportunity", "accepting", "applications are open", "apply now", "submit by", "deadline"))
        if clean and has_funding and (has_positive or (has_rfp and has_opportunity)):
            key = low
            if key not in seen:
                seen.add(key)
                evidence.append(clean[:700])
    return evidence[:100]


def extract_deadline_text(text: str) -> str:
    """Extract a source sentence containing a deadline or due date."""
    normalized_text = re.sub(
        r"\b(January|February|March|April|May|June|July|August|September|October|November|December|"
        r"Jan|Feb|Mar|Apr|Jun|Jul|Aug|Sep|Sept|Oct|Nov|Dec)\s+(\d{1,2})\s*[,;:/-]+\s*(\d{4})\b",
        r"\1 \2, \3",
        str(text or ""),
        flags=re.I,
    )
    sentences = re.split(r"(?<=[.!?])\s+|\s*[\n]+\s*", normalized_text)
    date_pattern = re.compile(
        r"\b(?:\d{1,2}[/-]\d{1,2}[/-]\d{2,4}|\d{4}[/-]\d{1,2}[/-]\d{1,2}|"
        r"(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\.?\s+\d{1,2}(?:st|nd|rd|th)?\s*[,;]?\s+\d{4}|"
        r"\d{1,2}(?:st|nd|rd|th)?\s+(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\.?\s+\d{4})\b",
        re.I,
    )
    for sentence in sentences:
        clean = re.sub(r"\s+", " ", sentence).strip(" -:;")
        if re.search(r"\b(?:deadline|due date|application deadline|submit by|submission deadline)\b", clean, re.I) and date_pattern.search(clean):
            return clean[:700]
    return ""

def email_categories(text):
    """Return only the supported RFP, CGA, and IME categories for email content."""
    return [category for category, pattern in EMAIL_CATEGORY_PATTERNS.items() if pattern.search(text or "")]

def email_evidence_snippets(evidence_items):
    """Split page evidence into shorter excerpts and retain only RFP/CGA/IME text."""
    snippets = []
    seen = set()
    for item in evidence_items:
        # The source page is flattened before extraction, so split on common
        # sentence, list, and table separators to avoid emailing whole sections.
        normalized = re.sub(r"\\\\(?=[*_])", "", str(item or ""))
        # Gemini and browser extraction can flatten HTML tables into one line.
        # Split common table labels so one alert does not become one unreadable
        # paragraph containing several unrelated fields.
        parts = re.split(
            r"(?<=[.!?])\s+|\s*[;|\u2022\u25aa]\s*|\s+(?=\d{4}\b)|"
            r"\s+(?=(?:RFP Code|RFP Issue Date|Area of Interest|Type of Request|"
            r"RFP Title|LOR Due Date|Due Date|Deadline|Important Notice)\b)",
            normalized,
            flags=re.I,
        )
        for part in parts:
            clean = re.sub(r"\s+", " ", part).strip(" -:;\u2022\u25aa")
            key = clean.casefold()
            table_context = re.match(
                r"(?:RFP Code|RFP Issue Date|Area of Interest|Type of Request|RFP Title|"
                r"LOR Due Date|Due Date|Deadline|Important Notice)\b",
                clean,
                flags=re.I,
            )
            if clean and (email_categories(clean) or table_context) and key not in seen:
                seen.add(key)
                snippets.append(clean[:500])
    return snippets

def _email_specialty(alert, evidence):
    """Choose specialty from verified fields, then alert-specific evidence."""
    values = alert.get("therapeutic_areas") or alert.get("focus")
    if isinstance(values, str):
        values = re.split(r"\s*;\s*|\s*,\s*", values)
    values = [re.sub(r"\s+", " ", str(value)).strip() for value in (values or [])]
    values = [value for value in values if value]
    if not values:
        values = find_terms(" ".join(evidence), TOPIC_TERMS)
    if not values:
        values = alert.get("topic_terms", [])
    return "; ".join(dict.fromkeys(values)) or "Not identified"

def _parse_deadline_date(value: str):
    """Parse common deadline formats without treating ambiguous text as a date."""
    value = re.sub(r"\s+", " ", str(value or "")).strip()
    value = re.sub(
        r"\b(January|February|March|April|May|June|July|August|September|October|November|December|"
        r"Jan|Feb|Mar|Apr|Jun|Jul|Aug|Sep|Sept|Oct|Nov|Dec)\s+(\d{1,2})\s*[,;:/-]+\s*(\d{4})\b",
        r"\1 \2, \3",
        value,
        flags=re.I,
    )
    value = re.sub(r"(\d{1,2})(st|nd|rd|th)\b", r"\1", value, flags=re.I)
    if not value:
        return None
    candidates = [value]
    candidates.extend(re.findall(
        r"\b(?:\d{1,2}[/-]\d{1,2}[/-]\d{2,4}|\d{4}[/-]\d{1,2}[/-]\d{1,2}|"
        r"(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Sept|Oct|Nov|Dec)[a-z]*\.?\s+\d{1,2}\s*[,;]?\s+\d{4}|"
        r"\d{1,2}\s+(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\.?\s+\d{4})\b",
        value, flags=re.I,
    ))
    formats = (
        "%Y-%m-%d", "%Y/%m/%d", "%d/%m/%Y", "%m/%d/%Y", "%d-%m-%Y", "%m-%d-%Y",
        "%B %d, %Y", "%B %d %Y", "%b %d, %Y", "%b %d %Y", "%d %B %Y", "%d %b %Y",
    )
    from datetime import datetime
    for candidate in candidates:
        candidate = candidate.strip().replace(".", "")
        for fmt in formats:
            try:
                return datetime.strptime(candidate, fmt).date()
            except ValueError:
                continue
    return None

def deadline_is_expired(alert, today=None):
    """Return True when a stated deadline was yesterday or earlier."""
    today = today or datetime.now(MONITOR_TIMEZONE).date()
    deadline = _parse_deadline_date(alert.get("deadline_date", ""))
    if deadline is None:
        deadline = _parse_deadline_date(alert.get("deadline_text", ""))
    return deadline is not None and deadline <= today - timedelta(days=1)

def deadline_days_remaining(alert, today=None):
    """Return calendar days remaining, or None when no reliable deadline exists."""
    today = today or datetime.now(MONITOR_TIMEZONE).date()
    deadline = _parse_deadline_date(alert.get("deadline_date", ""))
    if deadline is None:
        deadline = _parse_deadline_date(alert.get("deadline_text", ""))
    return (deadline - today).days if deadline else None

def deadline_is_too_soon(alert, today=None):
    """Block alerts expired or within the configured minimum lead time."""
    days = deadline_days_remaining(alert, today)
    return days is not None and days <= ALERT_MIN_LEAD_DAYS

def alert_deadline_block_reason(alert, today=None):
    """Return the reason an alert cannot be sent because of deadline quality."""
    if deadline_is_too_soon(alert, today):
        return "Expired or within minimum lead time"
    if REQUIRE_VERIFIABLE_ALERT_DEADLINE and deadline_days_remaining(alert, today) is None:
        return "No verifiable submission deadline"
    return ""

def first_email(text: str) -> str:
    match = re.search(r"\b[A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,}\b", text or "", re.I)
    return match.group(0) if match else ""

EMAIL_ALERT_COLUMNS = [
    "Pharma Company Name", "RFP URL", "Evidence Text", "Keywords", "Title of the RFP", "Specialty",
]

def build_email_alert_rows(alerts):
    """Build the alert records shown in emails and the alert spreadsheet tabs."""
    rows = []
    ordered_alerts = sorted(
        alerts,
        key=lambda alert: (0 if alert["opportunity_type"] == "RFP" else 1, alert["company"].casefold()),
    )
    for alert in ordered_alerts:
        email_url = alert.get("application_url") or alert.get("final_url") or alert.get("source_url")
        if (
            alert.get("email_eligible") != "Yes"
            or alert_deadline_block_reason(alert)
            or alert.get("email_block_reason")
            or email_url_block_reason(email_url)
            or alert.get("access_issue")
        ):
            continue
        evidence_source = [alert["evidence_quote"]] if alert.get("evidence_quote") else alert.get("new_evidence", [])
        evidence = email_evidence_snippets(evidence_source)
        if not evidence:
            continue
        keywords = list(dict.fromkeys(category for item in evidence for category in email_categories(item)))
        rows.append([
            alert["company"],
            email_url,
            "; ".join(evidence),
            "; ".join(keywords),
            get_rfp_mail_title(alert),
            _email_specialty(alert, evidence),
        ])
    return rows

def get_state():
    if STATE_FILE.exists():
        try:
            return json.loads(STATE_FILE.read_text(encoding="utf-8"))
        except Exception:
            logging.warning("State file is invalid; starting with empty state.")
    return {}

def save_state(state):
    atomic_write_json(STATE_FILE, state)

def append_daily_run_log(rows):
    """Append every finding and alert decision to that day's audit CSV.

    The human-readable run_date uses DD/MM/YY. Windows does not allow '/' in a
    filename, so the filename uses the equivalent safe form DD-MM-YY.
    """
    DAILY_RUN_LOG_DIR.mkdir(parents=True, exist_ok=True)
    if not rows:
        return None
    run_date = str(rows[0].get("run_date", ""))
    try:
        day = datetime.strptime(run_date, "%d/%m/%y")
    except ValueError:
        day = datetime.now(MONITOR_TIMEZONE)
    # Slashes are invalid in Windows filenames; the CSV field remains DD/MM/YY.
    daily_log = DAILY_RUN_LOG_DIR / f"{day.strftime('%d-%m-%y')}.csv"
    exists = daily_log.exists() and daily_log.stat().st_size > 0
    if exists:
        # Migrate a log created by an older version before appending. This
        # keeps one stable schema per daily CSV while preserving old findings.
        with daily_log.open("r", newline="", encoding="utf-8-sig") as handle:
            reader = csv.DictReader(handle)
            if reader.fieldnames != DAILY_RUN_LOG_COLUMNS:
                previous_rows = list(reader)
                temporary = daily_log.with_name(f"{daily_log.name}.{RUN_ID}.tmp")
                with temporary.open("w", newline="", encoding="utf-8-sig") as migrated:
                    writer = csv.DictWriter(migrated, fieldnames=DAILY_RUN_LOG_COLUMNS)
                    writer.writeheader()
                    for previous in previous_rows:
                        writer.writerow({field: previous.get(field, "") for field in DAILY_RUN_LOG_COLUMNS})
                    migrated.flush()
                    os.fsync(migrated.fileno())
                replaced = False
                for attempt in range(1, 4):
                    try:
                        os.replace(temporary, daily_log)
                        replaced = True
                        break
                    except PermissionError:
                        if attempt < 3:
                            time.sleep(attempt * 0.75)
                if not replaced:
                    # Excel, an editor, antivirus, or a backup tool may hold
                    # the daily file open. Preserve this run instead of
                    # failing after all reports and notifications completed.
                    fallback = daily_log.with_name(f"{daily_log.stem}.{RUN_ID}.csv")
                    logging.warning(
                        "Daily log is locked; writing this run to recovery file: %s",
                        fallback,
                    )
                    daily_log = fallback
                    exists = False
                    try:
                        temporary.unlink()
                    except FileNotFoundError:
                        pass
    try:
        with daily_log.open("a", newline="", encoding="utf-8-sig") as handle:
            writer = csv.DictWriter(handle, fieldnames=DAILY_RUN_LOG_COLUMNS, extrasaction="ignore")
            if not exists:
                writer.writeheader()
            for row in rows:
                writer.writerow({field: row.get(field, "") for field in DAILY_RUN_LOG_COLUMNS})
            handle.flush()
            os.fsync(handle.fileno())
    except PermissionError:
        fallback = daily_log.with_name(f"{daily_log.stem}.{RUN_ID}.csv")
        logging.warning("Daily log is locked; writing this run to recovery file: %s", fallback)
        with fallback.open("w", newline="", encoding="utf-8-sig") as handle:
            writer = csv.DictWriter(handle, fieldnames=DAILY_RUN_LOG_COLUMNS)
            writer.writeheader()
            for row in rows:
                writer.writerow({field: row.get(field, "") for field in DAILY_RUN_LOG_COLUMNS})
        daily_log = fallback
    return daily_log

def build_daily_run_log_rows(results, alerts, review_candidates, *, args, email_result, email_error, email_sent, review_email_sent=False):
    """Explain the finding and final alert decision for every checked record."""
    local_now = datetime.now(MONITOR_TIMEZONE)
    run_date = local_now.strftime("%d/%m/%y")
    checked_at = local_now.strftime("%d/%m/%y %H:%M:%S")
    sent_at = checked_at if email_sent else ""
    alert_keys = {
        (str(alert.get("company", "")).casefold(), str(alert.get("source_url", "")).casefold())
        for alert in alerts
    }
    review_keys = {
        (str(candidate.get("company", "")).casefold(), str(candidate.get("source_url", "")).casefold())
        for candidate in review_candidates
    }
    email_configured = bool(
        os.getenv("SMTP_HOST", "").strip()
        and os.getenv("ALERT_FROM", "").strip()
        and os.getenv("ALERT_TO", "").strip()
    )
    rows = []
    for result in results:
        key = (str(result.get("company", "")).casefold(), str(result.get("source_url", "")).casefold())
        if result.get("error") or int(result.get("http_status") or 0) >= 400:
            finding_status = "FAILED"
            finding_reason = result.get("error") or f"HTTP status {result.get('http_status')}"
        elif result.get("is_target_rfp"):
            finding_status = "TARGET_RFP"
            finding_reason = (
                "Verified specialty-scoped RFP or proposal finding"
                if SPECIALTY_FILTER_ENABLED
                else "Verified RFP or proposal finding"
            )
        elif result.get("flag"):
            finding_status = "FUNDING_FINDING"
            finding_reason = "Funding-related finding did not meet target RFP criteria"
        else:
            finding_status = "NO_TARGET_FINDING"
            finding_reason = (
                "No verified target specialty RFP finding"
                if SPECIALTY_FILTER_ENABLED
                else "No verified target RFP finding"
            )

        alert_candidate = key in alert_keys
        review_candidate = key in review_keys and not alert_candidate
        if alert_candidate and email_sent:
            alert_status, alert_reason = "SENT", "Email delivered successfully"
        elif review_candidate:
            alert_status, alert_reason = "REVIEW", "Potential RFP retained for manual review"
        elif args.baseline:
            alert_status, alert_reason = "NOT_SENT", "Baseline mode"
        elif result.get("error") or int(result.get("http_status") or 0) >= 400:
            alert_status, alert_reason = "NOT_SENT", "Page check failed"
        elif not result.get("is_target_rfp"):
            alert_status, alert_reason = "NOT_SENT", "Not a verified target RFP"
        elif result.get("email_eligible") != "Yes":
            alert_status, alert_reason = "NOT_SENT", result.get("email_block_reason") or "Email eligibility failed"
        elif alert_deadline_block_reason(result):
            alert_status, alert_reason = "NOT_SENT", alert_deadline_block_reason(result)
        elif email_url_block_reason(result.get("application_url") or result.get("final_url") or result.get("source_url")):
            alert_status, alert_reason = "NOT_SENT", "Application URL blocked"
        elif result.get("access_issue"):
            alert_status, alert_reason = "NOT_SENT", "Source access issue"
        elif result.get("change_type") == "UNCHANGED" and not args.force_alert:
            alert_status, alert_reason = "NOT_SENT", "No new or changed evidence"
        elif alert_candidate and email_error:
            alert_status, alert_reason = "NOT_SENT", f"Email delivery failed: {email_error}"
        elif alert_candidate and email_result is None:
            alert_status, alert_reason = "NOT_SENT", "Email not configured"
        elif alert_candidate and email_result is False:
            alert_status, alert_reason = "NOT_SENT", "Email delivery failed"
        else:
            alert_status, alert_reason = "NOT_SENT", "Did not pass final alert filters"

        discovered_from = str(result.get("discovered_from", "")).strip()
        independent = discovered_from.casefold() in {
            "gemini_google_search", "search_discovered", "independent_discovery"
        }
        rows.append({
            "run_date": run_date, "run_id": RUN_ID, "checked_at": checked_at,
            "company": result.get("company", ""), "source_url": result.get("source_url", ""),
            "final_url": result.get("final_url", ""), "page_title": result.get("page_title", ""),
            "rfp_title": get_rfp_mail_title(result), "title_source": result.get("title_source", ""),
            "discovery_stage": "INDEPENDENT_DISCOVERY" if independent else "KNOWN_SOURCE",
            "discovery_method": discovered_from or "workbook_seed",
            "opportunity_type": result.get("opportunity_type", ""),
            "opportunity_title": result.get("opportunity_title", ""),
            "candidate_type": result.get("candidate_type") or classify_candidate_type(result),
            "opportunity_status": result.get("opportunity_status", ""),
            "target_topics": result.get("target_topics", ""),
            "deadline_date": result.get("deadline_date", ""),
            "deadline_text": result.get("deadline_text", ""),
            "change_type": result.get("change_type", ""),
            "finding_status": finding_status, "finding_reason": finding_reason,
            "alert_candidate": "Yes" if alert_candidate else "No",
            "alert_status": alert_status, "alert_reason": alert_reason,
            "alert_sent_at": sent_at if key in alert_keys and email_sent else "",
            "review_email_sent": "Yes" if review_candidate and review_email_sent else "No",
            "alert_level": "CONFIRMED" if alert_candidate else "REVIEW" if review_candidate else "NONE",
            "review_candidate": "Yes" if review_candidate else "No",
            "email_configured": "Yes" if email_configured else "No",
            "email_attempted": "Yes" if email_result is not None else "No",
            "http_status": result.get("http_status", ""),
            "extraction_method": result.get("extraction_method", ""),
            "evidence": result.get("evidence", ""), "error": result.get("error", ""),
            "review_level": result.get("review_level", ""),
            "gemini_second_review": result.get("gemini_second_review", ""),
            "gemini_second_relevant": result.get("gemini_second_relevant", ""),
            "gemini_second_confidence": result.get("gemini_second_confidence", ""),
            "gemini_second_summary": result.get("gemini_second_summary", ""),
            "gemini_second_evidence": result.get("gemini_second_evidence", ""),
        })
    return rows

def sync_google_sheet(csv_path):
    """Replace the configured worksheet contents with the cumulative matches CSV."""
    spreadsheet_id = os.getenv("GOOGLE_SHEETS_SPREADSHEET_ID", "").strip()
    worksheet_name = os.getenv("GOOGLE_SHEETS_WORKSHEET", "").strip()
    credentials_setting = os.getenv("GOOGLE_SERVICE_ACCOUNT_JSON", "").strip()
    if not (spreadsheet_id and worksheet_name and credentials_setting):
        logging.info("Google Sheets sync is not configured; skipping spreadsheet update.")
        return False
    # Accept either the spreadsheet ID or its full Google Sheets URL in .env.
    spreadsheet_match = re.search(r"/spreadsheets/d/([A-Za-z0-9_-]+)", spreadsheet_id)
    spreadsheet_key = spreadsheet_match.group(1) if spreadsheet_match else spreadsheet_id

    try:
        import gspread
        from google.oauth2.service_account import Credentials
    except ImportError as exc:
        raise RuntimeError("Google Sheets sync requires gspread and google-auth; install requirements.txt.") from exc

    credentials_path = Path(credentials_setting)
    if not credentials_path.is_absolute():
        credentials_path = ROOT / credentials_path
    credentials = Credentials.from_service_account_file(
        str(credentials_path),
        scopes=["https://www.googleapis.com/auth/spreadsheets"],
    )
    with open(csv_path, "r", encoding="utf-8-sig", newline="") as csv_file:
        values = list(csv.reader(csv_file))
    client = gspread.authorize(credentials)
    spreadsheet = client.open_by_key(spreadsheet_key)
    logging.info(
        "Google Sheets target: spreadsheet='%s' | URL=%s | configured worksheet='%s' | CSV=%s",
        spreadsheet.title, spreadsheet.url, worksheet_name, csv_path.resolve(),
    )
    try:
        worksheet = spreadsheet.worksheet(worksheet_name)
    except gspread.WorksheetNotFound:
        row_count = max(100, len(values))
        column_count = max(1, max((len(row) for row in values), default=1))
        worksheet = spreadsheet.add_worksheet(
            title=worksheet_name,
            rows=str(row_count),
            cols=str(column_count),
        )
        logging.info("Created missing Google Sheets worksheet '%s'.", worksheet_name)

    # Replace the tab contents with the CSV, then read the tab back to verify.
    worksheet.clear()
    if values:
        worksheet.update(range_name="A1", values=values)
    expected_rows = len(values)
    expected_cols = max((len(row) for row in values), default=0)
    written_values = worksheet.get_all_values()
    written_rows = len(written_values)
    logging.info(
        "Google Sheets write verification: tab_url=%s | expected_rows_including_header=%d | readback_rows=%d | expected_columns=%d",
        worksheet.url, expected_rows, written_rows, expected_cols,
    )
    # Sheets omits trailing blank cells when reading rows back, so normalize row
    # widths before comparing the data to avoid false mismatches.
    def pad_rows(rows):
        return [list(row) + [""] * max(0, expected_cols - len(row)) for row in rows]

    if pad_rows(written_values) != pad_rows(values):
        logging.warning(
            "Google Sheets read-back differs from CSV. CSV header=%r; sheet header=%r",
            values[0] if values else [], written_values[0] if written_values else [],
        )
        raise RuntimeError("Google Sheets write completed but read-back did not match the CSV.")
    logging.info(
        "Google Sheet updated and verified: spreadsheet='%s' | worksheet='%s' | %d data row(s).",
        spreadsheet.title, worksheet_name, max(0, len(values) - 1),
    )
    return True

def sync_email_alerts_to_google_sheet(alerts):
    """Replace the current-alert tab and maintain a separate 30-day history tab."""
    current_rows = build_email_alert_rows(alerts)
    sent_at = datetime.now(UTC).isoformat(timespec="seconds")
    history_headers = EMAIL_ALERT_COLUMNS + ["Alert Sent At (UTC)"]
    old_email_headers = EMAIL_ALERT_COLUMNS[:-1]
    old_url_email_headers = ["Pharma Company Name", "URL", "Evidence Text", "Keywords", "Title of the RFP"]
    old_history_headers = [old_email_headers + ["Alert Sent At (IST)"], old_url_email_headers + ["Alert Sent At (IST)"],
                           old_email_headers + ["Alert Sent At (UTC)"], old_url_email_headers + ["Alert Sent At (UTC)"]]
    new_history_rows = [row + [sent_at] for row in current_rows]

    spreadsheet_id = os.getenv("GOOGLE_SHEETS_SPREADSHEET_ID", "").strip()
    credentials_setting = os.getenv("GOOGLE_SERVICE_ACCOUNT_JSON", "").strip()
    current_name = os.getenv("GOOGLE_SHEETS_EMAIL_WORKSHEET", "Email Alerts").strip() or "Email Alerts"
    history_name = os.getenv("GOOGLE_SHEETS_EMAIL_HISTORY_WORKSHEET", "Email Alerts History").strip() or "Email Alerts History"
    if not (spreadsheet_id and credentials_setting):
        logging.info("Google Sheets email-alert sync is not configured; skipping.")
        return False
    if current_name == history_name:
        raise ValueError("Current email alerts and email history must use different worksheet names.")
    spreadsheet_match = re.search(r"/spreadsheets/d/([A-Za-z0-9_-]+)", spreadsheet_id)
    spreadsheet_key = spreadsheet_match.group(1) if spreadsheet_match else spreadsheet_id

    try:
        import gspread
        from google.oauth2.service_account import Credentials
    except ImportError as exc:
        raise RuntimeError("Google Sheets sync requires gspread and google-auth; install requirements.txt.") from exc

    credentials_path = Path(credentials_setting)
    if not credentials_path.is_absolute():
        credentials_path = ROOT / credentials_path
    credentials = Credentials.from_service_account_file(
        str(credentials_path), scopes=["https://www.googleapis.com/auth/spreadsheets"],
    )
    spreadsheet = gspread.authorize(credentials).open_by_key(spreadsheet_key)

    def get_or_create_tab(name, columns):
        try:
            return spreadsheet.worksheet(name)
        except gspread.WorksheetNotFound:
            tab = spreadsheet.add_worksheet(title=name, rows="1000", cols=str(columns))
            logging.info("Created Google Sheets worksheet '%s'.", name)
            return tab

    current_tab = get_or_create_tab(current_name, len(EMAIL_ALERT_COLUMNS))
    history_tab = get_or_create_tab(history_name, len(history_headers))
    current_values = current_tab.get_all_values()
    history_values = history_tab.get_all_values()

    def records_for_tab(values, name):
        values = [row for row in values if any(str(cell).strip() for cell in row)]
        if not values:
            return [], []
        if values[0] == history_headers:
            rows = [row[:len(history_headers)] + [""] * max(0, len(history_headers) - len(row)) for row in values[1:]]
            return [normalize_history_timestamp(row) for row in rows], []
        if values[0] in old_history_headers:
            rows = []
            for old_row in values[1:]:
                old_row = old_row + [""] * max(0, 6 - len(old_row))
                row = old_row[:5] + ["Not identified"] + [old_row[5]]
                rows.append(normalize_history_timestamp(row))
            return rows, []
        if values[0] == EMAIL_ALERT_COLUMNS:
            return [], [row[:len(EMAIL_ALERT_COLUMNS)] + [""] * max(0, len(EMAIL_ALERT_COLUMNS) - len(row)) for row in values[1:]]
        if values[0] in (old_email_headers, old_url_email_headers):
            return [], [row[:5] + ["Not identified"] for row in values[1:]]
        raise RuntimeError(f"Worksheet '{name}' has unexpected headers; leaving it unchanged.")

    def normalize_history_timestamp(row):
        """Convert stored timestamp instants to a consistent UTC ISO string."""
        try:
            timestamp = datetime.fromisoformat(row[-1])
            if timestamp.tzinfo is None:
                timestamp = timestamp.replace(tzinfo=UTC)
            row[-1] = timestamp.astimezone(UTC).isoformat(timespec="seconds")
        except ValueError:
            pass  # The retention pass below will discard malformed timestamps.
        return row

    history_rows, legacy_history_rows = records_for_tab(history_values, history_name)
    current_history_rows, legacy_current_rows = records_for_tab(current_values, current_name)
    known_timestamped_payloads = {
        tuple(row[:len(EMAIL_ALERT_COLUMNS)]) for row in history_rows + current_history_rows
    }
    legacy_rows = legacy_history_rows + [
        row for row in legacy_current_rows
        if tuple(row) not in known_timestamped_payloads
    ]

    # Preserve pre-timestamp data in a clearly labelled archive before migrating tabs.
    if legacy_rows:
        archive_headers = EMAIL_ALERT_COLUMNS + ["Timestamp Status"]
        archive = None
        archive_values = []
        for suffix in range(1, 100):
            archive_name = "Email Alerts Legacy Archive" if suffix == 1 else f"Email Alerts Legacy Archive {suffix}"
            try:
                candidate = spreadsheet.worksheet(archive_name)
                candidate_values = candidate.get_all_values()
            except gspread.WorksheetNotFound:
                candidate = spreadsheet.add_worksheet(title=archive_name, rows="1000", cols=str(len(archive_headers)))
                candidate_values = []
            if not candidate_values or candidate_values[0] == archive_headers:
                archive, archive_values = candidate, candidate_values
                break
            logging.warning("Leaving archive worksheet '%s' unchanged because its headers differ.", archive_name)
        if archive is None:
            raise RuntimeError("Could not find or create a compatible legacy email-alert archive worksheet.")
        if not archive_values:
            archive.update(range_name="A1", values=[archive_headers], value_input_option="RAW")
            archive.format("A1:G1", {"textFormat": {"bold": True}})
            archive_values = [archive_headers]
        known_legacy = {tuple(row[:len(EMAIL_ALERT_COLUMNS)]) for row in archive_values[1:]}
        archive_rows = [
            row + ["Timestamp unavailable (pre-change)"]
            for row in legacy_rows
            if tuple(row) not in known_legacy
        ]
        if archive_rows:
            archive.append_rows(archive_rows, value_input_option="RAW")
        logging.info("Archived %d pre-timestamp alert row(s).", len(archive_rows))

    # Existing current-tab history is migrated to the history tab. Identical
    # rows are deduplicated because it may already have been copied on a prior run.
    candidates = history_rows + current_history_rows + new_history_rows
    cutoff = datetime.now(UTC) - timedelta(days=30)
    retained_rows, expired_rows, seen = [], 0, set()
    for row in candidates:
        key = tuple(row)
        if key in seen:
            continue
        seen.add(key)
        try:
            timestamp = datetime.fromisoformat(row[-1])
            if timestamp.tzinfo is None:
                timestamp = timestamp.replace(tzinfo=UTC)
        except ValueError:
            expired_rows += 1
            continue
        if timestamp.astimezone(UTC) >= cutoff:
            retained_rows.append(row)
        else:
            expired_rows += 1

    updated_history = [history_headers] + retained_rows
    history_tab.clear()
    history_tab.update(range_name="A1", values=updated_history, value_input_option="RAW")
    history_tab.format("A1:G1", {"textFormat": {"bold": True}})
    history_tab.freeze(rows=1)
    if history_tab.get_all_values() != updated_history:
        raise RuntimeError(f"Google Sheets read-back did not match '{history_name}'.")

    # This tab represents only emails successfully sent in the current scrape.
    updated_current = [EMAIL_ALERT_COLUMNS] + (current_rows if alerts else [])
    current_tab.clear()
    current_tab.update(range_name="A1", values=updated_current, value_input_option="RAW")
    current_tab.format("A1:F1", {"textFormat": {"bold": True}})
    current_tab.freeze(rows=1)
    if current_tab.get_all_values() != updated_current:
        raise RuntimeError(f"Google Sheets read-back did not match current alerts in '{current_name}'.")

    logging.info(
        "Google Sheets email tabs updated: current='%s' (%d alert(s)); history='%s' (%d retained, %d expired); window=30 days.",
        current_name, len(current_rows) if alerts else 0, history_name, len(retained_rows), expired_rows,
    )
    return True

def send_email_alert(alerts):
    host = os.getenv("SMTP_HOST", "").strip()
    recipients = [r.strip() for r in re.split(r"[,;]", os.getenv("ALERT_TO", "")) if r.strip()]
    sender = os.getenv("ALERT_FROM", "").strip()
    if not (host and recipients and sender):
        logging.info("Email not configured; alerts will be written to CSV/log only.")
        return None
    port = int(os.getenv("SMTP_PORT", "587"))
    username = os.getenv("SMTP_USERNAME", "")
    password = os.getenv("SMTP_PASSWORD", "")
    use_tls = os.getenv("SMTP_USE_TLS", "true").lower() in {"1", "true", "yes"}
    if host.casefold() not in {"localhost", "127.0.0.1", "::1"} and not use_tls:
        raise RuntimeError("SMTP_USE_TLS must be enabled for non-local SMTP servers")

    msg = EmailMessage()
    msg["Subject"] = "Pharma RFP Monitor Alert"
    msg["From"] = sender
    msg["To"] = ", ".join(recipients)
    text_blocks, html_blocks = [], []
    for row in build_email_alert_rows(alerts):
        fields = list(zip(EMAIL_ALERT_COLUMNS, row))
        text_lines = [f"{label}: {value}" for label, value in fields]
        text_blocks.append("\n".join(text_lines))
        html_rows = []
        for label, value in fields:
            if label == "RFP URL":
                rendered_value = f'<a href="{html.escape(value, quote=True)}">{html.escape(value)}</a>'
            elif label == "Evidence Text":
                evidence_lines = [html.escape(part.strip()) for part in value.split("; ") if part.strip()]
                rendered_value = "<ul>" + "".join(f"<li>{part}</li>" for part in evidence_lines) + "</ul>"
            else:
                rendered_value = html.escape(value)
            html_rows.append(
                f"<tr><th align=\"left\" valign=\"top\">{html.escape(label)}</th>"
                f"<td valign=\"top\">{rendered_value}</td></tr>"
            )
        html_blocks.append(
            '<table cellpadding="6" cellspacing="0" border="1" style="border-collapse:collapse; margin:0 0 18px 0;">'
            + "".join(html_rows)
            + "</table>"
        )
    if not html_blocks:
        logging.info("No RFP, CGA, or IME evidence remains after email filtering.")
        return None
    spreadsheet_setting = os.getenv("GOOGLE_SHEETS_SPREADSHEET_ID", "").strip()
    spreadsheet_match = re.search(r"/spreadsheets/d/([A-Za-z0-9_-]+)", spreadsheet_setting)
    spreadsheet_id = spreadsheet_match.group(1) if spreadsheet_match else spreadsheet_setting
    spreadsheet_url = f"https://docs.google.com/spreadsheets/d/{spreadsheet_id}/edit" if spreadsheet_id else ""
    text_body = "\n\n".join(text_blocks)
    html_body = "<hr>".join(html_blocks)
    if spreadsheet_url:
        text_body += f"\n\nGoogle Spreadsheet: {spreadsheet_url}"
        html_body += (
            "<hr><p><strong>Google Spreadsheet:</strong> "
            f'<a href="{html.escape(spreadsheet_url, quote=True)}">Open spreadsheet</a></p>'
        )
    msg.set_content(text_body)
    msg.add_alternative("<html><body>" + html_body + "</body></html>", subtype="html")
    with smtplib.SMTP(host, port, timeout=25) as server:
        if use_tls:
            server.starttls()
        if username:
            server.login(username, password)
        server.send_message(msg, to_addrs=recipients)
    logging.info("Email alert sent to %s recipient(s)", len(recipients))
    return True

def send_review_digest(review_candidates):
    """Send a separate manual-review digest without treating candidates as confirmed alerts."""
    if not review_candidates or not REVIEW_EMAIL_ENABLED:
        return None
    host = os.getenv("SMTP_HOST", "").strip()
    recipients = [r.strip() for r in re.split(r"[,;]", os.getenv("REVIEW_ALERT_TO", "")) if r.strip()]
    sender = os.getenv("ALERT_FROM", "").strip()
    if not (host and recipients and sender):
        logging.info("Review email not configured; candidates remain in last_review_candidates.csv.")
        return None
    port = int(os.getenv("SMTP_PORT", "587"))
    username = os.getenv("SMTP_USERNAME", "")
    password = os.getenv("SMTP_PASSWORD", "")
    use_tls = os.getenv("SMTP_USE_TLS", "true").lower() in {"1", "true", "yes"}
    if host.casefold() not in {"localhost", "127.0.0.1", "::1"} and not use_tls:
        raise RuntimeError("SMTP_USE_TLS must be enabled for non-local SMTP servers")

    msg = EmailMessage()
    msg["Subject"] = f"Pharma RFP Monitor Review Candidates ({len(review_candidates)})"
    msg["From"] = sender
    msg["To"] = ", ".join(recipients)
    text_blocks, html_blocks = [], []
    for candidate in review_candidates[:50]:
        url = candidate.get("application_url") or candidate.get("final_url") or candidate.get("source_url", "")
        evidence = candidate.get("evidence_quote") or candidate.get("evidence") or candidate.get("gemini_summary") or "Manual verification required"
        fields = [
            ("Company", candidate.get("company", "")),
            ("Candidate type", candidate.get("candidate_type") or classify_candidate_type(candidate)),
            ("RFP title", get_rfp_mail_title(candidate)),
            ("Source page title", candidate.get("page_title", "") or "Not identified"),
            ("Application/source URL", url),
            ("Review level", candidate.get("review_level", "Further review required")),
            ("Deadline", candidate.get("deadline_text") or candidate.get("deadline_date", "") or "Not identified"),
            ("Why retained", candidate.get("verification_reason", "Review required")),
            ("Gemini confidence", candidate.get("gemini_second_confidence", "Not available")),
            ("Gemini second review", candidate.get("gemini_second_summary", "Not available")),
            ("Evidence", candidate.get("gemini_second_evidence") or evidence),
        ]
        text_blocks.append("\n".join(f"{label}: {value}" for label, value in fields))
        html_rows = []
        for label, value in fields:
            rendered = (
                f'<a href="{html.escape(str(value), quote=True)}">{html.escape(str(value))}</a>'
                if label == "Application/source URL" and value else html.escape(str(value))
            )
            html_rows.append(f"<tr><th align=\"left\">{html.escape(label)}</th><td>{rendered}</td></tr>")
        html_blocks.append('<table cellpadding="6" cellspacing="0" border="1" style="border-collapse:collapse;margin-bottom:18px">' + "".join(html_rows) + "</table>")
    msg.set_content("\n\n".join(text_blocks))
    msg.add_alternative("<html><body>" + "".join(html_blocks) + "</body></html>", subtype="html")
    with smtplib.SMTP(host, port, timeout=25) as server:
        if use_tls:
            server.starttls()
        if username:
            server.login(username, password)
        server.send_message(msg, to_addrs=recipients)
    logging.info("Review digest sent to %d recipient(s): %d candidate(s)", len(recipients), len(review_candidates[:50]))
    return True


def run_second_gemini_review(candidates, gemini, text_by_key, *, reject_unreviewed=False):
    """Run a strict IME-focused Gemini gate before sending the review digest."""
    if not candidates or not gemini:
        return candidates, 0, 0
    batch = candidates[:GEMINI_SECOND_REVIEW_MAX_RECORDS]
    updates = gemini.enrich_records(batch, text_by_key, strict_ime=True)
    by_url = {str(update.get("source_url", "")).casefold(): update for update in updates}
    retained, rejected = [], 0
    for candidate in batch:
        update = by_url.get(str(candidate.get("source_url", "")).casefold())
        if not update:
            if reject_unreviewed:
                rejected += 1
                continue
            candidate["review_level"] = "Further review required — Gemini response unavailable"
            retained.append(candidate)
            continue
        candidate["gemini_second_review"] = "Yes"
        candidate["gemini_second_relevant"] = bool(update.get("relevant"))
        candidate["gemini_second_confidence"] = str(update.get("confidence", ""))
        candidate["gemini_second_summary"] = str(update.get("summary", "")).strip()
        candidate["gemini_second_evidence"] = str(update.get("evidence_quote", "")).strip()
        if str(update.get("rfp_title", "")).strip():
            candidate["rfp_title"] = str(update.get("rfp_title", "")).strip()
            candidate["title_source"] = "gemini_second_review"
        elif str(update.get("opportunity_title", "")).strip() and not is_generic_page_title(update.get("opportunity_title")):
            candidate["rfp_title"] = str(update.get("opportunity_title", "")).strip()
            candidate["title_source"] = "gemini_second_review"
        candidate["review_level"] = (
            "Gemini second review — candidate"
            if update.get("relevant") and str(update.get("confidence", "")).casefold() in {"high", "medium"}
            else "Further review required — Gemini could not verify"
        )
        if (
            not update.get("relevant")
            or not is_target_rfp_record(candidate, update)
            or is_expired_opportunity(candidate)
            or is_page_not_found_result(candidate)
            or is_blocked_page_result(candidate)
            or is_login_only_result(candidate)
        ):
            rejected += 1
            continue
        retained.append(candidate)
    if len(candidates) > len(batch):
        for candidate in candidates[len(batch):]:
            candidate["review_level"] = "Further review required — second-review limit reached"
            retained.append(candidate)
    logging.info(
        "Gemini second review: submitted=%d; retained=%d; rejected=%d; limit=%d.",
        len(batch), len(retained), rejected, GEMINI_SECOND_REVIEW_MAX_RECORDS,
    )
    return retained, len(batch), rejected

def main():
    parser = argparse.ArgumentParser(description="Monitor pharma company URLs for grant/RFP-related content.")
    parser.add_argument("--input", default=str(INPUT_XLSX), help="Excel workbook path")
    parser.add_argument("--max-urls", type=int, default=0, help="Test with only the first N URLs")
    parser.add_argument("--force-alert", action="store_true", help="Email every current match, even if unchanged")
    parser.add_argument("--baseline", action="store_true", help="Save current state without sending alerts (recommended before enabling notifications)")
    parser.add_argument("--discover-gemini", action="store_true", help="Discover additional public pharma/biotech funding pages with Gemini Search grounding")
    parser.add_argument("--classification-input", default=LOGIN_CLASSIFICATION_XLSX, help="Optional workbook containing Login Required/No Login Required sheets")
    parser.add_argument("--pharma-names", default=PHARMA_NAMES_XLSX, help="Optional one-column workbook of pharma names for public grant-source discovery")
    parser.add_argument("--populate-pharma-names", action="store_true", help="Use Gemini Search to write grant/RFP URLs into the pharma names workbook and exit")
    parser.add_argument("--organize-pharma-names", action="store_true", help="Create a visible Grant_RFP_URLs worksheet from already discovered URLs and exit")
    args = parser.parse_args()

    setup_logging()
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    records = load_input(Path(args.input))
    retry_records = load_failed_url_retries()
    if retry_records:
        records = retry_records + records
    deduped_records = []
    seen_input_keys = set()
    for record in records:
        key = (record["company"].casefold(), record["url"].casefold())
        if key not in seen_input_keys:
            seen_input_keys.add(key)
            deduped_records.append(record)
    records = deduped_records
    input_keys = {(r["company"].casefold(), r["url"].casefold()) for r in records}
    if args.classification_input:
        classification_path = Path(args.classification_input)
        if classification_path.resolve() != Path(args.input).resolve():
            for record in load_input(classification_path):
                key = (record["company"].casefold(), record["url"].casefold())
                if key not in input_keys:
                    records.append(record)
                    input_keys.add(key)

    supplemental_names = []
    supplemental_url_records = []
    if args.pharma_names:
        supplemental_names = load_pharma_names(Path(args.pharma_names), PHARMA_NAMES_MAX)
        supplemental_url_records = load_pharma_workbook_urls(Path(args.pharma_names))
        for record in supplemental_url_records:
            key = (record["company"].casefold(), record["url"].casefold())
            if key not in input_keys:
                records.append(record)
                input_keys.add(key)
    write_url_classification(records)
    gemini = None
    gemini_status = "DISABLED"
    discovery_requested = args.discover_gemini or GEMINI_DISCOVERY
    review_requested = GEMINI_REVIEW
    if discovery_requested and not os.getenv("GEMINI_API_KEY", "").strip():
        raise SystemExit("GEMINI_DISCOVERY requires GEMINI_API_KEY to be configured.")
    public_source_discovery_requested = bool(
        supplemental_names or any(r.get("access_class") == "login_required" for r in records)
    )
    if discovery_requested or review_requested or public_source_discovery_requested or args.populate_pharma_names:
        try:
            gemini = GeminiEnricher(model=GEMINI_MODEL)
            gemini_status = "READY"
            logging.info("Gemini model ready: %s", GEMINI_MODEL)
        except Exception:
            gemini_status = "INITIALIZATION_FAILED"
            if discovery_requested or public_source_discovery_requested:
                raise
            logging.exception("Gemini setup failed; continuing without Gemini review or grounded discovery.")
            gemini = None
    if args.populate_pharma_names:
        if not args.pharma_names:
            raise SystemExit("--populate-pharma-names requires --pharma-names or PHARMA_NAMES_XLSX.")
        if not gemini:
            raise SystemExit("--populate-pharma-names requires a configured GEMINI_API_KEY.")
        candidates_count, matched_count = populate_pharma_names_workbook(
            Path(args.pharma_names), gemini
        )
        print(f"Gemini model status: READY ({GEMINI_MODEL})")
        print(f"Grant/RFP URL discovery complete: {candidates_count} URL(s), {matched_count} company name(s) matched.")
        return
    if args.organize_pharma_names:
        if not args.pharma_names:
            raise SystemExit("--organize-pharma-names requires --pharma-names or PHARMA_NAMES_XLSX.")
        row_count = organize_pharma_names_workbook(Path(args.pharma_names))
        print(f"Created Grant_RFP_URLs worksheet with {row_count} company row(s).")
        return
    if args.max_urls:
        records = records[:args.max_urls]
    if not records:
        raise SystemExit("No usable URL hyperlinks found in the workbook.")
    logging.info("Loaded %d company URL(s)", len(records))

    # Login-only portal URLs are classified and retained in the audit CSV, but
    # are not scraped as if they were public pages. Public alternatives are
    # discovered only after the known public URLs have completed stage 1.
    login_records = [r for r in records if r.get("access_class") == "login_required"]
    records = [r for r in records if r.get("access_class") != "login_required"]
    logging.info("Scrape input: public/unknown=%d; login-only skipped=%d.", len(records), len(login_records))

    not_found_suppressions = load_not_found_suppressions()
    before_cooldown = len(records)
    records = [
        record for record in records
        if not is_not_found_suppressed(record, not_found_suppressions)
    ]
    skipped_not_found = before_cooldown - len(records)
    logging.info(
        "Not-found cooldown: skipped=%d source(s); active=%d; duration=%d day(s).",
        skipped_not_found, len(not_found_suppressions), NOT_FOUND_COOLDOWN_DAYS,
    )

    session = make_session()
    records = discover_page_links(session, records)
    before_link_cooldown = len(records)
    records = [
        record for record in records
        if not is_not_found_suppressed(record, not_found_suppressions)
    ]
    skipped_not_found += before_link_cooldown - len(records)
    state = get_state()
    now = datetime.now(timezone.utc).astimezone().isoformat(timespec="seconds")
    results, alerts = [], []
    text_by_key = {}
    discovered_text = {}
    discovered_candidates_count = 0
    discovered_verified_count = 0
    public_candidates = []
    logging.info("Discovery stage 1/2 started: checking %d known workbook/same-site sources.", len(records))
    for i, rec in enumerate(records, start=1):
        logging.info("[%d/%d] Checking %s — %s", i, len(records), rec["company"], rec["url"])
        status, error, final_url, title, text = 0, "", rec["url"], "", ""
        retrieval_url = rec["url"]
        recovered_with_public_alternative = False
        application_url = ""
        method = "requests"
        try:
            final_url, title, text, status, note, method = extract_with_requests(session, rec["url"])
            if note:
                error = note
            if USE_PLAYWRIGHT_FALLBACK and not method.startswith(("pymupdf", "ocr", "no_extractable_text")) and (len(text) < 250 or status in (401, 403, 429)):
                try:
                    final_url, title, text, status, note, method = extract_with_playwright(rec["url"])
                    error = note or error
                except Exception as browser_exc:
                    error = (error + "; " if error else "") + f"Playwright fallback: {browser_exc}"
        except Exception as exc:
            error = str(exc)
            if USE_PLAYWRIGHT_FALLBACK:
                try:
                    final_url, title, text, status, note, method = extract_with_playwright(rec["url"])
                    error = note
                except Exception as browser_exc:
                    error += f"; Playwright fallback: {browser_exc}"

        original_access_issue = detect_access_issue(text, status) or detect_login_only_page(rec["url"], title, text)
        if gemini and GEMINI_ALTERNATIVE_LOOKUP and original_access_issue:
            try:
                alternative_url = gemini.find_public_alternative(
                    rec["company"], rec["url"], original_access_issue
                )
                if alternative_url and alternative_url.casefold() != rec["url"].casefold():
                    try:
                        alt_final_url, alt_title, alt_text, alt_status, alt_note, alt_method = extract_with_requests(
                            session, alternative_url
                        )
                        alt_error = alt_note
                        if USE_PLAYWRIGHT_FALLBACK and (len(alt_text) < 250 or alt_status in (401, 403, 429)):
                            try:
                                alt_final_url, alt_title, alt_text, alt_status, alt_note, alt_method = extract_with_playwright(
                                    alternative_url
                                )
                                alt_error = alt_note or alt_error
                            except Exception as browser_exc:
                                alt_error = (alt_error + "; " if alt_error else "") + f"Playwright fallback: {browser_exc}"
                        alt_access_issue = detect_access_issue(alt_text, alt_status) or detect_login_only_page(
                            alternative_url, alt_title, alt_text
                        )
                        if alt_status < 400 and not alt_access_issue and alt_text.strip():
                            retrieval_url = alternative_url
                            final_url, title, text, status, method = (
                                alt_final_url, alt_title, alt_text, alt_status,
                                f"{alt_method}; grounded_alternative",
                            )
                            recovered_with_public_alternative = True
                            error = f"Original page inaccessible ({original_access_issue}); verified public alternative used."
                            logging.info("Verified public alternative for %s: %s", rec["url"], final_url)
                    except Exception as alternative_exc:
                        logging.warning("Could not verify grounded alternative for %s: %s", rec["url"], alternative_exc)
            except Exception:
                logging.exception("Grounded public-alternative lookup failed for %s", rec["url"])

        application_url = resolve_application_url_from_page(session, retrieval_url, final_url, page_text=text)

        cls = classify(rec["company"], rec["url"], rec["description"], text)
        key = rec["company"].casefold() + "|" + rec["url"].casefold()
        previous = state.get(key, {})
        evidence = opportunity_evidence(text)
        source_deadline_text = extract_deadline_text(text)
        source_deadline_date = _parse_deadline_date(source_deadline_text)
        prior_evidence = set(previous.get("opportunity_evidence", []))
        new_evidence = [item for item in evidence if item not in prior_evidence]
        is_rfp = bool(cls["rfp_terms"] and cls["target_topics"])
        positive_change = bool(new_evidence) and cls["flag"]
        opportunity_type = "RFP" if is_rfp else "Grant"
        if cls["closed_signals"]:
            opportunity_status = "CLOSED"
            status_reason = "Closed wording detected: " + "; ".join(cls["closed_signals"])
        elif cls["open_signals"]:
            opportunity_status = "OPEN"
            status_reason = "Open wording detected: " + "; ".join(cls["open_signals"])
        else:
            opportunity_status = "UNKNOWN"
            status_reason = "No open/closed status terms detected"
        relevance_score = (2 if cls["flag"] else 0) + (1 if cls["topic_terms"] else 0) + (1 if cls["open_signals"] and not cls["closed_signals"] else 0)
        result = {
            "company": rec["company"], "source_url": rec["url"], "final_url": final_url,
            "discovered_from": rec.get("discovered_from", ""), "http_status": status, "extraction_method": method,
            "page_title": title, "opportunity_type": opportunity_type,
            "opportunity_title": title, "opportunity_status": opportunity_status,
            "status_reason": status_reason, "opportunity_id": "", "published_date": "",
            "published_date_text": "", "deadline_text": source_deadline_text,
            "deadline_date": source_deadline_date.isoformat() if source_deadline_date else "",
            "eligibility": "", "application_url": application_url,
            "evidence": "; ".join(new_evidence or evidence),
            "evidence_quote": "",
            "field_evidence": "",
            "funding_amount": "",
            "sponsor": rec["company"],
            "sponsor_type": "pharmaceutical" if not rec.get("discovered_from") else "unknown",
            "therapeutic_areas": "; ".join(cls["topic_terms"]),
            "target_topics": "; ".join(cls["target_topics"]),
            "focus": rec.get("description", ""),
            "geography": "",
            "reference_id": "",
            "contact_email": first_email(text),
            "source_type": "seed_url" if not rec.get("discovered_from") else "search_discovered",
            "source_authority": "unverified",
            "priority": cls["priority"],
            "funding_terms": "; ".join(cls["funding_terms"]), "relevance_score": relevance_score,
            "change_type": "",
            "changed_fields": "",
            "flag": cls["flag"], "gemini_relevance": "", "gemini_confidence": "",
            "gemini_summary": "", "checked_at": now, "error": error,
        }
        result.update(verify_opportunity(rec["url"], final_url, title, text))
        result["access_issue"] = detect_access_issue(text, status)
        result["is_target_rfp"] = is_target_rfp_record(result)
        fingerprint = opportunity_fingerprint(
            final_url, application_url, result.get("opportunity_title", ""),
            result.get("deadline_text", ""), result.get("evidence_quote", "") or result.get("evidence", ""),
            cls["target_topics"],
        )
        is_new_or_changed = previous.get("fingerprint") != fingerprint
        result["change_type"] = "NEW_OR_CHANGED" if is_new_or_changed else "UNCHANGED"
        result["changed_fields"] = "opportunity_fields" if is_new_or_changed else ""
        results.append(result)
        text_by_key[key] = text
        email_evidence = email_evidence_snippets(new_evidence)
        if cls["is_target_rfp"] and email_evidence and (positive_change or args.force_alert) and not args.baseline:
            alert = dict(result)
            alert.update({
                "priority": cls["priority"],
                "change_summary": "New RFP related evidence" if is_rfp else "New grant opportunity evidence",
                "new_evidence": email_evidence,
                "topic_terms": cls["target_topics"],
            })
            alerts.append(alert)
        if (not error or recovered_with_public_alternative) and status < 400:
            state[key] = {
                "fingerprint": fingerprint,
                "checked_at": now,
                "flag": cls["flag"],
                "final_url": final_url,
                "application_url": application_url,
                "opportunity_evidence": evidence,
            }
        else:
            logging.warning("State not advanced for failed check: %s", rec["url"])
        if error:
            logging.warning("Issue for %s: %s", rec["company"], error)
        elif cls["flag"]:
            logging.info("FLAG [%s] %s | funding=%s | topics=%s",
                         cls["priority"], rec["company"], cls["funding_terms"], cls["topic_terms"])
        time.sleep(DELAY_SECONDS)

    known_source_count = len(results)
    logging.info(
        "Discovery stage 1/2 completed: checked=%d flagged=%d failed=%d.",
        known_source_count,
        sum(bool(result.get("flag")) for result in results),
        sum(bool(result.get("error") or int(result.get("http_status") or 0) >= 400) for result in results),
    )

    # Do not search for unknown pharmaceutical sources until every known
    # workbook/same-site source has been checked. The resulting candidates are
    # passed into the same independent verification loop as other discovery.
    if gemini and public_source_discovery_requested:
        logging.info("Known-source stage completed; beginning unknown-pharma public-source discovery.")
        target_companies = [r["company"] for r in login_records]
        companies_with_stored_urls = {record["company"].casefold() for record in supplemental_url_records}
        target_companies.extend(
            name for name in supplemental_names if name.casefold() not in companies_with_stored_urls
        )
        unique_targets = list(dict.fromkeys(target_companies))
        try:
            for start in range(0, len(unique_targets), 50):
                public_candidates.extend(gemini.discover_company_sources(
                    unique_targets[start:start + 50],
                    max_results=max(GEMINI_MAX_RESULTS, 100),
                ))
        except Exception:
            gemini_status = "API_ERROR_OR_QUOTA"
            logging.exception("Post-known public company-source discovery failed; known-source results will be retained.")
        logging.info(
            "Unknown-pharma public-source discovery completed: targets=%d candidates=%d.",
            len(unique_targets),
            len(public_candidates),
        )

    if gemini and (args.discover_gemini or GEMINI_DISCOVERY or GEMINI_REVIEW):
        try:
            review_records = select_gemini_review_records(results)
            updates = gemini.enrich_records(review_records, text_by_key)
            by_url = {str(update.get("source_url", "")).casefold(): update for update in updates}
            alert_keys = {(a["company"].casefold(), a["source_url"].casefold()) for a in alerts}
            for result in results:
                update = by_url.get(result["source_url"].casefold())
                if not update:
                    continue
                merge_enrichment(result, update)
                if update.get("target_topics"):
                    result["target_topics"] = "; ".join(
                        dict.fromkeys(str(value).strip() for value in update["target_topics"] if str(value).strip())
                    )
                result["is_target_rfp"] = is_target_rfp_record(result, update)
                result.update(verify_opportunity(
                    result["source_url"], result.get("final_url", ""),
                    result.get("opportunity_title", ""),
                    text_by_key.get(result["company"].casefold() + "|" + result["source_url"].casefold(), ""),
                ))
                reviewed_deadline = _parse_deadline_date(str(result.get("deadline_text", "")))
                result["deadline_date"] = reviewed_deadline.isoformat() if reviewed_deadline else ""
                result["flag"] = bool(result.get("is_target_rfp"))
                source_text = text_by_key.get(
                    result["company"].casefold() + "|" + result["source_url"].casefold(), ""
                )
                ai_quote = str(update.get("evidence_quote", "")).strip()
                if ai_quote and ai_quote.casefold() in source_text.casefold():
                    result["evidence_quote"] = ai_quote[:700]
                for alert in alerts:
                    if (alert["company"].casefold(), alert["source_url"].casefold()) == (result["company"].casefold(), result["source_url"].casefold()):
                        merge_enrichment(alert, update)
                        alert["target_topics"] = result.get("target_topics", "")
                        alert["is_target_rfp"] = result.get("is_target_rfp", False)
                        alert.update({k: result.get(k, "") for k in ("document_status", "confidence_score", "verification_reason", "evidence_quote", "email_eligible", "email_block_reason", "deadline_text", "deadline_date")})
                        if result.get("evidence_quote"):
                            alert["new_evidence"] = [result["evidence_quote"]]
                state_key = result["company"].casefold() + "|" + result["source_url"].casefold()
                if state_key in state:
                    state[state_key].update({
                        "flag": result["flag"],
                        "application_url": result.get("application_url", ""),
                        "gemini_summary": result.get("gemini_summary", ""),
                    })
                if update.get("relevant") and is_target_rfp_record(result, update) and result["change_type"] == "NEW_OR_CHANGED" and not args.baseline:
                    key = (result["company"].casefold(), result["source_url"].casefold())
                    if key not in alert_keys:
                        alert = dict(result)
                        alert.update({
                            "priority": "HIGH" if update.get("confidence") == "high" else "MEDIUM",
                            "change_summary": "Gemini-reviewed funding opportunity",
                            "new_evidence": [result.get("evidence_quote", "")] if result.get("evidence_quote") else [],
                            "topic_terms": result.get("target_topics", "").split("; ") if result.get("target_topics") else [],
                        })
                        alerts.append(alert)
                        alert_keys.add(key)
            alerts = [alert for alert in alerts if alert.get("email_eligible") == "Yes"]
            logging.info(
                "Gemini post-scrape review processed %d of %d eligible record(s).",
                len(updates), len(review_records),
            )
        except Exception:
            gemini_status = "API_ERROR_OR_QUOTA"
            logging.exception("Gemini post-scrape review failed; deterministic results will be used.")

    # Grounded discovery intentionally runs after the existing pharmaceutical
    # URLs have been scraped and reviewed. Newly discovered URLs are then
    # fetched and independently verified before they can become alerts.
    if gemini and (public_candidates or args.discover_gemini or GEMINI_DISCOVERY):
        try:
            logging.info("Discovery stage 2/2 started: searching for sources outside the known source set.")
            excluded = [record["company"] for record in records]
            discovered = list(public_candidates)
            if args.discover_gemini or GEMINI_DISCOVERY:
                discovered.extend(gemini.discover(excluded, max_results=GEMINI_MAX_RESULTS))
            discovered = list({
                (candidate.company.casefold(), candidate.url.casefold()): candidate
                for candidate in discovered
            }.values())
            discovered_candidates_count = len(discovered)
            logging.info("Independent discovery returned %d candidate source(s).", discovered_candidates_count)
            existing_keys = {
                (result["company"].casefold(), result["source_url"].casefold())
                for result in results
            }
            discovered_results = []
            discovered_text = {}
            for candidate in discovered:
                if is_not_found_suppressed(
                    {"company": candidate.company, "url": candidate.url},
                    not_found_suppressions,
                ):
                    logging.info(
                        "Skipping grounded discovery inside not-found cooldown: %s — %s",
                        candidate.company, candidate.url,
                    )
                    skipped_not_found += 1
                    continue
                key = (candidate.company.casefold(), candidate.url.casefold())
                if key in existing_keys:
                    continue
                logging.info("Checking grounded discovery: %s — %s", candidate.company, candidate.url)
                status, error, final_url, title, text = 0, "", candidate.url, "", ""
                method = "requests"
                recovered_with_public_alternative = False
                try:
                    final_url, title, text, status, note, method = extract_with_requests(session, candidate.url)
                    error = note or ""
                    if USE_PLAYWRIGHT_FALLBACK and (len(text) < 250 or status in (401, 403, 429)):
                        try:
                            final_url, title, text, status, note, method = extract_with_playwright(candidate.url)
                            error = note or error
                        except Exception as browser_exc:
                            error = (error + "; " if error else "") + f"Playwright fallback: {browser_exc}"
                except Exception as exc:
                    error = str(exc)

                # Gemini grounding may return a temporary redirect URL. Keep
                # the verified official destination as the source URL so
                # reports, deduplication, and future retries use a stable link.
                candidate_host = (urlparse(candidate.url).hostname or "").casefold()
                if (
                    status < 400
                    and final_url
                    and "vertexaisearch.cloud.google.com" in candidate_host
                    and "vertexaisearch.cloud.google.com" not in (urlparse(final_url).hostname or "").casefold()
                ):
                    candidate.url = normalize_url(final_url)
                    key = (candidate.company.casefold(), candidate.url.casefold())
                    logging.info("Canonicalized grounded URL for %s: %s", candidate.company, candidate.url)
                    if is_not_found_suppressed(
                        {"company": candidate.company, "url": candidate.url},
                        not_found_suppressions,
                    ):
                        logging.info(
                            "Skipping canonical grounded URL inside not-found cooldown: %s — %s",
                            candidate.company, candidate.url,
                        )
                        skipped_not_found += 1
                        continue

                discovered_access_issue = detect_access_issue(text, status) or detect_login_only_page(
                    candidate.url, title, text
                )
                if gemini and GEMINI_ALTERNATIVE_LOOKUP and discovered_access_issue:
                    try:
                        alternative_url = gemini.find_public_alternative(
                            candidate.company, candidate.url, discovered_access_issue
                        )
                        if alternative_url and alternative_url.casefold() != candidate.url.casefold():
                            alt_final_url, alt_title, alt_text, alt_status, alt_note, alt_method = extract_with_requests(
                                session, alternative_url
                            )
                            alt_access_issue = detect_access_issue(alt_text, alt_status) or detect_login_only_page(
                                alternative_url, alt_title, alt_text
                            )
                            if alt_status < 400 and not alt_access_issue and alt_text.strip():
                                final_url, title, text, status, method = (
                                    alt_final_url, alt_title, alt_text, alt_status,
                                    f"{alt_method}; grounded_alternative",
                                )
                                recovered_with_public_alternative = True
                                error = f"Original page inaccessible ({discovered_access_issue}); verified public alternative used."
                                logging.info("Verified grounded alternative for %s: %s", candidate.url, final_url)
                    except Exception:
                        logging.exception("Grounded alternative lookup failed for discovered URL %s", candidate.url)

                application_url = resolve_application_url_from_page(
                    session, candidate.url, final_url, page_text=text
                )
                cls = classify(candidate.company, candidate.url, candidate.description, text)
                evidence = opportunity_evidence(text)
                deadline_text = extract_deadline_text(text)
                deadline_date = _parse_deadline_date(deadline_text)
                source_key = candidate.company.casefold() + "|" + candidate.url.casefold()
                result = {
                    "company": candidate.company, "source_url": candidate.url, "final_url": final_url,
                    "discovered_from": candidate.discovered_from, "http_status": status,
                    "extraction_method": method, "page_title": title,
                    "opportunity_type": "RFP" if any(term in " ".join(evidence).casefold() for term in RFP_TERMS) else "Grant",
                    "opportunity_title": title, "opportunity_status": "UNKNOWN",
                    "status_reason": "Grounded discovery; status requires verified review",
                    "opportunity_id": "", "published_date": "", "published_date_text": "",
                    "deadline_text": deadline_text,
                    "deadline_date": deadline_date.isoformat() if deadline_date else "",
                    "eligibility": "", "application_url": application_url,
                    "evidence": "; ".join(evidence), "evidence_quote": "", "field_evidence": "",
                    "funding_amount": "", "sponsor": candidate.company, "sponsor_type": "unknown",
                    "therapeutic_areas": "; ".join(cls["topic_terms"]),
                    "target_topics": "; ".join(cls["target_topics"]), "focus": candidate.description,
                    "geography": "", "reference_id": "", "contact_email": first_email(text),
                    "source_type": "search_discovered", "source_authority": "unverified",
                    "priority": cls["priority"], "funding_terms": "; ".join(cls["funding_terms"]),
                    "relevance_score": (2 if cls["flag"] else 0) + (1 if cls["topic_terms"] else 0),
                    "change_type": "NEW_OR_CHANGED", "changed_fields": "page_content",
                    "flag": cls["flag"], "is_target_rfp": cls["is_target_rfp"],
                    "gemini_relevance": "", "gemini_confidence": "",
                    "gemini_summary": "", "checked_at": now, "error": error,
                }
                result.update(verify_opportunity(candidate.url, final_url, title, text))
                result["access_issue"] = detect_access_issue(text, status)
                result["is_target_rfp"] = is_target_rfp_record(result)
                results.append(result)
                discovered_results.append(result)
                discovered_text[source_key] = text
                existing_keys.add(key)
                if (not error or recovered_with_public_alternative) and status < 400:
                    state[source_key] = {
                        "fingerprint": opportunity_fingerprint(
                            final_url, application_url, result.get("opportunity_title", ""),
                            result.get("deadline_text", ""), result.get("evidence", ""),
                            cls["target_topics"],
                        ),
                        "checked_at": now, "flag": cls["flag"], "final_url": final_url,
                        "application_url": application_url, "opportunity_evidence": evidence,
                    }

            # Persist canonicalized official URLs, not temporary grounding redirects.
            save_discovered(discovered, GEMINI_DISCOVERED_FILE)
            if discovered_results:
                review_records = select_gemini_review_records(discovered_results)
                updates = gemini.enrich_records(review_records, discovered_text)
                by_url = {str(update.get("source_url", "")).casefold(): update for update in updates}
                for result in discovered_results:
                    update = by_url.get(result["source_url"].casefold())
                    if not update:
                        continue
                    merge_enrichment(result, update)
                    if update.get("target_topics"):
                        result["target_topics"] = "; ".join(
                            dict.fromkeys(str(value).strip() for value in update["target_topics"] if str(value).strip())
                        )
                    result["is_target_rfp"] = is_target_rfp_record(result, update)
                    source_text = discovered_text.get(
                        result["company"].casefold() + "|" + result["source_url"].casefold(), ""
                    )
                    ai_quote = str(update.get("evidence_quote", "")).strip()
                    if ai_quote and ai_quote.casefold() in source_text.casefold():
                        result["evidence_quote"] = ai_quote[:700]
                    result.update(verify_opportunity(
                        result["source_url"], result.get("final_url", ""),
                        result.get("opportunity_title", ""), source_text,
                    ))
                    result["flag"] = bool(result.get("is_target_rfp"))
                    reviewed_deadline = _parse_deadline_date(str(result.get("deadline_text", "")))
                    result["deadline_date"] = reviewed_deadline.isoformat() if reviewed_deadline else ""
                    if (
                        update.get("relevant")
                        and is_target_rfp_record(result, update)
                        and result.get("email_eligible") == "Yes"
                        and result.get("evidence_quote")
                        and not alert_deadline_block_reason(result)
                        and not args.baseline
                    ):
                        alert = dict(result)
                        alert.update({
                            "priority": "HIGH" if update.get("confidence") == "high" else "MEDIUM",
                            "change_summary": "Gemini-grounded RFP discovery",
                            "new_evidence": [result["evidence_quote"]],
                            "topic_terms": result.get("therapeutic_areas", "").split("; ") if result.get("therapeutic_areas") else [],
                        })
                        alerts.append(alert)
            discovered_verified_count = len(discovered_results)
            logging.info(
                "Discovery stage 2/2 completed: %d candidate(s), %d independently verified record(s).",
                len(discovered), len(discovered_results),
            )
        except Exception:
            gemini_status = "API_ERROR_OR_QUOTA"
            logging.exception("Discovery stage 2/2 failed; known-source results retained.")

    alerts = [
        alert for alert in alerts
        if (
            is_target_rfp_record(alert)
            and not is_expired_opportunity(alert)
            and
            alert.get("email_eligible") == "Yes"
            and not alert_deadline_block_reason(alert)
            and not alert.get("email_block_reason")
            and not email_url_block_reason(alert.get("application_url") or alert.get("final_url") or alert.get("source_url"))
            and not alert.get("access_issue")
        )
    ]
    logging.info("Filtered expired alerts; remaining eligible alerts: %d", len(alerts))
    alert_second_review_submitted = 0
    alert_second_review_rejected = 0
    if alerts and gemini and not args.baseline:
        try:
            second_review_text = dict(text_by_key)
            second_review_text.update(discovered_text)
            alerts, alert_second_review_submitted, alert_second_review_rejected = run_second_gemini_review(
                alerts, gemini, second_review_text, reject_unreviewed=True
            )
            logging.info(
                "Confirmed-alert second review: retained=%d; rejected=%d.",
                len(alerts), alert_second_review_rejected,
            )
        except Exception:
            logging.exception("Confirmed-alert second review failed; alerts will remain blocked for safety.")
            alerts = []
    confirmed_keys = {
        (str(alert.get("company", "")).casefold(), str(alert.get("source_url", "")).casefold())
        for alert in alerts
    }
    review_candidates = []
    excluded_review_candidates = 0
    for result in results:
        key = (str(result.get("company", "")).casefold(), str(result.get("source_url", "")).casefold())
        if (
            result.get("is_target_rfp")
            and result.get("change_type") != "UNCHANGED"
            and key not in confirmed_keys
        ):
            if (
                result.get("error")
                or int(result.get("http_status") or 0) >= 400
                or result.get("access_issue")
                or is_page_not_found_result(result)
                or is_blocked_page_result(result)
                or is_login_only_result(result)
                or is_expired_opportunity(result)
            ):
                excluded_review_candidates += 1
                continue
            review_candidates.append(result)
    second_review_submitted = 0
    second_review_rejected = 0
    if review_candidates and gemini and not args.baseline:
        try:
            second_review_text = dict(text_by_key)
            second_review_text.update(discovered_text)
            review_candidates, second_review_submitted, second_review_rejected = run_second_gemini_review(
                review_candidates, gemini, second_review_text
            )
        except Exception:
            logging.exception("Gemini second review failed; first-pass review candidates remain available.")
    logging.info(
        "Review filtering: retained=%d; expired/failed/blocked excluded=%d; second_review_submitted=%d; second_review_rejected=%d; IME focus=%s; fellowship opportunities excluded.",
        len(review_candidates), excluded_review_candidates, second_review_submitted, second_review_rejected, IME_FOCUS_ENABLED,
    )
    for result in results:
        result["candidate_type"] = classify_candidate_type(result)
        result["rfp_title"] = get_rfp_mail_title(result)
    for candidate in review_candidates:
        candidate["candidate_type"] = classify_candidate_type(candidate)
        candidate["rfp_title"] = get_rfp_mail_title(candidate)
    failed_results = [
        result for result in results
        if result.get("error") or int(result.get("http_status") or 0) >= 500
    ]
    not_found_updates = update_not_found_suppressions(not_found_suppressions, results)
    logging.info(
        "Not-found cooldown updated: %d source(s); skipped this run=%d; active after run=%d.",
        not_found_updates, skipped_not_found, len(not_found_suppressions),
    )
    logging.info(
        "Alert levels: confirmed=%d review=%d failed_urls=%d.",
        len(alerts), len(review_candidates), len(failed_results),
    )
    # Write full run report and cumulative current flagged results.
    write_records(RUN_REPORT, results, REPORT_COLUMNS)
    write_records(ALERT_REPORT, alerts, REPORT_COLUMNS)
    write_records(REVIEW_ALERT_REPORT, review_candidates, REPORT_COLUMNS)
    write_records(FAILED_URL_REPORT, failed_results, REPORT_COLUMNS)
    try:
        write_source_health(results)
    except Exception:
        logging.exception("Source-health report could not be updated; primary run reports remain available.")
    old = read_records(MATCHES_FILE) if MATCHES_FILE.exists() else []
    by_key = {(str(r.get("company", "")).casefold(), str(r.get("source_url", "")).casefold()): r for r in old}
    for r in results:
        k = (r["company"].casefold(), r["source_url"].casefold())
        if r["flag"]:
            by_key[k] = r
        elif k in by_key:
            del by_key[k]
    write_records(MATCHES_FILE, list(by_key.values()), REPORT_COLUMNS)
    write_markdown(MARKDOWN_REPORT, results, now)

    health = {
        "run_id": RUN_ID,
        "checked_at": now,
        "status": "degraded" if failed_results else "ok",
        "records": len(results),
        "failed_records": len(failed_results),
        "flagged_records": sum(bool(result.get("flag")) for result in results),
        "alerts": len(alerts),
        "review_candidates": len(review_candidates),
        "failed_urls_for_retry": len(failed_results),
        "known_source_records": known_source_count,
        "independent_discovery_candidates": discovered_candidates_count,
        "independent_discovery_verified": discovered_verified_count,
        "not_found_cooldown_days": NOT_FOUND_COOLDOWN_DAYS,
        "not_found_cooldown_skipped": skipped_not_found,
        "not_found_suppressions_active": len(not_found_suppressions),
        "gemini_second_review_submitted": second_review_submitted,
        "gemini_second_review_rejected": second_review_rejected,
        "gemini_alert_second_review_submitted": alert_second_review_submitted,
        "gemini_alert_second_review_rejected": alert_second_review_rejected,
    }
    atomic_write_json(HEALTH_FILE, health)
    failure_ratio = len(failed_results) / len(results) if results else 1.0
    if results and failure_ratio >= MAX_FAILURE_RATIO:
        logging.error("Monitor health check failed: %.0f%% of URLs failed.", failure_ratio * 100)
        raise RuntimeError("Monitor health is too degraded to send or advance alerts")

    try:
        # Record candidates before delivery, but never mark them as sent yet.
        persist_run(results, alerts, health, delivered_alerts=[])
    except Exception:
        logging.exception("PostgreSQL update failed; local reports and notifications will continue.")

    # Sync the cumulative matches after writing the local CSV. A Sheets failure
    # must not prevent local reports or email alerts from being produced.
    try:
        sync_google_sheet(MATCHES_FILE)
    except Exception:
        logging.exception("Google Sheets update failed; local CSV and email-alert processing will continue.")

    state_saved = not alerts or args.baseline
    email_sent = False
    email_result = None
    email_error = ""
    review_email_sent = False
    if alerts and not args.baseline:
        try:
            email_result = send_email_alert(alerts)
            email_sent = email_result is True
            # Unconfigured email is an intentional optional mode and should
            # not cause the same alert to be retried forever. A real delivery
            # failure remains False and is retried on the next run.
            state_saved = email_result is not False
        except Exception:
            email_error = "SMTP delivery failed"
            logging.exception("Email notification failed; see CSV output for matches.")
            state_saved = False
    if review_candidates and not args.baseline:
        try:
            review_email_sent = send_review_digest(review_candidates) is True
        except Exception:
            logging.exception("Review-candidate digest failed; CSV report remains available.")
    if email_sent:
        try:
            # Update delivery state only after SMTP accepted the complete message.
            persist_run(results, alerts, health, delivered_alerts=alerts)
        except Exception:
            logging.exception("PostgreSQL delivery-status update failed; email was sent but DB status may lag.")
    try:
        sync_email_alerts_to_google_sheet(alerts if email_sent else [])
    except Exception:
        logging.exception("Google Sheets email-alert history update failed.")
    if state_saved:
        save_state(state)
    else:
        logging.warning("State was not advanced so these alerts can be retried on the next run.")
    try:
        persist_output_files(OUTPUT_DIR, RUN_ID)
    except Exception:
        logging.exception("PostgreSQL output-file persistence failed; local output files remain available.")
    daily_log_rows = build_daily_run_log_rows(
        results, alerts, review_candidates, args=args, email_result=email_result,
        email_error=email_error, email_sent=email_sent, review_email_sent=review_email_sent,
    )
    daily_log = append_daily_run_log(daily_log_rows)
    logging.info("Daily run log: %s", daily_log)
    reason_counts = Counter(row.get("alert_reason", "") for row in daily_log_rows if row.get("alert_reason"))
    logging.info("Alert decision reasons: %s", dict(reason_counts))
    logging.info(
        "Run audit summary: known=%d, discovered_candidates=%d, discovered_verified=%d, "
        "findings=%d, alert_candidates=%d, alerts_sent=%d, alerts_not_sent=%d.",
        known_source_count,
        discovered_candidates_count,
        discovered_verified_count,
        len(results),
        sum(1 for row in daily_log_rows if row.get("alert_candidate") == "Yes"),
        sum(1 for row in daily_log_rows if row.get("alert_status") == "SENT"),
        sum(1 for row in daily_log_rows if row.get("alert_status") == "NOT_SENT"),
    )
    logging.info("Finished. Flagged this run: %d; positive-change alerts: %d", sum(r["flag"] for r in results), len(alerts))
    logging.info("Gemini model status: %s (%s)", gemini_status, GEMINI_MODEL)
    print(f"Gemini model status: {gemini_status} ({GEMINI_MODEL})")
    logging.info("Run report: %s", RUN_REPORT)
    logging.info("Current flagged matches: %s", MATCHES_FILE)


if __name__ == "__main__":
    main()
