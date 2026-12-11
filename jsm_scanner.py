#!/usr/bin/env python3
"""
Jira Service Management (ServiceDesk) secrets scanner.

Discovers requests in two ways:
  - jql (default): searches all issues of each service desk project through the
    Jira search API, following project browse permissions.
  - jsm: lists requests through the Jira Service Management API, matching the
    customer portal view (can return fewer requests than jql).

For each request it checks the summary, description, custom text fields,
comments (including internal comments visible to agents) and, optionally,
attachments (text/code, PDF, DOCX, images via OCR, ZIP archives).

Output: XLSX report (and optional JSON), email summary and author notifications via AWS SES.
"""

import argparse
import json
import re
import signal
import sys
import tempfile
import time
import warnings
import zipfile
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime
from email import encoders
from email.header import Header
from email.mime.base import MIMEBase
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from io import BytesIO
from pathlib import Path
from typing import Dict, List, Optional, Set, Tuple

import requests
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from requests.auth import HTTPBasicAuth

try:
    import yaml
except ImportError:
    yaml = None

try:
    from PIL import Image
    import pytesseract
    warnings.simplefilter("ignore", Image.DecompressionBombWarning)
    OCR_AVAILABLE = True
except ImportError:
    OCR_AVAILABLE = False

try:
    from pillow_heif import register_heif_opener  # HEIC images from iPhone
    register_heif_opener()
except ImportError:
    pass

try:
    import fitz  # PyMuPDF
    PDF_AVAILABLE = True
except ImportError:
    PDF_AVAILABLE = False

try:
    import docx as python_docx
    DOCX_AVAILABLE = True
except ImportError:
    DOCX_AVAILABLE = False

try:
    import boto3
    AWS_SES_AVAILABLE = True
except ImportError:
    AWS_SES_AVAILABLE = False

API_TIMEOUT = 30
DEFAULT_PATTERNS_FILE = "secret_patterns.txt"
DEFAULT_OWNERSHIP = "ALL_REQUESTS"  # requestOwnership for the JSM source (agent view)
ZIP_MEMBER_MAX = 5 * 1024 * 1024    # max size of a single file inside an archive
ZIP_TOTAL_MAX = 50 * 1024 * 1024    # max total uncompressed size per archive (zip bomb guard)

TEXT_EXTS = {
    "txt", "log", "md", "rst", "conf", "cfg", "ini", "properties", "env",
    "json", "xml", "yaml", "yml", "toml", "csv", "tsv",
    "py", "sh", "bash", "bat", "ps1", "js", "ts", "java", "go", "rb",
    "php", "cs", "c", "cpp", "h", "sql", "tf", "hcl", "dockerfile",
    "html", "htm", "css",
}
IMAGE_EXTS = {"png", "jpg", "jpeg", "gif", "bmp", "tiff"}

BLOCK_NODES = {"paragraph", "heading", "codeBlock", "listItem", "blockquote",
               "tableRow", "tableCell"}

BUILTIN_PATTERNS_RAW = [
    ("AWS Access Key ID",
     r"(?:^|[^A-Za-z0-9])((AKIA|ASIA|AGPA|AIDA|AROA|AIPA|ANPA|ANVA)(?!([A-Z0-9])\3{5,})[A-Z0-9]{16})(?:[^A-Za-z0-9]|$)",
     1),
    ("GitHub Personal Access Token",
     r"(?:^|[^a-z0-9_])(ghp_[0-9a-zA-Z]{36})(?:[^a-zA-Z0-9]|$)", 1),
    ("Atlassian API Token",
     r"(?:^|[^A-Z])(ATATT[a-zA-Z0-9\-_]{28,})(?:[^a-zA-Z0-9\-_]|$)", 1),
]

_interrupted = False


def _on_sigint(signum, frame):
    global _interrupted
    _interrupted = True
    print("\n⚠️  Interrupted. Saving partial results…")


signal.signal(signal.SIGINT, _on_sigint)


# ─────────────────────────────────────────────
# HTTP
# ─────────────────────────────────────────────
def make_session(email: str, token: str) -> requests.Session:
    session = requests.Session()
    session.auth = HTTPBasicAuth(email, token)
    session.headers.update({"Accept": "application/json"})
    return session


def describe(resp: Optional[requests.Response]) -> str:
    if resp is None:
        return "no response"
    return f"HTTP {resp.status_code}: {resp.text[:200]}"


def api_get(session: requests.Session, url: str, params: Optional[Dict] = None,
            retries: int = 4) -> Optional[requests.Response]:
    """GET with retries on HTTP 429, 5xx and network errors."""
    for attempt in range(retries):
        last = attempt == retries - 1
        try:
            resp = session.get(url, params=params, timeout=API_TIMEOUT)
        except requests.RequestException as exc:
            if last:
                print(f"❌ Network error ({url}): {exc}")
                return None
            time.sleep(2 ** attempt)
            continue
        if resp.status_code == 429 or resp.status_code >= 500:
            if last:
                return resp
            try:
                wait = float(resp.headers.get("Retry-After", 2 ** attempt))
            except ValueError:
                wait = 2 ** attempt
            time.sleep(wait)
            continue
        return resp
    return None


# ─────────────────────────────────────────────
# Jira Service Management API
# ─────────────────────────────────────────────
def fetch_service_desks(session: requests.Session, base_url: str) -> List[Dict]:
    desks: List[Dict] = []
    start = 0
    while True:
        resp = api_get(session, f"{base_url}/rest/servicedeskapi/servicedesk",
                       {"start": start, "limit": 50})
        if resp is None or resp.status_code != 200:
            sys.exit(f"❌ Failed to fetch service desks: {describe(resp)}")
        data = resp.json()
        values = data.get("values", [])
        desks.extend(values)
        start += len(values)
        if data.get("isLastPage", True) or not values:
            return desks


def list_request_keys(session: requests.Session, base_url: str, desk_id: str,
                      status_filter: str, ownership: str,
                      limit_total: int) -> List[str]:
    """Issue keys of all requests in a service desk matching the status filter (JSM source)."""
    keys: List[str] = []
    start = 0
    while True:
        resp = api_get(session, f"{base_url}/rest/servicedeskapi/request", {
            "serviceDeskId": desk_id,
            "requestStatus": status_filter,
            "requestOwnership": ownership,
            "start": start,
            "limit": 100,
        })
        if resp is None or resp.status_code != 200:
            print(f"   ❌ Failed to fetch requests: {describe(resp)}")
            break
        data = resp.json()
        values = data.get("values", [])
        keys.extend(v["issueKey"] for v in values if v.get("issueKey"))
        start += len(values)
        if data.get("isLastPage", True) or not values:
            break
        if limit_total and len(keys) >= limit_total:
            break
    return keys[:limit_total] if limit_total else keys


def fetch_request(session: requests.Session, base_url: str, key: str) -> Dict:
    """Request details via the JSM API, with the same access as the customer portal."""
    resp = api_get(session, f"{base_url}/rest/servicedeskapi/request/{key}")
    if resp is None or resp.status_code != 200:
        raise RuntimeError(describe(resp))
    return resp.json()


def request_field(req: Dict, field_id: str):
    for field in req.get("requestFieldValues") or []:
        if field.get("fieldId") == field_id:
            return field.get("value")
    return None


def fetch_request_comments(session: requests.Session, base_url: str, key: str) -> List[Dict]:
    """Request comments via the JSM API. internal=true includes internal comments for agents."""
    comments: List[Dict] = []
    start = 0
    while True:
        resp = api_get(session, f"{base_url}/rest/servicedeskapi/request/{key}/comment",
                       {"start": start, "limit": 100, "internal": "true"})
        if resp is None or resp.status_code != 200:
            raise RuntimeError(f"comments: {describe(resp)}")
        data = resp.json()
        values = data.get("values", [])
        comments.extend(values)
        start += len(values)
        if data.get("isLastPage", True) or not values:
            return comments


def list_request_attachments(session: requests.Session, base_url: str, key: str) -> List[Dict]:
    """Attachments of a request via the JSM API."""
    attachments: List[Dict] = []
    start = 0
    while True:
        resp = api_get(session, f"{base_url}/rest/servicedeskapi/request/{key}/attachment",
                       {"start": start, "limit": 50})
        if resp is None or resp.status_code != 200:
            print(f"   ⚠️  {key}: failed to list attachments ({describe(resp)})")
            return attachments
        data = resp.json()
        values = data.get("values", [])
        attachments.extend(values)
        start += len(values)
        if data.get("isLastPage", True) or not values:
            return attachments


def download_attachment(session: requests.Session, att: Dict,
                        max_bytes: Optional[int]) -> Optional[bytes]:
    url = (att.get("_links") or {}).get("content")
    if not url:
        return None
    if max_bytes and (att.get("size") or 0) > max_bytes:
        return None
    resp = api_get(session, url, retries=2)
    if resp is None or resp.status_code != 200:
        return None
    return resp.content


def scan_request(session: requests.Session, base_url: str, key: str,
                 patterns, scan_attachments: bool,
                 max_att: Optional[int]) -> Tuple[List[Dict], int]:
    """Scan a request discovered through the JSM source."""
    req = fetch_request(session, base_url, key)
    reporter = req.get("reporter") or {}
    meta = {
        "issue_key": key,
        "issue_url": f"{base_url}/browse/{key}",
        "summary": req.get("summary") or "",
        "author": reporter.get("displayName") or "Unknown",
        "author_email": reporter.get("emailAddress") or "N/A",
        "created": (req.get("createdDate") or {}).get("iso8601", "N/A"),
        "status": (req.get("currentStatus") or {}).get("status", ""),
    }

    texts: List[Tuple[str, str]] = []
    if meta["summary"]:
        texts.append(("Summary", meta["summary"]))

    # Description and other request form fields (custom fields can also contain secrets)
    for field in req.get("requestFieldValues") or []:
        value = field.get("value")
        if field.get("fieldId") == "description":
            text = adf_to_text(value)
            if text:
                texts.append(("Description", text))
        elif isinstance(value, str) and value.strip():
            texts.append((f"Field: {field.get('label', field.get('fieldId'))}", value))

    for idx, comment in enumerate(fetch_request_comments(session, base_url, key), 1):
        body = adf_to_text(comment.get("body"))
        if not body:
            continue
        internal = comment.get("public") is False
        label = f"Comment {idx}" + (" (internal)" if internal else "")
        texts.append((label, body))

    if scan_attachments:
        for att in list_request_attachments(session, base_url, key):
            content = download_attachment(session, att, max_att)
            if content is None:
                print(f"   ⚠️  {key}: could not download '{att.get('filename', '?')}' "
                      f"(no link, size limit exceeded, or error)")
                continue
            for name, text in extract_text(att.get("filename", "unknown"), content):
                if text.strip():
                    texts.append((f"Attachment: {name}", text))

    findings = []
    for location, text in texts:
        for hit in scan_text(text, patterns):
            findings.append({**meta, "location": location, **hit})
    return findings, len(texts)


# ─────────────────────────────────────────────
# Jira search API (JQL source)
# ─────────────────────────────────────────────
def search_issues(session: requests.Session, base_url: str, jql: str) -> List[Dict]:
    """All issues matching JQL via /rest/api/3/search/jql (the old /search endpoint was removed)."""
    issues: List[Dict] = []
    token = None
    while True:
        params = {"jql": jql, "maxResults": 100, "fields": "*all"}
        if token:
            params["nextPageToken"] = token
        resp = api_get(session, f"{base_url}/rest/api/3/search/jql", params)
        if resp is None or resp.status_code != 200:
            print(f"   ❌ JQL search failed: {describe(resp)}")
            return issues
        data = resp.json()
        batch = data.get("issues", [])
        issues.extend(batch)
        token = data.get("nextPageToken")
        if data.get("isLast", True) or not token or not batch:
            return issues


def fetch_issue_comments(session: requests.Session, base_url: str, key: str) -> List[Dict]:
    comments: List[Dict] = []
    start = 0
    while True:
        resp = api_get(session, f"{base_url}/rest/api/3/issue/{key}/comment",
                       {"startAt": start, "maxResults": 100})
        if resp is None or resp.status_code != 200:
            raise RuntimeError(f"comments: {describe(resp)}")
        data = resp.json()
        batch = data.get("comments", [])
        comments.extend(batch)
        start += len(batch)
        if not batch or start >= data.get("total", 0):
            return comments


def scan_issue(session: requests.Session, base_url: str, issue: Dict,
               patterns, scan_attachments: bool, max_att: Optional[int]) -> Tuple[List[Dict], int]:
    """Scan an issue returned by JQL (fields are already in the issue payload)."""
    key = issue["key"]
    f = issue.get("fields", {})
    reporter = f.get("reporter") or f.get("creator") or {}
    meta = {
        "issue_key": key,
        "issue_url": f"{base_url}/browse/{key}",
        "summary": f.get("summary") or "",
        "author": reporter.get("displayName") or "Unknown",
        "author_email": reporter.get("emailAddress") or "N/A",
        "created": f.get("created") or "N/A",
        "status": (f.get("status") or {}).get("name", ""),
    }

    texts: List[Tuple[str, str]] = []
    if meta["summary"]:
        texts.append(("Summary", meta["summary"]))
    description = adf_to_text(f.get("description"))
    if description:
        texts.append(("Description", description))
    for fid, value in f.items():
        if not fid.startswith("customfield_") or value is None:
            continue
        text = adf_to_text(value) if isinstance(value, dict) else (value if isinstance(value, str) else "")
        if text.strip():
            texts.append((f"Field: {fid}", text))

    for idx, comment in enumerate(fetch_issue_comments(session, base_url, key), 1):
        body = adf_to_text(comment.get("body"))
        if body:
            internal = comment.get("jsdPublic") is False
            texts.append((f"Comment {idx}" + (" (internal)" if internal else ""), body))

    if scan_attachments:
        for att in f.get("attachment") or []:
            name = att.get("filename", "unknown")
            url = att.get("content")
            if not url or (max_att and (att.get("size") or 0) > max_att):
                print(f"   ⚠️  {key}: skipped attachment '{name}' (no link or size limit exceeded)")
                continue
            resp = api_get(session, url, retries=2)
            if resp is None or resp.status_code != 200:
                print(f"   ⚠️  {key}: could not download '{name}' ({describe(resp)})")
                continue
            for part_name, text in extract_text(name, resp.content):
                if text.strip():
                    texts.append((f"Attachment: {part_name}", text))

    findings = []
    for location, text in texts:
        for hit in scan_text(text, patterns):
            findings.append({**meta, "location": location, **hit})
    return findings, len(texts)


# ─────────────────────────────────────────────
# Text extraction: ADF, attachments
# ─────────────────────────────────────────────
def adf_to_text(node) -> str:
    """Plain text from Atlassian Document Format (or a plain string)."""
    if node is None:
        return ""
    if isinstance(node, str):
        return node
    parts: List[str] = []

    def walk(n):
        if isinstance(n, list):
            for item in n:
                walk(item)
            return
        if not isinstance(n, dict):
            return
        if isinstance(n.get("text"), str):
            parts.append(n["text"])
        if n.get("type") == "hardBreak":
            parts.append("\n")
        for child in n.get("content") or []:
            walk(child)
        if n.get("type") in BLOCK_NODES:
            parts.append("\n")

    walk(node)
    return "".join(parts).strip()


def extract_text(name: str, content: bytes, in_archive: bool = False) -> List[Tuple[str, str]]:
    """Return (name, text) pairs. ZIP archives are expanded one level deep."""
    ext = Path(name).suffix.lstrip(".").lower()
    try:
        if ext == "zip" and not in_archive:
            results: List[Tuple[str, str]] = []
            total = 0
            with zipfile.ZipFile(BytesIO(content)) as zf:
                for info in zf.infolist():
                    if info.is_dir() or info.file_size > ZIP_MEMBER_MAX:
                        continue
                    total += info.file_size
                    if total > ZIP_TOTAL_MAX:
                        print(f"   ⚠️  '{name}': archive exceeds size limit, remaining entries skipped")
                        break
                    results.extend(extract_text(f"{name}/{info.filename}",
                                                zf.read(info), in_archive=True))
            return results
        if ext in TEXT_EXTS:
            return [(name, content.decode("utf-8", errors="ignore"))]
        if ext == "docx" and DOCX_AVAILABLE:
            doc = python_docx.Document(BytesIO(content))
            return [(name, "\n".join(p.text for p in doc.paragraphs))]
        if ext == "pdf" and PDF_AVAILABLE:
            with fitz.open(stream=content, filetype="pdf") as pdf:
                return [(name, "\n".join(page.get_text() for page in pdf))]
        if ext in IMAGE_EXTS and OCR_AVAILABLE:
            # Re-encode as PNG: the content may be WebP or HEIC despite a .jpeg extension
            img = Image.open(BytesIO(content)).convert("RGB")
            buf = BytesIO()
            img.save(buf, format="PNG")
            buf.seek(0)
            return [(name, pytesseract.image_to_string(Image.open(buf)))]
    except Exception as exc:
        print(f"   ⚠️  Could not extract text from '{name}': {exc}")
    return []


# ─────────────────────────────────────────────
# Secret patterns
# ─────────────────────────────────────────────
def load_patterns_file(path: str) -> List[Tuple[str, re.Pattern, int]]:
    """Line format: Name:::Regex:::GroupIndex"""
    out = []
    for lineno, line in enumerate(Path(path).read_text(encoding="utf-8").splitlines(), 1):
        line = line.strip()
        if not line or line.startswith("#") or ":::" not in line:
            continue
        parts = [p.strip() for p in line.split(":::")]
        if len(parts) < 3:
            print(f"⚠️  Line {lineno} in patterns file skipped")
            continue
        name, rx, grp = parts[0], parts[1], parts[2]
        try:
            out.append((name, re.compile(rx, re.MULTILINE | re.IGNORECASE), int(grp)))
        except (re.error, ValueError) as exc:
            print(f"⚠️  Pattern '{name}' (line {lineno}) is invalid: {exc}")
    return out


def load_trufflehog(path: str, include: Optional[List[str]],
                    exclude: Optional[List[str]]) -> List[Tuple[str, re.Pattern, int]]:
    """Load TruffleHog v3 YAML detectors and filter them by keywords."""
    if yaml is None:
        sys.exit("❌ PyYAML is required for TruffleHog detectors: pip install pyyaml")
    rules = yaml.safe_load(Path(path).read_text(encoding="utf-8")) or []
    inc = {k.lower() for k in include} if include else None
    exc_set = {k.lower() for k in exclude} if exclude else None
    out = []
    for rule in rules:
        name = rule.get("name", "unknown")
        kws = {k.lower() for k in rule.get("keywords", []) or []}
        if inc is not None and not (kws & inc):
            continue
        if exc_set is not None and (kws & exc_set):
            continue
        for rx_str in (rule.get("regex") or {}).values():
            if not rx_str:
                continue
            try:
                rx = re.compile(rx_str, re.MULTILINE | re.IGNORECASE)
            except re.error as exc:
                print(f"⚠️  Invalid regex in '{name}': {exc}")
                continue
            out.append((name, rx, 1 if rx.groups else 0))
    return out


def load_patterns(args) -> List[Tuple[str, re.Pattern, int]]:
    if args.trufflehog:
        if not Path(args.trufflehog).exists():
            sys.exit(f"❌ TruffleHog file '{args.trufflehog}' not found")
        include = [k.strip() for k in args.th_keywords.split(",")] if args.th_keywords else None
        exclude = [k.strip() for k in args.th_exclude_keywords.split(",")] if args.th_exclude_keywords else None
        patterns = load_trufflehog(args.trufflehog, include, exclude)
        source = args.trufflehog
    elif Path(args.patterns).exists():
        patterns = load_patterns_file(args.patterns)
        source = args.patterns
    else:
        print(f"⚠️  Patterns file '{args.patterns}' not found, using built-in patterns.")
        patterns = [(n, re.compile(rx, re.MULTILINE | re.IGNORECASE), g)
                    for n, rx, g in BUILTIN_PATTERNS_RAW]
        source = "built-in"
    print(f"✅ Patterns loaded: {len(patterns)} ({source})")
    return patterns


def scan_text(text: str, patterns: List[Tuple[str, re.Pattern, int]]) -> List[Dict]:
    hits = []
    for name, rx, grp in patterns:
        for m in rx.finditer(text):
            try:
                value = m.group(grp) if grp > 0 else m.group(0)
            except IndexError:
                continue
            if not value:
                continue
            start, end = max(0, m.start() - 50), min(len(text), m.end() + 50)
            context = text[start:end].replace("\n", " ").replace("\r", "").strip()
            hits.append({"secret_type": name, "secret_value": value, "context": context})
    return hits


# ─────────────────────────────────────────────
# Ignore list (false positives)
# ─────────────────────────────────────────────
def load_ignore(path: Optional[str]) -> Set[Tuple[str, str, str]]:
    """Line format: REQUEST-KEY:SecretType:SecretValue. '*' as the key matches any issue."""
    entries: Set[Tuple[str, str, str]] = set()
    if not path:
        return entries
    p = Path(path)
    if not p.exists():
        print(f"⚠️  Ignore file '{path}' not found; no exclusions applied")
        return entries
    for lineno, line in enumerate(p.read_text(encoding="utf-8").splitlines(), 1):
        line = line.strip()
        if not line or line.startswith("#"):
            continue
        parts = [x.strip() for x in line.split(":", 2)]
        if len(parts) != 3:
            print(f"⚠️  Line {lineno} is malformed (expected KEY:Type:Value)")
            continue
        entries.add((parts[0], parts[1], parts[2]))
    print(f"✅ Ignore entries loaded: {len(entries)}")
    return entries


def is_ignored(f: Dict, ignore: Set[Tuple[str, str, str]]) -> bool:
    if not ignore:
        return False
    return ((f["issue_key"], f["secret_type"], f["secret_value"]) in ignore
            or ("*", f["secret_type"], f["secret_value"]) in ignore)


# ─────────────────────────────────────────────
# XLSX report
# ─────────────────────────────────────────────
REPORT_HEADERS = [
    "Service Desk", "Request Key", "Request URL", "Summary", "Reporter",
    "Reporter Email", "Created", "Status", "Location", "Secret Type",
    "Secret Value", "Context",
]
REPORT_WIDTHS = [14, 14, 45, 40, 22, 28, 22, 16, 20, 30, 50, 60]
WRAP_COLUMNS = {4, 11, 12}


def write_xlsx(findings: List[Dict], path: str) -> str:
    wb = Workbook()
    ws = wb.active
    ws.title = "Found Secrets"

    thin = Side(style="thin")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    head_fill = PatternFill(start_color="DC143C", end_color="DC143C", fill_type="solid")

    for col, header in enumerate(REPORT_HEADERS, 1):
        cell = ws.cell(row=1, column=col, value=header)
        cell.fill = head_fill
        cell.font = Font(bold=True, color="FFFFFF")
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border

    for row_num, f in enumerate(findings, 2):
        values = [
            f.get("desk", ""), f["issue_key"], f["issue_url"], f["summary"],
            f["author"], f["author_email"], f["created"], f["status"],
            f["location"], f["secret_type"], f["secret_value"], f["context"],
        ]
        for col, value in enumerate(values, 1):
            cell = ws.cell(row=row_num, column=col, value=value)
            # Text starting with '=' must not become a formula
            if isinstance(value, str) and value.startswith("="):
                cell.data_type = "s"
            cell.border = border
            cell.alignment = Alignment(wrap_text=col in WRAP_COLUMNS, vertical="top")
        ws.cell(row=row_num, column=3).hyperlink = f["issue_url"]
        ws.cell(row=row_num, column=3).font = Font(color="0563C1", underline="single")
        ws.cell(row=row_num, column=11).font = Font(color="DC143C", bold=True)

    for col, width in enumerate(REPORT_WIDTHS, 1):
        ws.column_dimensions[ws.cell(row=1, column=col).column_letter].width = width
    ws.freeze_panes = "A2"

    stats = wb.create_sheet("Statistics")
    stats["A1"] = "Secret Scanning Statistics (Jira Service Management)"
    stats["A1"].font = Font(bold=True, size=14)
    summary_rows = [
        ("Total secrets found:", len(findings)),
        ("Affected requests:", len({f["issue_key"] for f in findings})),
        ("Affected service desks:", len({f.get("desk", "") for f in findings})),
        ("Unique secret types:", len({f["secret_type"] for f in findings})),
    ]
    for idx, (label, value) in enumerate(summary_rows, 3):
        stats.cell(row=idx, column=1, value=label).font = Font(bold=True)
        stats.cell(row=idx, column=2, value=value)

    start = len(summary_rows) + 5
    stats.cell(row=start, column=1, value="Secrets by type:").font = Font(bold=True, size=12)
    counts: Dict[str, int] = {}
    for f in findings:
        counts[f["secret_type"]] = counts.get(f["secret_type"], 0) + 1
    for idx, (name, count) in enumerate(sorted(counts.items(), key=lambda x: -x[1]), start + 1):
        stats.cell(row=idx, column=1, value=name)
        stats.cell(row=idx, column=2, value=count)
    stats.column_dimensions["A"].width = 35
    stats.column_dimensions["B"].width = 15

    wb.save(path)
    return path


# ─────────────────────────────────────────────
# Email via AWS SES
# ─────────────────────────────────────────────
def build_message(sender: str, recipients: List[str], subject: str, body: str,
                  attachment: Optional[Tuple[str, str]] = None):
    msg = MIMEMultipart()
    msg["From"] = sender
    msg["To"] = ", ".join(recipients)
    msg["Subject"] = Header(subject, "utf-8")
    msg.attach(MIMEText(body, "plain", "utf-8"))
    if attachment:
        path, name = attachment
        part = MIMEBase("application", "octet-stream")
        part.set_payload(Path(path).read_bytes())
        encoders.encode_base64(part)
        part.add_header("Content-Disposition", "attachment", filename=name)
        msg.attach(part)
    return msg


def send_summary(ses, sender: str, recipient_raw: str, findings: List[Dict],
                 report_path: Optional[str], stats: Dict) -> None:
    recipients = [r.strip() for r in recipient_raw.split(",") if r.strip()]
    if not recipients:
        print("❌ No valid recipient addresses")
        return
    n = len(findings)
    subject = (f"CRITICAL: Jira Service Desk scan - {n} secret{'s' if n != 1 else ''} found"
               if n else "INFO: Jira Service Desk scan - no secrets found")
    body = (
        f"Jira Service Desk secrets scan - {datetime.now():%d.%m.%Y %H:%M}\n\n"
        f"Requests scanned: {stats['requests']}\n"
        f"Secrets found: {n}\n"
        f"Affected requests: {len({f['issue_key'] for f in findings})}\n"
        f"Request errors: {stats['errors']}\n\n"
    )
    body += ("ACTION REQUIRED:\n1. Review the attached report immediately\n"
             "2. Rotate/revoke exposed credentials\n"
             "3. Remove secrets from requests and comments\n"
             if n else "No secrets detected in scanned requests.\n")
    attachment = (report_path, "jsm_secrets.xlsx") if report_path and n else None
    msg = build_message(sender, recipients, subject, body, attachment)
    try:
        resp = ses.send_raw_email(Source=sender, Destinations=recipients,
                                  RawMessage={"Data": msg.as_string()})
        print(f"✅ Email sent ({resp['MessageId']}) → {', '.join(recipients)}")
    except Exception as exc:
        print(f"❌ Failed to send email: {exc}")


def notify_authors(ses, sender: str, findings: List[Dict], allowed_domains: List[str]) -> None:
    by_author: Dict[str, List[Dict]] = {}
    for f in findings:
        addr = f.get("author_email", "")
        if addr and addr != "N/A":
            by_author.setdefault(addr, []).append(f)
    no_email = len({f["author"] for f in findings
                    if not f.get("author_email") or f["author_email"] == "N/A"})

    sent = failed = skipped_domain = 0
    print(f"\n📨 Personal notifications: {len(by_author)} author(s)")
    with tempfile.TemporaryDirectory() as tmp:
        for addr, items in by_author.items():
            domain = addr.split("@")[-1].lower()
            if allowed_domains and domain not in allowed_domains:
                skipped_domain += 1
                print(f"   ⏭️  Skipped (domain not allowed): {addr}")
                continue

            path = Path(tmp) / (re.sub(r"[^A-Za-z0-9]+", "_", addr) + ".xlsx")
            write_xlsx(items, str(path))
            n = len(items)
            keys = sorted({f["issue_key"] for f in items})
            keys_str = ", ".join(keys[:10]) + (f" and {len(keys) - 10} more" if len(keys) > 10 else "")
            name = items[0].get("author") or ""
            greeting = f"Hi {name}," if name and name.lower() != "unknown" else "Hi,"
            subject = (f"⚠️ Security Alert: {n} exposed secret{'s' if n != 1 else ''} "
                       f"in your Jira Service Desk request{'s' if len(keys) != 1 else ''}")
            body = (
                f"{greeting}\n\n"
                f"Our automated scanner found {n} exposed secret{'s' if n != 1 else ''} "
                f"in request{'s' if len(keys) != 1 else ''} you created or commented on:\n\n"
                f"  {keys_str}\n\n"
                "Please take the following actions immediately:\n"
                "  1. Revoke / rotate the exposed credentials\n"
                "  2. Review the attached report for details\n"
                "  3. Never store secrets in requests - use a secrets manager "
                "(Vault, AWS Secrets Manager, etc.)\n\n"
                "If you believe this is a false positive, contact the security team.\n\n"
                "---\nThis is an automated message from the Jira Service Desk Secrets Scanner."
            )
            try:
                msg = build_message(sender, [addr], subject, body,
                                    (str(path), "your_jsm_secrets.xlsx"))
                ses.send_raw_email(Source=sender, Destinations=[addr],
                                   RawMessage={"Data": msg.as_string()})
                sent += 1
                print(f"   ✅ {addr} ({n} finding{'s' if n != 1 else ''})")
            except Exception as exc:
                failed += 1
                print(f"   ❌ {addr}: {exc}")

    print(f"   Sent: {sent}, failed: {failed}, "
          f"skipped by domain: {skipped_domain}, no email: {no_email}")


# ─────────────────────────────────────────────
# CLI
# ─────────────────────────────────────────────
def parse_args():
    p = argparse.ArgumentParser(
        description="Scan Jira Service Management (ServiceDesk) requests for exposed secrets.",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  # Scan every visible service desk (all issues via JQL), open and closed
  python jsm_scanner.py --env --scan-secrets

  # One service desk, open issues only
  python jsm_scanner.py --env --scan-secrets --desks DOITIT --statuses open

  # With attachments and TruffleHog detectors, XLSX + JSON
  python jsm_scanner.py --env --scan-secrets --scan-attachments -tp detectors.yaml --json -o report

  # Notify authors (company domain only) and send the summary to the SOC
  python jsm_scanner.py --env --scan-secrets --email-sender sec@company.com \\
      --email-recipient soc@company.com --notify-authors --notify-domain company.com
""",
    )
    p.add_argument("-e", "--email", help="Atlassian account email (or JIRA_EMAIL in .env)")
    p.add_argument("-t", "--token", help="Atlassian API token (or JIRA_TOKEN in .env)")
    p.add_argument("-u", "--url", help="Jira base URL, e.g. https://your-company.atlassian.net (or JIRA_URL in .env)")
    p.add_argument("--env", action="store_true", help="Load credentials from the .env file")
    p.add_argument("--env-file", default=".env", help="Path to the .env file (default: .env)")
    p.add_argument("--scan-secrets", action="store_true", help="Run the scan")

    p.add_argument("--desks", help="Comma-separated service desk project keys or IDs (default: all visible)")
    p.add_argument("--statuses", default="open,closed", help="open, closed, or open,closed (default)")
    p.add_argument("--source", choices=["jql", "jsm"], default="jql",
                   help="jql: all issues of each project, based on project permissions (full coverage, default); "
                        "jsm: only what the JSM API returns (may be incomplete)")
    p.add_argument("--ownership", default=DEFAULT_OWNERSHIP,
                   help=f"requestOwnership for --source jsm (default: {DEFAULT_OWNERSHIP})")
    p.add_argument("--max-requests", type=int, default=0,
                   help="Limit requests per service desk for --source jsm (0 = no limit)")
    p.add_argument("--workers", type=int, default=5, help="Number of parallel threads (default: 5)")

    p.add_argument("--scan-attachments", action="store_true", help="Scan attachments")
    p.add_argument("--max-attachment-size", default=None, help="Skip attachments larger than this, e.g. 2mb, 500kb")

    p.add_argument("--patterns", default=DEFAULT_PATTERNS_FILE,
                   help="Pattern file in Name:::Regex:::GroupIndex format (default: secret_patterns.txt)")
    p.add_argument("-tp", "--trufflehog", default=None, help="TruffleHog v3 YAML detectors file")
    p.add_argument("-tk", "--th-keywords", default=None, help="Include only detectors with these keywords (comma-separated)")
    p.add_argument("-tek", "--th-exclude-keywords", default=None, help="Exclude detectors with these keywords (comma-separated)")
    p.add_argument("--ignore-file", default=None, help="Ignore list in KEY:Type:Value format")
    p.add_argument("-nd", "--no-duplicates", action="store_true",
                   help="Remove duplicates (same request and secret value)")

    p.add_argument("-o", "--output", default=None, help="Base name for report files, without extension")
    p.add_argument("--json", action="store_true", help="Also write a JSON report")
    p.add_argument("-q", "--quiet", action="store_true", help="Less console output")

    p.add_argument("--email-sender", help="Sender address (must be verified in SES)")
    p.add_argument("--email-recipient", help="Comma-separated recipients for the summary email")
    p.add_argument("--aws-region", default="eu-central-1", help="AWS region for SES (default: eu-central-1)")
    p.add_argument("--notify-authors", action="store_true",
                   help="Email each request author their own findings")
    p.add_argument("--notify-domain", default=None,
                   help="Only notify authors in these domains (comma-separated, e.g. company.com)")
    return p.parse_args()


def load_env(path: str) -> Dict[str, str]:
    values: Dict[str, str] = {}
    p = Path(path)
    if not p.exists():
        return values
    for line in p.read_text(encoding="utf-8").splitlines():
        line = line.strip()
        if line and not line.startswith("#") and "=" in line:
            k, v = line.split("=", 1)
            values[k.strip()] = v.strip().strip('"').strip("'")
    return values


def parse_size(size_str: Optional[str]) -> Optional[int]:
    if not size_str:
        return None
    m = re.match(r"(\d+)(kb|mb|gb)?", size_str.lower().strip())
    if not m:
        return None
    mult = {"kb": 1024, "mb": 1024 ** 2, "gb": 1024 ** 3, None: 1}[m.group(2)]
    return int(m.group(1)) * mult


def resolve_status_filter(statuses: str) -> str:
    wanted = {s.strip().lower() for s in statuses.split(",") if s.strip()}
    if wanted == {"open", "closed"}:
        return "ALL_REQUESTS"
    if wanted == {"open"}:
        return "OPEN_REQUESTS"
    if wanted == {"closed"}:
        return "CLOSED_REQUESTS"
    sys.exit("❌ --statuses must be open, closed, or open,closed")


def main():
    args = parse_args()
    env = load_env(args.env_file) if args.env else {}

    email = args.email or env.get("JIRA_EMAIL") or input("Atlassian email: ").strip()
    token = args.token or env.get("JIRA_TOKEN") or input("API token: ").strip()
    base_url = (args.url or env.get("JIRA_URL") or input("Jira URL: ").strip()).rstrip("/")
    if not (email and token and base_url):
        sys.exit("❌ Email, token and URL are required.")

    if not args.scan_secrets:
        print("ℹ️  Add --scan-secrets to run the scan.")
        return

    session = make_session(email, token)
    print("🔄 Fetching service desks…")
    desks = fetch_service_desks(session, base_url)
    if args.desks:
        wanted = {x.strip().lower() for x in args.desks.split(",") if x.strip()}
        desks = [d for d in desks
                 if str(d.get("projectKey", "")).lower() in wanted or str(d.get("id")) in wanted]
    print(f"✅ Service desks to scan: {len(desks)}")
    if not desks:
        sys.exit("❌ No service desks to scan (check --desks).")

    status_filter = resolve_status_filter(args.statuses)
    status_clause = {
        "ALL_REQUESTS": "",
        "OPEN_REQUESTS": "statusCategory != Done",
        "CLOSED_REQUESTS": "statusCategory = Done",
    }[status_filter]
    patterns = load_patterns(args)
    ignore = load_ignore(args.ignore_file)
    max_att = parse_size(args.max_attachment_size)

    all_findings: List[Dict] = []
    stats = {"requests": 0, "errors": 0}

    print("\n🔐 Starting scan…")
    for desk in desks:
        if _interrupted:
            break
        desk_key = desk.get("projectKey") or str(desk.get("id"))
        print(f"\n📊 Service desk: {desk_key} — {desk.get('projectName', '')}")

        if args.source == "jql":
            jql = f"project = \"{desk_key}\""
            if status_clause:
                jql += f" AND {status_clause}"
            issues = search_issues(session, base_url, jql)
            print(f"   Issues found via JQL: {len(issues)}")
            targets = {i["key"]: (scan_issue, (session, base_url, i, patterns,
                                               args.scan_attachments, max_att))
                       for i in issues}
        else:
            keys = list_request_keys(session, base_url, str(desk["id"]),
                                     status_filter, args.ownership, args.max_requests)
            print(f"   Requests found via JSM: {len(keys)}")
            targets = {k: (scan_request, (session, base_url, k, patterns,
                                          args.scan_attachments, max_att))
                       for k in keys}

        stats["requests"] += len(targets)
        if not targets:
            continue

        desk_findings: List[Dict] = []
        done = 0
        with ThreadPoolExecutor(max_workers=args.workers) as executor:
            futures = {executor.submit(fn, *fargs): key
                       for key, (fn, fargs) in targets.items()}
            for future in as_completed(futures):
                if _interrupted:
                    executor.shutdown(wait=False, cancel_futures=True)
                    break
                done += 1
                key = futures[future]
                try:
                    hits, _ = future.result()
                except Exception as exc:
                    stats["errors"] += 1
                    print(f"   ⚠️  {key}: {exc}")
                    continue
                for h in hits:
                    h["desk"] = desk_key
                desk_findings.extend(hits)
                if not args.quiet and done % 100 == 0:
                    print(f"   … checked {done}/{len(targets)}")

        all_findings.extend(desk_findings)
        if desk_findings:
            print(f"   ⚠️  Secrets found: {len(desk_findings)}")

    before = len(all_findings)
    all_findings = [f for f in all_findings if not is_ignored(f, ignore)]
    if before != len(all_findings):
        print(f"\n🚫 Excluded by ignore file: {before - len(all_findings)}")

    if args.no_duplicates:
        seen = set()
        unique = []
        for f in all_findings:
            key = (f["issue_key"], f["secret_value"])
            if key not in seen:
                seen.add(key)
                unique.append(f)
        all_findings = unique

    interrupted_note = " (SCAN INTERRUPTED, partial result)" if _interrupted else ""
    print(f"\n📊 Total findings: {len(all_findings)}{interrupted_note}")
    print(f"   Requests checked: {stats['requests']}, errors: {stats['errors']}")

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    base_name = (re.sub(r"\.(xlsx|json)$", "", args.output, flags=re.IGNORECASE)
                 if args.output else f"jsm_secrets_{timestamp}")

    report_path = None
    if all_findings:
        report_path = write_xlsx(all_findings, base_name + ".xlsx")
        print(f"✅ XLSX report: {report_path}")

    if args.json:
        json_path = base_name + ".json"
        with open(json_path, "w", encoding="utf-8") as fh:
            json.dump({
                "generated_at": datetime.now().isoformat(),
                "scan_stats": {**stats, "interrupted": _interrupted},
                "total_findings": len(all_findings),
                "findings": all_findings,
            }, fh, indent=2, ensure_ascii=False, default=str)
        print(f"✅ JSON report: {json_path}")

    if not all_findings:
        print("✅ No secrets found.")

    needs_ses = bool(args.email_sender and (args.email_recipient or args.notify_authors))
    if needs_ses and not AWS_SES_AVAILABLE:
        print("❌ boto3 is not installed: pip install boto3. Emails were not sent.")
    elif needs_ses:
        ses = boto3.client("ses", region_name=args.aws_region)
        if args.email_recipient:
            send_summary(ses, args.email_sender, args.email_recipient,
                         all_findings, report_path, stats)
        if args.notify_authors:
            if not all_findings:
                print("ℹ️  --notify-authors: no findings, nobody to notify")
            else:
                allowed = ([d.strip().lstrip("@").lower() for d in args.notify_domain.split(",") if d.strip()]
                           if args.notify_domain else [])
                if not allowed:
                    print("⚠️  No domain filter set — emails will go to all authors")
                notify_authors(ses, args.email_sender, all_findings, allowed)


if __name__ == "__main__":
    main()
