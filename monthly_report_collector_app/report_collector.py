from __future__ import annotations

import csv
import hashlib
import logging
import re
import shutil
import tempfile
import time
import zipfile
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Callable, Iterable
from urllib.parse import unquote, urljoin, urlparse, urlunparse

import pandas as pd
import requests
from bs4 import BeautifulSoup
from openpyxl.styles import Font
from pypdf import PdfReader, PdfWriter


USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
    "AppleWebKit/537.36 (KHTML, like Gecko) "
    "Chrome/125.0 Safari/537.36"
)
REQUEST_HEADERS = {"User-Agent": USER_AGENT, "Accept": "text/html,application/pdf,*/*"}
DEFAULT_INCLUDE_KEYWORDS = (
    "monthly report, statistics, production, despatch, dispatch, import, export, "
    "monthly statistics, review, publication, archive, at a glance"
)
DEFAULT_EXCLUDE_KEYWORDS = (
    "tender, recruitment, notice, circular, advertisement, vacancy, auction, "
    "corrigendum, expression of interest, eoi, notification, transfer, appointment"
)

MONTHS = {
    "jan": ("01", "January"),
    "january": ("01", "January"),
    "feb": ("02", "February"),
    "february": ("02", "February"),
    "mar": ("03", "March"),
    "march": ("03", "March"),
    "apr": ("04", "April"),
    "april": ("04", "April"),
    "may": ("05", "May"),
    "jun": ("06", "June"),
    "june": ("06", "June"),
    "jul": ("07", "July"),
    "july": ("07", "July"),
    "aug": ("08", "August"),
    "august": ("08", "August"),
    "sep": ("09", "September"),
    "sept": ("09", "September"),
    "september": ("09", "September"),
    "oct": ("10", "October"),
    "october": ("10", "October"),
    "nov": ("11", "November"),
    "november": ("11", "November"),
    "dec": ("12", "December"),
    "december": ("12", "December"),
}

INDEX_COLUMNS = [
    "Serial Number",
    "Commodity",
    "Source",
    "Source Website Number",
    "Source Website URL",
    "Source Page URL",
    "PDF Download URL",
    "Original Link Text",
    "Nearby Text",
    "Original File Name",
    "Cleaned File Name",
    "Report Year",
    "Report Month",
    "Report Month Name",
    "Report Period",
    "Local File Path",
    "File Size MB",
    "Number of Pages",
    "SHA256 Hash",
    "Download Status",
    "Duplicate Status",
    "Selected For Download",
    "Ignore Reason",
    "Error Message",
    "Date Downloaded",
    "Notes",
]


@dataclass
class CollectorOptions:
    commodity: str
    source: str
    from_year: int
    to_year: int
    combine_pdfs: bool = True
    create_excel: bool = True
    create_csv: bool = True
    create_zip: bool = True
    browser_fallback: bool = False
    include_unknown_dates: bool = False
    follow_pagination: bool = True
    skip_duplicates: bool = True
    validate_pdfs: bool = True
    include_keywords: str = DEFAULT_INCLUDE_KEYWORDS
    exclude_keywords: str = DEFAULT_EXCLUDE_KEYWORDS
    max_pages_per_website: int = 50
    delay_seconds: float = 1.0


@dataclass
class ProgressState:
    current_website: str = ""
    current_file: str = ""
    pages_visited: int = 0
    pdf_links_discovered: int = 0
    reports_downloaded: int = 0
    duplicates_skipped: int = 0
    failed_downloads: int = 0
    message: str = ""


@dataclass
class CollectorResult:
    run_dir: Path
    folders: dict[str, Path]
    index_path: Path | None = None
    csv_path: Path | None = None
    raw_links_path: Path | None = None
    combined_pdf_path: Path | None = None
    zip_path: Path | None = None
    log_path: Path | None = None
    summary: dict[str, object] = field(default_factory=dict)
    records: list[dict[str, object]] = field(default_factory=list)


def sanitize_text(value: object) -> str:
    return re.sub(r"\s+", " ", str(value or "")).strip()


def sanitize_filename(value: object, max_length: int = 150) -> str:
    text = sanitize_text(value)
    text = re.sub(r'[\\/:*?"<>|]+', " ", text)
    text = re.sub(r"[\u0000-\u001f]+", " ", text)
    text = re.sub(r"\s+", "_", text)
    text = re.sub(r"_+", "_", text).strip("._ ")
    return (text[:max_length].rstrip("._ ") or "file")


def split_keywords(value: str) -> list[str]:
    return [sanitize_text(item).lower() for item in re.split(r"[,;\n]+", value or "") if sanitize_text(item)]


def parse_urls_from_text(text: str) -> tuple[list[str], list[str]]:
    urls: list[str] = []
    invalid: list[str] = []
    seen: set[str] = set()
    for line in (text or "").splitlines():
        candidate = sanitize_text(line)
        if not candidate:
            continue
        if validate_url(candidate):
            normalized = normalize_url(candidate)
            if normalized not in seen:
                urls.append(normalized)
                seen.add(normalized)
        else:
            invalid.append(candidate)
    return urls, invalid


def validate_url(url: str) -> bool:
    parsed = urlparse(url)
    return parsed.scheme in {"http", "https"} and bool(parsed.netloc)


def create_run_folders(base_dir: Path | None = None, commodity: str = "Reports") -> tuple[Path, dict[str, Path]]:
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    root = Path(base_dir or tempfile.gettempdir()) / "monthly_report_collector_output" / f"run_{timestamp}"
    folders = {
        "root": root,
        "pdfs": root / "pdfs",
        "combined": root / "combined",
        "combined_by_source": root / "combined" / f"{sanitize_filename(commodity)}_Combined_By_Source",
        "index": root / "index",
        "raw_links": root / "raw_links",
        "logs": root / "logs",
        "zip": root / "zip",
        "failed": root / "failed",
    }
    for folder in folders.values():
        folder.mkdir(parents=True, exist_ok=True)
    return root, folders


def setup_logger(log_path: Path) -> logging.Logger:
    logger = logging.getLogger(f"monthly_report_collector_{log_path.parent.parent.name}")
    logger.setLevel(logging.INFO)
    logger.handlers.clear()
    handler = logging.FileHandler(log_path, encoding="utf-8")
    handler.setFormatter(logging.Formatter("%(asctime)s | %(levelname)s | %(message)s"))
    logger.addHandler(handler)
    return logger


def normalize_url(url: str, base_url: str | None = None) -> str:
    joined = urljoin(base_url, url) if base_url else url
    parsed = urlparse(joined)
    parsed = parsed._replace(fragment="")
    return urlunparse(parsed)


def fetch_page(url: str, timeout: int = 25) -> tuple[str, str]:
    response = requests.get(url, headers=REQUEST_HEADERS, timeout=timeout)
    response.raise_for_status()
    content_type = response.headers.get("content-type", "")
    return response.text, content_type


def fetch_page_with_browser_optional(url: str) -> str | None:
    try:
        from playwright.sync_api import sync_playwright
    except Exception:
        return None
    try:
        with sync_playwright() as playwright:
            browser = playwright.chromium.launch(headless=True)
            page = browser.new_page(user_agent=USER_AGENT)
            page.goto(url, wait_until="networkidle", timeout=30000)
            html = page.content()
            browser.close()
            return html
    except Exception:
        return None


def extract_nearby_text(tag) -> str:
    parent = tag.find_parent(["tr", "li", "article", "section", "div"]) if tag else None
    return sanitize_text(parent.get_text(" ", strip=True) if parent else tag.get_text(" ", strip=True))


def discover_pdf_links(html: str, page_url: str) -> list[dict[str, str]]:
    soup = BeautifulSoup(html or "", "html.parser")
    discovered: list[dict[str, str]] = []
    for link in soup.find_all("a", href=True):
        href = link.get("href", "")
        normalized = normalize_url(href, page_url)
        text = sanitize_text(link.get_text(" ", strip=True))
        nearby = extract_nearby_text(link)
        combined = f"{href} {text} {nearby}".lower()
        if ".pdf" in combined or normalized.lower().split("?")[0].endswith(".pdf"):
            discovered.append(
                {
                    "source_page_url": page_url,
                    "link_text": text,
                    "pdf_url": normalized,
                    "nearby_text": nearby,
                    "discovery_method": "anchor_pdf",
                }
            )
    return dedupe_dicts(discovered, "pdf_url")


def discover_pagination_links(html: str, page_url: str, source_url: str) -> list[str]:
    source_host = urlparse(source_url).netloc.lower()
    keywords = (
        "next",
        "older",
        "previous",
        "archive",
        "publication",
        "reports",
        "monthly",
        "statistics",
    )
    links: list[str] = []
    soup = BeautifulSoup(html or "", "html.parser")
    for tag in soup.find_all("a", href=True):
        href = normalize_url(tag["href"], page_url)
        parsed = urlparse(href)
        if parsed.scheme not in {"http", "https"} or parsed.netloc.lower() != source_host:
            continue
        text = sanitize_text(tag.get_text(" ", strip=True)).lower()
        joined = f"{href.lower()} {text}"
        if any(keyword in joined for keyword in keywords) or re.search(r"[?&]page=\d+", joined):
            links.append(href)
    return list(dict.fromkeys(links))


def dedupe_dicts(items: Iterable[dict[str, str]], key: str) -> list[dict[str, str]]:
    seen: set[str] = set()
    output: list[dict[str, str]] = []
    for item in items:
        value = item.get(key, "")
        if value and value not in seen:
            output.append(item)
            seen.add(value)
    return output


def is_relevant_pdf(item: dict[str, str], options: CollectorOptions) -> tuple[bool, str]:
    haystack = " ".join(
        [
            item.get("pdf_url", ""),
            item.get("link_text", ""),
            item.get("nearby_text", ""),
            options.commodity,
        ]
    ).lower()
    for keyword in split_keywords(options.exclude_keywords):
        if keyword in haystack:
            return False, f"excluded keyword: {keyword}"
    includes = split_keywords(options.include_keywords)
    if includes and any(keyword in haystack for keyword in includes):
        return True, "matched include keyword"
    if options.commodity and options.commodity.lower() in haystack:
        return True, "matched commodity"
    if ".pdf" in haystack:
        return True, "pdf link on selected page"
    return False, "no report keyword match"


def month_name_to_number(month: str) -> tuple[str, str]:
    return MONTHS.get(month.lower()[:3], ("UnknownMonth", "UnknownMonth"))


def extract_month_year(*parts: str) -> tuple[str, str, str]:
    text = " ".join(unquote(part or "") for part in parts)
    text = re.sub(r"[_/]+", " ", text)
    lower = text.lower()
    year = "UnknownYear"
    month_num = "UnknownMonth"
    month_name = "UnknownMonth"

    month_pattern = "|".join(sorted(MONTHS.keys(), key=len, reverse=True))
    month_year = re.search(rf"\b({month_pattern})[\s,\-]+((?:19|20)\d{{2}})\b", lower)
    year_month = re.search(rf"\b((?:19|20)\d{{2}})[\s,\-]+({month_pattern})\b", lower)
    numeric = re.search(r"\b((?:19|20)\d{2})[\-_\.]?(0[1-9]|1[0-2])\b", lower)
    numeric_reverse = re.search(r"\b(0[1-9]|1[0-2])[\-_\.]((?:19|20)\d{2})\b", lower)

    if month_year:
        month_num, month_name = MONTHS[month_year.group(1)]
        year = month_year.group(2)
    elif year_month:
        year = year_month.group(1)
        month_num, month_name = MONTHS[year_month.group(2)]
    elif numeric:
        year, month_num = numeric.group(1), numeric.group(2)
        month_name = next((name for number, name in MONTHS.values() if number == month_num), "UnknownMonth")
    elif numeric_reverse:
        month_num, year = numeric_reverse.group(1), numeric_reverse.group(2)
        month_name = next((name for number, name in MONTHS.values() if number == month_num), "UnknownMonth")
    else:
        year_match = re.search(r"\b((?:19|20)\d{2})\b", lower)
        if year_match:
            year = year_match.group(1)
        for key, (number, name) in MONTHS.items():
            if re.search(rf"\b{re.escape(key)}\b", lower):
                month_num, month_name = number, name
                break

    return year, month_num, month_name


def clean_report_filename(item: dict[str, str], options: CollectorOptions, existing: set[str]) -> str:
    original = Path(urlparse(item["pdf_url"]).path).name or "report.pdf"
    stem = Path(original).stem
    year, month, _ = extract_month_year(item.get("link_text", ""), item.get("nearby_text", ""), original, item["pdf_url"])
    source = sanitize_filename(options.source or "Unknown_Source", 50)
    commodity = sanitize_filename(options.commodity or "Commodity", 50)
    if year != "UnknownYear" and month != "UnknownMonth":
        base = f"{year}-{month}_{commodity}_Report_{source}.pdf"
    elif year != "UnknownYear":
        base = f"{year}-UnknownMonth_{commodity}_Report_{source}_{stem}.pdf"
    else:
        base = f"UnknownYear_UnknownMonth_{commodity}_Report_{source}_{stem}.pdf"
    filename = sanitize_filename(Path(base).stem, 160) + ".pdf"
    candidate = filename
    counter = 1
    while candidate.lower() in existing:
        candidate = f"{Path(filename).stem}_{counter:02d}.pdf"
        counter += 1
    existing.add(candidate.lower())
    return candidate


def download_pdf(url: str, destination: Path, delay_seconds: float = 1.0, retries: int = 3) -> tuple[bool, str]:
    if delay_seconds:
        time.sleep(delay_seconds)
    last_error = ""
    for attempt in range(1, retries + 1):
        try:
            with requests.get(url, headers=REQUEST_HEADERS, timeout=40, stream=True) as response:
                response.raise_for_status()
                content_type = response.headers.get("content-type", "").lower()
                if "pdf" not in content_type and not urlparse(url).path.lower().endswith(".pdf"):
                    return False, f"non-pdf content type: {content_type or 'unknown'}"
                with destination.open("wb") as handle:
                    for chunk in response.iter_content(chunk_size=1024 * 128):
                        if chunk:
                            handle.write(chunk)
            return True, ""
        except Exception as exc:
            last_error = f"attempt {attempt}: {exc}"
            time.sleep(min(attempt * 2, 5))
    return False, last_error


def validate_pdf(path: Path) -> tuple[bool, int, str]:
    try:
        if not path.exists() or path.stat().st_size <= 0:
            return False, 0, "file is empty or missing"
        with path.open("rb") as handle:
            if handle.read(5) != b"%PDF-":
                return False, 0, "missing PDF signature"
        reader = PdfReader(str(path))
        return True, len(reader.pages), ""
    except Exception as exc:
        return False, 0, str(exc)


def calculate_sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def build_index_dataframe(records: list[dict[str, object]]) -> pd.DataFrame:
    rows = []
    for index, record in enumerate(records, start=1):
        row = {column: record.get(column, "") for column in INDEX_COLUMNS}
        row["Serial Number"] = index
        rows.append(row)
    return pd.DataFrame(rows, columns=INDEX_COLUMNS)


def write_csv_index(df: pd.DataFrame, path: Path) -> Path:
    df.to_csv(path, index=False, encoding="utf-8-sig")
    return path


def write_excel_index(df: pd.DataFrame, summary: dict[str, object], path: Path) -> Path:
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Report_Index")
        pd.DataFrame([{"Metric": key, "Value": value} for key, value in summary.items()]).to_excel(
            writer, index=False, sheet_name="Summary"
        )
        worksheet = writer.sheets["Report_Index"]
        worksheet.freeze_panes = "A2"
        worksheet.auto_filter.ref = worksheet.dimensions
        for cell in worksheet[1]:
            cell.font = Font(bold=True)
        for column in worksheet.columns:
            max_length = min(max(len(str(cell.value or "")) for cell in column) + 2, 60)
            worksheet.column_dimensions[column[0].column_letter].width = max_length
    return path


def combine_pdfs(records: list[dict[str, object]], output_path: Path, logger: logging.Logger) -> Path | None:
    valid = [record for record in records if record.get("Download Status") == "downloaded" and record.get("Local File Path")]
    if not valid:
        return None

    def sort_key(record: dict[str, object]) -> tuple[int, int, str]:
        year = int(record["Report Year"]) if str(record.get("Report Year", "")).isdigit() else 9999
        month = int(record["Report Month"]) if str(record.get("Report Month", "")).isdigit() else 99
        return year, month, str(record.get("Source", ""))

    writer = PdfWriter()
    added = 0
    for record in sorted(valid, key=sort_key):
        try:
            reader = PdfReader(str(record["Local File Path"]))
            for page in reader.pages:
                writer.add_page(page)
            added += 1
        except Exception as exc:
            logger.warning("Could not merge %s: %s", record.get("Local File Path"), exc)
    if added == 0:
        return None
    with output_path.open("wb") as handle:
        writer.write(handle)
    return output_path


def create_zip_file(source_root: Path, zip_path: Path) -> Path:
    with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as archive:
        for path in source_root.rglob("*"):
            if path.is_file() and path != zip_path:
                archive.write(path, path.relative_to(source_root))
    return zip_path


def create_readme_for_run(path: Path, options: CollectorOptions, summary: dict[str, object]) -> Path:
    content = [
        "# Monthly Commodity Report Collector Run",
        "",
        f"Commodity: {options.commodity}",
        f"Source: {options.source}",
        f"Year range: {options.from_year} to {options.to_year}",
        f"Run date: {datetime.now().isoformat(timespec='seconds')}",
        "",
        "## Summary",
    ]
    content.extend(f"- {key}: {value}" for key, value in summary.items())
    path.write_text("\n".join(content), encoding="utf-8")
    return path


def raw_link_row(source_url: str, item: dict[str, str], selected: bool, reason: str) -> dict[str, str]:
    return {
        "Source website URL": source_url,
        "Page where link was found": item.get("source_page_url", ""),
        "Link text": item.get("link_text", ""),
        "PDF URL": item.get("pdf_url", ""),
        "Nearby text": item.get("nearby_text", ""),
        "Discovery method": item.get("discovery_method", ""),
        "Selected for download": "Yes" if selected else "No",
        "Reason selected or ignored": reason,
    }


def process_single_website(
    source_url: str,
    website_number: int,
    options: CollectorOptions,
    folders: dict[str, Path],
    logger: logging.Logger,
    progress_callback: Callable[[ProgressState], None] | None,
    global_seen_urls: set[str],
    global_seen_hashes: set[str],
    global_seen_names: set[str],
) -> tuple[list[dict[str, object]], list[dict[str, str]], ProgressState]:
    state = ProgressState(current_website=source_url, message="Starting website")
    records: list[dict[str, object]] = []
    raw_links: list[dict[str, str]] = []
    queue = [source_url]
    visited: set[str] = set()
    site_folder = folders["pdfs"] / f"Website_{website_number}"
    site_folder.mkdir(parents=True, exist_ok=True)

    while queue and len(visited) < max(1, options.max_pages_per_website):
        page_url = queue.pop(0)
        if page_url in visited:
            continue
        visited.add(page_url)
        state.pages_visited = len(visited)
        state.message = f"Visiting {page_url}"
        if progress_callback:
            progress_callback(state)
        try:
            html, content_type = fetch_page(page_url)
            if "pdf" in content_type.lower() or page_url.lower().split("?")[0].endswith(".pdf"):
                html = f'<a href="{page_url}">{Path(urlparse(page_url).path).name}</a>'
        except Exception as exc:
            logger.warning("Failed to fetch page %s: %s", page_url, exc)
            if options.browser_fallback:
                html = fetch_page_with_browser_optional(page_url) or ""
            else:
                html = ""
        discovered = discover_pdf_links(html, page_url)
        state.pdf_links_discovered += len(discovered)
        for item in discovered:
            selected, reason = is_relevant_pdf(item, options)
            year, month, month_name = extract_month_year(
                item.get("link_text", ""), item.get("nearby_text", ""), item.get("pdf_url", "")
            )
            year_ok = year.isdigit() and options.from_year <= int(year) <= options.to_year
            unknown_date = year == "UnknownYear" or month == "UnknownMonth"
            if not selected:
                status, ignore_reason = "ignored_by_keyword_filter", reason
            elif unknown_date and not options.include_unknown_dates:
                selected, status, ignore_reason = False, "unknown_period", "unknown date and option disabled"
            elif year != "UnknownYear" and not year_ok:
                selected, status, ignore_reason = False, "outside_year_range", "outside selected year range"
            else:
                status, ignore_reason = "pending", ""

            raw_links.append(raw_link_row(source_url, item, selected, ignore_reason or reason))
            record = base_record(options, website_number, source_url, item, year, month, month_name)
            record["Selected For Download"] = "Yes" if selected else "No"
            record["Ignore Reason"] = ignore_reason

            if not selected:
                record["Download Status"] = status
                records.append(record)
                continue
            if options.skip_duplicates and item["pdf_url"] in global_seen_urls:
                record["Download Status"] = "duplicate"
                record["Duplicate Status"] = "duplicate_url"
                records.append(record)
                state.duplicates_skipped += 1
                continue
            global_seen_urls.add(item["pdf_url"])
            filename = clean_report_filename(item, options, global_seen_names)
            record["Cleaned File Name"] = filename
            destination = site_folder / filename
            state.current_file = item["pdf_url"]
            if progress_callback:
                progress_callback(state)
            ok, error = download_pdf(item["pdf_url"], destination, options.delay_seconds)
            if not ok:
                record["Download Status"] = "failed"
                record["Error Message"] = error
                records.append(record)
                state.failed_downloads += 1
                logger.warning("Download failed %s: %s", item["pdf_url"], error)
                continue
            record["Local File Path"] = str(destination)
            record["File Size MB"] = round(destination.stat().st_size / (1024 * 1024), 3)
            record["Date Downloaded"] = datetime.now().isoformat(timespec="seconds")
            if options.validate_pdfs:
                valid, page_count, validation_error = validate_pdf(destination)
                record["Number of Pages"] = page_count
                if not valid:
                    record["Download Status"] = "failed_validation"
                    record["Error Message"] = validation_error
                    shutil.move(str(destination), folders["failed"] / destination.name)
                    records.append(record)
                    state.failed_downloads += 1
                    continue
            sha = calculate_sha256(destination)
            record["SHA256 Hash"] = sha
            if options.skip_duplicates and sha in global_seen_hashes:
                record["Download Status"] = "duplicate"
                record["Duplicate Status"] = "duplicate_hash"
                destination.unlink(missing_ok=True)
                records.append(record)
                state.duplicates_skipped += 1
                continue
            global_seen_hashes.add(sha)
            record["Download Status"] = "downloaded"
            record["Duplicate Status"] = "unique"
            records.append(record)
            state.reports_downloaded += 1
            logger.info("Downloaded %s", destination)
        if options.follow_pagination:
            for next_url in discover_pagination_links(html, page_url, source_url):
                if next_url not in visited and next_url not in queue:
                    queue.append(next_url)
    return records, raw_links, state


def base_record(
    options: CollectorOptions,
    website_number: int,
    source_url: str,
    item: dict[str, str],
    year: str,
    month: str,
    month_name: str,
) -> dict[str, object]:
    original_name = sanitize_filename(Path(urlparse(item.get("pdf_url", "")).path).name or "report.pdf")
    period = f"{year}-{month}" if year != "UnknownYear" and month != "UnknownMonth" else "Unknown"
    return {
        "Commodity": options.commodity,
        "Source": options.source,
        "Source Website Number": website_number,
        "Source Website URL": source_url,
        "Source Page URL": item.get("source_page_url", ""),
        "PDF Download URL": item.get("pdf_url", ""),
        "Original Link Text": item.get("link_text", ""),
        "Nearby Text": item.get("nearby_text", ""),
        "Original File Name": original_name,
        "Cleaned File Name": "",
        "Report Year": year,
        "Report Month": month,
        "Report Month Name": month_name,
        "Report Period": period,
        "Local File Path": "",
        "File Size MB": "",
        "Number of Pages": "",
        "SHA256 Hash": "",
        "Download Status": "",
        "Duplicate Status": "",
        "Selected For Download": "",
        "Ignore Reason": "",
        "Error Message": "",
        "Date Downloaded": "",
        "Notes": "",
    }


def summarize_results(records: list[dict[str, object]], websites_processed: int, pages_visited: int, raw_count: int, options: CollectorOptions) -> dict[str, object]:
    statuses = pd.Series([record.get("Download Status", "") for record in records])
    return {
        "Total websites processed": websites_processed,
        "Total pages visited": pages_visited,
        "Total PDF links discovered": raw_count,
        "Total reports downloaded": int((statuses == "downloaded").sum()),
        "Total duplicates skipped": int((statuses == "duplicate").sum()),
        "Total failed downloads": int(statuses.isin(["failed", "failed_validation"]).sum()),
        "Total ignored PDFs": int(statuses.isin(["outside_year_range", "ignored_non_report_pdf", "unknown_period", "ignored_by_keyword_filter"]).sum()),
        "From year": options.from_year,
        "To year": options.to_year,
        "Commodity": options.commodity,
        "Source": options.source,
        "Date run": datetime.now().isoformat(timespec="seconds"),
    }


def process_all_websites(
    url_text: str,
    options: CollectorOptions,
    progress_callback: Callable[[ProgressState], None] | None = None,
    base_dir: Path | None = None,
) -> CollectorResult:
    urls, invalid_urls = parse_urls_from_text(url_text)
    run_dir, folders = create_run_folders(base_dir, options.commodity)
    log_path = folders["logs"] / "download_log.txt"
    logger = setup_logger(log_path)
    logger.info("App run started")
    logger.info("Options: %s", options)
    logger.info("Invalid URLs: %s", invalid_urls)
    all_records: list[dict[str, object]] = []
    raw_links: list[dict[str, str]] = []
    total_pages = 0
    seen_urls: set[str] = set()
    seen_hashes: set[str] = set()
    seen_names: set[str] = set()
    for index, url in enumerate(urls, start=1):
        try:
            records, raw, state = process_single_website(
                url,
                index,
                options,
                folders,
                logger,
                progress_callback,
                seen_urls,
                seen_hashes,
                seen_names,
            )
            all_records.extend(records)
            raw_links.extend(raw)
            total_pages += state.pages_visited
        except Exception as exc:
            logger.exception("Website failed %s: %s", url, exc)
    summary = summarize_results(all_records, len(urls), total_pages, len(raw_links), options)
    summary["Invalid URLs"] = len(invalid_urls)
    df = build_index_dataframe(all_records)

    raw_links_path = folders["raw_links"] / "discovered_pdf_links.csv"
    with raw_links_path.open("w", newline="", encoding="utf-8-sig") as handle:
        writer = csv.DictWriter(handle, fieldnames=list(raw_link_row("", {}, False, "").keys()))
        writer.writeheader()
        writer.writerows(raw_links)

    csv_path = folders["index"] / "monthly_reports_index.csv" if options.create_csv else None
    excel_path = folders["index"] / "monthly_reports_index.xlsx" if options.create_excel else None
    if csv_path:
        write_csv_index(df, csv_path)
    if excel_path:
        write_excel_index(df, summary, excel_path)

    combined_path = None
    if options.combine_pdfs:
        combined_name = (
            f"{options.from_year}_to_{options.to_year}_"
            f"{sanitize_filename(options.commodity)}_All_Monthly_Reports_Combined.pdf"
        )
        combined_path = combine_pdfs(all_records, folders["combined"] / combined_name, logger)
        summary["Combined PDF status"] = "created" if combined_path else "not created"
    else:
        summary["Combined PDF status"] = "not selected"

    create_readme_for_run(run_dir / "README.txt", options, summary)
    zip_path = None
    if options.create_zip:
        zip_name = f"{sanitize_filename(options.commodity)}_Monthly_Reports_{options.from_year}_to_{options.to_year}.zip"
        zip_path = create_zip_file(run_dir, folders["zip"] / zip_name)
        summary["ZIP file status"] = "created"
    else:
        summary["ZIP file status"] = "not selected"

    logger.info("Summary: %s", summary)
    logger.info("App run ended")
    return CollectorResult(
        run_dir=run_dir,
        folders=folders,
        index_path=excel_path,
        csv_path=csv_path,
        raw_links_path=raw_links_path,
        combined_pdf_path=combined_path,
        zip_path=zip_path,
        log_path=log_path,
        summary=summary,
        records=all_records,
    )
