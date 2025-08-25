import io
import re
import os
from typing import List, Dict, Optional, Tuple

import dateparser

import pdfplumber
from docx import Document

# Azure Cognitive Services 
try:
    from azure.ai.formrecognizer import DocumentAnalysisClient
    from azure.core.credentials import AzureKeyCredential
    _AZURE_AVAILABLE = True
    AZURE_ENDPOINT = "https://YOUR_AZURE_ENDPOINT_HERE.cognitiveservices.azure.com/"
    AZURE_KEY = os.environ.get("AZURE_KEY")
except Exception:
    _AZURE_AVAILABLE = False

try:
    import pypdfium2 as pdfium  
    _PDFIUM_AVAILABLE = True
except Exception:
    _PDFIUM_AVAILABLE = False


EVENT_KEYWORDS = [
    "arrived", "all fast", "berthed", "anchored", "anchor aweigh", "cargo",
    "loading", "discharging", "ballast", "bunkering", "shifting", "draft survey",
    "NOR", "laytime", "rain", "stoppage", "weather", "shifted", "gangway",
    "hatch", "stevedore", "customs", "immigration", "tugs", "pilot",
]

DATETIME_PATTERNS = [
    r"\b\d{1,2}[/.-]\d{1,2}[/.-]\d{2,4}[ T]?\d{1,2}[:.]\d{2}(\s?(AM|PM|am|pm))?\b",
    r"\b\d{1,2}[/.-]\d{1,2}[/.-]\d{2,4}\b",
    r"\b\d{1,2}[:.]\d{2}(\s?(AM|PM|am|pm))\b",
    r"\b\d{1,2}(AM|PM|am|pm)\b",
    r"\b\d{3,4}\b",  # HHMM
    r"\b\d{1,2}\s+(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\s+\d{2,4}(\s+\d{1,2}[:.]\d{2}(\s?(AM|PM|am|pm))?)?\b",
]

# Full date expressions to anchor times
FULL_DATE_REGEXES = [
    re.compile(r"\b\d{1,2}[/.-]\d{1,2}[/.-]\d{2,4}\b"),
    re.compile(r"\b\d{1,2}\s+(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\s+\d{2,4}\b", re.IGNORECASE),
    re.compile(r"\b(January|February|March|April|May|June|July|August|September|October|November|December)\s+\d{1,2},\s*\d{2,4}\b", re.IGNORECASE),
]

HEADER_PATTERNS = {
    "event": re.compile(r"\b(event|operation|activity|description|remarks|session|topic|agenda)\b", re.IGNORECASE),
    "start": re.compile(r"\b(start|from|commence|begin|date ?/? ?time|dtg|time)\b", re.IGNORECASE),
    "end": re.compile(r"\b(end|to|complete|finish|stop|until)\b", re.IGNORECASE),
}

# Time range like "9:00 AM - 10:00 AM" or "09:00–10:00" or with 'Hrs'
TIME_RANGE_REGEX = re.compile(
    r"(?P<start>\b\d{1,2}([:.]\d{2})?(\s?(AM|PM|am|pm))?\b)\s*(?:-|–|to|until)\s*(?P<end>\b\d{1,2}([:.]\d{2})?(\s?(AM|PM|am|pm))?\b)\s*(Hrs|hrs|HRs|HRS)?"
)

# Enhanced patterns for timeline documents
TIMELINE_PATTERNS = [
    re.compile(r"(\d{1,2}:\d{2}(?:am|pm)?)\s+(.+?)(?=\d{1,2}:\d{2}(?:am|pm)?|$)", re.IGNORECASE | re.DOTALL),
    re.compile(r"(\d{1,2}:\d{2})\s+(.+?)(?=\d{1,2}:\d{2}|$)", re.DOTALL),
    re.compile(r"(\d{1,2}:\d{2}(?:am|pm)?)\s*[-–]\s*(\d{1,2}:\d{2}(?:am|pm)?)\s+(.+)", re.IGNORECASE),
]

# Specific pattern for individual timeline entries
TIMELINE_ENTRY_PATTERN = re.compile(r"(\d{1,2}:\d{2}(?:am|pm)?)\s+(.+)", re.IGNORECASE)


def _find_full_date(text: str) -> Optional[str]:
    for rx in FULL_DATE_REGEXES:
        m = rx.search(text)
        if m:
            return m.group(0)
    return None


def _parse_time_components(time_text: str) -> Optional[Tuple[int, int]]:
    t = time_text.strip()
    t = re.sub(r"\b(Hrs|hrs|HRs|HRS)\b", "", t).strip()
    ampm = None
    m_ampm = re.search(r"\b(AM|PM|am|pm)\b", t)
    if m_ampm:
        ampm = m_ampm.group(1).lower()
        t = re.sub(r"\b(AM|PM|am|pm)\b", "", t).strip()
    t = t.replace(".", ":")
    # HHMM compact form
    if re.fullmatch(r"\d{3,4}", t):
        if len(t) == 3:
            h = int(t[0])
            m = int(t[1:])
        else:
            h = int(t[:2])
            m = int(t[2:])
    else:
        mobj = re.match(r"^(\d{1,2})(?::(\d{2}))?$", t)
        if not mobj:
            dp = dateparser.parse(time_text)
            if dp:
                return dp.hour, dp.minute
            return None
        h = int(mobj.group(1))
        m = int(mobj.group(2) or 0)
    if ampm:
        if ampm == "pm" and 1 <= h <= 11:
            h += 12
        if ampm == "am" and h == 12:
            h = 0
    if not (0 <= h <= 23 and 0 <= m <= 59):
        return None
    return h, m


def _normalize_time_with_context(time_text: str, date_context: Optional[str]) -> str:
    comps = _parse_time_components(time_text)
    if comps and date_context:
        dt_date = dateparser.parse(date_context)
        if dt_date:
            h, mi = comps
            return dt_date.replace(hour=h, minute=mi, second=0, microsecond=0).isoformat(sep=" ")
    combined = f"{date_context} {time_text}" if date_context else time_text
    for settings in ({"PREFER_DATES_FROM": "past"}, {}):
        try:
            dt = dateparser.parse(combined, settings=settings)
            if dt:
                return dt.isoformat(sep=" ")
        except Exception:
            continue
    return time_text


def normalize_datetime(text: str) -> str:
    for settings in ({"PREFER_DATES_FROM": "past"}, {}):
        try:
            dt = dateparser.parse(text, settings=settings)
            if dt:
                return dt.isoformat(sep=" ")
        except Exception:
            continue
    return text


def _azure_ocr_pdf(file_bytes: bytes) -> List[str]:
    if not _AZURE_AVAILABLE:
        print("Azure OCR not available")
        return []
    if AZURE_KEY == "YOUR_AZURE_KEY_HERE" or not AZURE_KEY:
        print("Azure key not set")
        return []
    lines: List[str] = []
    try:
        print("Starting Azure OCR...")
        client = DocumentAnalysisClient(AZURE_ENDPOINT, AzureKeyCredential(AZURE_KEY))
        poller = client.begin_analyze_document("prebuilt-layout", file_bytes)
        result = poller.result()
        
        print(f"Azure OCR completed. Content length: {len(result.content) if result.content else 0}")
        
        # Extract text content
        if result.content:
            lines.extend([ln.strip() for ln in result.content.splitlines() if ln.strip()])
            print(f"Extracted {len(lines)} text lines")
        
        # Extract tables
        print(f"Found {len(result.tables)} tables")
        for table in result.tables:
            table_lines = []
            for row_idx in range(table.row_count):
                row_data = []
                for col_idx in range(table.column_count):
                    for cell in table.cells:
                        if cell.row_index == row_idx and cell.column_index == col_idx:
                            row_data.append(cell.content.strip())
                if row_data:
                    table_lines.append(" \t ".join(row_data))
            lines.extend(table_lines)
            print(f"Extracted {len(table_lines)} table lines")
            
    except Exception as e:
        print(f"Azure OCR error: {e}")
        return []
    print(f"Total lines from Azure OCR: {len(lines)}")
    return lines


def extract_lines_from_pdf(file_bytes: bytes) -> List[str]:
    lines: List[str] = []
    with pdfplumber.open(io.BytesIO(file_bytes)) as pdf:
        for page in pdf.pages:
            text = page.extract_text() or ""
            if text:
                lines.extend([ln.strip() for ln in text.splitlines() if ln.strip()])
        for page in pdf.pages:
            tables = page.extract_tables() or []
            for tbl in tables:
                for row in tbl:
                    cells = [c.strip() for c in row if isinstance(c, str) and c and c.strip()]
                    if cells:
                        lines.append(" \t ".join(cells))
    if len(lines) < 3:
        azure_lines = _azure_ocr_pdf(file_bytes)
        if azure_lines:
            lines = azure_lines
    return lines


def extract_lines_from_docx(file_bytes: bytes) -> List[str]:
    buf = io.BytesIO(file_bytes)
    doc = Document(buf)
    lines: List[str] = []
    for p in doc.paragraphs:
        t = (p.text or "").strip()
        if t:
            lines.append(t)
    for tbl in doc.tables:
        for row in tbl.rows:
            row_text = [cell.text.strip() for cell in row.cells]
            if any(row_text):
                lines.append(" \t ".join(row_text))
    return lines


def _split_columns(line: str) -> List[str]:
    parts = re.split(r"\s{2,}|\t|\s\|\s|\|", line)
    return [p.strip() for p in parts if p and p.strip()]


def _find_header_map(headers: List[str]) -> Dict[str, int]:
    mapping: Dict[str, int] = {}
    for idx, h in enumerate(headers):
        if "event" not in mapping and HEADER_PATTERNS["event"].search(h):
            mapping["event"] = idx
        if "start" not in mapping and HEADER_PATTERNS["start"].search(h):
            mapping["start"] = idx
        if "end" not in mapping and HEADER_PATTERNS["end"].search(h):
            mapping["end"] = idx
    return mapping


def detect_events(lines: List[str]) -> List[Dict[str, str]]:
    results: List[Dict[str, str]] = []

    last_date_context: Optional[str] = None

    for line in lines:
        fd = _find_full_date(line)
        if fd:
            last_date_context = fd
            break

    for i, line in enumerate(lines):
        cols = _split_columns(line)
        if len(cols) >= 2:
            mapping = _find_header_map(cols)
            if mapping and ("start" in mapping or "end" in mapping):
                j = i + 1
                while j < len(lines):
                    row = lines[j]
                    row_cols = _split_columns(row)
                    if not row_cols or len(row_cols) < 1:
                        break
                    event_name = row_cols[mapping.get("event", 0)] if row_cols else ""
                    start_raw = row_cols[mapping["start"]] if "start" in mapping and mapping["start"] < len(row_cols) else ""
                    end_raw = row_cols[mapping["end"]] if "end" in mapping and mapping["end"] < len(row_cols) else ""
                    if start_raw or end_raw:
                        row_date = _find_full_date(row) or last_date_context
                        if any(re.search(p, start_raw) for p in DATETIME_PATTERNS) or any(re.search(p, end_raw) for p in DATETIME_PATTERNS):
                            results.append({
                                "event": event_name,
                                "start": _normalize_time_with_context(start_raw, row_date) if start_raw else "",
                                "end": _normalize_time_with_context(end_raw, row_date) if end_raw else "",
                                "notes": "",
                                "source": row[:200],
                            })
                            j += 1
                            continue
                    break

    # Pass 2: lines with explicit time ranges (AM/PM or 24h, hyphen or en-dash)
    current_date_context = last_date_context
    for line in lines:
        fd = _find_full_date(line)
        if fd:
            current_date_context = fd
        m = TIME_RANGE_REGEX.search(line)
        if m:
            start_raw = m.group("start")
            end_raw = m.group("end")
            event_text = line.replace(m.group(0), "").strip(" -–:\t|,")
            if not event_text:
                tokens = _split_columns(line)
                non_time = [t for t in tokens if not TIME_RANGE_REGEX.search(t) and not any(re.search(p, t) for p in DATETIME_PATTERNS)]
                event_text = non_time[0] if non_time else "event"
            results.append({
                "event": event_text,
                "start": _normalize_time_with_context(start_raw, fd or current_date_context),
                "end": _normalize_time_with_context(end_raw, fd or current_date_context),
                "notes": "",
                "source": line[:200],
            })

    # Pass 3: Timeline style documents (time + description)
    current_date_context = last_date_context
    for line in lines:
        fd = _find_full_date(line)
        if fd:
            current_date_context = fd
        
        timeline_matches = TIMELINE_ENTRY_PATTERN.findall(line)
        for time_part, event_desc in timeline_matches:
            if time_part and event_desc and len(event_desc.strip()) > 3:
                event_desc = event_desc.strip()
                event_desc = re.sub(r'\s+', ' ', event_desc)  # normalizing whitespace
                if len(event_desc) > 100:
                    event_desc = event_desc[:100] + "..."
                
                start_time = _normalize_time_with_context(time_part, current_date_context)
                results.append({
                    "event": event_desc,
                    "start": start_time,
                    "end": "",
                    "notes": "",
                    "source": line[:200],
                })
        
        # Checking for range patterns
        for pattern in TIMELINE_PATTERNS:
            matches = pattern.findall(line)
            for match in matches:
                if len(match) >= 2:
                    time_part = match[0].strip()
                    event_desc = match[1].strip()
                    if time_part and event_desc and len(event_desc) > 3:
                        start_time = _normalize_time_with_context(time_part, current_date_context)
                        end_match = re.search(r"until\s+(\d{1,2}:\d{2}(?:am|pm)?)", event_desc, re.IGNORECASE)
                        end_time = ""
                        if end_match:
                            end_time = _normalize_time_with_context(end_match.group(1), current_date_context)
                        results.append({
                            "event": event_desc[:100],
                            "start": start_time,
                            "end": end_time,
                            "notes": "",
                            "source": line[:200],
                        })

    # Pass 4: generic lines
    if not results:
        current_date_context = last_date_context
        for line in lines:
            fd = _find_full_date(line)
            if fd:
                current_date_context = fd
            tokens = _split_columns(line)
            if len(tokens) < 1:
                continue
            date_tokens = [t for t in tokens if any(re.search(p, t, flags=re.IGNORECASE) for p in DATETIME_PATTERNS)]
            if len(date_tokens) >= 2:
                non_dates = [t for t in tokens if t not in date_tokens]
                event_name = None
                for t in non_dates:
                    if any(k in t.lower() for k in [kw.lower() for kw in EVENT_KEYWORDS]):
                        event_name = t
                        break
                if not event_name:
                    event_name = non_dates[0] if non_dates else tokens[0]
                start = _normalize_time_with_context(date_tokens[0], current_date_context)
                end = _normalize_time_with_context(date_tokens[1], current_date_context)
                notes = " ".join([t for t in non_dates if t != event_name])
                results.append({
                    "event": event_name,
                    "start": start,
                    "end": end,
                    "notes": notes,
                    "source": line[:200],
                })

    # Pass 5: phrase based from to
    if not results:
        joined = "\n".join(lines)
        pattern = re.compile(r"(?P<event>[A-Za-z /-]{3,60})\s+(from|fm)\s+(?P<start>[^\n]{5,40})\s+(to|till|until|\-)\s+(?P<end>[^\n]{5,40})", re.IGNORECASE)
        for m in pattern.finditer(joined):
            start = m.group("start").strip()
            end = m.group("end").strip()
            line = m.group(0)
            fd = _find_full_date(line) or last_date_context
            results.append({
                "event": m.group("event").strip(),
                "start": _normalize_time_with_context(start, fd),
                "end": _normalize_time_with_context(end, fd),
                "notes": "",
                "source": line[:200]
            })

    seen = set()
    unique: List[Dict[str, str]] = []
    for r in results:
        key = (r.get("event", "").lower(), r.get("start", ""), r.get("end", ""))
        if key in seen:
            continue
        seen.add(key)
        unique.append(r)
    return unique


def process_file(filename: str, file_bytes: bytes) -> List[Dict[str, str]]:
    ext = filename.rsplit(".", 1)[1].lower()
    if ext == "pdf":
        lines = extract_lines_from_pdf(file_bytes)
    elif ext in ("doc", "docx"):
        lines = extract_lines_from_docx(file_bytes)
    else:
        raise ValueError("Unsupported file type")
    return detect_events(lines)


def process_text(raw_text: str) -> List[Dict[str, str]]:
    lines = [ln.strip() for ln in raw_text.splitlines() if ln.strip()]
    return detect_events(lines)
