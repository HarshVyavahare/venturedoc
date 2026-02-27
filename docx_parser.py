"""
docx_parser.py — Extracts structured content from .docx, .txt, .md files
No AI needed — pure text extraction and pattern matching.
"""
import io
import re

def parse_docx(file_bytes: bytes, filename: str) -> dict:
    """Parse uploaded file and return structured content dict."""
    ext = filename.lower().rsplit(".", 1)[-1]

    if ext == "docx":
        return _parse_docx_bytes(file_bytes, filename)
    elif ext in ("txt", "md"):
        text = file_bytes.decode("utf-8", errors="ignore")
        return _parse_text(text, filename)
    else:
        return _empty_structure(filename)


def _parse_docx_bytes(file_bytes: bytes, filename: str) -> dict:
    try:
        from docx import Document
        doc = Document(io.BytesIO(file_bytes))
        lines = []
        for para in doc.paragraphs:
            t = para.text.strip()
            if t:
                lines.append((t, para.style.name if para.style else "Normal"))

        # Also grab table content
        tables_raw = []
        for table in doc.tables:
            tbl = []
            for row in table.rows:
                r = [c.text.strip() for c in row.cells]
                if any(r):
                    tbl.append(r)
            if tbl:
                tables_raw.append(tbl)

        full_text = "\n".join(l for l,_ in lines)
        return _build_structure(full_text, lines, tables_raw, filename)

    except ImportError:
        # python-docx not installed — treat as binary and extract text naively
        try:
            text = file_bytes.decode("utf-8", errors="ignore")
        except:
            text = ""
        return _parse_text(text, filename)
    except Exception as e:
        return _empty_structure(filename, error=str(e))


def _parse_text(text: str, filename: str) -> dict:
    lines = [(l.strip(), "Normal") for l in text.split("\n") if l.strip()]
    return _build_structure(text, lines, [], filename)


def _build_structure(full_text: str, lines: list, tables_raw: list, filename: str) -> dict:
    """Extract meaningful structure from raw text."""

    # ── Detect company name ──
    company = ""
    for text, style in lines[:10]:
        if any(k in style for k in ("Heading 1", "Title")):
            company = text
            break
    if not company:
        company = re.split(r'[—\-–|:]', lines[0][0])[0].strip() if lines else "Company"

    # ── Detect document title ──
    title = ""
    for text, style in lines[:15]:
        if any(k in style for k in ("Heading", "Title")) and text != company:
            title = text
            break
    if not title:
        title = filename.replace("_", " ").rsplit(".", 1)[0]

    # ── Detect doc type ──
    lower = full_text.lower()
    if any(k in lower for k in ["venture plan", "strategic", "steering"]):
        doc_type = "Venture Plan"
    elif any(k in lower for k in ["stream", "streams overview", "control document"]):
        doc_type = "Streams Overview"
    elif any(k in lower for k in ["playbook", "deliverable", "execution plan"]):
        doc_type = "Deliverable Playbook"
    else:
        doc_type = "Business Report"

    # ── Extract sections ──
    sections = []
    current_section = None
    section_colors = ["orange", "blue", "green", "red", "dark"]
    color_idx = 0

    for text, style in lines:
        is_heading = any(k in style for k in ["Heading", "Title"]) or (
            text.isupper() and len(text) < 80
        ) or re.match(r'^\d+\.\s+[A-Z]', text)

        if is_heading and len(text) > 3:
            if current_section and current_section["bullets"]:
                sections.append(current_section)
            current_section = {
                "title": text,
                "color": section_colors[color_idx % len(section_colors)],
                "bullets": [],
                "tables": []
            }
            color_idx += 1
        elif current_section:
            if len(text) > 5:
                current_section["bullets"].append(text)
        else:
            # Before first heading
            current_section = {
                "title": "Overview",
                "color": "blue",
                "bullets": [text] if len(text) > 5 else [],
                "tables": []
            }

    if current_section and (current_section["bullets"] or current_section["tables"]):
        sections.append(current_section)

    # Attach extracted tables to nearest section
    if tables_raw and sections:
        for i, tbl in enumerate(tables_raw):
            target_idx = min(i, len(sections) - 1)
            sections[target_idx]["tables"].append(tbl)

    # ── Extract metrics / numbers ──
    metrics = _extract_metrics(full_text)

    # ── Extract risks ──
    risks = _extract_risks(full_text)

    # ── Extract timeline items ──
    timeline = _extract_timeline(full_text)

    # ── Extract KPIs ──
    kpis = _extract_kpis(full_text)

    # ── Summary ──
    summary_lines = [b for s in sections[:2] for b in s["bullets"][:3]]
    summary = " ".join(summary_lines[:3])[:400] if summary_lines else full_text[:300]

    return {
        "company":     company,
        "title":       title,
        "doc_type":    doc_type,
        "summary":     summary,
        "sections":    sections,
        "metrics":     metrics,
        "risks":       risks,
        "timeline":    timeline,
        "kpis":        kpis,
        "tables_raw":  tables_raw,
        "full_text":   full_text[:5000],
        "line_count":  len(lines),
        "filename":    filename,
    }


def _extract_metrics(text: str) -> list:
    """Extract numeric metrics like revenue, percentages, counts."""
    metrics = []
    patterns = [
        (r'₹\s*([\d,.]+)\s*[Cc]r', 'Revenue', '₹ Cr'),
        (r'([\d]+)\s*%\s*(?:export|margin|GM|share)', 'Target %', '%'),
        (r'([\d]+)\s*(?:weeks?|days?)\s*(?:duration|timeline)', 'Duration', 'weeks'),
        (r'([\d]+)\s*(?:hours?|hrs?)', 'Effort', 'hrs'),
        (r'≥\s*([\d]+)\s*%', 'Minimum', '%'),
    ]

    seen = set()
    for pattern, label, unit in patterns:
        for m in re.finditer(pattern, text, re.IGNORECASE):
            val = m.group(1).replace(",", "")
            key = f"{label}:{val}"
            if key not in seen and len(metrics) < 6:
                seen.add(key)
                metrics.append({"label": label, "value": val, "unit": unit})

    # Defaults if nothing found
    if not metrics:
        metrics = [
            {"label": "Pages", "value": "5", "unit": "A4"},
            {"label": "Format", "value": "A4", "unit": "PDF"},
        ]
    return metrics[:6]


def _extract_risks(text: str) -> list:
    """Extract risk-related content."""
    risks = []
    risk_keywords = [
        ("margin", 3, "Finance"),
        ("working capital", 3, "Finance"),
        ("delivery delay", 2, "Operations"),
        ("partner", 2, "Sales"),
        ("pipeline", 2, "Sales"),
        ("capacity", 2, "Operations"),
        ("export", 1, "Sales"),
        ("compliance", 2, "Legal"),
        ("cash", 3, "Finance"),
    ]
    lower = text.lower()
    for keyword, level, stream in risk_keywords:
        if keyword in lower:
            risks.append({
                "risk": keyword.title(),
                "level": level,
                "stream": stream
            })
    return risks[:8]


def _extract_timeline(text: str) -> list:
    """Extract week/day milestones."""
    timeline = []
    colors = ["green", "blue", "orange", "yellow", "blue", "green", "orange", "green"]

    # Look for Week N patterns
    for m in re.finditer(r'[Ww](?:eek)?\s*(\d+)[:\s]+([^\n]{10,60})', text):
        week = int(m.group(1))
        action = m.group(2).strip()[:50]
        # Look for output code nearby
        out_m = re.search(r'(O\d+|D\d+)', action)
        output = out_m.group(1) if out_m else f"W{week}"
        timeline.append({
            "week": week,
            "action": action[:35],
            "output": output,
            "color": colors[len(timeline) % len(colors)]
        })
        if len(timeline) >= 8:
            break

    # Fallback generic timeline
    if not timeline:
        timeline = [
            {"week": 1,  "action": "Foundation & Setup",  "output": "D1", "color": "green"},
            {"week": 4,  "action": "Build & Structure",   "output": "D2", "color": "blue"},
            {"week": 8,  "action": "Execute & Validate",  "output": "D3", "color": "orange"},
            {"week": 12, "action": "Review & Sign-off",   "output": "D4", "color": "green"},
        ]
    return timeline


def _extract_kpis(text: str) -> list:
    """Extract KPI-like statements."""
    kpis = []
    lines = text.split("\n")
    for line in lines:
        line = line.strip()
        if any(k in line.lower() for k in ["target", "kpi", "goal", "objective", "metric"]):
            if len(line) > 10 and len(line) < 120:
                kpis.append({
                    "metric": line[:60],
                    "current": "—",
                    "target": "Set",
                    "status": "amber"
                })
        if len(kpis) >= 6:
            break
    return kpis


def _empty_structure(filename: str, error: str = "") -> dict:
    return {
        "company": "Company",
        "title": filename.replace("_", " ").rsplit(".", 1)[0],
        "doc_type": "Business Report",
        "summary": "Document content extracted for report generation.",
        "sections": [{"title": "Report Content", "color": "blue", "bullets": [], "tables": []}],
        "metrics": [],
        "risks": [],
        "timeline": [],
        "kpis": [],
        "tables_raw": [],
        "full_text": "",
        "line_count": 0,
        "filename": filename,
        "error": error,
    }
