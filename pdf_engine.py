"""
pdf_engine.py — Builds professional A4 PDF reports using ReportLab only.
Charts, gauges, heat maps, timelines, metric cards — all pure Python.
"""
import io
import math
from reportlab.lib.pagesizes import A4
from reportlab.lib import colors
from reportlab.lib.units import cm
from reportlab.lib.styles import ParagraphStyle
from reportlab.platypus import (
    SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle,
    PageBreak, HRFlowable
)
from reportlab.lib.enums import TA_LEFT, TA_CENTER, TA_RIGHT
from reportlab.graphics.shapes import (
    Drawing, Rect, String, Line, Circle, Polygon, Group
)

W, H   = A4
LM = RM = 1.5 * cm
TM = BM = 1.5 * cm
CW = W - LM - RM   # ~512 pts


# ── Color helpers ──────────────────────────────────────────────────────────────
def hex_color(h): return colors.HexColor(h)

NAMED = {
    "orange": "#E8611A", "blue": "#1565C0", "green": "#2E7D32",
    "red": "#C62828",    "yellow": "#F9A825","dark": "#1A1A2E",
    "purple": "#6A1B9A", "teal": "#00695C",
}
LIGHT = {
    "orange": "#FFF3E0", "blue": "#E3F2FD", "green": "#E8F5E9",
    "red": "#FFEBEE",    "yellow": "#FFFDE7","dark": "#EEEEEE",
}


def col(name_or_hex):
    if name_or_hex.startswith("#"): return hex_color(name_or_hex)
    return hex_color(NAMED.get(name_or_hex, "#1565C0"))

def col_light(name_or_hex):
    if name_or_hex.startswith("#"): return hex_color(name_or_hex + "22")
    return hex_color(LIGHT.get(name_or_hex, "#E3F2FD"))

WHITE   = colors.white
DARK    = hex_color("#1A1A2E")
GREY    = hex_color("#666666")
LGREY   = hex_color("#EEEEEE")
ROW_ALT = hex_color("#F7F9FC")


# ── Paragraph styles ──────────────────────────────────────────────────────────
def PS(name, **kw):
    d = dict(fontName="Helvetica", fontSize=9, leading=12, textColor=DARK,
             spaceAfter=0, spaceBefore=0)
    d.update(kw)
    return ParagraphStyle(name, **d)

def make_styles(primary, secondary, accent):
    P = col(primary); S = col(secondary); A = col(accent)
    return {
        "banner_co":  PS("bc", fontName="Helvetica-Bold", fontSize=13, textColor=WHITE, leading=17),
        "banner_ti":  PS("bt", fontName="Helvetica-Bold", fontSize=10, textColor=hex_color("#FFE0B2"), leading=13),
        "banner_me":  PS("bm", fontSize=8, textColor=hex_color("#B3E5FC"), leading=11),
        "sec":        PS("sc", fontName="Helvetica-Bold", fontSize=9.5, textColor=WHITE, leading=13),
        "body":       PS("bo", fontSize=8.5, leading=12, textColor=DARK),
        "bodyb":      PS("bb", fontName="Helvetica-Bold", fontSize=8.5, leading=12, textColor=DARK),
        "th":         PS("th", fontName="Helvetica-Bold", fontSize=8, textColor=WHITE, leading=11),
        "td":         PS("td", fontSize=8, leading=11, textColor=DARK),
        "tdb":        PS("tdb", fontName="Helvetica-Bold", fontSize=8, leading=11, textColor=DARK),
        "tdr":        PS("tdr", fontName="Helvetica-Bold", fontSize=8, leading=11, textColor=hex_color("#C62828")),
        "tdg":        PS("tdg", fontName="Helvetica-Bold", fontSize=8, leading=11, textColor=hex_color("#2E7D32")),
        "tdo":        PS("tdo", fontName="Helvetica-Bold", fontSize=8, leading=11, textColor=P),
        "label":      PS("lb", fontSize=7.5, leading=10, textColor=GREY),
        "box":        PS("bx", fontName="Helvetica-Bold", fontSize=8.5, leading=12, textColor=DARK),
        "center":     PS("ce", fontSize=8, leading=11, textColor=DARK, alignment=TA_CENTER),
        "centerb":    PS("ceb", fontName="Helvetica-Bold", fontSize=10, leading=13, textColor=DARK, alignment=TA_CENTER),
    }

def sp(n=4): return Spacer(1, n)


# ── Banner ─────────────────────────────────────────────────────────────────────
def banner(ST, company, title, meta, bg_color):
    C = col(bg_color)
    t = Table([
        [Paragraph(company, ST["banner_co"])],
        [Paragraph(title,   ST["banner_ti"])],
        [Paragraph(meta,    ST["banner_me"])],
    ], colWidths=[CW])
    t.setStyle(TableStyle([
        ("BACKGROUND", (0,0), (-1,-1), C),
        ("LEFTPADDING", (0,0), (-1,-1), 14),
        ("RIGHTPADDING", (0,0), (-1,-1), 14),
        ("TOPPADDING",  (0,0), (0,0), 12),
        ("TOPPADDING",  (0,1), (-1,-1), 3),
        ("BOTTOMPADDING", (0,-1), (-1,-1), 12),
        ("BOTTOMPADDING", (0,0), (0,-2), 2),
    ]))
    return t


# ── Section header bar ────────────────────────────────────────────────────────
def sec(ST, text, color):
    C = col(color)
    t = Table([[Paragraph(text, ST["sec"])]], colWidths=[CW])
    t.setStyle(TableStyle([
        ("BACKGROUND", (0,0), (-1,-1), C),
        ("TOPPADDING", (0,0), (-1,-1), 5),
        ("BOTTOMPADDING", (0,0), (-1,-1), 5),
        ("LEFTPADDING", (0,0), (-1,-1), 8),
        ("RIGHTPADDING", (0,0), (-1,-1), 8),
    ]))
    return t


# ── Generic table ─────────────────────────────────────────────────────────────
def tbl(ST, headers, rows, widths, hbg="blue"):
    def cell(c):
        if isinstance(c, tuple): v, sk = c; return Paragraph(str(v), ST.get(sk, ST["td"]))
        return Paragraph(str(c), ST["td"])
    data = [[Paragraph(str(h), ST["th"]) for h in headers]]
    data += [[cell(c) for c in r] for r in rows]
    t = Table(data, colWidths=widths, repeatRows=1)
    t.setStyle(TableStyle([
        ("BACKGROUND", (0,0), (-1,0), col(hbg)),
        ("ROWBACKGROUNDS", (0,1), (-1,-1), [WHITE, ROW_ALT]),
        ("GRID", (0,0), (-1,-1), 0.4, hex_color("#CCCCCC")),
        ("TOPPADDING", (0,0), (-1,-1), 4),
        ("BOTTOMPADDING", (0,0), (-1,-1), 4),
        ("LEFTPADDING", (0,0), (-1,-1), 5),
        ("RIGHTPADDING", (0,0), (-1,-1), 5),
        ("VALIGN", (0,0), (-1,-1), "MIDDLE"),
    ]))
    return t


# ── Callout box ───────────────────────────────────────────────────────────────
def box(ST, text, bg="orange", border="orange", width=None):
    W2 = width or CW
    C  = col(border); BG = col_light(bg)
    t = Table([[Paragraph(text, ST["box"])]], colWidths=[W2])
    t.setStyle(TableStyle([
        ("BACKGROUND", (0,0), (-1,-1), BG),
        ("LINEBEFORE", (0,0), (0,-1), 4, C),
        ("TOPPADDING", (0,0), (-1,-1), 7),
        ("BOTTOMPADDING", (0,0), (-1,-1), 7),
        ("LEFTPADDING", (0,0), (-1,-1), 10),
        ("RIGHTPADDING", (0,0), (-1,-1), 10),
    ]))
    return t


# ── Two-column layout ─────────────────────────────────────────────────────────
def two_col(left_items, right_items, split=0.5):
    lw = CW * split - 4
    rw = CW * (1-split) - 4
    def col_tbl(items, w):
        t = Table([[item] for item in items], colWidths=[w])
        t.setStyle(TableStyle([
            ("TOPPADDING", (0,0), (-1,-1), 0),
            ("BOTTOMPADDING", (0,0), (-1,-1), 0),
            ("LEFTPADDING", (0,0), (-1,-1), 0),
            ("RIGHTPADDING", (0,0), (-1,-1), 0),
        ]))
        return t
    outer = Table([[col_tbl(left_items, lw), col_tbl(right_items, rw)]],
                  colWidths=[CW*split, CW*(1-split)])
    outer.setStyle(TableStyle([
        ("VALIGN", (0,0), (-1,-1), "TOP"),
        ("LEFTPADDING", (0,0), (-1,-1), 0),
        ("RIGHTPADDING", (0,0), (-1,-1), 0),
        ("TOPPADDING", (0,0), (-1,-1), 0),
        ("BOTTOMPADDING", (0,0), (-1,-1), 0),
    ]))
    return outer


# ══════════════════════════════════════════════════════════════════════════════
#  VISUALIZATIONS
# ══════════════════════════════════════════════════════════════════════════════

def metric_cards(items, primary="#E8611A"):
    """items = [(label, value, unit, color_hex), ...]"""
    n = max(len(items), 1)
    cw = CW / n
    bgs   = ["#FFF3E0","#E3F2FD","#E8F5E9","#FFFDE7","#FFEBEE","#F3E5F5"]
    bords = ["#E8611A","#1565C0","#2E7D32","#F9A825","#C62828","#6A1B9A"]
    cells = []
    for i, (label, val, unit, c) in enumerate(items):
        bg = hex_color(bgs[i % len(bgs)])
        bd = hex_color(c or bords[i % len(bords)])
        inner = Table([
            [Paragraph(str(val), PS("mv", fontName="Helvetica-Bold", fontSize=17,
                        leading=21, textColor=bd, alignment=TA_CENTER))],
            [Paragraph(unit,     PS("mu", fontSize=7.5, leading=10, textColor=bd, alignment=TA_CENTER))],
            [Paragraph(label,    PS("ml", fontSize=7.5, leading=10, textColor=GREY, alignment=TA_CENTER))],
        ], colWidths=[cw - 8])
        inner.setStyle(TableStyle([
            ("BACKGROUND", (0,0), (-1,-1), bg),
            ("LINEBELOW",  (0,0), (0,0), 2, bd),
            ("TOPPADDING", (0,0), (-1,-1), 7),
            ("BOTTOMPADDING", (0,0), (-1,-1), 7),
            ("LEFTPADDING", (0,0), (-1,-1), 4),
            ("RIGHTPADDING", (0,0), (-1,-1), 4),
        ]))
        cells.append(inner)
    row = Table([cells], colWidths=[cw]*n)
    row.setStyle(TableStyle([
        ("LEFTPADDING", (0,0), (-1,-1), 2),
        ("RIGHTPADDING", (0,0), (-1,-1), 2),
        ("TOPPADDING", (0,0), (-1,-1), 0),
        ("BOTTOMPADDING", (0,0), (-1,-1), 0),
    ]))
    return row


def progress_bars(items, width=CW):
    """items = [(label, value, max_val, color_hex), ...]"""
    h = len(items) * 26 + 4
    d = Drawing(width, h)
    label_w = 120
    bar_area = width - label_w - 50
    for i, (label, val, mx, c_hex) in enumerate(items):
        y = h - (i+1) * 26 + 6
        pct = min(val / max(mx, 1), 1.0)
        bc  = hex_color(c_hex)
        d.add(String(0, y+2, str(label)[:22], fontName="Helvetica", fontSize=8, fillColor=DARK))
        d.add(Rect(label_w, y, bar_area, 14, fillColor=hex_color("#EEEEEE"), strokeColor=None))
        d.add(Rect(label_w, y, max(bar_area*pct, 2), 14, fillColor=bc, strokeColor=None))
        pct_str = f"{int(pct*100)}%" if mx != val else str(val)
        d.add(String(label_w + bar_area + 4, y+2, pct_str,
                     fontName="Helvetica-Bold", fontSize=8, fillColor=bc))
    return d


def donut_chart(data_vals, data_hex_colors, center_text, center_sub, size=120):
    d = Drawing(size, size)
    cx, cy = size/2, size/2
    r_out, r_in = size/2 - 4, size/2 - 22
    total = sum(data_vals) or 1
    angle = 90.0
    for val, c_hex in zip(data_vals, data_hex_colors):
        sweep = 360 * val / total
        n_pts = max(int(sweep / 5), 3)
        pts = [cx, cy]
        for j in range(n_pts + 1):
            a = math.radians(angle - j * sweep / n_pts)
            pts += [cx + r_out*math.cos(a), cy + r_out*math.sin(a)]
        d.add(Polygon(pts, fillColor=hex_color(c_hex), strokeColor=WHITE, strokeWidth=1.5))
        angle -= sweep
    d.add(Circle(cx, cy, r_in, fillColor=WHITE, strokeColor=None))
    d.add(String(cx, cy + 5,  center_text, fontName="Helvetica-Bold", fontSize=14,
                 fillColor=DARK, textAnchor="middle"))
    d.add(String(cx, cy - 8,  center_sub,  fontName="Helvetica", fontSize=7.5,
                 fillColor=GREY, textAnchor="middle"))
    return d


def timeline_strip(steps, width=CW, accent="#E8611A"):
    """steps = [(label, week_or_day, output, color_hex), ...]"""
    h = 72
    d = Drawing(width, h)
    n = max(len(steps), 1)
    step_w = width / n
    # Base line
    d.add(Line(step_w/2, 44, width - step_w/2, 44,
               strokeColor=hex_color("#DDDDDD"), strokeWidth=2))
    for i, (label, week, output, c_hex) in enumerate(steps):
        x   = step_w/2 + i * step_w
        bc  = hex_color(c_hex)
        # Connector
        if i < n - 1:
            d.add(Line(x, 44, x + step_w, 44, strokeColor=bc, strokeWidth=2))
        # Circle
        d.add(Circle(x, 44, 11, fillColor=bc, strokeColor=WHITE, strokeWidth=1.5))
        # Week label in circle
        lbl = f"W{week}" if str(week).isdigit() else str(week)[:3]
        d.add(String(x, 41, lbl, fontName="Helvetica-Bold", fontSize=7,
                     fillColor=WHITE, textAnchor="middle"))
        # Action below
        words = str(label)[:28].split()
        line1 = " ".join(words[:3])
        line2 = " ".join(words[3:6]) if len(words) > 3 else ""
        d.add(String(x, 28, line1, fontName="Helvetica", fontSize=6.5,
                     fillColor=DARK, textAnchor="middle"))
        if line2:
            d.add(String(x, 19, line2, fontName="Helvetica", fontSize=6.5,
                         fillColor=DARK, textAnchor="middle"))
        # Output tag
        d.add(String(x, 8, str(output)[:6], fontName="Helvetica-Bold", fontSize=6.5,
                     fillColor=bc, textAnchor="middle"))
        # Week label above
        d.add(String(x, 59, f"Week {week}" if str(week).isdigit() else str(week),
                     fontName="Helvetica", fontSize=6.5, fillColor=GREY, textAnchor="middle"))
    return d


def risk_heatmap(streams, risks, cells, width=CW):
    """
    streams = column labels, risks = row labels
    cells   = list of rows, each row = list of (level 0-3, short_text)
    """
    cmap = {
        0: "#F5F5F5", 1: "#C8E6C9", 2: "#FFE082", 3: "#EF9A9A"
    }
    n_cols = len(streams)
    label_w = 100
    cell_w  = (width - label_w) / max(n_cols, 1)
    row_h   = 22
    total_h = (len(risks) + 1) * row_h + 6

    d = Drawing(width, total_h)

    # Header row
    y = total_h - row_h
    d.add(Rect(0, y, label_w, row_h, fillColor=DARK, strokeColor=None))
    d.add(String(6, y + 6, "Risk / Stream", fontName="Helvetica-Bold",
                 fontSize=7, fillColor=WHITE))
    for j, stream in enumerate(streams):
        x = label_w + j * cell_w
        d.add(Rect(x, y, cell_w, row_h, fillColor=DARK,
                   strokeColor=WHITE, strokeWidth=0.5))
        d.add(String(x + cell_w/2, y + 6, str(stream)[:10],
                     fontName="Helvetica-Bold", fontSize=6.5,
                     fillColor=WHITE, textAnchor="middle"))

    # Data rows
    for i, (risk, row) in enumerate(zip(risks, cells)):
        y = total_h - (i + 2) * row_h
        row_bg = hex_color("#EEEEEE") if i % 2 == 0 else WHITE
        d.add(Rect(0, y, label_w, row_h, fillColor=row_bg,
                   strokeColor=hex_color("#CCCCCC"), strokeWidth=0.4))
        d.add(String(5, y + 6, str(risk)[:18], fontName="Helvetica",
                     fontSize=7, fillColor=DARK))
        for j, (level, txt) in enumerate(row):
            x  = label_w + j * cell_w
            bg = hex_color(cmap.get(level, cmap[0]))
            d.add(Rect(x, y, cell_w, row_h, fillColor=bg,
                       strokeColor=hex_color("#CCCCCC"), strokeWidth=0.4))
            d.add(String(x + cell_w/2, y + 6, str(txt),
                         fontName="Helvetica-Bold", fontSize=6.5,
                         fillColor=DARK, textAnchor="middle"))
    return d


def gauge_row(items, width=CW):
    """items = [(label, pct 0-1, color_hex), ...]"""
    n  = max(len(items), 1)
    gw = width / n
    gh = 58
    d  = Drawing(width, gh)
    for i, (label, pct, c_hex) in enumerate(items):
        cx = gw * i + gw / 2
        cy = 20
        r  = min(gw/2 - 8, 22)
        bc = hex_color(c_hex)
        # Grey background semi-circle
        n_pts = 24
        bg_pts = []
        for j in range(n_pts + 1):
            a = math.radians(180 - j * 180 / n_pts)
            bg_pts += [cx + r*math.cos(a), cy + r*math.sin(a)]
        bg_pts = [cx - r, cy] + bg_pts + [cx + r, cy]
        d.add(Polygon(bg_pts, fillColor=hex_color("#EEEEEE"), strokeColor=None))
        # Colored arc
        safe_pct = max(0.0, min(pct, 1.0))
        f_pts_out = []
        f_pts_in  = []
        ri = r * 0.42
        for j in range(n_pts + 1):
            frac = j / n_pts
            a = math.radians(180 - frac * 180 * safe_pct)
            f_pts_out.append((cx + r*math.cos(a),  cy + r*math.sin(a)))
            f_pts_in.append( (cx + ri*math.cos(a), cy + ri*math.sin(a)))
        all_pts = []
        for px, py in f_pts_out: all_pts += [px, py]
        for px, py in reversed(f_pts_in): all_pts += [px, py]
        if len(all_pts) >= 6:
            d.add(Polygon(all_pts, fillColor=bc, strokeColor=None))
        # White center
        d.add(Circle(cx, cy, ri * 0.9, fillColor=WHITE, strokeColor=None))
        # Percentage text
        d.add(String(cx, cy - 5, f"{int(safe_pct*100)}%",
                     fontName="Helvetica-Bold", fontSize=9,
                     fillColor=bc, textAnchor="middle"))
        # Label below
        d.add(String(cx, 3, str(label)[:14], fontName="Helvetica", fontSize=6.5,
                     fillColor=DARK, textAnchor="middle"))
        # Title above
        d.add(String(cx, gh - 10, str(label)[:14], fontName="Helvetica-Bold", fontSize=7,
                     fillColor=DARK, textAnchor="middle"))
    return d


def color_legend(items, width=CW):
    """items = [(hex_color, label), ...]"""
    d = Drawing(width, 16)
    x = 0
    for c_hex, lbl in items:
        d.add(Rect(x, 3, 12, 10, fillColor=hex_color(c_hex), strokeColor=None))
        d.add(String(x + 15, 4, str(lbl), fontName="Helvetica", fontSize=7.5, fillColor=DARK))
        x += len(str(lbl)) * 5.5 + 28
    return d


# ══════════════════════════════════════════════════════════════════════════════
#  MAIN GENERATOR
# ══════════════════════════════════════════════════════════════════════════════

def generate_pdf_from_content(
    parsed_data: dict,
    company_name: str,
    report_style: str,
    max_pages: int,
    theme: dict,
    doc_type: str,
    viz_options: dict,
    filename: str,
) -> bytes:
    """Build and return A4 PDF bytes from parsed document data."""

    primary   = theme.get("primary",   "#E8611A")
    secondary = theme.get("secondary", "#1565C0")
    accent    = theme.get("accent",    "#2E7D32")
    highlight = theme.get("highlight", "#F9A825")

    ST = make_styles(primary, secondary, accent)

    # Resolve detected vs user-supplied values
    company  = company_name or parsed_data.get("company", "Company")
    title    = parsed_data.get("title", filename.rsplit(".",1)[0].replace("_"," "))
    summary  = parsed_data.get("summary", "")
    sections = parsed_data.get("sections", [])
    metrics  = parsed_data.get("metrics",  [])
    risks    = parsed_data.get("risks",    [])
    timeline = parsed_data.get("timeline", [])
    kpis     = parsed_data.get("kpis",     [])
    tables   = parsed_data.get("tables_raw", [])

    story = []

    # ── PAGE 1: Cover + Overview ──────────────────────────────────────────────
    story.append(banner(ST, company, title,
        f"Style: {report_style}  ·  Generated by VentureDoc  ·  Format: A4 PDF",
        primary))
    story.append(sp(8))

    # Metric cards from extracted data
    if viz_options.get("metrics") and metrics:
        card_items = [(m["label"], m["value"], m["unit"],
                       [primary, secondary, accent, highlight, "#C62828", "#6A1B9A"][i % 6])
                      for i, m in enumerate(metrics[:5])]
        story.append(metric_cards(card_items, primary))
        story.append(sp(8))

    # Summary section
    story.append(sec(ST, "EXECUTIVE SUMMARY", primary))
    story.append(sp(3))
    if summary:
        story.append(Paragraph(summary[:500], ST["body"]))
        story.append(sp(6))

    # First tables from document
    used_tables = 0
    for tbl_data in tables[:2]:
        if len(tbl_data) >= 2 and len(tbl_data[0]) >= 2:
            headers = tbl_data[0]
            rows    = tbl_data[1:]
            n_cols  = len(headers)
            col_w   = CW / max(n_cols, 1)
            widths  = [col_w] * n_cols
            story.append(tbl(ST, headers, rows[:8], widths, primary))
            story.append(sp(5))
            used_tables += 1
            if used_tables >= 2: break

    # First section bullets
    if sections:
        s0 = sections[0]
        if s0["bullets"]:
            story.append(sec(ST, s0["title"].upper(), s0.get("color", secondary)))
            story.append(sp(3))
            for b in s0["bullets"][:6]:
                story.append(Paragraph(f"• {b}", ST["body"]))
                story.append(sp(2))

    # ── PAGE 2: Timeline + Sections ───────────────────────────────────────────
    story.append(PageBreak())

    if viz_options.get("timeline") and timeline:
        story.append(sec(ST, "EXECUTION TIMELINE", accent))
        story.append(sp(4))
        tl_steps = [(t["action"], t["week"], t["output"],
                     {"green": accent, "blue": secondary, "orange": primary,
                      "yellow": highlight, "red": "#C62828"}.get(t.get("color","blue"), secondary))
                    for t in timeline[:8]]
        story.append(timeline_strip(tl_steps, width=CW, accent=primary))
        story.append(sp(8))

    # Sections 1–3
    for s_idx, section in enumerate(sections[1:4]):
        story.append(sec(ST, section["title"].upper(),
                         section.get("color", [primary, secondary, accent][s_idx % 3])))
        story.append(sp(3))
        if section["bullets"]:
            bullets = section["bullets"][:8]
            if len(bullets) >= 4:
                # Two columns
                mid = len(bullets) // 2
                left_ps  = [Paragraph(f"• {b}", ST["body"]) for b in bullets[:mid]]
                right_ps = [Paragraph(f"• {b}", ST["body"]) for b in bullets[mid:]]
                left_sp  = [sp(2)] * (len(left_ps) - 1)
                right_sp = [sp(2)] * (len(right_ps) - 1)
                left_items  = [item for pair in zip(left_ps,  left_sp  + [sp(0)]) for item in pair]
                right_items = [item for pair in zip(right_ps, right_sp + [sp(0)]) for item in pair]
                story.append(two_col(left_items, right_items, split=0.5))
            else:
                for b in bullets:
                    story.append(Paragraph(f"• {b}", ST["body"]))
                    story.append(sp(2))
        # Section tables
        for t_data in section.get("tables", [])[:1]:
            if len(t_data) >= 2 and len(t_data[0]) >= 2:
                h2 = t_data[0]; r2 = t_data[1:]
                w2 = [CW / len(h2)] * len(h2)
                story.append(sp(3))
                story.append(tbl(ST, h2, r2[:6], w2, secondary))
        story.append(sp(6))

    # ── PAGE 3: Risk Heat Map + Charts ────────────────────────────────────────
    if max_pages >= 3:
        story.append(PageBreak())

        if viz_options.get("heatmap") and risks:
            story.append(sec(ST, "RISK MATRIX — Impact Assessment", "#C62828"))
            story.append(sp(3))
            # Build heat map from extracted risks
            risk_streams = list({r["stream"] for r in risks})[:6]
            risk_names   = [r["risk"] for r in risks[:6]]
            heat_cells   = []
            for r in risks[:6]:
                row_cells = []
                for stream in risk_streams:
                    if r["stream"] == stream:
                        lvl = r["level"]
                        txt = ["—","Low","Med","High"][min(lvl,3)]
                    else:
                        lvl, txt = 0, "—"
                    row_cells.append((lvl, txt))
                heat_cells.append(row_cells)
            story.append(risk_heatmap(risk_streams, risk_names, heat_cells, width=CW))
            story.append(sp(3))
            story.append(color_legend([
                ("#C8E6C9","Low Risk"),
                ("#FFE082","Medium Risk"),
                ("#EF9A9A","High Risk"),
            ]))
            story.append(sp(8))

        # Sections 4–6
        for s_idx, section in enumerate(sections[4:7]):
            story.append(sec(ST, section["title"].upper(),
                             [primary, secondary, accent][s_idx % 3]))
            story.append(sp(3))
            for b in section["bullets"][:5]:
                story.append(Paragraph(f"• {b}", ST["body"]))
                story.append(sp(2))
            story.append(sp(5))

        # Tables 3–4
        for t_data in tables[2:4]:
            if len(t_data) >= 2 and len(t_data[0]) >= 2:
                h3 = t_data[0]; r3 = t_data[1:]
                w3 = [CW / len(h3)] * len(h3)
                story.append(tbl(ST, h3, r3[:6], w3, accent))
                story.append(sp(5))

    # ── PAGE 4: KPIs + Progress bars ─────────────────────────────────────────
    if max_pages >= 4:
        story.append(PageBreak())

        if viz_options.get("bars") and metrics:
            story.append(sec(ST, "KEY METRICS — Progress Overview", secondary))
            story.append(sp(4))
            bar_items = []
            for m in metrics[:6]:
                try:
                    val = float(str(m["value"]).replace(",","").replace("₹","").strip())
                    mx  = val * 1.5
                except:
                    val, mx = 50, 100
                bar_items.append((f"{m['label']} ({m['unit']})", val, mx,
                                  [primary, secondary, accent, highlight][len(bar_items) % 4]))
            if bar_items:
                story.append(progress_bars(bar_items, width=CW))
                story.append(sp(8))

        if viz_options.get("gauges"):
            story.append(sec(ST, "DELIVERY READINESS GAUGES", accent))
            story.append(sp(4))
            gauge_items = []
            for i, section in enumerate(sections[:6]):
                pct = min(0.1 + i * 0.12, 0.95)  # placeholder completion
                c   = [primary, secondary, accent, highlight, "#C62828", "#6A1B9A"][i % 6]
                gauge_items.append((section["title"][:12], pct, c))
            if gauge_items:
                story.append(gauge_row(gauge_items[:6], width=CW))
                story.append(sp(4))
                story.append(Paragraph(
                    "Note: Update gauge percentages to reflect actual completion status.",
                    ST["label"]))
                story.append(sp(8))

        # Remaining sections
        for s_idx, section in enumerate(sections[7:10]):
            story.append(sec(ST, section["title"].upper(),
                             [primary, secondary, accent][s_idx % 3]))
            story.append(sp(3))
            for b in section["bullets"][:4]:
                story.append(Paragraph(f"• {b}", ST["body"]))
                story.append(sp(2))
            story.append(sp(5))

    # ── PAGE 5: Summary + Donut + Action Plan ─────────────────────────────────
    if max_pages >= 5:
        story.append(PageBreak())

        # Donut + remaining tables side by side
        if viz_options.get("donut") and len(sections) >= 3:
            story.append(sec(ST, "SECTION OVERVIEW & COMPLETION STATUS", primary))
            story.append(sp(4))
            donut_n      = min(len(sections), 6)
            donut_vals   = [1] * donut_n
            donut_colors = [primary, secondary, accent, highlight, "#C62828", "#6A1B9A"][:donut_n]
            dn = donut_chart(donut_vals, donut_colors,
                             str(donut_n), "Sections", size=130)
            # Legend for donut
            legend_items = [(donut_colors[i], sections[i]["title"][:20])
                            for i in range(donut_n)]
            LW5 = CW * 0.32 - 4
            RW5 = CW * 0.68 - 4
            right_rows = [[s["title"][:35], f"{len(s['bullets'])} items"]
                          for s in sections[:donut_n]]
            rt = tbl(ST, ["Section", "Items"], right_rows,
                     [RW5*0.75, RW5*0.25], primary)
            story.append(two_col(
                [dn, sp(3), color_legend(legend_items[:4], width=LW5)],
                [sp(6), rt],
                split=0.32
            ))
            story.append(sp(8))

        # Final action items from last sections
        remaining = sections[10:]
        if not remaining:
            remaining = sections[-2:] if len(sections) >= 2 else sections

        for section in remaining[:2]:
            story.append(sec(ST, section["title"].upper(), accent))
            story.append(sp(3))
            for b in section["bullets"][:5]:
                story.append(Paragraph(f"• {b}", ST["body"]))
                story.append(sp(2))
            story.append(sp(5))

        # Final summary callout
        story.append(sp(4))
        story.append(box(ST,
            f"Report generated from: {filename}  ·  Style: {report_style}  ·  "
            f"Pages: {max_pages}  ·  Built with VentureDoc",
            bg="orange", border="orange"))
        story.append(sp(6))

        # Final metric cards
        if viz_options.get("metrics"):
            story.append(metric_cards([
                ("Pages",      str(max_pages), "A4 Pages",    primary),
                ("Sections",   str(len(sections)), "Total",   secondary),
                ("Visuals",    str(sum(viz_options.values())), "Chart Types", accent),
                ("Format",     "A4",           "PDF",         highlight),
                ("Cost",       "₹0",           "Free",        "#2E7D32"),
            ], primary))

    # ── Build PDF ─────────────────────────────────────────────────────────────
    buf = io.BytesIO()
    doc = SimpleDocTemplate(
        buf, pagesize=A4,
        leftMargin=LM, rightMargin=RM,
        topMargin=TM, bottomMargin=BM,
    )
    doc.build(story)
    return buf.getvalue()
