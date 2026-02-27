import streamlit as st
import io
import os
import tempfile
from pdf_engine import generate_pdf_from_content
from docx_parser import parse_docx

# ── Page config ───────────────────────────────────────────────────────────────
st.set_page_config(
    page_title="VentureDoc — PDF Report Generator",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="collapsed"
)

# ── Custom CSS ─────────────────────────────────────────────────────────────────
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=DM+Serif+Display:ital@0;1&family=DM+Sans:opsz,wght@9..40,300;9..40,400;9..40,500;9..40,600;9..40,700&family=JetBrains+Mono:wght@400;600&display=swap');

/* ── Global ── */
html, body, [class*="css"] {
    font-family: 'DM Sans', sans-serif !important;
}

.stApp {
    background: #0F1117;
    color: #E8EAF0;
}

/* Hide default streamlit elements */
#MainMenu, footer, header { visibility: hidden; }
.block-container { padding-top: 2rem !important; padding-bottom: 4rem !important; max-width: 900px !important; }

/* ── Hero header ── */
.hero {
    background: linear-gradient(135deg, #0F1117 0%, #161B27 100%);
    border: 1px solid rgba(232,97,26,0.15);
    border-radius: 20px;
    padding: 40px 44px;
    margin-bottom: 28px;
    position: relative;
    overflow: hidden;
}

.hero::before {
    content: '';
    position: absolute;
    top: -60px; right: -60px;
    width: 240px; height: 240px;
    background: radial-gradient(circle, rgba(232,97,26,0.12) 0%, transparent 70%);
    pointer-events: none;
}

.hero::after {
    content: '';
    position: absolute;
    bottom: -40px; left: -40px;
    width: 180px; height: 180px;
    background: radial-gradient(circle, rgba(21,101,192,0.08) 0%, transparent 70%);
    pointer-events: none;
}

.hero-logo {
    font-family: 'DM Serif Display', serif !important;
    font-size: 36px !important;
    color: #fff !important;
    margin: 0 0 8px 0 !important;
    line-height: 1.1 !important;
}

.hero-logo span { color: #E8611A; }

.hero-tag {
    font-size: 14px;
    color: #7B8194;
    line-height: 1.6;
    max-width: 520px;
    margin-bottom: 20px;
}

.badge-row { display: flex; gap: 8px; flex-wrap: wrap; margin-top: 4px; }

.badge {
    font-family: 'JetBrains Mono', monospace;
    font-size: 10px;
    padding: 4px 12px;
    border-radius: 100px;
    border: 1px solid;
    letter-spacing: 0.05em;
    text-transform: uppercase;
    display: inline-block;
}
.badge-o { color: #E8611A; border-color: rgba(232,97,26,0.4); background: rgba(232,97,26,0.08); }
.badge-b { color: #42A5F5; border-color: rgba(66,165,245,0.4); background: rgba(66,165,245,0.08); }
.badge-g { color: #66BB6A; border-color: rgba(102,187,106,0.4); background: rgba(102,187,106,0.08); }

/* ── Cards ── */
.card {
    background: #161B27;
    border: 1px solid rgba(255,255,255,0.07);
    border-radius: 16px;
    padding: 24px;
    margin-bottom: 16px;
    transition: border-color 0.2s;
}

.card:hover { border-color: rgba(232,97,26,0.2); }

.card-title {
    font-size: 11px;
    font-weight: 600;
    text-transform: uppercase;
    letter-spacing: 0.1em;
    color: #7B8194;
    margin-bottom: 16px;
    font-family: 'JetBrains Mono', monospace !important;
}

/* ── Feature grid ── */
.feat-grid {
    display: grid;
    grid-template-columns: repeat(3, 1fr);
    gap: 12px;
    margin-bottom: 28px;
}

.feat {
    background: #161B27;
    border: 1px solid rgba(255,255,255,0.06);
    border-radius: 12px;
    padding: 16px;
}

.feat-icon { font-size: 22px; margin-bottom: 8px; }
.feat h4 { font-size: 12px; font-weight: 600; color: #fff; margin-bottom: 4px; }
.feat p  { font-size: 11px; color: #7B8194; line-height: 1.5; margin: 0; }

/* ── Steps ── */
.steps-row {
    display: grid;
    grid-template-columns: repeat(4, 1fr);
    gap: 10px;
    margin-bottom: 28px;
}

.step {
    background: #161B27;
    border: 1px solid rgba(255,255,255,0.06);
    border-radius: 12px;
    padding: 16px 12px;
    text-align: center;
}

.step-num {
    font-family: 'DM Serif Display', serif;
    font-size: 32px;
    color: #E8611A;
    opacity: 0.35;
    line-height: 1;
    margin-bottom: 8px;
}

.step h4 { font-size: 12px; font-weight: 600; color: #fff; margin-bottom: 4px; }
.step p  { font-size: 11px; color: #7B8194; line-height: 1.5; margin: 0; }

/* ── File uploader override ── */
[data-testid="stFileUploader"] {
    background: rgba(255,255,255,0.02) !important;
    border: 2px dashed rgba(255,255,255,0.12) !important;
    border-radius: 14px !important;
    padding: 8px !important;
}

[data-testid="stFileUploader"]:hover {
    border-color: rgba(232,97,26,0.5) !important;
}

/* ── Selectbox ── */
[data-testid="stSelectbox"] > div > div {
    background: rgba(255,255,255,0.04) !important;
    border: 1px solid rgba(255,255,255,0.1) !important;
    border-radius: 10px !important;
    color: #E8EAF0 !important;
}

/* ── Button ── */
.stButton > button {
    width: 100%;
    background: linear-gradient(135deg, #E8611A 0%, #c45516 100%) !important;
    color: white !important;
    border: none !important;
    border-radius: 12px !important;
    padding: 14px 28px !important;
    font-size: 15px !important;
    font-weight: 700 !important;
    font-family: 'DM Sans', sans-serif !important;
    letter-spacing: 0.01em !important;
    box-shadow: 0 8px 32px rgba(232,97,26,0.35) !important;
    transition: all 0.25s !important;
    height: 54px !important;
}

.stButton > button:hover {
    box-shadow: 0 12px 40px rgba(232,97,26,0.55) !important;
    transform: translateY(-1px) !important;
}

/* ── Download button ── */
[data-testid="stDownloadButton"] > button {
    width: 100%;
    background: linear-gradient(135deg, #2E7D32 0%, #1B5E20 100%) !important;
    color: white !important;
    border: none !important;
    border-radius: 12px !important;
    padding: 14px 28px !important;
    font-size: 15px !important;
    font-weight: 700 !important;
    box-shadow: 0 8px 32px rgba(46,125,50,0.35) !important;
    height: 54px !important;
}

/* ── Success box ── */
.success-box {
    background: rgba(46,125,50,0.1);
    border: 1px solid rgba(46,125,50,0.3);
    border-radius: 14px;
    padding: 20px 24px;
    margin: 16px 0;
    display: flex;
    align-items: center;
    gap: 16px;
}

.success-icon { font-size: 32px; }
.success-text h3 { font-size: 16px; font-weight: 700; color: #fff; margin-bottom: 4px; }
.success-text p  { font-size: 13px; color: #7B8194; margin: 0; }

/* ── Progress ── */
.stProgress > div > div > div { background: linear-gradient(90deg, #E8611A, #F9A825) !important; border-radius: 100px !important; }
[data-testid="stProgressBar"] { border-radius: 100px !important; background: rgba(255,255,255,0.05) !important; }

/* ── Status text ── */
.status-row {
    display: flex;
    align-items: center;
    gap: 10px;
    padding: 6px 0;
    font-size: 13px;
    color: #7B8194;
    transition: color 0.3s;
}
.status-row.active { color: #E8EAF0; }
.status-row.done   { color: #66BB6A; }
.dot { width: 8px; height: 8px; border-radius: 50%; background: rgba(255,255,255,0.1); flex-shrink: 0; }
.dot.active { background: #E8611A; }
.dot.done   { background: #66BB6A; }

/* ── Divider ── */
.hdivider {
    height: 1px;
    background: rgba(255,255,255,0.07);
    margin: 24px 0;
}

/* ── Labels ── */
.stSelectbox label, .stFileUploader label {
    font-size: 11px !important;
    font-weight: 600 !important;
    text-transform: uppercase !important;
    letter-spacing: 0.08em !important;
    color: #7B8194 !important;
    font-family: 'JetBrains Mono', monospace !important;
}

/* ── Theme swatches ── */
.theme-row { display: flex; gap: 10px; margin-top: 8px; flex-wrap: wrap; }
.swatch-demo {
    width: 36px; height: 36px;
    border-radius: 8px;
    cursor: pointer;
    display: inline-block;
    border: 2px solid transparent;
}

/* ── Info box ── */
.info-box {
    background: rgba(21,101,192,0.08);
    border: 1px solid rgba(21,101,192,0.2);
    border-radius: 12px;
    padding: 14px 18px;
    font-size: 12px;
    color: #7B8194;
    line-height: 1.7;
    margin-bottom: 20px;
}
.info-box strong { color: #E8EAF0; }

/* ── Stat strip ── */
.stat-strip {
    display: grid;
    grid-template-columns: repeat(5, 1fr);
    gap: 10px;
    margin: 20px 0;
}
.stat {
    background: #161B27;
    border: 1px solid rgba(255,255,255,0.06);
    border-radius: 10px;
    padding: 14px 10px;
    text-align: center;
}
.stat-val { font-family: 'DM Serif Display', serif; font-size: 22px; color: #E8611A; }
.stat-lbl { font-size: 10px; color: #7B8194; margin-top: 4px; text-transform: uppercase; letter-spacing: 0.06em; font-family: 'JetBrains Mono', monospace; }
</style>
""", unsafe_allow_html=True)


# ── Hero Header ───────────────────────────────────────────────────────────────
st.markdown("""
<div class="hero">
  <p class="hero-logo">Venture<span>Doc</span> <span style="font-size:24px">📊</span></p>
  <p class="hero-tag">Upload any business document and get a professional A4 PDF report — with charts, risk heat maps, timelines, gauges, and consulting-grade layout. Instantly. No API key needed.</p>
  <div class="badge-row">
    <span class="badge badge-o">A4 Exact Fit</span>
    <span class="badge badge-b">Visual Charts</span>
    <span class="badge badge-g">5 Pages Max</span>
    <span class="badge badge-o">Risk Heat Maps</span>
    <span class="badge badge-b">Timeline Strips</span>
    <span class="badge badge-g">Zero Cost</span>
  </div>
</div>
""", unsafe_allow_html=True)

# ── How it works ──────────────────────────────────────────────────────────────
st.markdown("""
<div class="steps-row">
  <div class="step"><div class="step-num">01</div><h4>Upload .docx</h4><p>Drop your venture plan, stream doc, or playbook</p></div>
  <div class="step"><div class="step-num">02</div><h4>Pick Settings</h4><p>Choose style, pages & colour theme</p></div>
  <div class="step"><div class="step-num">03</div><h4>Generate</h4><p>PDF engine builds charts, tables & layout</p></div>
  <div class="step"><div class="step-num">04</div><h4>Download</h4><p>Get your polished A4 PDF in seconds</p></div>
</div>
""", unsafe_allow_html=True)

# ── What's included ───────────────────────────────────────────────────────────
st.markdown("""
<div class="feat-grid">
  <div class="feat"><div class="feat-icon">📈</div><h4>Progress Bar Charts</h4><p>Timelines, weights and exposure levels as visual bars</p></div>
  <div class="feat"><div class="feat-icon">🎯</div><h4>Gauge Indicators</h4><p>Semi-circle gauges showing current vs target for KPIs</p></div>
  <div class="feat"><div class="feat-icon">🟥</div><h4>Risk Heat Maps</h4><p>Color-coded matrix (Green/Amber/Red) across streams</p></div>
  <div class="feat"><div class="feat-icon">🕐</div><h4>Timeline Strips</h4><p>Week-by-week execution roadmap with milestones</p></div>
  <div class="feat"><div class="feat-icon">🍩</div><h4>Donut Charts</h4><p>Stream status distribution and completion ratios</p></div>
  <div class="feat"><div class="feat-icon">📊</div><h4>Metric Cards</h4><p>Key numbers as bold visual stat blocks with color accents</p></div>
</div>
""", unsafe_allow_html=True)

st.markdown('<div class="hdivider"></div>', unsafe_allow_html=True)

# ── Upload & Settings ─────────────────────────────────────────────────────────
col_left, col_right = st.columns([1.1, 0.9], gap="large")

with col_left:
    st.markdown('<div class="card-title">📁 Upload Document</div>', unsafe_allow_html=True)

    uploaded = st.file_uploader(
        "Upload your .docx file",
        type=["docx", "txt", "md"],
        accept_multiple_files=False,
        label_visibility="collapsed",
        help="Supports Venture Plans, Stream Overviews, Deliverable Playbooks"
    )

    if uploaded:
        size_kb = len(uploaded.getvalue()) // 1024
        st.markdown(f"""
        <div style="display:flex;align-items:center;gap:12px;background:rgba(46,125,50,0.08);
        border:1px solid rgba(46,125,50,0.25);border-radius:10px;padding:12px 16px;margin-top:10px">
          <span style="font-size:24px">📄</span>
          <div>
            <div style="font-size:13px;font-weight:600;color:#fff">{uploaded.name}</div>
            <div style="font-size:11px;color:#7B8194;font-family:JetBrains Mono,monospace">
              {uploaded.type.split('.')[-1].upper()} · {size_kb} KB
            </div>
          </div>
          <span style="margin-left:auto;color:#66BB6A;font-size:18px">✓</span>
        </div>
        """, unsafe_allow_html=True)

    st.markdown('<br>', unsafe_allow_html=True)
    st.markdown('<div class="card-title">⚙️ Settings</div>', unsafe_allow_html=True)

    company_name = st.text_input(
        "Company Name",
        placeholder="e.g. Zeus Engitech",
        label_visibility="visible"
    )

    report_style = st.selectbox(
        "Report Style",
        ["Bain Consulting Style", "McKinsey Style", "Executive Summary", "Operational Deep-Dive"],
        label_visibility="visible"
    )

    max_pages = st.selectbox(
        "Max Pages",
        ["5 Pages (Recommended)", "3 Pages (Executive)", "8 Pages (Detailed)"],
        label_visibility="visible"
    )
    max_pages_num = int(max_pages.split()[0])

with col_right:
    st.markdown('<div class="card-title">🎨 Colour Theme</div>', unsafe_allow_html=True)

    THEMES = {
        "🔶 Zeus — Orange + Blue":    {"primary": "#E8611A", "secondary": "#1565C0", "accent": "#2E7D32", "highlight": "#F9A825"},
        "🟢 Emerald — Green + Yellow": {"primary": "#2E7D32", "secondary": "#F9A825", "accent": "#1565C0", "highlight": "#E8611A"},
        "🔵 Sapphire — Blue + Red":   {"primary": "#1565C0", "secondary": "#C62828", "accent": "#2E7D32", "highlight": "#F9A825"},
        "⚫ Slate — Professional Grey":{"primary": "#37474F", "secondary": "#78909C", "accent": "#546E7A", "highlight": "#90A4AE"},
        "🟣 Violet — Purple + Orange": {"primary": "#6A1B9A", "secondary": "#E8611A", "accent": "#1565C0", "highlight": "#F9A825"},
        "🩵 Teal — Green + Blue":      {"primary": "#00695C", "secondary": "#1565C0", "accent": "#2E7D32", "highlight": "#E8611A"},
    }

    theme_name = st.selectbox(
        "Select Theme",
        list(THEMES.keys()),
        label_visibility="collapsed"
    )
    theme = THEMES[theme_name]

    # Theme preview strip
    p, s, a, h = theme["primary"], theme["secondary"], theme["accent"], theme["highlight"]
    st.markdown(f"""
    <div style="display:flex;gap:6px;margin:10px 0 20px">
      <div style="flex:1;height:32px;background:{p};border-radius:6px"></div>
      <div style="flex:1;height:32px;background:{s};border-radius:6px"></div>
      <div style="flex:1;height:32px;background:{a};border-radius:6px"></div>
      <div style="flex:1;height:32px;background:{h};border-radius:6px"></div>
    </div>
    """, unsafe_allow_html=True)

    st.markdown('<div class="card-title" style="margin-top:8px">📋 Document Type</div>', unsafe_allow_html=True)

    doc_type = st.selectbox(
        "Document Type",
        ["Auto-Detect", "Venture Plan", "Streams Overview", "Deliverable Playbook", "Strategy Report", "Other Business Doc"],
        label_visibility="collapsed"
    )

    st.markdown('<div class="card-title" style="margin-top:20px">📊 Visualizations to Include</div>', unsafe_allow_html=True)

    col_v1, col_v2 = st.columns(2)
    with col_v1:
        inc_gauges   = st.checkbox("Gauge Charts",    value=True)
        inc_timeline = st.checkbox("Timeline Strip",  value=True)
        inc_heatmap  = st.checkbox("Risk Heat Map",   value=True)
    with col_v2:
        inc_donut    = st.checkbox("Donut Charts",    value=True)
        inc_bars     = st.checkbox("Progress Bars",   value=True)
        inc_metrics  = st.checkbox("Metric Cards",    value=True)

    viz_options = {
        "gauges": inc_gauges, "timeline": inc_timeline, "heatmap": inc_heatmap,
        "donut": inc_donut, "bars": inc_bars, "metrics": inc_metrics
    }

# ── Generate Button ───────────────────────────────────────────────────────────
st.markdown('<div class="hdivider"></div>', unsafe_allow_html=True)

gen_col, _ = st.columns([1, 0.001])
with gen_col:
    generate = st.button(
        "⚡  Generate PDF Report",
        disabled=(uploaded is None),
        use_container_width=True
    )

if uploaded is None:
    st.markdown("""
    <div style="text-align:center;color:#7B8194;font-size:13px;margin-top:8px">
      Upload a .docx file above to enable generation
    </div>
    """, unsafe_allow_html=True)

# ── Generation Flow ───────────────────────────────────────────────────────────
if generate and uploaded:
    st.markdown('<div class="hdivider"></div>', unsafe_allow_html=True)
    st.markdown('<div class="card-title">⏳ Generating your report...</div>', unsafe_allow_html=True)

    STEPS = [
        ("📖", "Reading document content"),
        ("🔍", "Parsing sections and structure"),
        ("📊", "Building charts and visualizations"),
        ("📐", "Laying out A4 pages"),
        ("🖨️", "Rendering PDF"),
        ("✅", "Done!"),
    ]

    progress_bar = st.progress(0)
    status_placeholder = st.empty()

    def update_status(step_idx):
        html = ""
        for i, (icon, label) in enumerate(STEPS):
            if i < step_idx:
                cls = "done"; dot_cls = "done"
                prefix = "✓"
            elif i == step_idx:
                cls = "active"; dot_cls = "active"
                prefix = icon
            else:
                cls = ""; dot_cls = ""
                prefix = icon
            html += f'<div class="status-row {cls}"><div class="dot {dot_cls}"></div>{prefix} {label}</div>'
        status_placeholder.markdown(html, unsafe_allow_html=True)
        progress_bar.progress((step_idx) / (len(STEPS) - 1))

    try:
        update_status(0)

        # Step 1: Parse the document
        import time
        time.sleep(0.3)
        update_status(1)

        file_bytes = uploaded.getvalue()
        filename   = uploaded.name

        parsed = parse_docx(file_bytes, filename)

        update_status(2)
        time.sleep(0.3)
        update_status(3)

        # Step 2: Generate PDF
        pdf_bytes = generate_pdf_from_content(
            parsed_data   = parsed,
            company_name  = company_name or parsed.get("company", "Company"),
            report_style  = report_style,
            max_pages     = max_pages_num,
            theme         = theme,
            doc_type      = doc_type,
            viz_options   = viz_options,
            filename      = filename,
        )

        update_status(4)
        time.sleep(0.2)
        update_status(5)
        progress_bar.progress(1.0)

        # ── Success ──
        pdf_filename = filename.rsplit(".", 1)[0] + "_report.pdf"

        st.markdown(f"""
        <div class="success-box">
          <div class="success-icon">🎉</div>
          <div class="success-text">
            <h3>Report Ready!</h3>
            <p>{pdf_filename} · A4 PDF · {max_pages_num} pages · {len(pdf_bytes)//1024} KB</p>
          </div>
        </div>
        """, unsafe_allow_html=True)

        st.download_button(
            label="⬇️  Download PDF Report",
            data=pdf_bytes,
            file_name=pdf_filename,
            mime="application/pdf",
            use_container_width=True
        )

        # Stats
        st.markdown(f"""
        <div class="stat-strip">
          <div class="stat"><div class="stat-val">{max_pages_num}</div><div class="stat-lbl">Pages</div></div>
          <div class="stat"><div class="stat-val">A4</div><div class="stat-lbl">Format</div></div>
          <div class="stat"><div class="stat-val">{len(pdf_bytes)//1024}KB</div><div class="stat-lbl">File Size</div></div>
          <div class="stat"><div class="stat-val">6+</div><div class="stat-lbl">Chart Types</div></div>
          <div class="stat"><div class="stat-val">0</div><div class="stat-lbl">Cost</div></div>
        </div>
        """, unsafe_allow_html=True)

    except Exception as e:
        st.markdown(f"""
        <div style="background:rgba(198,40,40,0.1);border:1px solid rgba(198,40,40,0.3);
        border-radius:12px;padding:16px 20px;color:#EF5350;font-size:13px;margin-top:16px">
          ⚠️ <strong>Error:</strong> {str(e)}
        </div>
        """, unsafe_allow_html=True)

# ── Footer ────────────────────────────────────────────────────────────────────
st.markdown("""
<div style="margin-top:60px;padding-top:24px;border-top:1px solid rgba(255,255,255,0.07);
text-align:center;font-size:12px;color:#7B8194;line-height:2">
  VentureDoc · Built with Python + ReportLab · No API key · No data stored · Free forever<br>
  <span style="opacity:0.5">Upload → Parse → Generate → Download. Files processed locally, never stored.</span>
</div>
""", unsafe_allow_html=True)
