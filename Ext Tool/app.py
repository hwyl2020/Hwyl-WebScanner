import streamlit as st
import requests
from bs4 import BeautifulSoup
from groq import Groq
import pandas as pd
import json
import re
import io
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

# ══════════════════════════════════════════════════════════════════════════════
#  DEVELOPER CONFIG
# ══════════════════════════════════════════════════════════════════════════════
GROQ_API_KEY = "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"   # ← paste your Groq key here
# ══════════════════════════════════════════════════════════════════════════════

st.set_page_config(page_title="Hwyl WebScanner", page_icon="⚡", layout="centered")

st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Cabinet+Grotesk:wght@400;500;700;800;900&family=JetBrains+Mono:wght@400;500&display=swap');

*, *::before, *::after { box-sizing: border-box; margin: 0; padding: 0; }

html, body, [class*="css"], .stApp {
    font-family: 'Cabinet Grotesk', sans-serif !important;
    background: #EEF2FF !important;
    color: #0F1733 !important;
}

/* Kill ALL streamlit padding/margins/whitespace */
#MainMenu, footer, header, .stDeployButton { visibility: hidden !important; display: none !important; }
.block-container { padding: 0 !important; max-width: 680px !important; margin: 0 auto !important; }
.element-container { margin: 0 !important; padding: 0 !important; }
.stVerticalBlock { gap: 0 !important; }
div[data-testid="stVerticalBlock"] > div { margin-bottom: 0 !important; }

/* ── Full page wrapper ── */
.page {
    min-height: 100vh;
    background: #EEF2FF;
    padding: 0 1.5rem 4rem;
}

/* ── Nav bar ── */
.navbar {
    display: flex; align-items: center; justify-content: space-between;
    padding: 1.4rem 0 1.2rem;
    border-bottom: 1px solid rgba(37,99,235,0.1);
    margin-bottom: 2.8rem;
}
.nav-logo {
    font-size: 1.15rem; font-weight: 900; letter-spacing: -0.02em; color: #0F1733;
}
.nav-logo span { color: #2563EB; }
.nav-pill {
    background: #DBEAFE; color: #1D4ED8;
    font-family: 'JetBrains Mono', monospace;
    font-size: 0.68rem; font-weight: 500;
    padding: 0.3rem 0.85rem; border-radius: 999px;
    letter-spacing: 0.06em;
}

/* ── Hero section ── */
.hero {
    margin-bottom: 3rem;
}
.hero-eyebrow {
    display: inline-flex; align-items: center; gap: 0.5rem;
    font-family: 'JetBrains Mono', monospace;
    font-size: 0.72rem; font-weight: 500; color: #2563EB;
    letter-spacing: 0.1em; text-transform: uppercase;
    margin-bottom: 1rem;
}
.hero-eyebrow::before {
    content: ''; display: block;
    width: 24px; height: 2px; background: #2563EB; border-radius: 2px;
}
.hero-h1 {
    font-size: clamp(2.4rem, 6vw, 3.6rem);
    font-weight: 900; letter-spacing: -0.04em; line-height: 1.05;
    color: #0F1733; margin-bottom: 1.1rem;
}
.hero-h1 .blue { color: #2563EB; }
.hero-h1 .light { color: #93C5FD; }
.hero-desc {
    font-size: 1.05rem; color: #4B5A8A; font-weight: 400;
    line-height: 1.65; max-width: 480px;
}

/* ── Input section ── */
.input-section {
    # background: #ffffff;
    # border-radius: 20px;
    padding: 0.2rem;
    # border: 1px solid #DBEAFE;
    # box-shadow: 0 8px 40px rgba(37,99,235,0.08), 0 1px 3px rgba(37,99,235,0.06);
    margin-bottom: 1.5rem;
    position: relative;
    overflow: hidden;
}
.input-section::before {
    content: '';
    position: absolute; top: 0; left: 0; right: 0; height: 3px;
    # background: linear-gradient(90deg, #2563EB, #60A5FA, #2563EB);
}
.input-label {
    font-family: 'JetBrains Mono', monospace;
    font-size: 0.7rem; font-weight: 500; color: #93A8D8;
    letter-spacing: 0.1em; text-transform: uppercase;
    margin-bottom: 0.6rem; display: flex; align-items: center; gap: 0.4rem;
}

.stTextInput { margin-bottom: 0 !important; }
.stTextInput > div { margin: 0 !important; }
.stTextInput > div > div > input {
    background: #F5F8FF !important;
    border: 1.5px solid #DBEAFE !important;
    border-radius: 12px !important;
    color: #0F1733 !important;
    font-family: 'JetBrains Mono', monospace !important;
    font-size: 0.88rem !important;
    padding: 0.85rem 1.1rem !important;
    width: 100% !important;
    transition: all 0.2s ease !important;
    margin-bottom: 0 !important;
}
.stTextInput > div > div > input:focus {
    border-color: #2563EB !important;
    background: #ffffff !important;
    box-shadow: 0 0 0 4px rgba(37,99,235,0.08) !important;
    outline: none !important;
}
.stTextInput > div > div > input::placeholder { color: #A8B8D8 !important; }
.stTextInput > label { display: none !important; }

/* ── Button ── */
.stButton { margin-top: 1rem !important; }
.stButton > button {
    background: #0F1733 !important;
    color: #ffffff !important;
    font-family: 'Cabinet Grotesk', sans-serif !important;
    font-weight: 700 !important; font-size: 0.95rem !important;
    border: none !important; border-radius: 12px !important;
    padding: 0.85rem 2rem !important; width: 100% !important;
    cursor: pointer !important;
    transition: all 0.2s ease !important;
    letter-spacing: -0.01em !important;
    position: relative !important;
}
.stButton > button:hover {
    background: #2563EB !important;
    transform: translateY(-2px) !important;
    box-shadow: 0 8px 24px rgba(37,99,235,0.35) !important;
}

/* ── Status ── */
.s-card {
    border-radius: 12px; padding: 0.85rem 1.1rem;
    font-family: 'JetBrains Mono', monospace; font-size: 0.8rem;
    display: flex; align-items: flex-start; gap: 0.7rem; line-height: 1.5;
    margin: 0.5rem 0;
}
.s-ok  { background: #F0FDF4; border: 1px solid #BBF7D0; color: #166534; }
.s-err { background: #FEF2F2; border: 1px solid #FECACA; color: #991B1B; }

/* ── Step badge ── */
.step-b {
    display: inline-flex; align-items: center; gap: 0.5rem;
    font-family: 'JetBrains Mono', monospace; font-size: 0.68rem; font-weight: 600;
    color: #2563EB; letter-spacing: 0.08em; text-transform: uppercase;
    margin: 1rem 0 0.4rem;
}
.step-dot { width: 6px; height: 6px; background: #2563EB; border-radius: 50%; animation: pulse 1.5s infinite; }
@keyframes pulse { 0%,100%{opacity:1;transform:scale(1)} 50%{opacity:0.5;transform:scale(0.8)} }

/* ── Results section ── */
.results-wrap {
    background: #ffffff;
    border-radius: 20px;
    padding: 2rem;
    border: 1px solid #DBEAFE;
    box-shadow: 0 8px 40px rgba(37,99,235,0.08);
    margin-top: 1.5rem;
    position: relative; overflow: hidden;
}
.results-wrap::before {
    content: '';
    position: absolute; top: 0; left: 0; right: 0; height: 3px;
    background: linear-gradient(90deg, #10B981, #34D399, #10B981);
}
.results-title {
    font-size: 1rem; font-weight: 800; color: #0F1733;
    letter-spacing: -0.02em; margin-bottom: 1.25rem;
}

/* ── Metric row ── */
.m-row { display: grid; grid-template-columns: repeat(3, 1fr); gap: 0.85rem; margin-bottom: 1.25rem; }
.m-tile {
    background: #F5F8FF; border: 1px solid #DBEAFE;
    border-radius: 12px; padding: 1rem; text-align: center;
}
.m-val { font-size: 1.8rem; font-weight: 900; color: #2563EB; line-height: 1; letter-spacing: -0.03em; }
.m-lbl { font-family: 'JetBrains Mono', monospace; font-size: 0.65rem; color: #93A8D8; margin-top: 0.25rem; text-transform: uppercase; letter-spacing: 0.08em; }

/* ── Fields tag ── */
.f-wrap {
    background: #F5F8FF; border: 1px solid #DBEAFE; border-radius: 10px;
    padding: 0.75rem 1rem; margin-bottom: 1.25rem;
    font-family: 'JetBrains Mono', monospace; font-size: 0.75rem; color: #4B6CB7; line-height: 1.7;
}
.f-label { color: #A8B8D8; font-size: 0.65rem; text-transform: uppercase; letter-spacing: 0.1em; display: block; margin-bottom: 0.2rem; }

/* ── Download button ── */
.stDownloadButton { margin-top: 1.25rem !important; }
.stDownloadButton > button {
    background: linear-gradient(135deg, #2563EB, #1D4ED8) !important;
    color: #ffffff !important;
    font-family: 'Cabinet Grotesk', sans-serif !important; font-weight: 700 !important;
    border: none !important; border-radius: 12px !important;
    width: 100% !important; font-size: 0.95rem !important;
    padding: 0.85rem 2rem !important;
    box-shadow: 0 4px 18px rgba(37,99,235,0.3) !important;
    transition: all 0.2s !important;
}
.stDownloadButton > button:hover {
    transform: translateY(-2px) !important;
    box-shadow: 0 8px 28px rgba(37,99,235,0.4) !important;
}

/* ── Dataframe ── */
.stDataFrame { border-radius: 10px !important; overflow: hidden !important; }
[data-testid="stDataFrame"] { border: 1px solid #DBEAFE !important; border-radius: 10px !important; }

/* ── Footer ── */
.ft {
    margin-top: 3rem; padding-top: 1.5rem;
    border-top: 1px solid #DBEAFE;
    display: flex; align-items: center; justify-content: space-between;
    font-family: 'JetBrains Mono', monospace; font-size: 0.68rem; color: #93A8D8;
}
.ft-right { display: flex; gap: 1.2rem; }

/* ── Spinner override ── */
.stSpinner > div { border-top-color: #2563EB !important; }
</style>
""", unsafe_allow_html=True)


# ── Helpers ───────────────────────────────────────────────────────────────────

def fetch_page_text(url: str) -> tuple[str, str]:
    headers = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"}
    resp = requests.get(url, headers=headers, timeout=15)
    resp.raise_for_status()
    soup = BeautifulSoup(resp.text, "html.parser")
    title = soup.title.string.strip() if soup.title else url
    for tag in soup(["script", "style", "nav", "footer", "head", "iframe", "noscript"]):
        tag.decompose()
    lines = [l.strip() for l in soup.get_text(separator="\n").splitlines() if l.strip()]
    return "\n".join(lines), title


def extract_data_with_groq(page_text: str) -> list[dict]:
    client = Groq(api_key=GROQ_API_KEY)
    prompt = f"""You are a data extraction expert. Below is the text content of a webpage.

Your job:
1. Identify the main repeating structured data (e.g. faculty, staff, products, events, jobs, etc.)
2. Extract ALL entries as a JSON array of objects
3. Each object must have consistent keys across all entries
4. Use clean key names (e.g. "name", "title", "email", "department", "phone", "location")
5. If a field is missing for an entry, use null
6. Return ONLY valid JSON — no explanation, no markdown, no code fences

Webpage content:
\"\"\"
{page_text[:12000]}
\"\"\"

Return only a JSON array like: [{{"key": "value"}}, ...]"""

    response = client.chat.completions.create(
        model="llama-3.3-70b-versatile",
        messages=[{"role": "user", "content": prompt}],
        temperature=0.1,
        max_tokens=4000,
    )
    raw = response.choices[0].message.content.strip()
    raw = re.sub(r"^```json|^```|```$", "", raw, flags=re.MULTILINE).strip()
    return json.loads(raw)


def build_excel(data: list[dict]) -> bytes:
    df = pd.DataFrame(data)
    df.columns = [col.replace("_", " ").title() for col in df.columns]
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Extracted Data")
        ws = writer.sheets["Extracted Data"]
        thin   = Side(style="thin", color="DBEAFE")
        border = Border(left=thin, right=thin, top=thin, bottom=thin)
        for cell in ws[1]:
            cell.font      = Font(name="Arial", bold=True, color="FFFFFF", size=11)
            cell.fill      = PatternFill("solid", start_color="2563EB")
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border    = border
        ws.row_dimensions[1].height = 30
        alt_fill = PatternFill("solid", start_color="EEF2FF")
        for row_idx, row in enumerate(ws.iter_rows(min_row=2), start=2):
            for cell in row:
                cell.font      = Font(name="Arial", size=10, color="0F1733")
                cell.alignment = Alignment(vertical="center", wrap_text=True)
                cell.border    = border
                if row_idx % 2 == 0:
                    cell.fill = alt_fill
            ws.row_dimensions[row_idx].height = 20
        for col in ws.columns:
            max_len = max((len(str(c.value)) if c.value else 0) for c in col)
            ws.column_dimensions[col[0].column_letter].width = min(max(max_len + 3, 14), 42)
        ws.freeze_panes = "A2"
    buf.seek(0)
    return buf.read()


# ── PAGE ──────────────────────────────────────────────────────────────────────

#st.markdown('<div class="page">', unsafe_allow_html=True)

# Navbar
st.markdown("""
<div class="navbar">
    <div class="nav-logo">Hwyl<span>WebScanner</span></div>
</div>
""", unsafe_allow_html=True)

# Hero
st.markdown("""
<div class="hero">
    <div class="hero-h1">Turn any webpage<br>into <span class="blue">clean</span> <span class="light">Excel</span> data.</div>
    <div class="hero-desc">Paste a link to any directory, listing, or table page.Hwyl Web Scanner reads it intelligently and exports every record as a perfectly structured spreadsheet.</div>
</div>
""", unsafe_allow_html=True)

# Input card
st.markdown("""
<div class="input-section">
    <div class="input-label">🔗 &nbsp;Target URL</div>
""", unsafe_allow_html=True)

url = st.text_input(
    "url",
    placeholder="https://example.com/faculty  ·  any listing or directory page",
    label_visibility="collapsed"
)

st.markdown('</div>', unsafe_allow_html=True)

extract_btn = st.button("Extract & Download Excel")

# ── Pipeline ──────────────────────────────────────────────────────────────────

if extract_btn:
    if not url.strip():
        st.markdown('<div class="s-card s-err">⚠️&nbsp; Please paste a valid URL to continue.</div>', unsafe_allow_html=True)
        st.stop()

    if GROQ_API_KEY == "gsk_your_groq_api_key_here":
        st.markdown('<div class="s-card s-err">🔑&nbsp; Developer: set your GROQ_API_KEY at the top of app.py</div>', unsafe_allow_html=True)
        st.stop()

    # Step 1
    st.markdown('<div class="step-b"><span class="step-dot"></span>STEP 1 / 3 &nbsp;— Fetching page</div>', unsafe_allow_html=True)
    with st.spinner(""):
        try:
            page_text, page_title = fetch_page_text(url.strip())
            st.markdown(f'<div class="s-card s-ok"> &nbsp;Fetched &nbsp;<b>{page_title}</b> &nbsp;·&nbsp; {len(page_text):,} chars</div>', unsafe_allow_html=True)
        except Exception as e:
            st.markdown(f'<div class="s-card s-err"> &nbsp;Could not fetch page — {e}</div>', unsafe_allow_html=True)
            st.stop()

    # Step 2
    st.markdown('<div class="step-b"><span class="step-dot"></span>STEP 2 / 3 &nbsp;— AI extracting structured data</div>', unsafe_allow_html=True)
    with st.spinner(""):
        try:
            data = extract_data_with_groq(page_text)
            if not data:
                st.markdown('<div class="s-card s-err"> &nbsp;No structured/repeating data found on this page</div>', unsafe_allow_html=True)
                st.stop()
            cols = list(data[0].keys())
            st.markdown(f'<div class="s-card s-ok"> &nbsp;Found <b>{len(data)} records</b> · <b>{len(cols)} fields</b> per record</div>', unsafe_allow_html=True)
        except Exception as e:
            st.markdown(f'<div class="s-card s-err"> &nbsp;Extraction failed — {e}</div>', unsafe_allow_html=True)
            st.stop()

    # Step 3
    st.markdown('<div class="step-b"><span class="step-dot"></span>STEP 3 / 3 &nbsp;— Building Excel file</div>', unsafe_allow_html=True)
    with st.spinner(""):
        try:
            excel_bytes = build_excel(data)
            st.markdown('<div class="s-card s-ok"> &nbsp;Excel ready — download below</div>', unsafe_allow_html=True)
        except Exception as e:
            st.markdown(f'<div class="s-card s-err"> &nbsp;Excel build failed — {e}</div>', unsafe_allow_html=True)
            st.stop()

    # Results card
    cols_display = " · ".join([c.replace("_", " ").title() for c in cols[:7]])
    more = f" · +{len(cols)-7} more" if len(cols) > 7 else ""

    st.markdown(f"""
    <div class="results-wrap">
        <div class="results-title"> &nbsp;Extraction Complete</div>
        <div class="m-row">
            <div class="m-tile"><div class="m-val">{len(data)}</div><div class="m-lbl">Records</div></div>
            <div class="m-tile"><div class="m-val">{len(cols)}</div><div class="m-lbl">Fields</div></div>
            <div class="m-tile"><div class="m-val">{round(len(excel_bytes)/1024,1)}<span style="font-size:1rem"> KB</span></div><div class="m-lbl">File Size</div></div>
        </div>
        <div class="f-wrap">
            <span class="f-label">Fields detected</span>
            {cols_display}{more}
        </div>
    </div>
    """, unsafe_allow_html=True)

    df_preview = pd.DataFrame(data)
    df_preview.columns = [c.replace("_", " ").title() for c in df_preview.columns]
    st.dataframe(df_preview, use_container_width=True, height=250)

    safe_name = re.sub(r"[^a-z0-9]+", "_", page_title.lower())[:40]
    st.download_button(
        label="⬇️  Download Excel File",
        data=excel_bytes,
        file_name=f"{safe_name}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

# Footer
st.markdown("""
<div class="ft">
    <span>Hwyl WebScanner &nbsp;·&nbsp; 2026</span>
    
</div>
""", unsafe_allow_html=True)

st.markdown('</div>', unsafe_allow_html=True)
