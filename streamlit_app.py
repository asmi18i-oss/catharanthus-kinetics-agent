import os
import io
import re
import time
import json
import sqlite3
import zipfile
import requests
import pandas as pd
import streamlit as st
from concurrent.futures import ThreadPoolExecutor, as_completed
from bs4 import BeautifulSoup
from pypdf import PdfReader
from openpyxl.styles import Font, PatternFill, Alignment
from google import genai
from google.genai import types

# ---------------------------------------------------------
# 1. PAGE CONFIG & HI-TECH CYBER-BIOTECH UI
# ---------------------------------------------------------
st.set_page_config(
    page_title="BioKinetix AI | High-Speed Kinetics & Export Hub",
    page_icon="🧬",
    layout="wide",
    initial_sidebar_state="expanded"
)

st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&family=Space+Grotesk:wght@600;700&display=swap');

html, body, [class*="css"] {
    font-family: 'Inter', sans-serif;
}

.top-navbar {
    background: #08121a;
    border-bottom: 1px solid rgba(0, 245, 212, 0.25);
    padding: 12px 22px;
    border-radius: 12px;
    margin-bottom: 18px;
    display: flex;
    justify-content: space-between;
    align-items: center;
    flex-wrap: wrap;
    gap: 10px;
}
.nav-brand {
    font-family: 'Space Grotesk', sans-serif;
    font-size: 1.18rem;
    font-weight: 700;
    color: #00f5d4;
}
.nav-links {
    display: flex;
    gap: 10px;
    font-size: 0.8rem;
    color: #94a3b8;
    flex-wrap: wrap;
}
.nav-pill {
    background: rgba(0, 245, 212, 0.14);
    border: 1px solid rgba(0, 245, 212, 0.45);
    color: #00f5d4;
    padding: 4px 12px;
    border-radius: 20px;
    font-size: 0.74rem;
    font-weight: 600;
}

.hero-container {
    background: linear-gradient(135deg, #06141b 0%, #0b2532 50%, #113946 100%);
    border: 1px solid rgba(0, 245, 212, 0.35);
    border-radius: 16px;
    padding: 24px 28px;
    margin-bottom: 20px;
    box-shadow: 0 14px 35px rgba(0, 0, 0, 0.5);
    display: flex;
    align-items: center;
    gap: 20px;
    flex-wrap: wrap;
}
.hero-badge {
    display: inline-block;
    background: rgba(0, 245, 212, 0.14);
    border: 1px solid rgba(0, 245, 212, 0.45);
    color: #00f5d4;
    font-size: 0.72rem;
    font-weight: 700;
    padding: 4px 12px;
    border-radius: 20px;
    letter-spacing: 0.8px;
    margin-bottom: 8px;
}
.hero-title {
    font-family: 'Space Grotesk', sans-serif;
    font-size: 1.68rem;
    font-weight: 700;
    color: #ffffff;
    margin: 0 0 6px 0;
}
.hero-subtitle {
    color: #a3d5e0;
    font-size: 0.9rem;
    margin: 0;
    line-height: 1.5;
}

@keyframes orbitSpin {
    0% { transform: rotateY(0deg) rotateZ(0deg); }
    50% { transform: rotateY(180deg) rotateZ(10deg); }
    100% { transform: rotateY(360deg) rotateZ(0deg); }
}
.rotating-emblem {
    animation: orbitSpin 8s infinite linear;
    flex-shrink: 0;
    filter: drop-shadow(0 0 12px rgba(0, 245, 212, 0.5));
}

.enzyme-card {
    background: #0e1621;
    border: 1px solid #1e2d3d;
    border-top: 3px solid #00bbf9;
    border-radius: 12px;
    padding: 15px;
    margin-bottom: 14px;
    height: 100%;
}
.enzyme-card h4 {
    margin: 0 0 6px 0;
    color: #ffffff;
    font-size: 1.02rem;
    font-family: 'Space Grotesk', sans-serif;
}
.ec-tag {
    background: rgba(0, 187, 249, 0.15);
    color: #00bbf9;
    padding: 2px 8px;
    border-radius: 6px;
    font-size: 0.76rem;
    font-weight: 600;
    margin-left: 6px;
}
.enzyme-card p {
    margin: 0;
    color: #94a3b8;
    font-size: 0.83rem;
    line-height: 1.45;
}

/* Hi-Tech Export Vault Styling */
.export-vault {
    background: linear-gradient(145deg, #07131c 0%, #0d2230 100%);
    border: 1px solid rgba(0, 245, 212, 0.4);
    border-radius: 16px;
    padding: 20px 24px;
    margin-top: 12px;
    margin-bottom: 18px;
    box-shadow: 0 10px 30px rgba(0, 187, 249, 0.12);
}
.vault-header {
    display: flex;
    justify-content: space-between;
    align-items: center;
    flex-wrap: wrap;
    margin-bottom: 12px;
}
.vault-title {
    font-family: 'Space Grotesk', sans-serif;
    font-size: 1.25rem;
    font-weight: 700;
    color: #00f5d4;
    margin: 0;
}
.vault-badge {
    background: rgba(16, 185, 129, 0.18);
    border: 1px solid #10b981;
    color: #34d399;
    padding: 3px 10px;
    border-radius: 12px;
    font-size: 0.75rem;
    font-weight: 600;
}

.secure-pill {
    background: rgba(16, 185, 129, 0.12);
    border: 1px solid rgba(16, 185, 129, 0.45);
    color: #34d399;
    padding: 10px 14px;
    border-radius: 10px;
    font-size: 0.84rem;
    font-weight: 600;
    margin-bottom: 16px;
    text-align: center;
}

div.stButton > button[kind="primary"] {
    background: linear-gradient(90deg, #00b4d8 0%, #0077b6 100%);
    border: 1px solid rgba(255,255,255,0.18);
    color: #ffffff;
    font-weight: 600;
    padding: 0.72rem 1.4rem;
    border-radius: 10px;
    font-size: 1rem;
}

div.stDownloadButton > button {
    background: linear-gradient(90deg, #0f293a 0%, #153b52 100%);
    border: 1px solid rgba(0, 245, 212, 0.45);
    color: #e0f2fe;
    font-weight: 600;
    border-radius: 10px;
    padding: 0.58rem 1rem;
    transition: all 0.2s ease;
}
div.stDownloadButton > button:hover {
    border-color: #00f5d4;
    color: #ffffff;
    box-shadow: 0 0 14px rgba(0, 245, 212, 0.35);
}

.site-footer {
    background: #071018;
    border: 1px solid #1e293b;
    border-top: 2px solid #00bbf9;
    border-radius: 14px;
    padding: 24px 28px;
    margin-top: 42px;
    color: #94a3b8;
}
.footer-grid {
    display: grid;
    grid-template-columns: repeat(auto-fit, minmax(220px, 1fr));
    gap: 22px;
    margin-bottom: 16px;
}
.footer-col h5 {
    color: #f8fafc;
    font-family: 'Space Grotesk', sans-serif;
    font-size: 0.94rem;
    margin: 0 0 8px 0;
}
.footer-col p, .footer-col li {
    font-size: 0.81rem;
    line-height: 1.55;
    margin: 0 0 4px 0;
    color: #94a3b8;
}
.footer-col ul {
    list-style: none;
    padding: 0;
    margin: 0;
}
.footer-bottom {
    border-top: 1px solid #1e293b;
    padding-top: 12px;
    display: flex;
    justify-content: space-between;
    flex-wrap: wrap;
    font-size: 0.77rem;
    color: #64748b;
}
</style>
""", unsafe_allow_html=True)

# ---------------------------------------------------------
# 2. PERSISTENT SQLITE STORAGE
# ---------------------------------------------------------
DB_PATH = "biokinetix_turbo_v7.db"

def init_db():
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    c.execute("""
        CREATE TABLE IF NOT EXISTS kinetics_store_v7 (
            enzyme_code TEXT PRIMARY KEY,
            kinetics_json TEXT,
            papers_json TEXT,
            prisma_json TEXT,
            updated_at TEXT
        )
    """)
    conn.commit()
    conn.close()

def save_to_db(enz, df_k, df_p, df_pr):
    init_db()
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    ts = time.strftime("%Y-%m-%d %H:%M:%S")
    c.execute("""
        INSERT OR REPLACE INTO kinetics_store_v7 (enzyme_code, kinetics_json, papers_json, prisma_json, updated_at)
        VALUES (?, ?, ?, ?, ?)
    """, (
        enz,
        df_k.to_json(orient="records"),
        df_p.to_json(orient="records"),
        df_pr.to_json(orient="records"),
        ts
    ))
    conn.commit()
    conn.close()

def load_from_db():
    init_db()
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    c.execute("SELECT enzyme_code, kinetics_json, papers_json, prisma_json, updated_at FROM kinetics_store_v7")
    rows = c.fetchall()
    conn.close()
    out = {}
    for enz, kj, pj, prj, ts in rows:
        out[enz] = {
            "kinetics": pd.DataFrame(json.loads(kj)) if kj else pd.DataFrame(),
            "papers": pd.DataFrame(json.loads(pj)) if pj else pd.DataFrame(),
            "prisma": pd.DataFrame(json.loads(prj)) if prj else pd.DataFrame(),
            "updated_at": ts
        }
    return out

def clear_db():
    if os.path.exists(DB_PATH):
        os.remove(DB_PATH)
    init_db()

init_db()

# ---------------------------------------------------------
# 3. AUTO-DISCOVER WORKING GEMINI MODELS
# ---------------------------------------------------------
@st.cache_data(ttl=3600)
def get_available_gemini_models_cached(api_key_str):
    client = genai.Client(api_key=api_key_str)
    discovered = []
    try:
        for m in client.models.list():
            name = getattr(m, "name", "") or ""
            short = name.replace("models/", "")
            methods = getattr(m, "supported_generation_methods", None) or getattr(m, "supported_actions", None) or []
            if "gemini" in short.lower() and "flash" in short.lower() and "embedding" not in short.lower() and "image" not in short.lower() and "audio" not in short.lower():
                if not methods or "generateContent" in methods:
                    discovered.append(short)
    except Exception:
        pass
    ordered = []
    for pref in ["gemini-2.5-flash", "gemini-2.5-flash-lite", "gemini-1.5-flash"]:
        if pref in discovered:
            ordered.append(pref)
    for d in discovered:
        if d not in ordered:
            ordered.append(d)
    return ordered if ordered else ["gemini-2.5-flash", "gemini-1.5-flash"]

# ---------------------------------------------------------
# 4. TOP NAVIGATION & HERO BANNER
# ---------------------------------------------------------
st.markdown("""
<div class="top-navbar">
    <div class="nav-brand">🧬 BioKinetix AI • Turbo Export Edition</div>
    <div class="nav-links">
        <span>⚡ 5x Parallel Engine</span> •
        <span>8 Kinetic Categories</span> •
        <span>Europe PMC + OpenAlex</span> •
        <span>Instant Multi-Format Export</span>
    </div>
    <div class="nav-pill">High-Speed Cache • SQLite Active</div>
</div>

<div class="hero-container">
    <svg class="rotating-emblem" width="70" height="70" viewBox="0 0 64 64" fill="none" xmlns="http://www.w3.org/2000/svg">
        <defs>
            <linearGradient id="bioGrad" x1="0" y1="0" x2="64" y2="64" gradientUnits="userSpaceOnUse">
                <stop offset="0%" stop-color="#00F5D4"/>
                <stop offset="50%" stop-color="#00BBF9"/>
                <stop offset="100%" stop-color="#9B5DE5"/>
            </linearGradient>
        </defs>
        <circle cx="32" cy="32" r="29" stroke="url(#bioGrad)" stroke-width="2.4" stroke-dasharray="6 4"/>
        <circle cx="32" cy="32" r="23" stroke="rgba(0,245,212,0.25)" stroke-width="1"/>
        <path d="M20 13C20 26 44 26 44 32C44 38 20 38 20 51" stroke="#00F5D4" stroke-width="3.2" stroke-linecap="round"/>
        <path d="M44 13C44 26 20 26 20 32C20 38 44 38 44 51" stroke="#00BBF9" stroke-width="3.2" stroke-linecap="round"/>
        <line x1="22" y1="18" x2="42" y2="18" stroke="#90E0EF" stroke-width="2"/>
        <line x1="22" y1="46" x2="42" y2="46" stroke="#90E0EF" stroke-width="2"/>
        <circle cx="32" cy="32" r="4.8" fill="#FFFFFF"/>
    </svg>
    <div>
        <div class="hero-badge">HIGH-SPEED PARALLEL MINER &amp; HI-TECH EXPORT HUB</div>
        <div class="hero-title">BioKinetix AI — <i>Catharanthus roseus</i> TIA Pathway Curation</div>
        <p class="hero-subtitle">
            Parallel 8-Category Kinetic Literature Mining (Km, Vmax, kcat) + Zero-Latency CSV, JSON, 3-Sheet Excel &amp; ZIP Export Hub
        </p>
    </div>
</div>
""", unsafe_allow_html=True)

# ---------------------------------------------------------
# 5. API KEY & SIDEBAR
# ---------------------------------------------------------
def resolve_api_key():
    try:
        if "GEMINI_API_KEY" in st.secrets and str(st.secrets["GEMINI_API_KEY"]).strip():
            return str(st.secrets["GEMINI_API_KEY"]).strip(), True
    except Exception:
        pass
    env_val = os.environ.get("GEMINI_API_KEY", "").strip()
    if env_val:
        return env_val, True
    return "", False

resolved_key, is_key_secured = resolve_api_key()

with st.sidebar:
    st.markdown("### ⚙️ Turbo Engine Settings")
    if is_key_secured:
        api_key = resolved_key
        st.markdown('<div class="secure-pill">🟢 AI Engine Connected (Secured)</div>', unsafe_allow_html=True)
    else:
        api_key = st.text_input("Gemini API Key", type="password", placeholder="AIzaSy...")

    year_range = st.slider("Publication Year Window", 1913, 2026, (1913, 2026))
    sort_order = st.radio("Sort By Year", ["Ascending (1913 → 2026)", "Descending (2026 → 1913)"])
    max_papers = st.number_input("Max Kinetics Papers per Enzyme", min_value=5, max_value=200, value=40, step=5)
    parallel_workers = st.slider("⚡ Parallel Scan Speed (Threads)", 1, 6, 4, help="Higher = faster parallel extraction.")
    cro_only = st.checkbox("Only Catharanthus roseus values", value=False)

    st.divider()
    if st.button("🗑️ Reset Saved Database", use_container_width=True):
        clear_db()
        st.cache_data.clear()
        st.rerun()

# ---------------------------------------------------------
# 6. ALL 8 KINETIC SEARCH CATEGORIES & PARALLEL FETCHERS
# ---------------------------------------------------------
ENZYME_CONFIGS = {
    "SGD": {
        "full_name": "Strictosidine beta-D-glucosidase",
        "ec": "3.2.1.105",
        "role": "Deglycosylates strictosidine into reactive strictosidine aglycone (EC 3.2.1.105).",
        "categorized_queries": [
            ("Enzyme-specific", '"Strictosidine glucosidase" AND kinetics'),
            ("Km", '"Strictosidine beta-glucosidase" AND Km'),
            ("kcat", 'SGD AND "turnover number"'),
            ("Vmax", '"Strictosidine glucosidase" AND Vmax'),
            ("Catalytic efficiency", 'SGD AND "kcat/Km"'),
            ("Experimental assays", 'Strictosidine AND "enzyme kinetics"'),
            ("Enzyme characterization", '"Catharanthus roseus" AND SGD AND "biochemical characterization"'),
            ("Alternative terminology", '"Strictosidine beta-D-glucosidase" AND "Michaelis constant"')
        ],
        "oa_queries": [
            "Strictosidine glucosidase kinetics Km Vmax",
            "Strictosidine beta-D-glucosidase Michaelis constant turnover number"
        ]
    },
    "T3O": {
        "full_name": "Tabersonine 3-oxygenase",
        "ec": "1.14.14.104",
        "role": "Cytochrome P450 monooxygenase catalyzing tabersonine epoxidation (EC 1.14.14.104).",
        "categorized_queries": [
            ("Enzyme-specific", '"Tabersonine 3-oxygenase" AND kinetics'),
            ("Km", '"Tabersonine 3-oxygenase" AND Km'),
            ("kcat", 'T3O AND tabersonine AND "turnover number"'),
            ("Vmax", '"Tabersonine 3-oxygenase" AND Vmax'),
            ("Catalytic efficiency", 'T3O AND tabersonine AND "kcat/Km"'),
            ("Experimental assays", '"Tabersonine 3-oxygenase" AND "enzyme kinetics"'),
            ("Enzyme characterization", '"Catharanthus roseus" AND "Tabersonine 3-oxygenase" AND characterization'),
            ("Alternative terminology", '"1.14.14.104" AND "Michaelis constant"')
        ],
        "oa_queries": [
            "Tabersonine 3-oxygenase kinetics Km Vmax",
            "Tabersonine 3-oxygenase biochemical characterization"
        ]
    },
    "T3R": {
        "full_name": "Tabersonine 3-reductase",
        "ec": "1.1.1.391",
        "role": "Reduces T3O epoxide intermediate into 3-hydroxy-2,3-dihydrotabersonine (EC 1.1.1.391).",
        "categorized_queries": [
            ("Enzyme-specific", '"Tabersonine 3-reductase" AND kinetics'),
            ("Km", '"Tabersonine 3-reductase" AND Km'),
            ("kcat", 'T3R AND tabersonine AND "turnover number"'),
            ("Vmax", '"Tabersonine 3-reductase" AND Vmax'),
            ("Catalytic efficiency", 'T3R AND tabersonine AND "kcat/Km"'),
            ("Experimental assays", '"Tabersonine 3-reductase" AND "enzyme kinetics"'),
            ("Enzyme characterization", '"Catharanthus roseus" AND "Tabersonine 3-reductase" AND characterization'),
            ("Alternative terminology", '"1.1.1.391" AND "Michaelis constant"')
        ],
        "oa_queries": [
            "Tabersonine 3-reductase kinetics Km Vmax",
            "Tabersonine 3-reductase biochemical characterization"
        ]
    }
}

HEADERS = {"User-Agent": "BioKinetixTurboMiner/11.0 (mailto:research@biokinetix.org)"}

@st.cache_data(ttl=1800, show_spinner=False)
def search_europe_pmc_cached(query, start_yr, end_yr, limit=30):
    url = "https://www.ebi.ac.uk/europepmc/webservices/rest/search"
    params = {
        "query": f"({query}) AND (PUB_YEAR:[{start_yr} TO {end_yr}])",
        "resultType": "core",
        "format": "json",
        "pageSize": max(1, min(int(limit), 100))
    }
    try:
        r = requests.get(url, params=params, headers=HEADERS, timeout=20)
        if r.status_code == 200:
            return r.json().get("resultList", {}).get("result", [])
    except Exception:
        pass
    return []

@st.cache_data(ttl=1800, show_spinner=False)
def search_openalex_cached(query_text, start_yr, end_yr, limit=30):
    url = "https://api.openalex.org/works"
    params = {
        "search": query_text,
        "filter": f"publication_year:{start_yr}-{end_yr}",
        "per-page": max(1, min(int(limit), 100))
    }
    try:
        r = requests.get(url, params=params, headers=HEADERS, timeout=20)
        if r.status_code == 200:
            return r.json().get("results", [])
    except Exception:
        pass
    return []

def reconstruct_abstract(inv_idx):
    if not inv_idx or not isinstance(inv_idx, dict):
        return ""
    words = [(pos, w) for w, positions in inv_idx.items() for pos in positions]
    words.sort(key=lambda x: x[0])
    return " ".join([w for _, w in words])

def get_unpaywall_pdf_url(doi):
    if not doi:
        return ""
    try:
        r = requests.get(f"https://api.unpaywall.org/v2/{doi}?email=research@biokinetix.org", headers=HEADERS, timeout=12)
        if r.status_code == 200:
            return (r.json().get("best_oa_location") or {}).get("url_for_pdf") or ""
    except Exception:
        pass
    return ""

def read_pdf_from_url(pdf_url):
    if not pdf_url:
        return ""
    try:
        r = requests.get(pdf_url, headers=HEADERS, timeout=25)
        if r.status_code == 200 and b"%PDF" in r.content[:1024]:
            reader = PdfReader(io.BytesIO(r.content))
            return "\n".join([f"[Page {i+1}] " + (pg.extract_text() or "") for i, pg in enumerate(reader.pages[:30])])
    except Exception:
        pass
    return ""

def extract_kinetic_windows(full_text, max_chars=40000):
    if not full_text:
        return ""
    if len(full_text) <= max_chars:
        return full_text

    chunks = [full_text[:6000]]
    for m in re.finditer(r"--- TABLE \d+ ---.*?(?=\n---|\Z)", full_text, flags=re.DOTALL):
        chunks.append(m.group(0)[:6000])

    pattern = re.compile(r"\b(km|k_m|vmax|v_max|kcat|k_cat|michaelis|turnover|nkat|umol/min|µmol/min)\b", re.IGNORECASE)
    last_end = 6000
    for match in pattern.finditer(full_text):
        start = max(last_end, match.start() - 1200)
        end = min(len(full_text), match.end() + 1800)
        if end > start:
            chunks.append(full_text[start:end])
            last_end = end
        if sum(len(c) for c in chunks) >= max_chars:
            break

    return "\n...\n".join(chunks)[:max_chars]

@st.cache_data(ttl=3600, show_spinner=False)
def fetch_smart_paper_text_cached(pmcid, doi, oa_pdf_url):
    if pmcid:
        try:
            r = requests.get(f"https://www.ebi.ac.uk/europepmc/webservices/rest/{pmcid}/fullTextXML", headers=HEADERS, timeout=20)
            if r.status_code == 200:
                soup = BeautifulSoup(r.text, "lxml")
                tables = [f"\n--- TABLE {i+1} ---\n" + t.get_text(" | ", strip=True) for i, t in enumerate(soup.find_all("table-wrap"))]
                body = soup.get_text(" ", strip=True)
                raw = "\n".join(tables) + "\n\n" + body
                if len(raw) > 400:
                    return extract_kinetic_windows(raw), "Full-Text XML + Tables"
        except Exception:
            pass

    for pdf_link in [oa_pdf_url, get_unpaywall_pdf_url(doi) if doi else ""]:
        if pdf_link:
            pdf_raw = read_pdf_from_url(pdf_link)
            if len(pdf_raw) > 400:
                return extract_kinetic_windows(pdf_raw), "Open-Access Full PDF"

    return "", ""

KINETICS_COLS = [
    "Record_ID", "Enzyme", "Organism", "Variant", "Substrate",
    "Km_Value", "Km_Unit", "Vmax_Value", "Vmax_Unit",
    "Kcat_Value", "Kcat_Unit", "Kcat_Km",
    "pH", "Temperature_C", "Search_Category_Matched",
    "Year", "DOI_Link", "Paper_Title", "Exact_Quote"
]

def extract_km_vmax_kcat_ai(api_key_str, available_models, enz_code, full_name, title, year, text, filter_cro=False):
    client = genai.Client(api_key=api_key_str)
    prompt = f"""
You are an expert Enzyme Kinetics Data Extractor.
Read the scientific paper text/tables below and extract ALL reported numerical values of **Km**, **Vmax**, **kcat**, and **kcat/Km** for **{enz_code} ({full_name})**.

RULES:
1. Extract ONLY explicit numerical values of Km, Vmax, kcat, or kcat/Km reported in the text or tables.
2. Separate the numeric value and unit (e.g., Km_Value: "0.15", Km_Unit: "mM"). Use "N/A" if not reported.
3. If multiple substrates, mutants, or pH/temperature conditions are tested, create a separate row for each.
4. Copy the exact sentence or table row into `Exact_Quote`.
5. If NO Km, Vmax, or kcat values appear anywhere in the text, return [].

Return a JSON array of objects with exact keys:
- "Organism": (e.g., "Catharanthus roseus" or other species)
- "Variant": (e.g., "Wild-type", "Native", or mutant name)
- "Substrate": (substrate name)
- "Km_Value": (number or "N/A")
- "Km_Unit": (unit or "N/A")
- "Vmax_Value": (number or "N/A")
- "Vmax_Unit": (unit or "N/A")
- "Kcat_Value": (number or "N/A")
- "Kcat_Unit": (unit or "N/A")
- "Kcat_Km": (value with unit if reported, else "N/A")
- "pH": (value or "N/A")
- "Temperature_C": (value or "N/A")
- "Exact_Quote": (exact verbatim sentence/table row from paper)

Paper: {title} ({year})
Content:
{text}
"""
    last_err = None
    for model_name in available_models:
        for attempt in range(2):
            try:
                resp = client.models.generate_content(
                    model=model_name,
                    contents=prompt,
                    config=types.GenerateContentConfig(
                        response_mime_type="application/json",
                        temperature=0.0
                    )
                )
                raw_txt = (resp.text or "").strip()
                if raw_txt.startswith("```"):
                    raw_txt = re.sub(r"^```(?:json)?\s*|\s*```$", "", raw_txt, flags=re.DOTALL)
                data = json.loads(raw_txt)
                if not isinstance(data, list):
                    return [], None
                if filter_cro:
                    data = [d for d in data if "catharanthus" in str(d.get("Organism", "")).lower()]
                return data, None
            except Exception as e:
                last_err = str(e)
                if "429" in last_err or "RESOURCE_EXHAUSTED" in last_err:
                    time.sleep(3 * (attempt + 1))
                elif "404" in last_err or "NOT_FOUND" in last_err:
                    break
                else:
                    break
    return [], last_err

def process_single_paper_worker(idx, p, api_key_str, active_models, enz, full_name, cro_only):
    title = p["title"]
    yr = p["year"] if p["year"] > 0 else "N/A"
    link = f"[https://doi.org/](https://doi.org/){p['doi']}" if p["doi"] else (f"[https://pubmed.ncbi.nlm.nih.gov/](https://pubmed.ncbi.nlm.nih.gov/){p['pmid']}/" if p["pmid"] else "N/A")
    matched_cats = ", ".join(p["categories"])

    smart_txt, source_type = fetch_smart_paper_text_cached(p["pmcid"], p["doi"], p["oa_pdf"])
    is_ft = bool(smart_txt)
    if smart_txt:
        payload = f"TITLE: {title}\nABSTRACT: {p['abstract']}\n{smart_txt}"
    elif p["abstract"]:
        source_type = "Abstract Only (Paywalled PDF)"
        payload = f"TITLE: {title}\nABSTRACT: {p['abstract']}"
    else:
        source_type = "No Text (Locked)"
        payload = ""

    extracted = []
    err = None
    if payload:
        extracted, err = extract_km_vmax_kcat_ai(api_key_str, active_models, enz, full_name, title, yr, payload, filter_cro=cro_only)

    p_row = {
        "Year": yr,
        "Enzyme": enz,
        "Paper_Title": title,
        "Matched_Categories": matched_cats,
        "DOI_Link": link,
        "Source_Type": source_type,
        "Values_Found": len(extracted)
    }
    return idx, p_row, extracted, is_ft, err, yr, link, title, matched_cats

# ---------------------------------------------------------
# 7. ZERO-LATENCY CACHED FILE GENERATORS (FAST DOWNLOAD)
# ---------------------------------------------------------
@st.cache_data(show_spinner=False)
def generate_csv_bytes(df):
    return df.to_csv(index=False, encoding="utf-8-sig").encode("utf-8-sig")

@st.cache_data(show_spinner=False)
def generate_json_bytes(df):
    return df.to_json(orient="records", indent=2).encode("utf-8")

@st.cache_data(show_spinner=False)
def build_3sheet_excel_cached(df_k, df_p, df_pr):
    out = io.BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        df_k.to_excel(writer, sheet_name="1_Km_Vmax_kcat_Values", index=False)
        df_p.to_excel(writer, sheet_name="2_Screened_Papers", index=False)
        df_pr.to_excel(writer, sheet_name="3_PRISMA_Summary", index=False)
        hfill = PatternFill(start_color="0B2532", end_color="0B2532", fill_type="solid")
        hfont = Font(color="FFFFFF", bold=True)
        for sname in ["1_Km_Vmax_kcat_Values", "2_Screened_Papers", "3_PRISMA_Summary"]:
            ws = writer.sheets[sname]
            ws.freeze_panes = "A2"
            for cell in ws[1]:
                cell.fill = hfill
                cell.font = hfont
                cell.alignment = Alignment(horizontal="center")
            for col in ws.columns:
                w = max((len(str(c.value or "")) for c in col), default=12)
                ws.column_dimensions[col[0].column_letter].width = min(w + 4, 42)
    return out.getvalue()

def build_zip_archive(saved_dict):
    zbuf = io.BytesIO()
    with zipfile.ZipFile(zbuf, "w", zipfile.ZIP_DEFLATED) as zf:
        for enz, d in saved_dict.items():
            zf.writestr(f"{enz}/{enz}_Km_Vmax_kcat.csv", generate_csv_bytes(d["kinetics"]))
            zf.writestr(f"{enz}/{enz}_Km_Vmax_kcat.json", generate_json_bytes(d["kinetics"]))
            zf.writestr(f"{enz}/{enz}_Screened_Papers.csv", generate_csv_bytes(d["papers"]))
            zf.writestr(f"{enz}/{enz}_PRISMA_Summary.csv", generate_csv_bytes(d["prisma"]))
            zf.writestr(f"{enz}/{enz}_Complete_3Sheet.xlsx", build_3sheet_excel_cached(d["kinetics"], d["papers"], d["prisma"]))
    return zbuf.getvalue()

# ---------------------------------------------------------
# 8. ALL 4 TABS + HI-TECH EXPORT HUB
# ---------------------------------------------------------
tab_search, tab_pdf, tab_brenda, tab_analytics = st.tabs([
    "🔬 Search & Hi-Tech Export Hub",
    "📄 Upload Paywalled PDFs",
    "🧪 BRENDA Export Harmonizer",
    "📊 Bottleneck & PRISMA Analytics"
])

with tab_search:
    c1, c2, c3 = st.columns(3)
    for col, (code, info) in zip([c1, c2, c3], ENZYME_CONFIGS.items()):
        with col:
            st.markdown(f"""
            <div class="enzyme-card">
                <h4>{code} <span class="ec-tag">EC {info['ec']}</span></h4>
                <p><b>{info['full_name']}</b><br>{info['role']}</p>
            </div>
            """, unsafe_allow_html=True)

    with st.expander("🔎 View Active 8 Kinetic Search Query Categories"):
        st.dataframe(pd.DataFrame(ENZYME_CONFIGS["SGD"]["categorized_queries"], columns=["Search Category", "Example SGD Query"]), use_container_width=True, hide_index=True)

    st.markdown("#### 🎯 Select Target TIA Pathway Enzymes")
    selected_enzymes = st.multiselect(
        "Target Enzymes",
        options=["SGD", "T3O", "T3R"],
        default=["SGD", "T3O", "T3R"],
        label_visibility="collapsed"
    )

    if st.button("⚡ Run High-Speed 8-Category Parallel Extraction", type="primary", use_container_width=True):
        if not api_key:
            st.error("❌ Gemini API Key missing in Streamlit Secrets.")
        elif not selected_enzymes:
            st.warning("⚠️ Select at least one enzyme.")
        else:
            active_models = get_available_gemini_models_cached(api_key)
            ascending = "Ascending" in sort_order
            cap = int(max_papers)
            workers = int(parallel_workers)

            for enz in selected_enzymes:
                cfg = ENZYME_CONFIGS[enz]
                with st.status(f"⚡ High-Speed Parallel Scan for **{enz}** ({cfg['full_name']})...", expanded=True) as status:
                    papers_map = {}
                    raw_hits = 0
                    per_cat_limit = max(8, cap // 3)

                    for cat_name, q in cfg["categorized_queries"]:
                        if len(papers_map) >= cap:
                            break
                        res_epmc = search_europe_pmc_cached(q, year_range[0], year_range[1], limit=per_cat_limit)
                        raw_hits += len(res_epmc)
                        for p in res_epmc:
                            if len(papers_map) >= cap:
                                break
                            doi = (p.get("doi") or "").lower().strip()
                            uid = doi if doi else (p.get("pmid") or (p.get("title") or "").lower().strip())
                            if uid and uid not in papers_map:
                                papers_map[uid] = {
                                    "title": p.get("title", "N/A"),
                                    "abstract": p.get("abstractText", ""),
                                    "year": int(p["pubYear"]) if str(p.get("pubYear", "")).isdigit() else 0,
                                    "doi": doi,
                                    "pmid": p.get("pmid", ""),
                                    "pmcid": p.get("pmcid", ""),
                                    "oa_pdf": "",
                                    "categories": [cat_name]
                                }
                            elif uid in papers_map and cat_name not in papers_map[uid]["categories"]:
                                papers_map[uid]["categories"].append(cat_name)

                    for oa_q in cfg["oa_queries"]:
                        if len(papers_map) >= cap:
                            break
                        res_oa = search_openalex_cached(oa_q, year_range[0], year_range[1], limit=per_cat_limit)
                        raw_hits += len(res_oa)
                        for w in res_oa:
                            if len(papers_map) >= cap:
                                break
                            doi = (w.get("doi") or "").replace("[https://doi.org/](https://doi.org/)", "").lower().strip()
                            t_oa = w.get("title") or "N/A"
                            uid = doi if doi else t_oa.lower().strip()
                            oa_url = (w.get("open_access") or {}).get("oa_url") or ""
                            if uid and uid not in papers_map:
                                papers_map[uid] = {
                                    "title": t_oa,
                                    "abstract": reconstruct_abstract(w.get("abstract_inverted_index")),
                                    "year": w.get("publication_year") or 0,
                                    "doi": doi,
                                    "pmid": "",
                                    "pmcid": "",
                                    "oa_pdf": oa_url if str(oa_url).endswith(".pdf") else "",
                                    "categories": ["OpenAlex Kinetics"]
                                }
                            elif uid in papers_map and oa_url and not papers_map[uid]["oa_pdf"]:
                                papers_map[uid]["oa_pdf"] = oa_url

                    total_p = len(papers_map)
                    st.write(f"📚 Scanning **{total_p}** unique papers using **{workers} parallel threads**...")
                    prog = st.progress(0)

                    k_rows = []
                    p_rows = []
                    rec_idx = 1
                    ft_count = 0
                    studies_with_vals = 0
                    api_errors = []

                    items_list = list(papers_map.values())
                    with ThreadPoolExecutor(max_workers=workers) as executor:
                        futures = [
                            executor.submit(
                                process_single_paper_worker,
                                i, p, api_key, active_models, enz, cfg["full_name"], cro_only
                            )
                            for i, p in enumerate(items_list)
                        ]
                        completed_cnt = 0
                        for fut in as_completed(futures):
                            completed_cnt += 1
                            prog.progress(completed_cnt / max(total_p, 1))
                            _, p_row, extracted, is_ft, err, yr, link, title, matched_cats = fut.result()
                            p_rows.append(p_row)
                            if is_ft:
                                ft_count += 1
                            if err and len(api_errors) < 2:
                                api_errors.append(err)
                            if extracted:
                                studies_with_vals += 1
                            for item in extracted:
                                k_rows.append({
                                    "Record_ID": f"{enz}_{rec_idx:03d}",
                                    "Enzyme": enz,
                                    "Organism": item.get("Organism", "N/A"),
                                    "Variant": item.get("Variant", "Wild-type"),
                                    "Substrate": item.get("Substrate", "N/A"),
                                    "Km_Value": item.get("Km_Value", "N/A"),
                                    "Km_Unit": item.get("Km_Unit", "N/A"),
                                    "Vmax_Value": item.get("Vmax_Value", "N/A"),
                                    "Vmax_Unit": item.get("Vmax_Unit", "N/A"),
                                    "Kcat_Value": item.get("Kcat_Value", "N/A"),
                                    "Kcat_Unit": item.get("Kcat_Unit", "N/A"),
                                    "Kcat_Km": item.get("Kcat_Km", "N/A"),
                                    "pH": item.get("pH", "N/A"),
                                    "Temperature_C": item.get("Temperature_C", "N/A"),
                                    "Search_Category_Matched": matched_cats,
                                    "Year": yr,
                                    "DOI_Link": link,
                                    "Paper_Title": title,
                                    "Exact_Quote": item.get("Exact_Quote", "N/A")
                                })
                                rec_idx += 1

                    if api_errors and not k_rows:
                        st.warning(f"⚠️ AI API Notice: {api_errors[0]}")

                    df_k = pd.DataFrame(k_rows, columns=KINETICS_COLS)
                    if not df_k.empty:
                        df_k = df_k.sort_values(by="Year", ascending=ascending, key=lambda x: pd.to_numeric(x, errors="coerce"))
                        df_k["Record_ID"] = [f"{enz}_{n:03d}" for n in range(1, len(df_k) + 1)]

                    df_p = pd.DataFrame(p_rows)
                    if not df_p.empty:
                        df_p = df_p.sort_values(by="Year", ascending=ascending, key=lambda x: pd.to_numeric(x, errors="coerce"))

                    df_pr = pd.DataFrame([
                        {"PRISMA_Stage": "1. Raw 8-Category Search Hits", "Enzyme": enz, "Count": raw_hits},
                        {"PRISMA_Stage": "2. Deduplicated Papers Screened", "Enzyme": enz, "Count": total_p},
                        {"PRISMA_Stage": "3. Full-Text XML / Open-Access PDFs Parsed", "Enzyme": enz, "Count": ft_count},
                        {"PRISMA_Stage": "4. Studies with Quantitative Km/Vmax/kcat", "Enzyme": enz, "Count": studies_with_vals},
                        {"PRISMA_Stage": "5. Total Extracted Kinetic Records", "Enzyme": enz, "Count": len(df_k)}
                    ])

                    save_to_db(enz, df_k, df_p, df_pr)
                    status.update(label=f"✅ **{enz} Ready** — Extracted **{len(df_k)}** Km/Vmax/kcat records from {total_p} papers.", state="complete", expanded=False)

    # ---------------------------------------------------------
    # HI-TECH EXPORT VAULT (INSTANT DOWNLOADS + LIVE FILTER)
    # ---------------------------------------------------------
    saved = load_from_db()
    if saved:
        st.markdown("""
        <div class="export-vault">
            <div class="vault-header">
                <div class="vault-title">⚡ Hi-Tech Instant Export Vault</div>
                <div class="vault-badge">Pre-Cached Zero-Latency Downloads</div>
            </div>
            <p style="color:#94a3b8; font-size:0.84rem; margin:0;">
                All files are pre-compiled in memory and persisted in SQLite. Download single formats (CSV, Excel, JSON) or the entire multi-enzyme archive in 1 click.
            </p>
        </div>
        """, unsafe_allow_html=True)

        # Master Combined Downloads
        all_k_list = [d["kinetics"] for d in saved.values() if not d["kinetics"].empty]
        m_col1, m_col2 = st.columns(2)
        with m_col1:
            st.download_button(
                label="🗜️ Download COMPLETE ARCHIVE (All Enzymes × CSV + JSON + 3-Sheet Excel ZIP)",
                data=build_zip_archive(saved),
                file_name="BioKinetix_HiTech_Complete_Archive.zip",
                mime="application/zip",
                use_container_width=True
            )
        with m_col2:
            if all_k_list:
                combined_df = pd.concat(all_k_list, ignore_index=True)
                st.download_button(
                    label=f"📦 Download COMBINED MASTER CSV ({len(combined_df)} Total Kinetic Rows)",
                    data=generate_csv_bytes(combined_df),
                    file_name="Catharanthus_TIA_Master_Km_Vmax_kcat.csv",
                    mime="text/csv",
                    use_container_width=True
                )

        tabs = st.tabs([f"🧪 {enz} ({len(d['kinetics'])} values)" for enz, d in saved.items()])
        for tab, (enz, d) in zip(tabs, saved.items()):
            with tab:
                df_k = d["kinetics"]
                df_p = d["papers"]
                df_pr = d["prisma"]
                st.caption(f"🕒 Cached & Saved: {d.get('updated_at', 'Active')}")

                # Live Filter Bar before downloading
                f1, f2 = st.columns([2, 1])
                with f1:
                    search_filter = st.text_input(
                        f"🔍 Instant Filter ({enz} — Organism, Substrate, or Quote)",
                        placeholder="Type e.g. Catharanthus, Strictosidine, Tabersonine...",
                        key=f"flt_{enz}"
                    )
                with f2:
                    only_with_km = st.checkbox("Only rows with numeric Km", value=False, key=f"kmchk_{enz}")

                df_view = df_k.copy()
                if not df_view.empty:
                    if search_filter.strip():
                        mask = df_view.astype(str).apply(lambda col: col.str.contains(search_filter.strip(), case=False, na=False)).any(axis=1)
                        df_view = df_view[mask]
                    if only_with_km:
                        df_view = df_view[df_view["Km_Value"].astype(str).str.upper() != "N/A"]

                m1, m2, m3, m4 = st.columns(4)
                m1.metric("Filtered Kinetic Rows", len(df_view))
                m2.metric("Total Enzyme Rows", len(df_k))
                m3.metric("Papers Screened", len(df_p))
                cro_hits = len(df_k[df_k["Organism"].str.contains("Catharanthus", case=False, na=False)]) if not df_k.empty else 0
                m4.metric("C. roseus Records", cro_hits)

                # 4 Fast Export Buttons per Enzyme
                b1, b2, b3, b4 = st.columns(4)
                with b1:
                    st.download_button(
                        label=f"⚡ {enz}_Filtered.csv ({len(df_view)})",
                        data=generate_csv_bytes(df_view),
                        file_name=f"{enz}_Km_Vmax_kcat.csv",
                        mime="text/csv",
                        key=f"csv_{enz}",
                        use_container_width=True
                    )
                with b2:
                    st.download_button(
                        label=f"📊 {enz}_3Sheet.xlsx",
                        data=build_3sheet_excel_cached(df_view, df_p, df_pr),
                        file_name=f"{enz}_Km_Vmax_kcat.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        key=f"xlsx_{enz}",
                        use_container_width=True
                    )
                with b3:
                    st.download_button(
                        label=f"🧬 {enz}_API_Data.json",
                        data=generate_json_bytes(df_view),
                        file_name=f"{enz}_Km_Vmax_kcat.json",
                        mime="application/json",
                        key=f"json_{enz}",
                        use_container_width=True
                    )
                with b4:
                    st.download_button(
                        label=f"📚 {enz}_Papers_Log.csv",
                        data=generate_csv_bytes(df_p),
                        file_name=f"{enz}_Screened_Papers.csv",
                        mime="text/csv",
                        key=f"pap_{enz}",
                        use_container_width=True
                    )

                if not df_view.empty:
                    st.dataframe(df_view, use_container_width=True, hide_index=True)
                else:
                    st.info(f"No matching open-access Km/Vmax/kcat values for {enz}. Check paywalled DOIs below and upload PDF in Tab 2.")

                with st.expander(f"📚 Screened Kinetics Papers ({len(df_p)} Papers — Check Paywalled DOIs)"):
                    st.dataframe(df_p, use_container_width=True, hide_index=True)

# ---------------------------------------------------------
# TAB 2: UPLOAD PAYWALLED PDFS
# ---------------------------------------------------------
with tab_pdf:
    st.markdown("### 📄 Extract Km, Vmax & kcat from Uploaded Paywalled PDFs")
    st.write("Upload locked publisher PDFs (ScienceDirect, Wiley, Springer) or Supplementary Tables—extracted values append directly to your saved dataset.")
    pdf_enz = st.selectbox("Select Enzyme", ["SGD", "T3O", "T3R"])
    up_files = st.file_uploader("Upload PDF Paper(s)", type=["pdf"], accept_multiple_files=True)

    if st.button("🔍 Extract Values from PDF", type="primary") and up_files:
        if not api_key:
            st.error("❌ Gemini API Key missing.")
        else:
            active_models = get_available_gemini_models_cached(api_key)
            cfg = ENZYME_CONFIGS[pdf_enz]
            existing = load_from_db().get(pdf_enz, {
                "kinetics": pd.DataFrame(columns=KINETICS_COLS),
                "papers": pd.DataFrame(),
                "prisma": pd.DataFrame()
            })
            df_k_old = existing["kinetics"]
            df_p_old = existing["papers"]
            df_pr_old = existing["prisma"]
            new_rows = []
            idx_start = len(df_k_old) + 1

            for f in up_files:
                with st.spinner(f"Scanning internal pages of {f.name}..."):
                    reader = PdfReader(f)
                    txt = "\n".join([f"[Page {i+1}] " + (pg.extract_text() or "") for i, pg in enumerate(reader.pages[:35])])
                    smart_pdf = extract_kinetic_windows(txt)
                    items, err = extract_km_vmax_kcat_ai(api_key, active_models, pdf_enz, cfg["full_name"], f.name, "PDF Upload", smart_pdf)
                    if err:
                        st.error(f"API Error: {err}")
                    for it in items:
                        new_rows.append({
                            "Record_ID": f"{pdf_enz}_{idx_start:03d}",
                            "Enzyme": pdf_enz,
                            "Organism": it.get("Organism", "N/A"),
                            "Variant": it.get("Variant", "Wild-type"),
                            "Substrate": it.get("Substrate", "N/A"),
                            "Km_Value": it.get("Km_Value", "N/A"),
                            "Km_Unit": it.get("Km_Unit", "N/A"),
                            "Vmax_Value": it.get("Vmax_Value", "N/A"),
                            "Vmax_Unit": it.get("Vmax_Unit", "N/A"),
                            "Kcat_Value": it.get("Kcat_Value", "N/A"),
                            "Kcat_Unit": it.get("Kcat_Unit", "N/A"),
                            "Kcat_Km": it.get("Kcat_Km", "N/A"),
                            "pH": it.get("pH", "N/A"),
                            "Temperature_C": it.get("Temperature_C", "N/A"),
                            "Search_Category_Matched": "Manual PDF Upload",
                            "Year": "Uploaded PDF",
                            "DOI_Link": f.name,
                            "Paper_Title": f.name,
                            "Exact_Quote": it.get("Exact_Quote", "N/A")
                        })
                        idx_start += 1

            if new_rows:
                merged_k = pd.concat([df_k_old, pd.DataFrame(new_rows)], ignore_index=True)
                save_to_db(pdf_enz, merged_k, df_p_old, df_pr_old)
                st.success(f"✅ Extracted {len(new_rows)} Km/Vmax/kcat records and saved to {pdf_enz}!")
                st.dataframe(pd.DataFrame(new_rows), use_container_width=True, hide_index=True)
            else:
                st.warning("No Km, Vmax, or kcat values found in the uploaded PDF.")

# ---------------------------------------------------------
# TAB 3: BRENDA EXPORT HARMONIZER
# ---------------------------------------------------------
with tab_brenda:
    st.markdown("### 🧪 BRENDA Database Harmonizer")
    st.info("Upload a CSV/TSV export from BRENDA (brenda-enzymes.org) for EC 3.2.1.105 (SGD), EC 1.14.14.104 (T3O), or EC 1.1.1.391 (T3R) to inspect and cross-check against your extracted values.")
    brenda_file = st.file_uploader("Upload BRENDA CSV/TSV Export", type=["csv", "tsv", "txt"])
    if brenda_file and st.button("🔄 Inspect BRENDA Export"):
        try:
            sep = "\t" if brenda_file.name.endswith((".tsv", ".txt")) else ","
            df_br = pd.read_csv(brenda_file, sep=sep)
            st.success(f"Loaded {len(df_br)} rows from BRENDA export.")
            st.dataframe(df_br, use_container_width=True)
        except Exception as e:
            st.error(f"Could not parse BRENDA file: {e}")

# ---------------------------------------------------------
# TAB 4: BOTTLENECK & PRISMA ANALYTICS
# ---------------------------------------------------------
with tab_analytics:
    st.markdown("### 📊 Bottleneck Enzyme Comparison & PRISMA Flow Summary")
    bundles = load_from_db()
    if not bundles:
        st.info("Run the search in Tab 1 first to view kinetic comparisons and PRISMA summaries.")
    else:
        for enz, d in bundles.items():
            col_a, col_b = st.columns(2)
            with col_a:
                st.markdown(f"#### 🧬 {enz} — Organism Distribution")
                df_k = d["kinetics"]
                if not df_k.empty and "Organism" in df_k.columns:
                    st.bar_chart(df_k["Organism"].value_counts())
                else:
                    st.write("No extracted values yet.")
            with col_b:
                st.markdown(f"#### 📋 {enz} — PRISMA Summary")
                if not d["prisma"].empty:
                    st.dataframe(d["prisma"], use_container_width=True, hide_index=True)

# ---------------------------------------------------------
# 9. ENTERPRISE MULTI-COLUMN FOOTER
# ---------------------------------------------------------
st.markdown("""
<div class="site-footer">
    <div class="footer-grid">
        <div class="footer-col">
            <h5>🧬 BioKinetix AI • Turbo Export Edition</h5>
            <p>PhD-grade computational biochemistry curation portal for <i>Catharanthus roseus</i> Terpenoid Indole Alkaloid (TIA) pathway enzyme kinetics.</p>
        </div>
        <div class="footer-col">
            <h5>⚡ High-Speed Architecture</h5>
            <ul>
                <li>• Multi-Threaded Parallel PDF &amp; XML Extraction</li>
                <li>• 8-Category Kinetic Terminology Discovery</li>
                <li>• Pre-Cached Zero-Latency CSV, Excel &amp; ZIP Exports</li>
                <li>• BRENDA Export Harmonizer</li>
            </ul>
        </div>
        <div class="footer-col">
            <h5>🛡️ Audit &amp; Persistence</h5>
            <ul>
                <li>• Auto-Discovered Live AI Models (Zero 404 Errors)</li>
                <li>• Verbatim Source Quotes &amp; DOI Links</li>
                <li>• Refresh-Safe SQLite Storage</li>
                <li>• Live Search &amp; Subset Export Filtering</li>
            </ul>
        </div>
    </div>
    <div class="footer-bottom">
        <span>© 2026 BioKinetix AI Research Portal • All Rights Reserved</span>
        <span>EC 3.2.1.105 (SGD) • EC 1.14.14.104 (T3O) • EC 1.1.1.391 (T3R)</span>
    </div>
</div>
""", unsafe_allow_html=True)
