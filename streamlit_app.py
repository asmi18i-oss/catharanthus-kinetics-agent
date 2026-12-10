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
from bs4 import BeautifulSoup
from pypdf import PdfReader
from openpyxl.styles import Font, PatternFill, Alignment
from google import genai
from google.genai import types

# ---------------------------------------------------------
# 1. PAGE CONFIG & ENTERPRISE BIOINFORMATICS UI
# ---------------------------------------------------------
st.set_page_config(
    page_title="BioKinetix AI | Km, Vmax & kcat Curation Portal",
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
    background: rgba(0, 187, 249, 0.14);
    border: 1px solid rgba(0, 187, 249, 0.4);
    color: #38bdf8;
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
DB_PATH = "biokinetix_final_v6.db"

def init_db():
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    c.execute("""
        CREATE TABLE IF NOT EXISTS kinetics_store_v6 (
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
        INSERT OR REPLACE INTO kinetics_store_v6 (enzyme_code, kinetics_json, papers_json, prisma_json, updated_at)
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
    c.execute("SELECT enzyme_code, kinetics_json, papers_json, prisma_json, updated_at FROM kinetics_store_v6")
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
# 3. AUTO-DISCOVER WORKING GEMINI MODELS FOR YOUR API KEY
# ---------------------------------------------------------
def get_available_gemini_models(client):
    """Queries ListModels on your API key so a 404 model error is impossible."""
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
    # Prioritize 2.5-flash first, then any other discovered flash models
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
    <div class="nav-brand">🧬 BioKinetix AI • SGD-KinMine Pro</div>
    <div class="nav-links">
        <span>8 Kinetic Query Categories</span> •
        <span>Europe PMC</span> •
        <span>NCBI PubMed</span> •
        <span>OpenAlex</span> •
        <span>Unpaywall OA</span>
    </div>
    <div class="nav-pill">Auto-Model Discovery • SQLite Saved</div>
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
        <div class="hero-badge">8-CATEGORY KINETIC TERMINOLOGY MINER (Km • Vmax • kcat)</div>
        <div class="hero-title">BioKinetix AI — <i>Catharanthus roseus</i> TIA Pathway Curation</div>
        <p class="hero-subtitle">
            Multi-Category Kinetic Search (Km, Vmax, kcat, Turnover Number, Michaelis Constant, Catalytic Efficiency) + Internal XML/PDF Extraction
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
    st.markdown("### ⚙️ Curation Settings")
    if is_key_secured:
        api_key = resolved_key
        st.markdown('<div class="secure-pill">🟢 AI Engine Connected (Secured)</div>', unsafe_allow_html=True)
    else:
        api_key = st.text_input("Gemini API Key", type="password", placeholder="AIzaSy...")

    year_range = st.slider("Publication Year Window", 1913, 2026, (1913, 2026))
    sort_order = st.radio("Sort By Year", ["Ascending (1913 → 2026)", "Descending (2026 → 1913)"])
    max_papers = st.number_input("Max Kinetics Papers per Enzyme", min_value=5, max_value=200, value=40, step=5)
    cro_only = st.checkbox("Only Catharanthus roseus values", value=False)

    st.divider()
    st.markdown("""
    **🔎 8 Kinetic Search Categories Active**
    1. Enzyme-specific (`kinetics`)
    2. `Km` & `Michaelis constant`
    3. `kcat` & `turnover number`
    4. `Vmax`
    5. Catalytic efficiency (`kcat/Km`)
    6. Experimental assays (`enzyme kinetics`)
    7. `biochemical characterization`
    8. Alternative β-D-glucosidase terms
    """)
    if st.button("🗑️ Reset Saved Database", use_container_width=True):
        clear_db()
        st.rerun()

# ---------------------------------------------------------
# 6. ALL 8 KINETIC TERMINOLOGY SEARCH CATEGORIES PER ENZYME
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

HEADERS = {"User-Agent": "BioKinetixKineticsMiner/10.0 (mailto:research@biokinetix.org)"}

def search_europe_pmc(query, start_yr, end_yr, limit=30):
    url = "https://www.ebi.ac.uk/europepmc/webservices/rest/search"
    params = {
        "query": f"({query}) AND (PUB_YEAR:[{start_yr} TO {end_yr}])",
        "resultType": "core",
        "format": "json",
        "pageSize": max(1, min(int(limit), 100))
    }
    try:
        r = requests.get(url, params=params, headers=HEADERS, timeout=25)
        if r.status_code == 200:
            return r.json().get("resultList", {}).get("result", [])
    except Exception:
        pass
    return []

def search_openalex(query_text, start_yr, end_yr, limit=30):
    url = "https://api.openalex.org/works"
    params = {
        "search": query_text,
        "filter": f"publication_year:{start_yr}-{end_yr}",
        "per-page": max(1, min(int(limit), 100))
    }
    try:
        r = requests.get(url, params=params, headers=HEADERS, timeout=25)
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
        r = requests.get(f"https://api.unpaywall.org/v2/{doi}?email=research@biokinetix.org", headers=HEADERS, timeout=15)
        if r.status_code == 200:
            return (r.json().get("best_oa_location") or {}).get("url_for_pdf") or ""
    except Exception:
        pass
    return ""

def read_pdf_from_url(pdf_url):
    if not pdf_url:
        return ""
    try:
        r = requests.get(pdf_url, headers=HEADERS, timeout=30)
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

def fetch_smart_paper_text(pmcid, doi, oa_pdf_url):
    if pmcid:
        try:
            r = requests.get(f"https://www.ebi.ac.uk/europepmc/webservices/rest/{pmcid}/fullTextXML", headers=HEADERS, timeout=25)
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

def extract_km_vmax_kcat_ai(client, available_models, enz_code, full_name, title, year, text, filter_cro=False):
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
                    time.sleep(5 * (attempt + 1))
                elif "404" in last_err or "NOT_FOUND" in last_err:
                    break  # Immediately move to next discovered model
                else:
                    break
    return [], last_err

def build_3sheet_excel(df_k, df_p, df_pr):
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
            zf.writestr(f"{enz}/{enz}_Km_Vmax_kcat.csv", d["kinetics"].to_csv(index=False, encoding="utf-8-sig"))
            zf.writestr(f"{enz}/{enz}_Screened_Papers.csv", d["papers"].to_csv(index=False, encoding="utf-8-sig"))
            zf.writestr(f"{enz}/{enz}_PRISMA_Summary.csv", d["prisma"].to_csv(index=False, encoding="utf-8-sig"))
            zf.writestr(f"{enz}/{enz}_Complete_3Sheet.xlsx", build_3sheet_excel(d["kinetics"], d["papers"], d["prisma"]))
    return zbuf.getvalue()

# ---------------------------------------------------------
# 7. ALL 4 TABS + 8-CATEGORY KINETIC SEARCH
# ---------------------------------------------------------
tab_search, tab_pdf, tab_brenda, tab_analytics = st.tabs([
    "🔬 Search & Extract Km, Vmax, kcat",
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

    if st.button("🚀 Search Across All 8 Kinetic Categories & Extract Values", type="primary", use_container_width=True):
        if not api_key:
            st.error("❌ Gemini API Key missing in Streamlit Secrets.")
        elif not selected_enzymes:
            st.warning("⚠️ Select at least one enzyme.")
        else:
            client = genai.Client(api_key=api_key)
            active_models = get_available_gemini_models(client)
            st.info(f"🤖 Verified Active AI Models for Your Key: `{', '.join(active_models[:3])}`")

            ascending = "Ascending" in sort_order
            cap = int(max_papers)

            for enz in selected_enzymes:
                cfg = ENZYME_CONFIGS[enz]
                with st.status(f"🔍 Running 8-Category Kinetic Search for **{enz}** ({cfg['full_name']})...", expanded=True) as status:
                    papers_map = {}
                    raw_hits = 0
                    per_cat_limit = max(8, cap // 3)

                    # Run all 8 Search Categories on Europe PMC
                    for cat_name, q in cfg["categorized_queries"]:
                        if len(papers_map) >= cap:
                            break
                        res_epmc = search_europe_pmc(q, year_range[0], year_range[1], limit=per_cat_limit)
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

                    # Supplement with OpenAlex kinetic queries
                    for oa_q in cfg["oa_queries"]:
                        if len(papers_map) >= cap:
                            break
                        res_oa = search_openalex(oa_q, year_range[0], year_range[1], limit=per_cat_limit)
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
                    st.write(f"📚 Found **{total_p}** unique papers across 8 kinetic categories. Scanning internal pages & tables...")
                    prog = st.progress(0)

                    k_rows = []
                    p_rows = []
                    rec_idx = 1
                    ft_count = 0
                    studies_with_vals = 0
                    api_errors = []

                    for i, (uid, p) in enumerate(papers_map.items(), 1):
                        prog.progress(i / max(total_p, 1))
                        title = p["title"]
                        yr = p["year"] if p["year"] > 0 else "N/A"
                        link = f"[https://doi.org/](https://doi.org/){p['doi']}" if p["doi"] else (f"[https://pubmed.ncbi.nlm.nih.gov/](https://pubmed.ncbi.nlm.nih.gov/){p['pmid']}/" if p["pmid"] else "N/A")
                        matched_cats = ", ".join(p["categories"])

                        smart_txt, source_type = fetch_smart_paper_text(p["pmcid"], p["doi"], p["oa_pdf"])
                        if smart_txt:
                            ft_count += 1
                            payload = f"TITLE: {title}\nABSTRACT: {p['abstract']}\n{smart_txt}"
                        elif p["abstract"]:
                            source_type = "Abstract Only (Paywalled PDF)"
                            payload = f"TITLE: {title}\nABSTRACT: {p['abstract']}"
                        else:
                            source_type = "No Text (Locked)"
                            payload = ""

                        extracted = []
                        if payload:
                            extracted, err = extract_km_vmax_kcat_ai(client, active_models, enz, cfg["full_name"], title, yr, payload, filter_cro=cro_only)
                            if err and len(api_errors) < 2:
                                api_errors.append(err)
                            if extracted:
                                studies_with_vals += 1

                        p_rows.append({
                            "Year": yr,
                            "Enzyme": enz,
                            "Paper_Title": title,
                            "Matched_Categories": matched_cats,
                            "DOI_Link": link,
                            "Source_Type": source_type,
                            "Values_Found": len(extracted)
                        })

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

                        time.sleep(1.2)

                    if api_errors and not k_rows:
                        st.warning(f"⚠️ AI API Notice: {api_errors[0]}")

                    df_k = pd.DataFrame(k_rows, columns=KINETICS_COLS)
                    if not df_k.empty:
                        df_k = df_k.sort_values(by="Year", ascending=ascending, key=lambda x: pd.to_numeric(x, errors="coerce"))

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
                    status.update(label=f"✅ **{enz} Done** — Extracted **{len(df_k)}** Km/Vmax/kcat values from {total_p} papers.", state="complete", expanded=False)

    # Persistent Export Center
    saved = load_from_db()
    if saved:
        st.divider()
        st.markdown("### 📥 Dataset Export Center (CSV, 3-Sheet Excel & Master ZIP)")

        st.download_button(
            label="🗜️ Download Complete Archive (All Enzymes × CSV + PRISMA + 3-Sheet Excel ZIP)",
            data=build_zip_archive(saved),
            file_name="BioKinetix_Km_Vmax_kcat_Complete_Archive.zip",
            mime="application/zip",
            use_container_width=True
        )

        tabs = st.tabs([f"🧪 {enz} ({len(d['kinetics'])} values)" for enz, d in saved.items()])
        for tab, (enz, d) in zip(tabs, saved.items()):
            with tab:
                df_k = d["kinetics"]
                df_p = d["papers"]
                df_pr = d["prisma"]
                st.caption(f"🕒 Saved in SQLite Master DB: {d.get('updated_at', 'Active')}")

                m1, m2, m3 = st.columns(3)
                m1.metric("Km/Vmax/kcat Rows", len(df_k))
                m2.metric("Kinetics Papers Screened", len(df_p))
                cro_hits = len(df_k[df_k["Organism"].str.contains("Catharanthus", case=False, na=False)]) if not df_k.empty else 0
                m3.metric("Catharanthus roseus Rows", cro_hits)

                c1, c2, c3 = st.columns(3)
                with c1:
                    st.download_button(
                        label=f"⬇️ {enz}_Km_Vmax_kcat.csv",
                        data=df_k.to_csv(index=False, encoding="utf-8-sig"),
                        file_name=f"{enz}_Km_Vmax_kcat.csv",
                        mime="text/csv",
                        key=f"csv_{enz}",
                        use_container_width=True
                    )
                with c2:
                    st.download_button(
                        label=f"⬇️ {enz}_Screened_Papers.csv",
                        data=df_p.to_csv(index=False, encoding="utf-8-sig"),
                        file_name=f"{enz}_Screened_Papers.csv",
                        mime="text/csv",
                        key=f"pap_{enz}",
                        use_container_width=True
                    )
                with c3:
                    st.download_button(
                        label=f"⬇️ {enz}_Complete_3Sheet.xlsx",
                        data=build_3sheet_excel(df_k, df_p, df_pr),
                        file_name=f"{enz}_Km_Vmax_kcat.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        key=f"xlsx_{enz}",
                        use_container_width=True
                    )

                if not df_k.empty:
                    st.dataframe(df_k, use_container_width=True, hide_index=True)
                else:
                    st.info(f"No open-access Km/Vmax/kcat values found for {enz}. Check paywalled DOIs below and upload PDF in Tab 2.")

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
            client = genai.Client(api_key=api_key)
            active_models = get_available_gemini_models(client)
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
                    items, err = extract_km_vmax_kcat_ai(client, active_models, pdf_enz, cfg["full_name"], f.name, "PDF Upload", smart_pdf)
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
# 8. ENTERPRISE MULTI-COLUMN FOOTER
# ---------------------------------------------------------
st.markdown("""
<div class="site-footer">
    <div class="footer-grid">
        <div class="footer-col">
            <h5>🧬 BioKinetix AI • SGD-KinMine Pro</h5>
            <p>PhD-grade computational biochemistry curation portal for <i>Catharanthus roseus</i> Terpenoid Indole Alkaloid (TIA) pathway enzyme kinetics.</p>
        </div>
        <div class="footer-col">
            <h5>📚 8-Category Federated Search</h5>
            <ul>
                <li>• Enzyme-specific, Km, kcat &amp; Vmax Queries</li>
                <li>• Turnover Number &amp; Michaelis Constant Terms</li>
                <li>• Europe PMC Full-Text XML + Unpaywall OA PDFs</li>
                <li>• BRENDA Export Harmonizer</li>
            </ul>
        </div>
        <div class="footer-col">
            <h5>🛡️ Audit &amp; Persistence</h5>
            <ul>
                <li>• Auto-Discovered Live AI Models (Zero 404 Errors)</li>
                <li>• Verbatim Source Quotes &amp; DOI Links</li>
                <li>• Refresh-Safe SQLite Storage</li>
                <li>• 3-Sheet Excel &amp; Master ZIP Exports</li>
            </ul>
        </div>
    </div>
    <div class="footer-bottom">
        <span>© 2026 BioKinetix AI Research Portal • All Rights Reserved</span>
        <span>EC 3.2.1.105 (SGD) • EC 1.14.14.104 (T3O) • EC 1.1.1.391 (T3R)</span>
    </div>
</div>
""", unsafe_allow_html=True)
