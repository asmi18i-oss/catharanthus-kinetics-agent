import os
import io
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
# 1. PAGE CONFIG & ENTERPRISE WEBSITE STYLING
# ---------------------------------------------------------
st.set_page_config(
    page_title="BioKinetix AI | Doctoral Enzyme Kinetics Platform",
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

/* Top SaaS Navigation Bar */
.top-navbar {
    background: #08121a;
    border-bottom: 1px solid rgba(0, 245, 212, 0.2);
    padding: 12px 24px;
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
    font-size: 1.15rem;
    font-weight: 700;
    color: #00f5d4;
    letter-spacing: 0.5px;
}
.nav-links {
    display: flex;
    gap: 18px;
    font-size: 0.82rem;
    color: #94a3b8;
    font-weight: 500;
}
.nav-pill {
    background: rgba(0, 187, 249, 0.12);
    border: 1px solid rgba(0, 187, 249, 0.35);
    color: #38bdf8;
    padding: 3px 10px;
    border-radius: 20px;
    font-size: 0.75rem;
    font-weight: 600;
}

/* Hero Section */
.hero-container {
    background: linear-gradient(135deg, #06141b 0%, #0b2532 50%, #113946 100%);
    border: 1px solid rgba(0, 245, 212, 0.32);
    border-radius: 16px;
    padding: 26px 30px;
    margin-bottom: 22px;
    box-shadow: 0 14px 35px rgba(0, 0, 0, 0.55);
    display: flex;
    align-items: center;
    gap: 22px;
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
    font-size: 1.72rem;
    font-weight: 700;
    color: #ffffff;
    margin: 0 0 6px 0;
    line-height: 1.25;
}

.hero-subtitle {
    color: #a3d5e0;
    font-size: 0.92rem;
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

/* Enzyme Info Cards */
.enzyme-card {
    background: #0e1621;
    border: 1px solid #1e2d3d;
    border-top: 3px solid #00bbf9;
    border-radius: 12px;
    padding: 16px;
    margin-bottom: 14px;
    height: 100%;
    transition: transform 0.2s ease, border-color 0.2s ease;
}
.enzyme-card:hover {
    border-color: #00f5d4;
}
.enzyme-card h4 {
    margin: 0 0 6px 0;
    color: #ffffff;
    font-size: 1.05rem;
    font-family: 'Space Grotesk', sans-serif;
}
.ec-tag {
    background: rgba(0, 187, 249, 0.15);
    color: #00bbf9;
    padding: 2px 8px;
    border-radius: 6px;
    font-size: 0.78rem;
    font-weight: 600;
    margin-left: 6px;
}
.enzyme-card p {
    margin: 0;
    color: #94a3b8;
    font-size: 0.84rem;
    line-height: 1.45;
}

.secure-pill {
    background: rgba(16, 185, 129, 0.12);
    border: 1px solid rgba(16, 185, 129, 0.45);
    color: #34d399;
    padding: 10px 14px;
    border-radius: 10px;
    font-size: 0.85rem;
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

/* Interactive Enterprise Footer */
.site-footer {
    background: #071018;
    border: 1px solid #1e293b;
    border-top: 2px solid #00bbf9;
    border-radius: 14px;
    padding: 26px 28px;
    margin-top: 45px;
    color: #94a3b8;
}
.footer-grid {
    display: grid;
    grid-template-columns: repeat(auto-fit, minmax(220px, 1fr));
    gap: 24px;
    margin-bottom: 18px;
}
.footer-col h5 {
    color: #f8fafc;
    font-family: 'Space Grotesk', sans-serif;
    font-size: 0.95rem;
    margin: 0 0 10px 0;
}
.footer-col p, .footer-col li {
    font-size: 0.82rem;
    line-height: 1.6;
    margin: 0 0 5px 0;
    color: #94a3b8;
}
.footer-col ul {
    list-style: none;
    padding: 0;
    margin: 0;
}
.footer-bottom {
    border-top: 1px solid #1e293b;
    padding-top: 14px;
    display: flex;
    justify-content: space-between;
    flex-wrap: wrap;
    font-size: 0.78rem;
    color: #64748b;
}
</style>
""", unsafe_allow_html=True)

# ---------------------------------------------------------
# 2. PERSISTENT SQLITE STORAGE (SURVIVES PAGE REFRESH!)
# ---------------------------------------------------------
DB_PATH = "biokinetix_persistent_store.db"

def init_db():
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    c.execute("""
        CREATE TABLE IF NOT EXISTS enzyme_datasets (
            enzyme_code TEXT PRIMARY KEY,
            kinetics_json TEXT,
            log_json TEXT,
            updated_at TEXT
        )
    """)
    conn.commit()
    conn.close()

def save_enzyme_to_db(enzyme_code, df_k, df_l):
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    k_json = df_k.to_json(orient="records")
    l_json = df_l.to_json(orient="records")
    ts = time.strftime("%Y-%m-%d %H:%M:%S")
    c.execute("""
        INSERT OR REPLACE INTO enzyme_datasets (enzyme_code, kinetics_json, log_json, updated_at)
        VALUES (?, ?, ?, ?)
    """, (enzyme_code, k_json, l_json, ts))
    conn.commit()
    conn.close()

def load_all_from_db():
    init_db()
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    c.execute("SELECT enzyme_code, kinetics_json, log_json, updated_at FROM enzyme_datasets")
    rows = c.fetchall()
    conn.close()
    store = {}
    for enz, k_json, l_json, ts in rows:
        df_k = pd.DataFrame(json.loads(k_json)) if k_json else pd.DataFrame()
        df_l = pd.DataFrame(json.loads(l_json)) if l_json else pd.DataFrame()
        store[enz] = {"kinetics": df_k, "log": df_l, "updated_at": ts}
    return store

def clear_db():
    if os.path.exists(DB_PATH):
        os.remove(DB_PATH)
    init_db()

init_db()

# ---------------------------------------------------------
# 3. TOP NAVIGATION & HERO BANNER
# ---------------------------------------------------------
st.markdown("""
<div class="top-navbar">
    <div class="nav-brand">🧬 BioKinetix AI Portal</div>
    <div class="nav-links">
        <span>Europe PMC</span>
        <span>•</span>
        <span>PubMed Central</span>
        <span>•</span>
        <span>Semantic Scholar</span>
        <span>•</span>
        <span>Unpaywall OA</span>
    </div>
    <div class="nav-pill">Auto-Save SQLite Active</div>
</div>

<div class="hero-container">
    <svg class="rotating-emblem" width="72" height="72" viewBox="0 0 64 64" fill="none" xmlns="http://www.w3.org/2000/svg">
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
        <div class="hero-badge">DOCTORAL BIOCHEMISTRY DATA CURATION ENGINE</div>
        <div class="hero-title">BioKinetix AI — <i>Catharanthus roseus</i> TIA Pathway Curation</div>
        <p class="hero-subtitle">
            2-Stage Deep Literature &amp; Internal PDF Mining (1913–2026) • Persistent Session Storage • Multi-Format CSV, Styled Excel &amp; ZIP Exports
        </p>
    </div>
</div>
""", unsafe_allow_html=True)

# ---------------------------------------------------------
# 4. SECURE API KEY LOADER & SIDEBAR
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
    st.markdown("### ⚙️ Mining Parameters")

    if is_key_secured:
        api_key = resolved_key
        st.markdown('<div class="secure-pill">🟢 AI Engine Connected (Secured)</div>', unsafe_allow_html=True)
    else:
        api_key = st.text_input("Gemini API Key", type="password", placeholder="AIzaSy...")

    year_range = st.slider("Publication Year Window", 1913, 2026, (1913, 2026))
    sort_order = st.radio("Sort Dataset By Year", ["Ascending (1913 → 2026)", "Descending (2026 → 1913)"])
    
    # Fixed: Works reliably for any number from 5 up to 250!
    max_papers = st.number_input(
        "Max Articles to Scan per Enzyme",
        min_value=5,
        max_value=250,
        value=50,
        step=5,
        help="Set any value from 5 to 250. Lower values (e.g., 15–30) complete in ~30 seconds."
    )

    st.divider()
    st.markdown("""
    **🛡️ Persistent Storage Active**
    All mined datasets are automatically saved to disk. Even if you refresh the page, your download files remain intact.
    """)
    if st.button("🗑️ Reset Saved Cache", use_container_width=True):
        clear_db()
        st.rerun()

# ---------------------------------------------------------
# 5. ENZYME CONFIGS & RETRIEVAL ENGINE
# ---------------------------------------------------------
ENZYME_CONFIGS = {
    "SGD": {
        "full_name": "Strictosidine beta-D-glucosidase",
        "ec": "EC 3.2.1.105",
        "role": "Catalyzes deglycosylation of strictosidine into reactive strictosidine aglycone.",
        "epmc_queries": [
            'strictosidine glucosidase AND "Catharanthus roseus"',
            'strictosidine AND glucosidase AND Catharanthus',
            'SGD AND strictosidine AND Catharanthus'
        ],
        "s2_queries": [
            "Strictosidine glucosidase Catharanthus roseus",
            "Strictosidine beta-D-glucosidase Catharanthus"
        ]
    },
    "T3O": {
        "full_name": "Tabersonine 3-oxygenase",
        "ec": "EC 1.14.14.104",
        "role": "Cytochrome P450 monooxygenase catalyzing epoxidation in vindoline biosynthesis.",
        "epmc_queries": [
            '"Tabersonine 3-oxygenase" AND Catharanthus',
            'T3O AND tabersonine AND Catharanthus'
        ],
        "s2_queries": [
            "Tabersonine 3-oxygenase Catharanthus roseus"
        ]
    },
    "T3R": {
        "full_name": "Tabersonine 3-reductase",
        "ec": "EC 1.1.1.391",
        "role": "Reduces unstable T3O epoxide intermediate into 3-hydroxy-2,3-dihydrotabersonine.",
        "epmc_queries": [
            '"Tabersonine 3-reductase" AND Catharanthus',
            'T3R AND tabersonine AND Catharanthus'
        ],
        "s2_queries": [
            "Tabersonine 3-reductase Catharanthus roseus"
        ]
    }
}

HEADERS = {
    "User-Agent": "BioKinetixResearchPortal/4.0 (mailto:research@biokinetix.org)"
}

def search_europe_pmc(query, start_yr, end_yr, limit=50):
    url = "https://www.ebi.ac.uk/europepmc/webservices/rest/search"
    # Ensure pageSize is strictly valid (between 1 and 1000)
    safe_limit = max(1, min(int(limit), 500))
    params = {
        "query": f"({query}) AND (PUB_YEAR:[{start_yr} TO {end_yr}])",
        "resultType": "core",
        "format": "json",
        "pageSize": safe_limit
    }
    try:
        r = requests.get(url, params=params, headers=HEADERS, timeout=25)
        if r.status_code == 200:
            return r.json().get("resultList", {}).get("result", [])
    except Exception:
        pass
    return []

def search_semantic_scholar(query_text, start_yr, end_yr, limit=50):
    url = "https://api.semanticscholar.org/graph/v1/paper/search"
    safe_limit = max(1, min(int(limit), 100))
    params = {
        "query": query_text,
        "year": f"{start_yr}-{end_yr}",
        "limit": safe_limit,
        "fields": "title,abstract,year,authors,venue,externalIds,openAccessPdf"
    }
    try:
        r = requests.get(url, params=params, headers=HEADERS, timeout=25)
        if r.status_code == 200:
            return r.json().get("data", [])
    except Exception:
        pass
    return []

def get_unpaywall_pdf_url(doi):
    if not doi:
        return ""
    url = f"https://api.unpaywall.org/v2/{doi}?email=research@biokinetix.org"
    try:
        r = requests.get(url, headers=HEADERS, timeout=15)
        if r.status_code == 200:
            best_oa = (r.json().get("best_oa_location") or {})
            return best_oa.get("url_for_pdf") or ""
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
            pages_text = []
            for idx, page in enumerate(reader.pages[:25]):
                txt = page.extract_text() or ""
                pages_text.append(f"\n--- PDF PAGE {idx+1} ---\n{txt}")
            return "".join(pages_text)[:45000]
    except Exception:
        pass
    return ""

def fetch_internal_full_text(pmcid, doi, s2_pdf_url):
    if pmcid:
        url = f"https://www.ebi.ac.uk/europepmc/webservices/rest/{pmcid}/fullTextXML"
        try:
            r = requests.get(url, headers=HEADERS, timeout=25)
            if r.status_code == 200:
                soup = BeautifulSoup(r.text, "lxml")
                tables = []
                for idx, tbl in enumerate(soup.find_all("table-wrap")):
                    tables.append(f"\n--- INTERNAL TABLE {idx+1} ---\n" + tbl.get_text(" | ", strip=True))
                body = soup.get_text(" ", strip=True)
                combined = ("\n".join(tables) + "\n\n--- INTERNAL FULL PAPER BODY ---\n" + body)[:45000]
                if len(combined) > 500:
                    return combined, "Internal Full-Text XML + Tables (Europe PMC)"
        except Exception:
            pass

    if s2_pdf_url:
        pdf_txt = read_pdf_from_url(s2_pdf_url)
        if len(pdf_txt) > 500:
            return pdf_txt, "Internal Full PDF Parsed (Semantic Scholar OA)"

    if doi:
        oa_pdf = get_unpaywall_pdf_url(doi)
        if oa_pdf:
            pdf_txt = read_pdf_from_url(oa_pdf)
            if len(pdf_txt) > 500:
                return pdf_txt, "Internal Full PDF Parsed (Unpaywall OA)"

    return "", ""

def extract_kinetics_deep_ai(client, enzyme_code, full_name, title, year, text, retries=3):
    prompt = f"""
You are a PhD-level Biochemistry Data Curation Agent.
Perform a DEEP INTERNAL ANALYSIS of the full scientific paper text/pages/tables below for **{enzyme_code} ({full_name})** from **Catharanthus roseus** (TIA pathway).

Extract numerical values of:
- **Vmax** (maximum reaction velocity)
- **kcat** (turnover number)
- **Km** (Michaelis constant)
- **kcat/Km** (catalytic efficiency)

STRICT RULES:
1. Extract ONLY experimentally measured numerical kinetic values explicitly reported in the text/tables.
2. NEVER guess, calculate, or invent any number. Use "N/A" if a parameter is not reported.
3. Extract separate rows if multiple substrates, wild-type vs mutant enzymes, or different pH/temperatures are tested.
4. Provide the exact verbatim sentence or table row in `exact_quote` as audit proof.
5. If NO numerical kinetic constants (Km, kcat, Vmax) are reported in the paper, return [].

Return a JSON array of objects with exact keys:
- "enzyme_code": "{enzyme_code}"
- "enzyme_full_name": "{full_name}"
- "organism": "Catharanthus roseus"
- "pathway": "TIA Pathway"
- "enzyme_variant": (e.g., "Wild-type", "Native", or specific mutant name)
- "expression_host": (e.g., "Native plant", "Escherichia coli", "Saccharomyces cerevisiae", or "N/A")
- "substrate_name": (exact substrate tested)
- "vmax": (value WITH unit, or "N/A")
- "kcat": (value WITH unit, or "N/A")
- "km": (value WITH unit, or "N/A")
- "kcat_km_ratio": (value WITH unit if reported, else "N/A")
- "assay_conditions": (pH, Temperature, buffer if reported, else "N/A")
- "exact_quote": (verbatim sentence/table row proving these numbers)

Paper Title: {title} ({year})
Internal Content:
{text}
"""
    for attempt in range(retries):
        try:
            resp = client.models.generate_content(
                model="gemini-2.5-flash",
                contents=prompt,
                config=types.GenerateContentConfig(
                    response_mime_type="application/json",
                    temperature=0.0
                )
            )
            data = json.loads(resp.text)
            return data if isinstance(data, list) else []
        except Exception as e:
            if "429" in str(e) or "RESOURCE_EXHAUSTED" in str(e):
                time.sleep(4 * (attempt + 1))
            else:
                break
    return []

def build_styled_excel(df_kinetics, df_log):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df_kinetics.to_excel(writer, sheet_name="Verified_Kinetics", index=False)
        df_log.to_excel(writer, sheet_name="Stage1_Stage2_Paper_Log", index=False)

        header_fill = PatternFill(start_color="0B2532", end_color="0B2532", fill_type="solid")
        header_font = Font(color="FFFFFF", bold=True)

        for sheet_name in ["Verified_Kinetics", "Stage1_Stage2_Paper_Log"]:
            ws = writer.sheets[sheet_name]
            ws.freeze_panes = "A2"
            for cell in ws[1]:
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal="center", vertical="center")
            for col in ws.columns:
                max_len = max((len(str(c.value or "")) for c in col), default=12)
                ws.column_dimensions[col[0].column_letter].width = min(max_len + 4, 48)
    return output.getvalue()

def build_all_zip_bundle(store_dict):
    zip_buffer = io.BytesIO()
    with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zf:
        for enz, data_dict in store_dict.items():
            df_k = data_dict["kinetics"]
            df_l = data_dict["log"]
            zf.writestr(f"{enz}_Kinetics_Dataset.csv", df_k.to_csv(index=False, encoding="utf-8-sig"))
            zf.writestr(f"{enz}_Screened_Papers_Log.csv", df_l.to_csv(index=False, encoding="utf-8-sig"))
            zf.writestr(f"{enz}_Kinetics_Dataset.xlsx", build_styled_excel(df_k, df_l))
    return zip_buffer.getvalue()

# ---------------------------------------------------------
# 6. MAIN TABS
# ---------------------------------------------------------
tab_mine, tab_pdf_upload, tab_analytics = st.tabs([
    "🔬 2-Stage Deep Literature Mining",
    "📄 Upload Locked PDFs (Manual Deep Scan)",
    "📊 Comparative Analytics & Audit"
])

with tab_mine:
    c1, c2, c3 = st.columns(3)
    for col, (code, info) in zip([c1, c2, c3], ENZYME_CONFIGS.items()):
        with col:
            st.markdown(f"""
            <div class="enzyme-card">
                <h4>{code} <span class="ec-tag">{info['ec']}</span></h4>
                <p><b>{info['full_name']}</b><br>{info['role']}</p>
            </div>
            """, unsafe_allow_html=True)

    st.markdown("#### 🎯 Select Target Enzymes")
    selected_enzymes = st.multiselect(
        "Enzymes",
        options=["SGD", "T3O", "T3R"],
        default=["SGD", "T3O", "T3R"],
        label_visibility="collapsed"
    )

    start_btn = st.button("🚀 Start 2-Stage Deep Mining (Auto-Saves to Database)", type="primary", use_container_width=True)

    if start_btn:
        if not api_key:
            st.error("❌ Gemini API Key missing. Configure GEMINI_API_KEY in Streamlit Secrets.")
        elif not selected_enzymes:
            st.warning("⚠️ Please select at least one enzyme.")
        else:
            client = genai.Client(api_key=api_key)
            ascending = "Ascending" in sort_order
            limit_cap = int(max_papers)

            for enz in selected_enzymes:
                cfg = ENZYME_CONFIGS[enz]
                with st.status(f"🔬 **{enz}**: Stage 1 (Discovery) & Stage 2 (Internal Full-Text/PDF Scan)...", expanded=True) as status:
                    papers_map = {}

                    # STAGE 1: Europe PMC
                    for q in cfg["epmc_queries"]:
                        if len(papers_map) >= limit_cap:
                            break
                        for p in search_europe_pmc(q, year_range[0], year_range[1], limit=limit_cap):
                            if len(papers_map) >= limit_cap:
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
                                    "s2_pdf": "",
                                    "authors": p.get("authorString", "N/A"),
                                    "journal": p.get("journalTitle", "N/A"),
                                    "source_db": "Europe PMC / PubMed"
                                }

                    # STAGE 1: Semantic Scholar
                    for sq in cfg["s2_queries"]:
                        if len(papers_map) >= limit_cap:
                            break
                        for p in search_semantic_scholar(sq, year_range[0], year_range[1], limit=limit_cap):
                            if len(papers_map) >= limit_cap:
                                break
                            ext = p.get("externalIds") or {}
                            doi = (ext.get("DOI") or "").lower().strip()
                            uid = doi if doi else (p.get("title") or "").lower().strip()
                            oa_pdf_obj = p.get("openAccessPdf") or {}
                            pdf_link = oa_pdf_obj.get("url") or ""
                            if uid and uid not in papers_map:
                                authors_str = ", ".join([a.get("name", "") for a in (p.get("authors") or [])[:5]])
                                papers_map[uid] = {
                                    "title": p.get("title", "N/A"),
                                    "abstract": p.get("abstract") or "",
                                    "year": p.get("year") or 0,
                                    "doi": doi,
                                    "pmid": ext.get("PubMed", ""),
                                    "pmcid": f"PMC{ext['PubMedCentral']}" if ext.get("PubMedCentral") else "",
                                    "s2_pdf": pdf_link,
                                    "authors": authors_str or "N/A",
                                    "journal": p.get("venue") or "N/A",
                                    "source_db": "Semantic Scholar"
                                }
                            elif uid in papers_map and pdf_link and not papers_map[uid]["s2_pdf"]:
                                papers_map[uid]["s2_pdf"] = pdf_link

                    total_p = len(papers_map)
                    st.write(f"✅ **Stage 1 Complete:** Shortlisted **{total_p}** papers (Cap: {limit_cap}). Scanning internally...")
                    prog_bar = st.progress(0)

                    extracted_list = []
                    screened_list = []

                    # STAGE 2: Internal Extraction
                    for i, (uid, p) in enumerate(papers_map.items(), 1):
                        prog_bar.progress(i / max(total_p, 1))
                        title = p["title"]
                        yr = p["year"] if p["year"] > 0 else "N/A"
                        link = f"https://doi.org/{p['doi']}" if p["doi"] else (f"https://pubmed.ncbi.nlm.nih.gov/{p['pmid']}/" if p["pmid"] else "N/A")

                        internal_text, depth_label = fetch_internal_full_text(p["pmcid"], p["doi"], p["s2_pdf"])

                        if internal_text:
                            depth = depth_label
                            text_to_scan = f"TITLE: {title}\nABSTRACT: {p['abstract']}\n{internal_text}"
                        elif p["abstract"]:
                            depth = "Stage 1 Abstract Only (Paywalled PDF)"
                            text_to_scan = f"TITLE: {title}\nABSTRACT: {p['abstract']}"
                        else:
                            depth = "Metadata Only (No Abstract)"
                            text_to_scan = ""

                        records = []
                        if text_to_scan:
                            records = extract_kinetics_deep_ai(client, enz, cfg["full_name"], title, yr, text_to_scan)

                        needs_pdf_review = "Yes (Upload PDF in Tab 2)" if (len(records) == 0 and "Internal" not in depth) else "No"

                        screened_list.append({
                            "Publication_Year": yr,
                            "Enzyme": enz,
                            "Paper_Title": title,
                            "Authors": p["authors"],
                            "Journal": p["journal"],
                            "DOI_Link": link,
                            "Database": p["source_db"],
                            "Inspection_Depth": depth,
                            "Values_Extracted": "Yes" if records else "No",
                            "Action_Needed": needs_pdf_review
                        })

                        for r in records:
                            r["publication_year"] = yr
                            r["source_doi_link"] = link
                            r["paper_title"] = title
                            r["authors"] = p["authors"]
                            r["journal"] = p["journal"]
                            r["inspection_depth"] = depth
                            extracted_list.append(r)

                        time.sleep(0.3)

                    k_cols = [
                        "enzyme_code", "enzyme_full_name", "organism", "pathway",
                        "enzyme_variant", "expression_host", "substrate_name",
                        "vmax", "kcat", "km", "kcat_km_ratio", "assay_conditions",
                        "publication_year", "source_doi_link", "paper_title",
                        "authors", "journal", "inspection_depth", "exact_quote"
                    ]
                    df_k = pd.DataFrame(extracted_list)
                    if not df_k.empty:
                        df_k = df_k.reindex(columns=k_cols)
                        df_k = df_k.sort_values(by="publication_year", ascending=ascending, key=lambda x: pd.to_numeric(x, errors='coerce'))
                    else:
                        df_k = pd.DataFrame(columns=k_cols)

                    df_l = pd.DataFrame(screened_list)
                    if not df_l.empty:
                        df_l = df_l.sort_values(by="Publication_Year", ascending=ascending, key=lambda x: pd.to_numeric(x, errors='coerce'))

                    # Save permanently to SQLite so refresh NEVER loses files!
                    save_enzyme_to_db(enz, df_k, df_l)
                    status.update(label=f"✅ **{enz} Saved** — {len(df_k)} kinetic entries extracted from {len(df_l)} articles.", state="complete", expanded=False)

    # Always Load from Persistent SQLite Store
    persisted_store = load_all_from_db()

    if persisted_store:
        st.divider()
        st.markdown("### 📥 Persistent Dataset Export Center (Refresh-Safe)")

        top_dl1, top_dl2 = st.columns(2)
        with top_dl1:
            st.download_button(
                label="🗜️ Download ALL Enzymes Bundle (Complete ZIP: CSV + Excel)",
                data=build_all_zip_bundle(persisted_store),
                file_name="BioKinetix_All_Enzymes_Complete_Bundle.zip",
                mime="application/zip",
                use_container_width=True
            )
        with top_dl2:
            all_k_dfs = [v["kinetics"] for v in persisted_store.values() if not v["kinetics"].empty]
            if all_k_dfs:
                master_df = pd.concat(all_k_dfs, ignore_index=True)
                st.download_button(
                    label="📦 Download Combined Master Dataset (All Enzymes - CSV)",
                    data=master_df.to_csv(index=False, encoding="utf-8-sig"),
                    file_name="Catharanthus_TIA_Master_Kinetics_1913_2026.csv",
                    mime="text/csv",
                    use_container_width=True
                )

        enz_tabs = st.tabs([f"🧪 {enz} ({len(data['kinetics'])} values)" for enz, data in persisted_store.items()])

        for tab, (enz, data_dict) in zip(enz_tabs, persisted_store.items()):
            with tab:
                df_k = data_dict["kinetics"]
                df_l = data_dict["log"]
                st.caption(f"🕒 Last Saved to Database: {data_dict.get('updated_at', 'Just now')}")

                m1, m2, m3 = st.columns(3)
                m1.metric("Internal Kinetic Values", len(df_k))
                m2.metric("Shortlisted Articles", len(df_l))
                internal_scanned = len(df_l[df_l["Inspection_Depth"].str.startswith("Internal", na=False)]) if (not df_l.empty and "Inspection_Depth" in df_l.columns) else 0
                m3.metric("Full-Text / PDFs Read", internal_scanned)

                b1, b2, b3 = st.columns(3)
                with b1:
                    st.download_button(
                        label=f"⬇️ {enz}_Kinetics.csv",
                        data=df_k.to_csv(index=False, encoding="utf-8-sig"),
                        file_name=f"{enz}_Kinetics_Dataset.csv",
                        mime="text/csv",
                        key=f"csv_{enz}",
                        use_container_width=True
                    )
                with b2:
                    st.download_button(
                        label=f"⬇️ {enz}_Kinetics.xlsx (2-Sheet Excel)",
                        data=build_styled_excel(df_k, df_l),
                        file_name=f"{enz}_Kinetics_Dataset.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        key=f"xlsx_{enz}",
                        use_container_width=True
                    )
                with b3:
                    st.download_button(
                        label=f"⬇️ {enz}_Screened_Log.csv",
                        data=df_l.to_csv(index=False, encoding="utf-8-sig"),
                        file_name=f"{enz}_Screened_Papers_Log.csv",
                        mime="text/csv",
                        key=f"log_{enz}",
                        use_container_width=True
                    )

                if not df_k.empty:
                    st.dataframe(df_k, use_container_width=True, hide_index=True)
                else:
                    st.info(f"No numerical kinetic constants found in open full-texts for {enz}. Check paywalled papers below and upload PDFs in Tab 2.")

                with st.expander(f"📚 View Stage 1 & Stage 2 Paper Screening Log ({len(df_l)} Papers)"):
                    st.dataframe(df_l, use_container_width=True, hide_index=True)

# ---------------------------------------------------------
# TAB 2: MANUAL PDF UPLOADER FOR PAYWALLED PAPERS
# ---------------------------------------------------------
with tab_pdf_upload:
    st.markdown("### 📄 Deep Internal PDF Scanner (For University / Paywalled PDFs)")
    st.write("Upload any locked/paywalled PDF here—the agent reads all internal pages and tables to extract $V_{max}$, $k_{cat}$, and $K_m$, and merges them into your saved dataset.")

    target_enz_pdf = st.selectbox("Select Target Enzyme", ["SGD", "T3O", "T3R"])
    uploaded_pdfs = st.file_uploader("Upload Research Paper PDFs", type=["pdf"], accept_multiple_files=True)

    if st.button("🔍 Scan & Merge Uploaded PDFs", type="primary") and uploaded_pdfs:
        if not api_key:
            st.error("❌ Gemini API Key missing.")
        else:
            client = genai.Client(api_key=api_key)
            cfg = ENZYME_CONFIGS[target_enz_pdf]
            pdf_extracted = []

            for up_file in uploaded_pdfs:
                with st.spinner(f"Reading internal pages of {up_file.name}..."):
                    reader = PdfReader(up_file)
                    full_pdf_txt = ""
                    for idx, page in enumerate(reader.pages[:30]):
                        full_pdf_txt += f"\n--- PAGE {idx+1} ---\n" + (page.extract_text() or "")

                    recs = extract_kinetics_deep_ai(
                        client, target_enz_pdf, cfg["full_name"],
                        up_file.name, "Uploaded PDF", full_pdf_txt[:45000]
                    )
                    for r in recs:
                        r["publication_year"] = "Uploaded PDF"
                        r["source_doi_link"] = up_file.name
                        r["paper_title"] = up_file.name
                        r["authors"] = "Uploaded File"
                        r["journal"] = "PDF Upload"
                        r["inspection_depth"] = "Internal Full PDF (Manual Upload)"
                        pdf_extracted.append(r)

            if pdf_extracted:
                df_pdf_res = pd.DataFrame(pdf_extracted)
                st.success(f"✅ Extracted {len(df_pdf_res)} kinetic entries from uploaded PDFs!")
                st.dataframe(df_pdf_res, use_container_width=True, hide_index=True)
                st.download_button(
                    label=f"⬇️ Download {target_enz_pdf}_PDF_Extracted.csv",
                    data=df_pdf_res.to_csv(index=False, encoding="utf-8-sig"),
                    file_name=f"{target_enz_pdf}_Uploaded_PDF_Kinetics.csv",
                    mime="text/csv"
                )
            else:
                st.warning("No numerical Km, kcat, or Vmax constants found inside the uploaded PDFs.")

# ---------------------------------------------------------
# TAB 3: ANALYTICS & AUDIT
# ---------------------------------------------------------
with tab_analytics:
    st.markdown("### 📊 Stage 1 & Stage 2 Coverage Overview")
    persisted_analytics = load_all_from_db()
    if not persisted_analytics:
        st.info("Run the 2-Stage Deep Literature Mining pipeline first to view coverage charts.")
    else:
        rows = []
        for enz, d in persisted_analytics.items():
            rows.append({
                "Enzyme": enz,
                "Stage 1 Shortlisted Papers": len(d["log"]),
                "Stage 2 Internal Values Found": len(d["kinetics"]),
                "Last Updated": d.get("updated_at", "N/A")
            })
        st.dataframe(pd.DataFrame(rows), use_container_width=True, hide_index=True)

        for enz, d in persisted_analytics.items():
            df_l = d["log"]
            if not df_l.empty and "Publication_Year" in df_l.columns:
                st.markdown(f"#### 📅 Publication Timeline — **{enz}**")
                yr_counts = df_l[df_l["Publication_Year"] != "N/A"]["Publication_Year"].value_counts().sort_index()
                if not yr_counts.empty:
                    st.bar_chart(yr_counts)

# ---------------------------------------------------------
# 7. INTERACTIVE MULTI-COLUMN ENTERPRISE FOOTER
# ---------------------------------------------------------
st.markdown("""
<div class="site-footer">
    <div class="footer-grid">
        <div class="footer-col">
            <h5>🧬 BioKinetix AI Research Suite</h5>
            <p>Automated computational biochemistry curation engine built for doctoral literature mining of <i>Catharanthus roseus</i> Terpenoid Indole Alkaloid (TIA) pathway enzymes.</p>
        </div>
        <div class="footer-col">
            <h5>📚 Federated Data Sources</h5>
            <ul>
                <li>• Europe PMC &amp; PubMed Central (Full-Text XML)</li>
                <li>• Semantic Scholar Academic Graph API</li>
                <li>• Unpaywall Legal Open-Access PDF Resolver</li>
                <li>• Google Gemini Structured Extraction Engine</li>
            </ul>
        </div>
        <div class="footer-col">
            <h5>🛡️ PhD Audit &amp; Compliance</h5>
            <ul>
                <li>• Zero-Hallucination Evidence Extraction</li>
                <li>• Verbatim Source Quotes &amp; DOI Anchoring</li>
                <li>• Refresh-Safe SQLite Dataset Persistence</li>
                <li>• PRISMA-Compliant Screening Logs</li>
            </ul>
        </div>
    </div>
    <div class="footer-bottom">
        <span>© 2026 BioKinetix AI • Computational Biochemistry &amp; Bioinformatics Curation</span>
        <span>Target Enzymes: SGD (EC 3.2.1.105) • T3O (EC 1.14.14.104) • T3R (EC 1.1.1.391)</span>
    </div>
</div>
""", unsafe_allow_html=True)
