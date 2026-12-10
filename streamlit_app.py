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
    page_title="SGD-KinMine Pro | TIA Pathway Kinetics Curation Platform",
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
# 2. PERSISTENT SQLITE DATABASE (WITH PRISMA & SCHEMA SAFETY)
# ---------------------------------------------------------
DB_PATH = "sgd_kinmine_pro_v2.db"

def init_db():
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    c.execute("""
        CREATE TABLE IF NOT EXISTS curated_enzymes_v2 (
            enzyme_code TEXT PRIMARY KEY,
            params_json TEXT,
            refs_json TEXT,
            log_json TEXT,
            prisma_json TEXT,
            updated_at TEXT
        )
    """)
    conn.commit()
    conn.close()

def save_enzyme_bundle(enzyme_code, df_params, df_refs, df_log, df_prisma):
    init_db()
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    ts = time.strftime("%Y-%m-%d %H:%M:%S")
    c.execute("""
        INSERT OR REPLACE INTO curated_enzymes_v2 (enzyme_code, params_json, refs_json, log_json, prisma_json, updated_at)
        VALUES (?, ?, ?, ?, ?, ?)
    """, (
        enzyme_code,
        df_params.to_json(orient="records"),
        df_refs.to_json(orient="records"),
        df_log.to_json(orient="records"),
        df_prisma.to_json(orient="records"),
        ts
    ))
    conn.commit()
    conn.close()

def load_all_bundles():
    init_db()
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    c.execute("SELECT enzyme_code, params_json, refs_json, log_json, prisma_json, updated_at FROM curated_enzymes_v2")
    rows = c.fetchall()
    conn.close()
    store = {}
    for enz, p_j, r_j, l_j, pr_j, ts in rows:
        store[enz] = {
            "params": pd.DataFrame(json.loads(p_j)) if p_j else pd.DataFrame(),
            "refs": pd.DataFrame(json.loads(r_j)) if r_j else pd.DataFrame(),
            "log": pd.DataFrame(json.loads(l_j)) if l_j else pd.DataFrame(),
            "prisma": pd.DataFrame(json.loads(pr_j)) if pr_j else pd.DataFrame(),
            "updated_at": ts
        }
    return store

def reset_all_bundles():
    if os.path.exists(DB_PATH):
        os.remove(DB_PATH)
    init_db()

init_db()

# ---------------------------------------------------------
# 3. TOP NAVIGATION & HERO BANNER
# ---------------------------------------------------------
st.markdown("""
<div class="top-navbar">
    <div class="nav-brand">🧬 SGD-KinMine Pro • BioKinetix AI</div>
    <div class="nav-links">
        <span>NCBI PubMed</span> •
        <span>Europe PMC</span> •
        <span>OpenAlex</span> •
        <span>CrossRef</span> •
        <span>UniProt</span> •
        <span>Unpaywall OA</span>
    </div>
    <div class="nav-pill">32-Column Standardized Schema • PRISMA Ready</div>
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
        <div class="hero-badge">DOCTORAL TIA PATHWAY BOTTLENECK CURATION ENGINE</div>
        <div class="hero-title">SGD-KinMine Pro — <i>Catharanthus roseus</i> Kinetics Database</div>
        <p class="hero-subtitle">
            Federated Discovery • Internal Full-Text &amp; PDF Extraction • Auto Unit Normalization (µM, s⁻¹, M⁻¹s⁻¹) • Mutagenesis, Cofactor &amp; Inhibitor Tracking
        </p>
    </div>
</div>
""", unsafe_allow_html=True)

# ---------------------------------------------------------
# 4. SECURE API KEY & SIDEBAR CONTROLS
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
    st.markdown("### ⚙️ Curation Controls")

    if is_key_secured:
        api_key = resolved_key
        st.markdown('<div class="secure-pill">🟢 AI Engine Connected (Secured)</div>', unsafe_allow_html=True)
    else:
        api_key = st.text_input("Gemini API Key", type="password", placeholder="AIzaSy...")

    year_range = st.slider("Publication Year Window", 1913, 2026, (1913, 2026))
    sort_order = st.radio("Sort Records By Year", ["Ascending (1913 → 2026)", "Descending (2026 → 1913)"])
    max_papers = st.number_input(
        "Max Articles to Screen per Enzyme",
        min_value=5,
        max_value=250,
        value=50,
        step=5
    )

    species_scope = st.radio(
        "Organism Filter Mode",
        ["All Species (Tag Reference vs Homologs)", "Catharanthus roseus Only"]
    )

    st.divider()
    st.markdown("""
    **🛡️ Thesis Audit Safeguards**
    - **Dual-Unit Storage:** Keeps original reported units AND standardized `µM` / `s⁻¹` columns.
    - **No Inferred $k_{cat}$:** Strictly avoids calculating $k_{cat}$ without active enzyme concentration.
    - **Conflict & Duplicate Flagging:** Marks duplicate measurements across papers automatically.
    """)
    if st.button("🗑️ Reset Saved Database", use_container_width=True):
        reset_all_bundles()
        st.rerun()

# ---------------------------------------------------------
# 5. ENZYME METADATA & UNIT NORMALIZATION HELPERS
# ---------------------------------------------------------
ENZYME_CONFIGS = {
    "SGD": {
        "full_name": "Strictosidine beta-D-glucosidase",
        "ec": "3.2.1.105",
        "gene": "SGD",
        "default_uniprot": "Q945E3",
        "role": "Deglycosylates strictosidine into reactive strictosidine aglycone (EC 3.2.1.105).",
        "queries": [
            '"strictosidine glucosidase" OR "strictosidine beta-D-glucosidase" OR "3.2.1.105"',
            'SGD AND strictosidine AND (kinetics OR Km OR Vmax OR kcat)'
        ],
        "open_alex_query": "strictosidine glucosidase kinetics"
    },
    "T3O": {
        "full_name": "Tabersonine 3-oxygenase",
        "ec": "1.14.14.104",
        "gene": "T3O",
        "default_uniprot": "A0A0F6Q389",
        "role": "Cytochrome P450 monooxygenase catalyzing tabersonine epoxidation (EC 1.14.14.104).",
        "queries": [
            '"Tabersonine 3-oxygenase" OR "1.14.14.104"',
            'T3O AND tabersonine AND (kinetics OR Km OR Vmax OR kcat)'
        ],
        "open_alex_query": "Tabersonine 3-oxygenase kinetics"
    },
    "T3R": {
        "full_name": "Tabersonine 3-reductase",
        "ec": "1.1.1.391",
        "gene": "T3R",
        "default_uniprot": "A0A0F6Q392",
        "role": "Reduces T3O epoxide intermediate into 3-hydroxy-2,3-dihydrotabersonine (EC 1.1.1.391).",
        "queries": [
            '"Tabersonine 3-reductase" OR "1.1.1.391"',
            'T3R AND tabersonine AND (kinetics OR Km OR Vmax OR kcat)'
        ],
        "open_alex_query": "Tabersonine 3-reductase kinetics"
    }
}

HEADERS = {
    "User-Agent": "SGD-KinMine-Pro/6.0 (mailto:research@biokinetix.org)"
}

def extract_first_float(val_str):
    if not val_str or str(val_str).strip().lower() in ["not reported", "n/a", "none", ""]:
        return None
    m = re.search(r"[-+]?\d*\.?\d+(?:[eE][-+]?\d+)?", str(val_str))
    return float(m.group(0)) if m else None

def normalize_km_to_uM(val_str, unit_str):
    num = extract_first_float(val_str)
    if num is None or not unit_str:
        return "Not reported"
    u = str(unit_str).strip().lower().replace("μ", "u").replace("µ", "u")
    if "nm" in u:
        return round(num / 1000.0, 6)
    elif "um" in u:
        return round(num, 4)
    elif "mm" in u:
        return round(num * 1000.0, 4)
    elif u in ["m", "mol/l", "molar"]:
        return round(num * 1e6, 4)
    return "Not reported"

def normalize_kcat_to_s_inv(val_str, unit_str):
    num = extract_first_float(val_str)
    if num is None or not unit_str:
        return "Not reported"
    u = str(unit_str).strip().lower()
    if "min" in u:
        return round(num / 60.0, 6)
    elif "h" in u or "hr" in u:
        return round(num / 3600.0, 6)
    elif "s" in u or "sec" in u:
        return round(num, 6)
    return "Not reported"

def normalize_kcat_km_to_M_inv_s_inv(val_str, unit_str):
    num = extract_first_float(val_str)
    if num is None or not unit_str:
        return "Not reported"
    u = str(unit_str).strip().lower().replace("μ", "u").replace("µ", "u")
    factor = 1.0
    if "mm" in u:
        factor = 1e3
    elif "um" in u:
        factor = 1e6
    elif "nm" in u:
        factor = 1e9
    if "min" in u:
        factor = factor / 60.0
    return round(num * factor, 4)

# ---------------------------------------------------------
# 6. FEDERATED APIS (UNIPROT, EUROPE PMC, PUBMED, OPENALEX, CROSSREF, UNPAYWALL)
# ---------------------------------------------------------
def query_uniprot_metadata(ec_number):
    url = "https://rest.uniprot.org/uniprotkb/search"
    params = {"query": f"ec:{ec_number} AND taxonomy_id:4058", "format": "json", "size": 5}
    try:
        r = requests.get(url, params=params, headers=HEADERS, timeout=15)
        if r.status_code == 200:
            results = r.json().get("results", [])
            if results:
                return results[0].get("primaryAccession", "")
    except Exception:
        pass
    return ""

def search_europe_pmc(query, start_yr, end_yr, limit=50):
    url = "https://www.ebi.ac.uk/europepmc/webservices/rest/search"
    safe_limit = max(1, min(int(limit), 250))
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

def search_ncbi_pubmed(query, start_yr, end_yr, limit=50):
    esearch_url = "https://eutils.ncbi.nlm.nih.gov/entrez/eutils/esearch.fcgi"
    safe_limit = max(1, min(int(limit), 200))
    params = {
        "db": "pubmed",
        "term": f"({query}) AND ({start_yr}[PDAT] : {end_yr}[PDAT])",
        "retmode": "json",
        "retmax": safe_limit
    }
    try:
        r = requests.get(esearch_url, params=params, headers=HEADERS, timeout=20)
        if r.status_code == 200:
            pmids = r.json().get("esearchresult", {}).get("idlist", [])
            if not pmids:
                return []
            esum_url = "https://eutils.ncbi.nlm.nih.gov/entrez/eutils/esummary.fcgi"
            r2 = requests.get(esum_url, params={"db": "pubmed", "id": ",".join(pmids[:50]), "retmode": "json"}, headers=HEADERS, timeout=20)
            if r2.status_code == 200:
                res_dict = r2.json().get("result", {})
                articles = []
                for pid in pmids[:50]:
                    item = res_dict.get(pid)
                    if item and isinstance(item, dict):
                        doi = ""
                        for aid in item.get("articleids", []):
                            if aid.get("idtype") == "doi":
                                doi = aid.get("value", "")
                        articles.append({
                            "pmid": pid,
                            "title": item.get("title", "Not reported"),
                            "pubdate": item.get("pubdate", ""),
                            "source": item.get("source", "Not reported"),
                            "doi": doi,
                            "authors": ", ".join([a.get("name", "") for a in item.get("authors", [])[:5]])
                        })
                return articles
    except Exception:
        pass
    return []

def search_openalex(query_text, start_yr, end_yr, limit=50):
    url = "https://api.openalex.org/works"
    safe_limit = max(1, min(int(limit), 100))
    params = {
        "search": query_text,
        "filter": f"publication_year:{start_yr}-{end_yr}",
        "per-page": safe_limit
    }
    try:
        r = requests.get(url, params=params, headers=HEADERS, timeout=25)
        if r.status_code == 200:
            return r.json().get("results", [])
    except Exception:
        pass
    return []

def reconstruct_openalex_abstract(inv_idx):
    if not inv_idx or not isinstance(inv_idx, dict):
        return ""
    word_pos = []
    for word, positions in inv_idx.items():
        for pos in positions:
            word_pos.append((pos, word))
    word_pos.sort(key=lambda x: x[0])
    return " ".join([w for _, w in word_pos])

def search_crossref(query_text, start_yr, end_yr, limit=30):
    url = "https://api.crossref.org/works"
    safe_limit = max(1, min(int(limit), 100))
    params = {
        "query": query_text,
        "filter": f"from-pub-date:{start_yr}-01-01,until-pub-date:{end_yr}-12-31",
        "rows": safe_limit
    }
    try:
        r = requests.get(url, params=params, headers=HEADERS, timeout=25)
        if r.status_code == 200:
            return r.json().get("message", {}).get("items", [])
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

def fetch_internal_full_text(pmcid, doi, oa_pdf_url):
    if pmcid:
        url = f"https://www.ebi.ac.uk/europepmc/webservices/rest/{pmcid}/fullTextXML"
        try:
            r = requests.get(url, headers=HEADERS, timeout=25)
            if r.status_code == 200:
                soup = BeautifulSoup(r.text, "lxml")
                tables = []
                for idx, tbl in enumerate(soup.find_all("table-wrap")):
                    tables.append(f"\n--- TABLE {idx+1} ---\n" + tbl.get_text(" | ", strip=True))
                body = soup.get_text(" ", strip=True)
                combined = ("\n".join(tables) + "\n\n--- FULL PAPER TEXT ---\n" + body)[:45000]
                if len(combined) > 500:
                    return combined, "Full-Text XML + Tables (Europe PMC)"
        except Exception:
            pass

    if oa_pdf_url:
        pdf_txt = read_pdf_from_url(oa_pdf_url)
        if len(pdf_txt) > 500:
            return pdf_txt, "Open-Access PDF Parsed (OpenAlex)"

    if doi:
        up_pdf = get_unpaywall_pdf_url(doi)
        if up_pdf:
            pdf_txt = read_pdf_from_url(up_pdf)
            if len(pdf_txt) > 500:
                return pdf_txt, "Open-Access PDF Parsed (Unpaywall)"

    return "", ""

# ---------------------------------------------------------
# 7. AI EXTRACTION ENGINE (COMPLETE 32-COLUMN PHD SCHEMA)
# ---------------------------------------------------------
def extract_complete_kinetics_ai(client, enz_code, cfg, uniprot_acc, title, year, text, filter_cro_only=False, retries=3):
    prompt = f"""
You are a PhD-level Biochemistry Data Curation Agent executing the SGD-KinMine Pro protocol.
Extract experimentally reported, calculated, or predicted enzyme kinetic measurements for **{enz_code} ({cfg['full_name']}, EC {cfg['ec']})** from the scientific text below.

MANDATORY CURATION RULES:
1. NEVER discard original units. Split every parameter into separate Value and Unit fields (`Km_Value` & `Km_Unit`, `Vmax_Value` & `Vmax_Unit`, `Kcat_Value` & `Kcat_Unit`, `Kcat_Km_Value` & `Kcat_Km_Unit`). If not reported, set both to `"Not reported"`.
2. NEVER calculate or infer missing `kcat` unless active enzyme concentration (`Enzyme_Concentration`) and compatible `Vmax` are explicitly reported.
3. Preserve multiple measurements: create separate records for different substrates, wild-type vs mutant variants, pH values, temperatures, or inhibitors.
4. Classify `Organism_Match` strictly into one of these 4 exact values:
   - `"Reference enzyme – Catharanthus roseus"`
   - `"Close homolog – related plant species"`
   - `"Distant homolog – other organisms"`
   - `"Uncertain identity"`
5. Classify `Data_Type` strictly into `"Experimental"`, `"Calculated"`, or `"Predicted"`.
6. Classify `Extraction_Confidence` into `"High"`, `"Medium"`, or `"Low"`, and `Verification_Status` into `"Verified"` or `"Needs review"`.
7. If NO kinetic values (Km, Vmax, kcat, kcat/Km, Ki, IC50) are present in the text, return `[]`.

Return a JSON array of objects with these exact keys:
- "Organism": (exact species name, e.g., "Catharanthus roseus")
- "Organism_Match": (one of the 4 allowed classifications above)
- "Enzyme_Variant": ("Wild-type" or "Mutant" or "Native")
- "Mutation_Details": (e.g., "E207A", "H161A", or "None / Wild-type")
- "UniProt_ID": (accession if reported in paper, else "{uniprot_acc or 'Not reported'}")
- "Substrate": (exact substrate tested)
- "Cofactor_Used": (e.g., "NADPH", "FAD", "None", or "Not reported")
- "Inhibitor_Name": (inhibitor tested if any, else "None / Not tested")
- "Ki_IC50_Value_Unit": (e.g., "Ki = 12 uM", or "Not reported")
- "Km_Value": (number only, e.g., "0.15", or "Not reported")
- "Km_Unit": (unit only, e.g., "mM" or "uM", or "Not reported")
- "Vmax_Value": (number only, or "Not reported")
- "Vmax_Unit": (unit only, e.g., "umol/min/mg" or "nkat/mg", or "Not reported")
- "Kcat_Value": (number only, or "Not reported")
- "Kcat_Unit": (unit only, e.g., "s^-1", or "Not reported")
- "Kcat_Km_Value": (number only, or "Not reported")
- "Kcat_Km_Unit": (unit only, e.g., "M^-1 s^-1", or "Not reported")
- "Temperature_C": (assay temperature in Celsius, e.g., "30", or "Not reported")
- "pH": (assay pH, e.g., "6.5", or "Not reported")
- "Enzyme_Concentration": (number if reported, else "Not reported")
- "Enzyme_Concentration_Unit": (unit if reported, else "Not reported")
- "Assay_Method": (e.g., "HPLC", "LC-MS", "Spectrophotometry", "Fluorometry", or "Not reported")
- "Data_Source": (e.g., "Main text", "Table 1", "Results section", "Supplementary table", "Abstract")
- "Evidence_Location": (exact Table/Figure/Page/Section identifier)
- "Evidence_Text": (exact verbatim sentence or table row proving these numbers)
- "Data_Type": ("Experimental" or "Calculated" or "Predicted")
- "Verification_Status": ("Verified" or "Needs review")
- "Extraction_Confidence": ("High" or "Medium" or "Low")

Paper Title: {title} ({year})
Content:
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
            if not isinstance(data, list):
                return []
            if filter_cro_only:
                data = [d for d in data if "catharanthus" in str(d.get("Organism", "")).lower()]
            return data
        except Exception as e:
            if "429" in str(e) or "RESOURCE_EXHAUSTED" in str(e):
                time.sleep(4 * (attempt + 1))
            else:
                break
    return []

COLUMNS_FILE_1_PARAMS = [
    "Record_ID", "Paper_ID", "Enzyme_Name", "EC_Number", "Organism", "Organism_Match",
    "Enzyme_Variant", "Mutation_Details", "Gene_Name", "UniProt_ID", "Sequence_ID",
    "Substrate", "Cofactor_Used", "Inhibitor_Name", "Ki_IC50_Value_Unit",
    "Km_Value", "Km_Unit", "Km_Standardized_uM",
    "Vmax_Value", "Vmax_Unit",
    "Kcat_Value", "Kcat_Unit", "Kcat_Standardized_s_inv",
    "Kcat_Km_Value", "Kcat_Km_Unit", "Kcat_Km_Standardized_M_inv_s_inv",
    "Temperature_C", "pH", "Enzyme_Concentration", "Enzyme_Concentration_Unit",
    "Assay_Method", "Paper_Title", "Authors", "Publication_Year", "Journal",
    "DOI", "Paper_URL", "Data_Source", "Evidence_Location", "Evidence_Text",
    "Data_Type", "Verification_Status", "Extraction_Confidence", "Conflict_Duplicate_Flag"
]

COLUMNS_FILE_2_REFS = [
    "Paper_ID", "Enzyme_Queried", "Paper_Title", "Authors", "Journal",
    "Publication_Year", "DOI", "Paper_URL", "Source_Databases",
    "Full_Text_Availability", "Abstract"
]

COLUMNS_FILE_3_LOG = [
    "Record_ID", "Paper_ID", "Enzyme_Name", "Substrate",
    "Evidence_Text", "Data_Source", "Evidence_Location",
    "Extraction_Date", "Data_Type", "Verification_Status",
    "Extraction_Confidence", "Conflict_Duplicate_Flag"
]

def flag_duplicates_and_conflicts(df_p):
    if df_p.empty:
        return df_p
    seen_keys = {}
    flags = []
    for _, row in df_p.iterrows():
        sig = (
            str(row.get("Organism", "")).lower().strip(),
            str(row.get("Enzyme_Variant", "")).lower().strip(),
            str(row.get("Substrate", "")).lower().strip(),
            str(row.get("Km_Value", "")).strip(),
            str(row.get("Vmax_Value", "")).strip(),
            str(row.get("Kcat_Value", "")).strip()
        )
        if sig in seen_keys:
            flags.append(f"Potential Duplicate of {seen_keys[sig]}")
        else:
            seen_keys[sig] = row.get("Record_ID", "")
            flags.append("Unique Record")
    df_p["Conflict_Duplicate_Flag"] = flags
    return df_p

def build_4sheet_excel(df_p, df_r, df_l, df_prisma):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df_p.to_excel(writer, sheet_name="1_Kinetic_Parameters", index=False)
        df_r.to_excel(writer, sheet_name="2_Literature_References", index=False)
        df_l.to_excel(writer, sheet_name="3_Extraction_Log", index=False)
        df_prisma.to_excel(writer, sheet_name="4_PRISMA_Flow_Summary", index=False)

        header_fill = PatternFill(start_color="0B2532", end_color="0B2532", fill_type="solid")
        header_font = Font(color="FFFFFF", bold=True)

        for sname in ["1_Kinetic_Parameters", "2_Literature_References", "3_Extraction_Log", "4_PRISMA_Flow_Summary"]:
            ws = writer.sheets[sname]
            ws.freeze_panes = "A2"
            for cell in ws[1]:
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal="center", vertical="center")
            for col in ws.columns:
                max_len = max((len(str(c.value or "")) for c in col), default=12)
                ws.column_dimensions[col[0].column_letter].width = min(max_len + 4, 45)
    return output.getvalue()

def build_full_zip_archive(bundles_dict):
    zbuf = io.BytesIO()
    with zipfile.ZipFile(zbuf, "w", zipfile.ZIP_DEFLATED) as zf:
        for enz, b in bundles_dict.items():
            zf.writestr(f"{enz}/{enz}_Kinetic_Parameters.csv", b["params"].to_csv(index=False, encoding="utf-8-sig"))
            zf.writestr(f"{enz}/{enz}_Literature_References.csv", b["refs"].to_csv(index=False, encoding="utf-8-sig"))
            zf.writestr(f"{enz}/{enz}_Extraction_Log.csv", b["log"].to_csv(index=False, encoding="utf-8-sig"))
            zf.writestr(f"{enz}/{enz}_PRISMA_Summary.csv", b["prisma"].to_csv(index=False, encoding="utf-8-sig"))
            zf.writestr(f"{enz}/{enz}_Complete_4Sheet_Database.xlsx", build_4sheet_excel(b["params"], b["refs"], b["log"], b["prisma"]))
    return zbuf.getvalue()

# ---------------------------------------------------------
# 8. MAIN APPLICATION TABS
# ---------------------------------------------------------
tab_mine, tab_pdf, tab_brenda, tab_analytics = st.tabs([
    "🔬 8-Step Federated Mining",
    "📄 Upload Locked PDFs / Supplements",
    "🧪 BRENDA Export Harmonizer",
    "📊 Bottleneck Enzyme & PRISMA Analytics"
])

with tab_mine:
    c1, c2, c3 = st.columns(3)
    for col, (code, info) in zip([c1, c2, c3], ENZYME_CONFIGS.items()):
        with col:
            st.markdown(f"""
            <div class="enzyme-card">
                <h4>{code} <span class="ec-tag">EC {info['ec']}</span></h4>
                <p><b>{info['full_name']}</b><br>{info['role']}</p>
            </div>
            """, unsafe_allow_html=True)

    st.markdown("#### 🎯 Select Target TIA Pathway Enzymes")
    selected_enzymes = st.multiselect(
        "Target Enzymes",
        options=["SGD", "T3O", "T3R"],
        default=["SGD", "T3O", "T3R"],
        label_visibility="collapsed"
    )

    run_btn = st.button("🚀 Execute Final 8-Step SGD-KinMine Pro Pipeline", type="primary", use_container_width=True)

    if run_btn:
        if not api_key:
            st.error("❌ Gemini API Key missing. Please set GEMINI_API_KEY in Streamlit Secrets.")
        elif not selected_enzymes:
            st.warning("⚠️ Please select at least one enzyme.")
        else:
            client = genai.Client(api_key=api_key)
            ascending = "Ascending" in sort_order
            cap = int(max_papers)
            filter_cro = "Catharanthus roseus Only" in species_scope
            today_str = time.strftime("%Y-%m-%d")

            for enz in selected_enzymes:
                cfg = ENZYME_CONFIGS[enz]
                with st.status(f"🔬 Running **SGD-KinMine Pro** for **{enz}** (EC {cfg['ec']})...", expanded=True) as status:
                    live_uniprot = query_uniprot_metadata(cfg["ec"]) or cfg["default_uniprot"]
                    papers_map = {}
                    raw_hits_count = 0

                    # 1. Europe PMC
                    for q in cfg["queries"]:
                        if len(papers_map) >= cap:
                            break
                        res_epmc = search_europe_pmc(q, year_range[0], year_range[1], limit=cap)
                        raw_hits_count += len(res_epmc)
                        for p in res_epmc:
                            if len(papers_map) >= cap:
                                break
                            doi = (p.get("doi") or "").lower().strip()
                            uid = doi if doi else (p.get("pmid") or (p.get("title") or "").lower().strip())
                            if uid and uid not in papers_map:
                                papers_map[uid] = {
                                    "title": p.get("title", "Not reported"),
                                    "abstract": p.get("abstractText", ""),
                                    "year": int(p["pubYear"]) if str(p.get("pubYear", "")).isdigit() else 0,
                                    "doi": doi,
                                    "pmid": p.get("pmid", ""),
                                    "pmcid": p.get("pmcid", ""),
                                    "oa_pdf": "",
                                    "authors": p.get("authorString", "Not reported"),
                                    "journal": p.get("journalTitle", "Not reported"),
                                    "sources": ["Europe PMC"]
                                }

                    # 2. NCBI PubMed
                    if len(papers_map) < cap:
                        res_pm = search_ncbi_pubmed(cfg["queries"][0], year_range[0], year_range[1], limit=cap)
                        raw_hits_count += len(res_pm)
                        for p in res_pm:
                            if len(papers_map) >= cap:
                                break
                            doi = (p.get("doi") or "").lower().strip()
                            uid = doi if doi else p.get("pmid", "")
                            if uid and uid not in papers_map:
                                yr_digits = "".join([ch for ch in str(p.get("pubdate", ""))[:4] if ch.isdigit()])
                                papers_map[uid] = {
                                    "title": p.get("title", "Not reported"),
                                    "abstract": "",
                                    "year": int(yr_digits) if len(yr_digits) == 4 else 0,
                                    "doi": doi,
                                    "pmid": p.get("pmid", ""),
                                    "pmcid": "",
                                    "oa_pdf": "",
                                    "authors": p.get("authors", "Not reported"),
                                    "journal": p.get("source", "Not reported"),
                                    "sources": ["NCBI PubMed"]
                                }
                            elif uid in papers_map and "NCBI PubMed" not in papers_map[uid]["sources"]:
                                papers_map[uid]["sources"].append("NCBI PubMed")

                    # 3. OpenAlex
                    if len(papers_map) < cap:
                        res_oa = search_openalex(cfg["open_alex_query"], year_range[0], year_range[1], limit=cap)
                        raw_hits_count += len(res_oa)
                        for w in res_oa:
                            if len(papers_map) >= cap:
                                break
                            raw_doi = (w.get("doi") or "").replace("https://doi.org/", "").lower().strip()
                            title_oa = w.get("title") or "Not reported"
                            uid = raw_doi if raw_doi else title_oa.lower().strip()
                            oa_info = w.get("open_access") or {}
                            oa_url = oa_info.get("oa_url") or ""
                            if uid and uid not in papers_map:
                                auths = ", ".join([a.get("author", {}).get("display_name", "") for a in (w.get("authorships") or [])[:5]])
                                loc = (w.get("primary_location") or {}).get("source") or {}
                                papers_map[uid] = {
                                    "title": title_oa,
                                    "abstract": reconstruct_openalex_abstract(w.get("abstract_inverted_index")),
                                    "year": w.get("publication_year") or 0,
                                    "doi": raw_doi,
                                    "pmid": "",
                                    "pmcid": "",
                                    "oa_pdf": oa_url if str(oa_url).endswith(".pdf") else "",
                                    "authors": auths or "Not reported",
                                    "journal": loc.get("display_name") or "Not reported",
                                    "sources": ["OpenAlex"]
                                }
                            elif uid in papers_map:
                                if "OpenAlex" not in papers_map[uid]["sources"]:
                                    papers_map[uid]["sources"].append("OpenAlex")
                                if oa_url and not papers_map[uid]["oa_pdf"]:
                                    papers_map[uid]["oa_pdf"] = oa_url

                    # 4. CrossRef
                    if len(papers_map) < cap:
                        res_cr = search_crossref(cfg["open_alex_query"], year_range[0], year_range[1], limit=25)
                        raw_hits_count += len(res_cr)
                        for item in res_cr:
                            if len(papers_map) >= cap:
                                break
                            doi = (item.get("DOI") or "").lower().strip()
                            t_list = item.get("title") or []
                            t_str = t_list[0] if t_list else ""
                            uid = doi if doi else t_str.lower().strip()
                            if uid and uid not in papers_map and ("glucosidase" in t_str.lower() or "tabersonine" in t_str.lower() or "catharanthus" in t_str.lower()):
                                pub_parts = item.get("published", {}).get("date-parts", [[0]])
                                yr_val = pub_parts[0][0] if pub_parts and pub_parts[0] else 0
                                papers_map[uid] = {
                                    "title": t_str,
                                    "abstract": BeautifulSoup(item.get("abstract", ""), "lxml").get_text(" ", strip=True),
                                    "year": yr_val,
                                    "doi": doi,
                                    "pmid": "",
                                    "pmcid": "",
                                    "oa_pdf": "",
                                    "authors": "Not reported",
                                    "journal": (item.get("container-title") or ["Not reported"])[0],
                                    "sources": ["CrossRef"]
                                }

                    total_p = len(papers_map)
                    st.write(f"📚 **PRISMA Identification:** {raw_hits_count} raw hits $\rightarrow$ **{total_p}** unique deduplicated papers. Deep-scanning full texts & tables...")
                    prog_bar = st.progress(0)

                    params_rows = []
                    refs_rows = []
                    log_rows = []
                    rec_counter = 1
                    full_text_parsed_count = 0
                    papers_with_data_count = 0

                    for idx_p, (uid, p) in enumerate(papers_map.items(), 1):
                        prog_bar.progress(idx_p / max(total_p, 1))
                        paper_id = f"{enz}_PAPER_{idx_p:03d}"
                        title = p["title"]
                        yr = p["year"] if p["year"] > 0 else "Not reported"
                        doi_clean = p["doi"] if p["doi"] else "Not reported"
                        paper_url = f"https://doi.org/{p['doi']}" if p["doi"] else (f"https://pubmed.ncbi.nlm.nih.gov/{p['pmid']}/" if p["pmid"] else "Not reported")

                        internal_txt, avail_label = fetch_internal_full_text(p["pmcid"], p["doi"], p["oa_pdf"])
                        if internal_txt:
                            ft_status = avail_label
                            full_text_parsed_count += 1
                            scan_payload = f"TITLE: {title}\nABSTRACT: {p['abstract']}\n{internal_txt}"
                        elif p["abstract"]:
                            ft_status = "Abstract Only (Paywalled / Inaccessible Full-Text)"
                            scan_payload = f"TITLE: {title}\nABSTRACT: {p['abstract']}"
                        else:
                            ft_status = "Metadata Only (No Abstract)"
                            scan_payload = ""

                        refs_rows.append({
                            "Paper_ID": paper_id,
                            "Enzyme_Queried": enz,
                            "Paper_Title": title,
                            "Authors": p["authors"],
                            "Journal": p["journal"],
                            "Publication_Year": yr,
                            "DOI": doi_clean,
                            "Paper_URL": paper_url,
                            "Source_Databases": ", ".join(p["sources"]),
                            "Full_Text_Availability": ft_status,
                            "Abstract": p["abstract"] if p["abstract"] else "Not reported"
                        })

                        if scan_payload:
                            extracted_items = extract_complete_kinetics_ai(
                                client, enz, cfg, live_uniprot, title, yr, scan_payload, filter_cro_only=filter_cro
                            )
                            if extracted_items:
                                papers_with_data_count += 1
                            for item in extracted_items:
                                record_id = f"{enz}_{rec_counter:03d}"
                                seq_id = f"{enz}_SEQ_{rec_counter:03d}"
                                rec_counter += 1

                                km_val = item.get("Km_Value", "Not reported")
                                km_unit = item.get("Km_Unit", "Not reported")
                                kcat_val = item.get("Kcat_Value", "Not reported")
                                kcat_unit = item.get("Kcat_Unit", "Not reported")
                                kcat_km_val = item.get("Kcat_Km_Value", "Not reported")
                                kcat_km_unit = item.get("Kcat_Km_Unit", "Not reported")

                                params_rows.append({
                                    "Record_ID": record_id,
                                    "Paper_ID": paper_id,
                                    "Enzyme_Name": cfg["full_name"],
                                    "EC_Number": cfg["ec"],
                                    "Organism": item.get("Organism", "Not reported"),
                                    "Organism_Match": item.get("Organism_Match", "Uncertain identity"),
                                    "Enzyme_Variant": item.get("Enzyme_Variant", "Wild-type"),
                                    "Mutation_Details": item.get("Mutation_Details", "None / Wild-type"),
                                    "Gene_Name": cfg["gene"],
                                    "UniProt_ID": item.get("UniProt_ID", live_uniprot),
                                    "Sequence_ID": seq_id,
                                    "Substrate": item.get("Substrate", "Not reported"),
                                    "Cofactor_Used": item.get("Cofactor_Used", "Not reported"),
                                    "Inhibitor_Name": item.get("Inhibitor_Name", "None / Not tested"),
                                    "Ki_IC50_Value_Unit": item.get("Ki_IC50_Value_Unit", "Not reported"),
                                    "Km_Value": km_val,
                                    "Km_Unit": km_unit,
                                    "Km_Standardized_uM": normalize_km_to_uM(km_val, km_unit),
                                    "Vmax_Value": item.get("Vmax_Value", "Not reported"),
                                    "Vmax_Unit": item.get("Vmax_Unit", "Not reported"),
                                    "Kcat_Value": kcat_val,
                                    "Kcat_Unit": kcat_unit,
                                    "Kcat_Standardized_s_inv": normalize_kcat_to_s_inv(kcat_val, kcat_unit),
                                    "Kcat_Km_Value": kcat_km_val,
                                    "Kcat_Km_Unit": kcat_km_unit,
                                    "Kcat_Km_Standardized_M_inv_s_inv": normalize_kcat_km_to_M_inv_s_inv(kcat_km_val, kcat_km_unit),
                                    "Temperature_C": item.get("Temperature_C", "Not reported"),
                                    "pH": item.get("pH", "Not reported"),
                                    "Enzyme_Concentration": item.get("Enzyme_Concentration", "Not reported"),
                                    "Enzyme_Concentration_Unit": item.get("Enzyme_Concentration_Unit", "Not reported"),
                                    "Assay_Method": item.get("Assay_Method", "Not reported"),
                                    "Paper_Title": title,
                                    "Authors": p["authors"],
                                    "Publication_Year": yr,
                                    "Journal": p["journal"],
                                    "DOI": doi_clean,
                                    "Paper_URL": paper_url,
                                    "Data_Source": item.get("Data_Source", "Not reported"),
                                    "Evidence_Location": item.get("Evidence_Location", "Not reported"),
                                    "Evidence_Text": item.get("Evidence_Text", "Not reported"),
                                    "Data_Type": item.get("Data_Type", "Experimental"),
                                    "Verification_Status": item.get("Verification_Status", "Needs review"),
                                    "Extraction_Confidence": item.get("Extraction_Confidence", "Medium"),
                                    "Conflict_Duplicate_Flag": "Unique Record"
                                })

                                log_rows.append({
                                    "Record_ID": record_id,
                                    "Paper_ID": paper_id,
                                    "Enzyme_Name": cfg["full_name"],
                                    "Substrate": item.get("Substrate", "Not reported"),
                                    "Evidence_Text": item.get("Evidence_Text", "Not reported"),
                                    "Data_Source": item.get("Data_Source", "Not reported"),
                                    "Evidence_Location": item.get("Evidence_Location", "Not reported"),
                                    "Extraction_Date": today_str,
                                    "Data_Type": item.get("Data_Type", "Experimental"),
                                    "Verification_Status": item.get("Verification_Status", "Needs review"),
                                    "Extraction_Confidence": item.get("Extraction_Confidence", "Medium"),
                                    "Conflict_Duplicate_Flag": "Unique Record"
                                })

                        time.sleep(0.3)

                    df_p = pd.DataFrame(params_rows, columns=COLUMNS_FILE_1_PARAMS)
                    df_p = flag_duplicates_and_conflicts(df_p)
                    df_r = pd.DataFrame(refs_rows, columns=COLUMNS_FILE_2_REFS)
                    df_l = pd.DataFrame(log_rows, columns=COLUMNS_FILE_3_LOG)
                    if not df_p.empty and not df_l.empty:
                        df_l["Conflict_Duplicate_Flag"] = df_p["Conflict_Duplicate_Flag"].values

                    if not df_p.empty:
                        df_p = df_p.sort_values(by="Publication_Year", ascending=ascending, key=lambda x: pd.to_numeric(x, errors='coerce'))
                    if not df_r.empty:
                        df_r = df_r.sort_values(by="Publication_Year", ascending=ascending, key=lambda x: pd.to_numeric(x, errors='coerce'))

                    df_prisma = pd.DataFrame([
                        {"PRISMA_Stage": "1. Identification (Raw Federated Hits)", "Enzyme": enz, "Count": raw_hits_count},
                        {"PRISMA_Stage": "2. Deduplicated Unique Articles Screened", "Enzyme": enz, "Count": total_p},
                        {"PRISMA_Stage": "3. Full-Text XML / Open-Access PDFs Parsed", "Enzyme": enz, "Count": full_text_parsed_count},
                        {"PRISMA_Stage": "4. Paywalled Articles (Abstract Screened / PDF Flagged)", "Enzyme": enz, "Count": total_p - full_text_parsed_count},
                        {"PRISMA_Stage": "5. Studies Included with Quantitative Kinetic Data", "Enzyme": enz, "Count": papers_with_data_count},
                        {"PRISMA_Stage": "6. Total Verified Kinetic Parameter Records Extracted", "Enzyme": enz, "Count": len(df_p)}
                    ])

                    save_enzyme_bundle(enz, df_p, df_r, df_l, df_prisma)
                    status.update(label=f"✅ **{enz} Completed** — {len(df_p)} standardized kinetic records from {total_p} articles.", state="complete", expanded=False)

    # Persistent Export Center
    saved_bundles = load_all_bundles()
    if saved_bundles:
        st.divider()
        st.markdown("### 📥 Relational Dataset Export Center (4 Files per Enzyme + Master ZIP)")

        st.download_button(
            label="🗜️ Download Complete Thesis Archive (All Enzymes × Linked CSVs + PRISMA + 4-Sheet Excel ZIP)",
            data=build_full_zip_archive(saved_bundles),
            file_name="SGD_KinMine_Pro_Complete_Archive.zip",
            mime="application/zip",
            use_container_width=True
        )

        enz_tabs = st.tabs([f"🧪 {enz} ({len(b['params'])} records)" for enz, b in saved_bundles.items()])

        for tab, (enz, b) in zip(enz_tabs, saved_bundles.items()):
            with tab:
                df_p = b["params"]
                df_r = b["refs"]
                df_l = b["log"]
                df_pr = b["prisma"]
                st.caption(f"🕒 Saved in SQLite Master DB: {b.get('updated_at', 'Active')}")

                m1, m2, m3, m4 = st.columns(4)
                m1.metric("Kinetic Records (File 1)", len(df_p))
                m2.metric("Literature Refs (File 2)", len(df_r))
                cro_count = len(df_p[df_p["Organism_Match"].str.contains("Catharanthus", na=False)]) if (not df_p.empty and "Organism_Match" in df_p.columns) else 0
                m3.metric("C. roseus Direct Matches", cro_count)
                m4.metric("Homolog / Other Species", len(df_p) - cro_count)

                d1, d2, d3, d4 = st.columns(4)
                with d1:
                    st.download_button(
                        label=f"⬇️ 1_{enz}_Kinetic_Parameters.csv",
                        data=df_p.to_csv(index=False, encoding="utf-8-sig"),
                        file_name=f"{enz}_Kinetic_Parameters.csv",
                        mime="text/csv",
                        key=f"p_{enz}",
                        use_container_width=True
                    )
                with d2:
                    st.download_button(
                        label=f"⬇️ 2_{enz}_Literature_Refs.csv",
                        data=df_r.to_csv(index=False, encoding="utf-8-sig"),
                        file_name=f"{enz}_Literature_References.csv",
                        mime="text/csv",
                        key=f"r_{enz}",
                        use_container_width=True
                    )
                with d3:
                    st.download_button(
                        label=f"⬇️ 3_{enz}_Extraction_Log.csv",
                        data=df_l.to_csv(index=False, encoding="utf-8-sig"),
                        file_name=f"{enz}_Extraction_Log.csv",
                        mime="text/csv",
                        key=f"l_{enz}",
                        use_container_width=True
                    )
                with d4:
                    st.download_button(
                        label=f"⬇️ {enz}_4Sheet_Master.xlsx",
                        data=build_4sheet_excel(df_p, df_r, df_l, df_pr),
                        file_name=f"{enz}_Kinetic_Database.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        key=f"x_{enz}",
                        use_container_width=True
                    )

                st.markdown("#### File 1: `Kinetic_Parameters.csv` (Standardized Units + Mutagenesis + Cofactors)")
                if not df_p.empty:
                    st.dataframe(df_p, use_container_width=True, hide_index=True)
                else:
                    st.info(f"No kinetic values extracted from open abstracts/full-texts for {enz}. Upload paywalled PDFs in Tab 2.")

                with st.expander(f"📚 File 2: `Literature_References.csv` ({len(df_r)} Papers)"):
                    st.dataframe(df_r, use_container_width=True, hide_index=True)

                with st.expander(f"🧾 File 3: `Extraction_Log.csv` ({len(df_l)} Provenance Logs)"):
                    st.dataframe(df_l, use_container_width=True, hide_index=True)

                with st.expander(f"📋 File 4: `PRISMA_Flow_Summary` (Thesis Methodology Table)"):
                    st.dataframe(df_pr, use_container_width=True, hide_index=True)

# ---------------------------------------------------------
# TAB 2: UPLOAD LOCKED PDFS & SUPPLEMENTARY FILES
# ---------------------------------------------------------
with tab_pdf:
    st.markdown("### 📄 Deep PDF & Supplementary File Extractor (Auto-Normalizes Units)")
    st.write("Upload paywalled publisher PDFs (ScienceDirect, Wiley, Springer) or Supplementary Tables—the agent extracts all kinetic constants, normalizes units, and appends them to your saved database.")

    pdf_enz = st.selectbox("Select Enzyme", ["SGD", "T3O", "T3R"], key="pdf_enz_sel")
    up_files = st.file_uploader("Upload PDF Articles / Supplements", type=["pdf"], accept_multiple_files=True)

    if st.button("🔍 Extract & Append to Saved Database", type="primary") and up_files:
        if not api_key:
            st.error("❌ Gemini API Key missing.")
        else:
            client = genai.Client(api_key=api_key)
            cfg = ENZYME_CONFIGS[pdf_enz]
            today_str = time.strftime("%Y-%m-%d")
            existing = load_all_bundles().get(pdf_enz, {
                "params": pd.DataFrame(columns=COLUMNS_FILE_1_PARAMS),
                "refs": pd.DataFrame(columns=COLUMNS_FILE_2_REFS),
                "log": pd.DataFrame(columns=COLUMNS_FILE_3_LOG),
                "prisma": pd.DataFrame(columns=["PRISMA_Stage", "Enzyme", "Count"])
            })
            df_p_old = existing["params"]
            df_r_old = existing["refs"]
            df_l_old = existing["log"]
            df_pr_old = existing["prisma"]

            new_p, new_r, new_l = [], [], []
            next_rec = len(df_p_old) + 1
            next_pap = len(df_r_old) + 1

            for f in up_files:
                with st.spinner(f"Parsing all pages & tables of {f.name}..."):
                    reader = PdfReader(f)
                    full_txt = ""
                    for pg_i, pg in enumerate(reader.pages[:35]):
                        full_txt += f"\n--- PAGE {pg_i+1} ---\n" + (pg.extract_text() or "")

                    pap_id = f"{pdf_enz}_PDF_{next_pap:03d}"
                    next_pap += 1

                    new_r.append({
                        "Paper_ID": pap_id,
                        "Enzyme_Queried": pdf_enz,
                        "Paper_Title": f.name,
                        "Authors": "Uploaded PDF",
                        "Journal": "Manual Upload",
                        "Publication_Year": "Not reported",
                        "DOI": "Not reported",
                        "Paper_URL": f.name,
                        "Source_Databases": "Manual PDF Upload",
                        "Full_Text_Availability": "Full PDF Uploaded",
                        "Abstract": "Extracted from uploaded full PDF"
                    })

                    items = extract_complete_kinetics_ai(
                        client, pdf_enz, cfg, cfg["default_uniprot"], f.name, "Not reported", full_txt[:45000]
                    )
                    for it in items:
                        rec_id = f"{pdf_enz}_{next_rec:03d}"
                        seq_id = f"{pdf_enz}_SEQ_{next_rec:03d}"
                        next_rec += 1
                        km_v = it.get("Km_Value", "Not reported")
                        km_u = it.get("Km_Unit", "Not reported")
                        kc_v = it.get("Kcat_Value", "Not reported")
                        kc_u = it.get("Kcat_Unit", "Not reported")
                        kk_v = it.get("Kcat_Km_Value", "Not reported")
                        kk_u = it.get("Kcat_Km_Unit", "Not reported")

                        new_p.append({
                            "Record_ID": rec_id,
                            "Paper_ID": pap_id,
                            "Enzyme_Name": cfg["full_name"],
                            "EC_Number": cfg["ec"],
                            "Organism": it.get("Organism", "Not reported"),
                            "Organism_Match": it.get("Organism_Match", "Uncertain identity"),
                            "Enzyme_Variant": it.get("Enzyme_Variant", "Wild-type"),
                            "Mutation_Details": it.get("Mutation_Details", "None / Wild-type"),
                            "Gene_Name": cfg["gene"],
                            "UniProt_ID": it.get("UniProt_ID", cfg["default_uniprot"]),
                            "Sequence_ID": seq_id,
                            "Substrate": it.get("Substrate", "Not reported"),
                            "Cofactor_Used": it.get("Cofactor_Used", "Not reported"),
                            "Inhibitor_Name": it.get("Inhibitor_Name", "None / Not tested"),
                            "Ki_IC50_Value_Unit": it.get("Ki_IC50_Value_Unit", "Not reported"),
                            "Km_Value": km_v,
                            "Km_Unit": km_u,
                            "Km_Standardized_uM": normalize_km_to_uM(km_v, km_u),
                            "Vmax_Value": it.get("Vmax_Value", "Not reported"),
                            "Vmax_Unit": it.get("Vmax_Unit", "Not reported"),
                            "Kcat_Value": kc_v,
                            "Kcat_Unit": kc_u,
                            "Kcat_Standardized_s_inv": normalize_kcat_to_s_inv(kc_v, kc_u),
                            "Kcat_Km_Value": kk_v,
                            "Kcat_Km_Unit": kk_u,
                            "Kcat_Km_Standardized_M_inv_s_inv": normalize_kcat_km_to_M_inv_s_inv(kk_v, kk_u),
                            "Temperature_C": it.get("Temperature_C", "Not reported"),
                            "pH": it.get("pH", "Not reported"),
                            "Enzyme_Concentration": it.get("Enzyme_Concentration", "Not reported"),
                            "Enzyme_Concentration_Unit": it.get("Enzyme_Concentration_Unit", "Not reported"),
                            "Assay_Method": it.get("Assay_Method", "Not reported"),
                            "Paper_Title": f.name,
                            "Authors": "Uploaded PDF",
                            "Publication_Year": "Not reported",
                            "Journal": "Manual Upload",
                            "DOI": "Not reported",
                            "Paper_URL": f.name,
                            "Data_Source": it.get("Data_Source", "Uploaded PDF"),
                            "Evidence_Location": it.get("Evidence_Location", "Not reported"),
                            "Evidence_Text": it.get("Evidence_Text", "Not reported"),
                            "Data_Type": it.get("Data_Type", "Experimental"),
                            "Verification_Status": it.get("Verification_Status", "Needs review"),
                            "Extraction_Confidence": it.get("Extraction_Confidence", "Medium"),
                            "Conflict_Duplicate_Flag": "Unique Record"
                        })
                        new_l.append({
                            "Record_ID": rec_id,
                            "Paper_ID": pap_id,
                            "Enzyme_Name": cfg["full_name"],
                            "Substrate": it.get("Substrate", "Not reported"),
                            "Evidence_Text": it.get("Evidence_Text", "Not reported"),
                            "Data_Source": it.get("Data_Source", "Uploaded PDF"),
                            "Evidence_Location": it.get("Evidence_Location", "Not reported"),
                            "Extraction_Date": today_str,
                            "Data_Type": it.get("Data_Type", "Experimental"),
                            "Verification_Status": it.get("Verification_Status", "Needs review"),
                            "Extraction_Confidence": it.get("Extraction_Confidence", "Medium"),
                            "Conflict_Duplicate_Flag": "Unique Record"
                        })

            if new_p:
                merged_p = flag_duplicates_and_conflicts(pd.concat([df_p_old, pd.DataFrame(new_p)], ignore_index=True))
                merged_r = pd.concat([df_r_old, pd.DataFrame(new_r)], ignore_index=True)
                merged_l = pd.concat([df_l_old, pd.DataFrame(new_l)], ignore_index=True)
                save_enzyme_bundle(pdf_enz, merged_p, merged_r, merged_l, df_pr_old)
                st.success(f"✅ Appended {len(new_p)} standardized records into `{pdf_enz}` Master Database! Go to Tab 1 to download.")
                st.dataframe(pd.DataFrame(new_p), use_container_width=True, hide_index=True)
            else:
                st.warning("No numerical kinetic constants found in the uploaded PDFs.")

# ---------------------------------------------------------
# TAB 3: BRENDA / EXTERNAL CSV HARMONIZER
# ---------------------------------------------------------
with tab_brenda:
    st.markdown("### 🧪 BRENDA Database Harmonizer")
    st.info("Upload a CSV/TSV export from BRENDA (brenda-enzymes.org) for EC 3.2.1.105 (SGD), EC 1.14.14.104 (T3O), or EC 1.1.1.391 (T3R) to inspect and cross-check against your literature database.")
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
# TAB 4: BOTTLENECK ENZYME & PRISMA ANALYTICS
# ---------------------------------------------------------
with tab_analytics:
    st.markdown("### 📊 Bottleneck Enzyme Identification & PRISMA Flow Summary")
    bundles = load_all_bundles()
    if not bundles:
        st.info("Run the 8-Step SGD-KinMine Pro pipeline first to generate bottleneck & PRISMA analytics.")
    else:
        bottleneck_summary = []
        for enz, b in bundles.items():
            df_p = b["params"]
            if not df_p.empty:
                km_nums = pd.to_numeric(df_p["Km_Standardized_uM"], errors="coerce").dropna()
                kc_nums = pd.to_numeric(df_p["Kcat_Standardized_s_inv"], errors="coerce").dropna()
                eff_nums = pd.to_numeric(df_p["Kcat_Km_Standardized_M_inv_s_inv"], errors="coerce").dropna()
                bottleneck_summary.append({
                    "Enzyme": enz,
                    "Total_Records": len(df_p),
                    "Median_Km_uM": round(km_nums.median(), 3) if not km_nums.empty else "N/A",
                    "Median_Kcat_s_inv": round(kc_nums.median(), 4) if not kc_nums.empty else "N/A",
                    "Median_Efficiency_M_inv_s_inv": round(eff_nums.median(), 2) if not eff_nums.empty else "N/A"
                })
        if bottleneck_summary:
            st.markdown("#### 🏆 Pathway Kinetic Comparison (Lowest $k_{cat}/K_m$ = Potential Bottleneck)")
            st.dataframe(pd.DataFrame(bottleneck_summary), use_container_width=True, hide_index=True)

        for enz, b in bundles.items():
            col_a, col_b = st.columns(2)
            with col_a:
                st.markdown(f"#### 🧬 {enz} — Organism Match Breakdown")
                df_p = b["params"]
                if not df_p.empty and "Organism_Match" in df_p.columns:
                    st.bar_chart(df_p["Organism_Match"].value_counts())
                else:
                    st.write("No records yet.")
            with col_b:
                st.markdown(f"#### 📋 {enz} — PRISMA Flow Summary")
                if not b["prisma"].empty:
                    st.dataframe(b["prisma"], use_container_width=True, hide_index=True)

# ---------------------------------------------------------
# 9. ENTERPRISE MULTI-COLUMN FOOTER
# ---------------------------------------------------------
st.markdown("""
<div class="site-footer">
    <div class="footer-grid">
        <div class="footer-col">
            <h5>🧬 SGD-KinMine Pro Platform</h5>
            <p>PhD-grade computational biochemistry curation suite for <i>Catharanthus roseus</i> Terpenoid Indole Alkaloid (TIA) pathway bottleneck identification.</p>
        </div>
        <div class="footer-col">
            <h5>📚 Federated Repositories</h5>
            <ul>
                <li>• NCBI PubMed &amp; Entrez E-Utilities</li>
                <li>• Europe PMC Full-Text XML &amp; Tables</li>
                <li>• OpenAlex, CrossRef &amp; UniProt REST APIs</li>
                <li>• Unpaywall Legal OA PDF &amp; BRENDA Harmonizer</li>
            </ul>
        </div>
        <div class="footer-col">
            <h5>🛡️ Relational &amp; Audit Standards</h5>
            <ul>
                <li>• Dual-Unit Schema (Original + Standardized µM / s⁻¹)</li>
                <li>• 4 Linked Exports (Parameters, Refs, Log, PRISMA)</li>
                <li>• Mutagenesis, Cofactor &amp; Inhibitor Tracking</li>
                <li>• Refresh-Safe SQLite Persistence</li>
            </ul>
        </div>
    </div>
    <div class="footer-bottom">
        <span>© 2026 SGD-KinMine Pro • BioKinetix AI Research Suite</span>
        <span>EC 3.2.1.105 (SGD) • EC 1.14.14.104 (T3O) • EC 1.1.1.391 (T3R)</span>
    </div>
</div>
""", unsafe_allow_html=True)
