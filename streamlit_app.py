import os
import io
import time
import json
import requests
import pandas as pd
import streamlit as st
from bs4 import BeautifulSoup
from google import genai
from google.genai import types

# Page Config
st.set_page_config(
    page_title="TIA Enzyme Kinetics AI Agent",
    page_icon="🧬",
    layout="wide"
)

# Custom Modern Dark/High-Contrast Styling
st.markdown("""
    <style>
    .main-header {
        background: linear-gradient(90deg, #0f2027, #203a43, #2c5364);
        padding: 20px;
        border-radius: 12px;
        color: white;
        margin-bottom: 20px;
    }
    .stDownloadButton button {
        width: 100%;
        font-weight: bold;
    }
    </style>
""", unsafe_allow_html=True)

st.markdown("""
<div class="main-header">
    <h2>🧬 Catharanthus roseus TIA Pathway — PhD Kinetics AI Agent</h2>
    <p>Global Literature Mining (1913 – 2026) | Europe PMC + PubMed + Semantic Scholar + Full-Text Table Extraction</p>
</div>
""", unsafe_allow_html=True)

# Sidebar Settings
with st.sidebar:
    st.header("⚙️ Agent Configuration")
    
    # API Key (Secrets se ya Manual Input se)
    default_key = st.secrets.get("GEMINI_API_KEY", "") if hasattr(st, "secrets") else ""
    api_key = st.text_input("Gemini API Key", value=default_key, type="password", help="Apni Google Gemini API Key daalein")
    
    st.divider()
    st.subheader("📅 Year Range & Sorting")
    year_range = st.slider("Publication Year Range", 1913, 2026, (1913, 2026))
    sort_order = st.radio("Sort Dataset By Year", ["Increasing (1913 → 2026)", "Decreasing (2026 → 1913)"])
    max_papers = st.number_input("Max Papers per Query", min_value=10, max_value=250, value=100, step=10)
    
    st.divider()
    st.info("💡 **PhD Verification Mode:** Har extracted value ke saath paper ka DOI link aur Exact Quote save hota hai.")

# Enzyme Definitions
ENZYME_CONFIGS = {
    "SGD": {
        "full_name": "Strictosidine beta-D-glucosidase",
        "ec": "3.2.1.105",
        "queries": [
            '("Strictosidine beta-D-glucosidase" OR "Strictosidine glucosidase" OR "strictosidine-O-beta-D-glucosidase") AND ("Catharanthus roseus" OR "C. roseus")',
            '("SGD" AND "strictosidine" AND ("Catharanthus roseus" OR "C. roseus"))'
        ]
    },
    "T3O": {
        "full_name": "Tabersonine 3-oxygenase",
        "ec": "1.14.14.104",
        "queries": [
            '("Tabersonine 3-oxygenase" OR "tabersonine-3-oxygenase") AND ("Catharanthus roseus" OR "C. roseus")',
            '("T3O" AND "tabersonine" AND ("Catharanthus roseus" OR "C. roseus"))'
        ]
    },
    "T3R": {
        "full_name": "Tabersonine 3-reductase",
        "ec": "1.1.1.391",
        "queries": [
            '("Tabersonine 3-reductase" OR "tabersonine-3-reductase") AND ("Catharanthus roseus" OR "C. roseus")',
            '("T3R" AND "tabersonine" AND ("Catharanthus roseus" OR "C. roseus"))'
        ]
    }
}

# --- Multi-Database Search Functions ---

def search_europe_pmc(query, start_yr, end_yr, limit=100):
    url = "https://www.ebi.ac.uk/europepmc/webservices/rest/search"
    params = {
        "query": f"{query} AND (PUB_YEAR:[{start_yr} TO {end_yr}])",
        "resultType": "core",
        "format": "json",
        "pageSize": limit
    }
    try:
        r = requests.get(url, params=params, timeout=25)
        if r.status_code == 200:
            return r.json().get("resultList", {}).get("result", [])
    except Exception:
        pass
    return []

def search_semantic_scholar(query_text, start_yr, end_yr, limit=50):
    """Extra global coverage ke liye Semantic Scholar API"""
    url = "https://api.semanticscholar.org/graph/v1/paper/search"
    params = {
        "query": query_text,
        "year": f"{start_yr}-{end_yr}",
        "limit": min(limit, 100),
        "fields": "title,abstract,year,authors,venue,externalIds,openAccessPdf"
    }
    try:
        r = requests.get(url, params=params, timeout=25)
        if r.status_code == 200:
            return r.json().get("data", [])
    except Exception:
        pass
    return []

def fetch_full_text_xml(pmcid):
    if not pmcid:
        return ""
    url = f"https://www.ebi.ac.uk/europepmc/webservices/rest/{pmcid}/fullTextXML"
    try:
        r = requests.get(url, timeout=25)
        if r.status_code == 200:
            soup = BeautifulSoup(r.text, "lxml")
            tables = []
            for idx, tbl in enumerate(soup.find_all("table-wrap")):
                tables.append(f"\n--- TABLE {idx+1} ---\n" + tbl.get_text(" | ", strip=True))
            body = soup.get_text(" ", strip=True)
            return ("\n".join(tables) + "\n\n--- FULL PAPER ---\n" + body)[:35000]
    except Exception:
        pass
    return ""

def extract_kinetics_ai(client, enzyme_code, full_name, title, year, text):
    prompt = f"""
You are an expert Biochemistry Data Curation Agent for a PhD thesis.
Analyze the scientific paper text/tables below for **{enzyme_code} ({full_name})** from **Catharanthus roseus** (TIA pathway).

STRICT RULES:
1. Extract ONLY experimentally measured kinetic parameters: **Vmax**, **kcat**, **Km**, and **kcat/Km**.
2. NEVER guess or invent numbers. Use "N/A" if a value is not reported.
3. Create separate entries for different substrates, wild-type vs mutant enzymes, or different pH/temperatures.
4. Provide the verbatim sentence or table row in `exact_quote` as scientific proof.
5. If NO numerical kinetic values (Km, kcat, Vmax) are present in the text, return [].

Return a JSON array of objects with exact keys:
- "enzyme_code": "{enzyme_code}"
- "enzyme_full_name": "{full_name}"
- "organism": "Catharanthus roseus"
- "pathway": "TIA Pathway"
- "enzyme_variant": (e.g., "Wild-type", "Native", or mutant name)
- "expression_host": (e.g., "Native plant", "E. coli", "S. cerevisiae", or "N/A")
- "substrate_name": (exact substrate tested)
- "vmax": (value WITH unit, e.g., "12.4 umol/min/mg", or "N/A")
- "kcat": (value WITH unit, e.g., "4.1 s^-1", or "N/A")
- "km": (value WITH unit, e.g., "0.15 mM", or "N/A")
- "kcat_km_ratio": (value WITH unit if reported, else "N/A")
- "assay_conditions": (pH, Temperature, buffer if reported, else "N/A")
- "exact_quote": (exact verbatim quote/row from paper proving these numbers)

Paper Title: {title} ({year})
Content:
{text}
"""
    try:
        resp = client.models.generate_content(
            model="gemini-2.5-flash",
            contents=prompt,
            config=types.GenerateContentConfig(
                response_mime_type="application/json",
                temperature=0.0
            )
        )
        res = json.loads(resp.text)
        return res if isinstance(res, list) else []
    except Exception as e:
        st.warning(f"AI Parse warning on '{title[:40]}...': {e}")
        return []

def create_excel_bytes(df_kinetics, df_log):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df_kinetics.to_excel(writer, sheet_name="Verified_Kinetics", index=False)
        df_log.to_excel(writer, sheet_name="All_Screened_Papers", index=False)
    return output.getvalue()

# --- Main UI Controls ---

col1, col2 = st.columns([3, 1])
with col1:
    selected_enzymes = st.multiselect(
        "Select Target Enzymes (Alag-alag dataset banega):",
        options=["SGD", "T3O", "T3R"],
        default=["SGD", "T3O", "T3R"]
    )
with col2:
    st.write("")
    st.write("")
    start_btn = st.button("🚀 Start Global Data Mining", type="primary", use_container_width=True)

if "results_store" not in st.session_state:
    st.session_state.results_store = {}

if start_btn:
    if not api_key:
        st.error("❌ Kripya sidebar mein apni **Gemini API Key** daalein!")
    elif not selected_enzymes:
        st.warning("⚠️ Kam se kam ek enzyme select karein.")
    else:
        client = genai.Client(api_key=api_key)
        ascending = "Increasing" in sort_order

        for enz in selected_enzymes:
            cfg = ENZYME_CONFIGS[enz]
            st.markdown(f"### 🔬 Mining Data for **{enz}** ({cfg['full_name']})")
            progress_bar = st.progress(0)
            status_text = st.empty()

            # 1. Collect papers from Europe PMC + Semantic Scholar
            papers_map = {}

            for q in cfg["queries"]:
                epmc_res = search_europe_pmc(q, year_range[0], year_range[1], limit=max_papers)
                for p in epmc_res:
                    doi = (p.get("doi") or "").lower().strip()
                    uid = doi if doi else (p.get("pmid") or p.get("title", "").lower().strip())
                    if uid and uid not in papers_map:
                        papers_map[uid] = {
                            "title": p.get("title", "N/A"),
                            "abstract": p.get("abstractText", ""),
                            "year": int(p["pubYear"]) if str(p.get("pubYear", "")).isdigit() else 0,
                            "doi": doi,
                            "pmid": p.get("pmid", ""),
                            "pmcid": p.get("pmcid", ""),
                            "authors": p.get("authorString", "N/A"),
                            "journal": p.get("journalTitle", "N/A"),
                            "source_db": "Europe PMC / PubMed"
                        }

            # Semantic Scholar Backup Search
            s2_query = f"{cfg['full_name']} Catharanthus roseus kinetics"
            s2_res = search_semantic_scholar(s2_query, year_range[0], year_range[1], limit=50)
            for p in s2_res:
                ext = p.get("externalIds") or {}
                doi = (ext.get("DOI") or "").lower().strip()
                uid = doi if doi else (p.get("title") or "").lower().strip()
                if uid and uid not in papers_map:
                    authors_str = ", ".join([a.get("name", "") for a in (p.get("authors") or [])[:5]])
                    papers_map[uid] = {
                        "title": p.get("title", "N/A"),
                        "abstract": p.get("abstract") or "",
                        "year": p.get("year") or 0,
                        "doi": doi,
                        "pmid": ext.get("PubMed", ""),
                        "pmcid": f"PMC{ext['PubMedCentral']}" if ext.get("PubMedCentral") else "",
                        "authors": authors_str or "N/A",
                        "journal": p.get("venue") or "N/A",
                        "source_db": "Semantic Scholar"
                    }

            total_p = len(papers_map)
            status_text.info(f"📚 Total **{total_p}** unique papers mile (1913–2026). Full-text aur abstracts scan ho rahe hain...")

            extracted_list = []
            screened_list = []

            for i, (uid, p) in enumerate(papers_map.items(), 1):
                progress_bar.progress(i / max(total_p, 1))
                title = p["title"]
                yr = p["year"] if p["year"] > 0 else "N/A"
                link = f"https://doi.org/{p['doi']}" if p["doi"] else (f"https://pubmed.ncbi.nlm.nih.gov/{p['pmid']}/" if p["pmid"] else "N/A")

                full_xml_text = fetch_full_text_xml(p["pmcid"])
                if full_xml_text:
                    depth = "Full-Text + Tables (Open Access)"
                    text_to_scan = f"TITLE: {title}\nABSTRACT: {p['abstract']}\n{full_xml_text}"
                elif p["abstract"]:
                    depth = "Abstract Only (Check PDF if needed)"
                    text_to_scan = f"TITLE: {title}\nABSTRACT: {p['abstract']}"
                else:
                    depth = "Metadata Only (Locked/No Abstract)"
                    text_to_scan = ""

                status_text.text(f"[{i}/{total_p}] Scanning ({yr}): {title[:70]}...")

                records = []
                if text_to_scan:
                    records = extract_kinetics_ai(client, enz, cfg["full_name"], title, yr, text_to_scan)

                # Manual PDF Review Flag (PhD safety net)
                needs_pdf_review = "No"
                if len(records) == 0 and "Full-Text" not in depth:
                    needs_pdf_review = "Yes (Check Full PDF Manually)"

                screened_list.append({
                    "Publication_Year": yr,
                    "Enzyme": enz,
                    "Paper_Title": title,
                    "Authors": p["authors"],
                    "Journal": p["journal"],
                    "DOI_Link": link,
                    "Database": p["source_db"],
                    "Scan_Depth": depth,
                    "Kinetics_Extracted": "Yes" if records else "No",
                    "Manual_PDF_Check_Recommended": needs_pdf_review
                })

                for r in records:
                    r["publication_year"] = yr
                    r["source_doi_link"] = link
                    r["paper_title"] = title
                    r["authors"] = p["authors"]
                    r["journal"] = p["journal"]
                    r["scan_depth"] = depth
                    extracted_list.append(r)

                time.sleep(0.8)

            # Build DataFrames
            k_cols = [
                "enzyme_code", "enzyme_full_name", "organism", "pathway",
                "enzyme_variant", "expression_host", "substrate_name",
                "vmax", "kcat", "km", "kcat_km_ratio", "assay_conditions",
                "publication_year", "source_doi_link", "paper_title",
                "authors", "journal", "scan_depth", "exact_quote"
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

            st.session_state.results_store[enz] = {
                "kinetics": df_k,
                "log": df_l
            }
            status_text.success(f"✅ **{enz}** Complete! {len(df_k)} verified kinetic entries aur {len(df_l)} total papers log hue.")

# --- Display & Download Section (Separate CSV & Excel for Each Enzyme) ---
if st.session_state.results_store:
    st.divider()
    st.header("📥 Download Separate Datasets (CSV & Excel)")

    tabs = st.tabs([f"🧪 {enz} Dataset" for enz in st.session_state.results_store.keys()])

    for tab, (enz, data_dict) in zip(tabs, st.session_state.results_store.items()):
        with tab:
            df_k = data_dict["kinetics"]
            df_l = data_dict["log"]

            m1, m2, m3 = st.columns(3)
            m1.metric("Verified Kinetic Rows", len(df_k))
            m2.metric("Total Papers Screened (1913–2026)", len(df_l))
            pdf_flag_count = len(df_l[df_l["Manual_PDF_Check_Recommended"].str.startswith("Yes", na=False)]) if not df_l.empty else 0
            m3.metric("Locked Papers for Quick PDF Check", pdf_flag_count)

            # Download Buttons (CSV + Multi-sheet Excel)
            c1, c2, c3 = st.columns(3)
            with c1:
                st.download_button(
                    label=f"⬇️ Download {enz}_Kinetics.csv",
                    data=df_k.to_csv(index=False, encoding="utf-8-sig"),
                    file_name=f"{enz}_Kinetics_Dataset.csv",
                    mime="text/csv",
                    key=f"csv_{enz}"
                )
            with c2:
                st.download_button(
                    label=f"⬇️ Download {enz}_Complete.xlsx (2 Sheets)",
                    data=create_excel_bytes(df_k, df_l),
                    file_name=f"{enz}_Kinetics_Dataset.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    key=f"xlsx_{enz}"
                )
            with c3:
                st.download_button(
                    label=f"⬇️ Download {enz}_All_Papers_Log.csv",
                    data=df_l.to_csv(index=False, encoding="utf-8-sig"),
                    file_name=f"{enz}_Screened_Papers_1913_2026.csv",
                    mime="text/csv",
                    key=f"log_{enz}"
                )

            st.subheader(f"📊 Verified Kinetic Parameters ({enz})")
            st.dataframe(df_k, use_container_width=True)

            with st.expander(f"📚 View All {len(df_l)} Screened Papers Log (1913–2026)"):
                st.dataframe(df_l, use_container_width=True)
