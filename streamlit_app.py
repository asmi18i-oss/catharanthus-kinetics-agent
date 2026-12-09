# ---------------------------------------------------------
# 4. TARGET ENZYMES METADATA (CLEAN ASCII QUERIES FOR APIS)
# ---------------------------------------------------------
ENZYME_CONFIGS = {
    "SGD": {
        "full_name": "Strictosidine beta-D-glucosidase",
        "ec": "EC 3.2.1.105",
        "substrate": "Strictosidine",
        "role": "Deglycosylates strictosidine into reactive strictosidine aglycone.",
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
        "substrate": "Tabersonine / 16-Methoxytabersonine",
        "role": "Cytochrome P450 catalyzing epoxidation in vindoline biosynthesis.",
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
        "substrate": "Tabersonine 2,3-epoxide derivative",
        "role": "Reduces T3O epoxide intermediate into stable 3-hydroxy-2,3-dihydrotabersonine.",
        "epmc_queries": [
            '"Tabersonine 3-reductase" AND Catharanthus',
            'T3R AND tabersonine AND Catharanthus'
        ],
        "s2_queries": [
            "Tabersonine 3-reductase Catharanthus roseus"
        ]
    }
}

c1, c2, c3 = st.columns(3)
for col, (code, info) in zip([c1, c2, c3], ENZYME_CONFIGS.items()):
    with col:
        st.markdown(f"""
        <div class="enz-card">
            <h4>{code} • <span style="color:#5ce1e6;font-size:0.85rem;">{info['ec']}</span></h4>
            <p><b>{info['full_name']}</b><br>{info['role']}</p>
        </div>
        """, unsafe_allow_html=True)

# ---------------------------------------------------------
# 5. MULTI-DATABASE LITERATURE MINING ENGINE (4 GLOBAL APIS)
# ---------------------------------------------------------
HEADERS = {
    "User-Agent": "BioKinetixResearchAgent/1.0 (mailto:research@biokinetix.org)"
}

def search_europe_pmc(query, start_yr, end_yr, limit=100):
    url = "https://www.ebi.ac.uk/europepmc/webservices/rest/search"
    params = {
        "query": f"({query}) AND (PUB_YEAR:[{start_yr} TO {end_yr}])",
        "resultType": "core",
        "format": "json",
        "pageSize": limit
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
    params = {
        "query": query_text,
        "year": f"{start_yr}-{end_yr}",
        "limit": min(limit, 100),
        "fields": "title,abstract,year,authors,venue,externalIds"
    }
    try:
        r = requests.get(url, params=params, headers=HEADERS, timeout=25)
        if r.status_code == 200:
            return r.json().get("data", [])
    except Exception:
        pass
    return []

def search_crossref(query_text, start_yr, end_yr, limit=50):
    """CrossRef API: Purane aur paywalled papers (1913-2026) ke DOI aur abstracts ke liye"""
    url = "https://api.crossref.org/works"
    params = {
        "query": query_text,
        "filter": f"from-pub-date:{start_yr}-01-01,until-pub-date:{end_yr}-12-31",
        "rows": limit
    }
    try:
        r = requests.get(url, params=params, headers=HEADERS, timeout=25)
        if r.status_code == 200:
            return r.json().get("message", {}).get("items", [])
    except Exception:
        pass
    return []
