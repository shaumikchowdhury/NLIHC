import streamlit as st
import requests
import pandas as pd
import re
import base64
import json
import hashlib
import time
import difflib
from html.parser import HTMLParser
from io import BytesIO
from urllib.parse import urlparse, urljoin, unquote
from datetime import datetime

try:
    from pypdf import PdfReader
except ImportError:
    PdfReader = None

try:
    import trafilatura
except ImportError:
    trafilatura = None

try:
    from docx import Document
    from docx.shared import Inches, Pt
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
except ImportError:
    Document = None
    Inches = None
    Pt = None
    WD_ALIGN_PARAGRAPH = None
    WD_TABLE_ALIGNMENT = None
    WD_CELL_VERTICAL_ALIGNMENT = None
    OxmlElement = None
    qn = None

st.set_page_config(layout="wide")

API_KEY = "aa506fd9cd8b7234dc9e9a31ee4724a9"

# Prototype-only Tavily key for Housing Trust Fund government website URL discovery.
# Remove this before partner handoff and replace it with st.secrets or a password input.
TAVILY_API_KEY = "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"

JURISDICTION_OPTIONS = {
    "AL": "Alabama",
    "AK": "Alaska",
    "AZ": "Arizona",
    "AR": "Arkansas",
    "CA": "California",
    "CO": "Colorado",
    "CT": "Connecticut",
    "DE": "Delaware",
    "FL": "Florida",
    "GA": "Georgia",
    "HI": "Hawaii",
    "ID": "Idaho",
    "IL": "Illinois",
    "IN": "Indiana",
    "IA": "Iowa",
    "KS": "Kansas",
    "KY": "Kentucky",
    "LA": "Louisiana",
    "ME": "Maine",
    "MD": "Maryland",
    "MA": "Massachusetts",
    "MI": "Michigan",
    "MN": "Minnesota",
    "MS": "Mississippi",
    "MO": "Missouri",
    "MT": "Montana",
    "NE": "Nebraska",
    "NV": "Nevada",
    "NH": "New Hampshire",
    "NJ": "New Jersey",
    "NM": "New Mexico",
    "NY": "New York",
    "NC": "North Carolina",
    "ND": "North Dakota",
    "OH": "Ohio",
    "OK": "Oklahoma",
    "OR": "Oregon",
    "PA": "Pennsylvania",
    "RI": "Rhode Island",
    "SC": "South Carolina",
    "SD": "South Dakota",
    "TN": "Tennessee",
    "TX": "Texas",
    "UT": "Utah",
    "VT": "Vermont",
    "VA": "Virginia",
    "WA": "Washington",
    "WV": "West Virginia",
    "WI": "Wisconsin",
    "WY": "Wyoming",
    "DC": "Washington, D.C.",
    "US": "U.S. Congress",
}

ALL_JURISDICTION_CODES = list(JURISDICTION_OPTIONS.keys())

JURISDICTION_GROUPS = {
    "Northeast": {
        "New England": ["CT", "ME", "MA", "NH", "RI", "VT"],
        "Middle Atlantic": ["NJ", "NY", "PA"],
    },
    "Midwest": {
        "East North Central": ["IL", "IN", "MI", "OH", "WI"],
        "West North Central": ["IA", "KS", "MN", "MO", "NE", "ND", "SD"],
    },
    "South": {
        "South Atlantic": ["DE", "FL", "GA", "MD", "NC", "SC", "VA", "WV"],
        "East South Central": ["AL", "KY", "MS", "TN"],
        "West South Central": ["AR", "LA", "OK", "TX"],
    },
    "West": {
        "Mountain": ["AZ", "CO", "ID", "MT", "NV", "NM", "UT", "WY"],
        "Pacific": ["AK", "CA", "HI", "OR", "WA"],
    },
    "Federal / D.C.": {
        "Federal / D.C.": ["US", "DC"],
    },
}

BILL_STATUS_OPTIONS = {
    1: "Introduced",
    2: "Engrossed",
    3: "Enrolled",
    4: "Passed",
    5: "Vetoed",
    6: "Failed",
}

STATUS_SORT_PRIORITY = {
    "Passed": 1,
    "Enrolled": 2,
    "Engrossed": 3,
    "Introduced": 4,
    "Failed": 5,
    "Vetoed": 6,
}

SORT_OPTIONS = [
    "Original order",
    "AI relevance score",
    "Status",
    "Bill number",
    "Title A–Z",
]

RESULTS_PER_PAGE_OPTIONS = [10, 25, 50]

LAYER_1_KEYWORD_CATEGORIES = {
    "Broad housing topics": [
        "housing",
        "tenant",
        "renter",
        "landlord",
        "residential",
        "eviction",
        "rent",
        "rental",
        "discrimination",
    ]
}

LAYER_2_KEYWORD_CATEGORIES = {
    "Eviction process": [
        "notice",
        "rental assistance",
        "mediation",
        "legal aid",
        "record sealing",
        "evict",
        "unlawful detainer",
    ],
    "Tenant rights and retaliation": [
        "retaliation",
        "tenant rights",
        "habitability",
        "code enforcement",
    ],
    "Fees, deposits, and screening": [
        "security deposit",
        "fees",
        "screening",
        "credit reporting",
    ],
    "Voucher and fair housing": [
        "source of income",
        "voucher",
        "fair housing",
    ],
    "Rent regulation": [
        "just cause",
        "rent control",
        "rent stabilization",
        "rent increase",
    ],
}

LAYER_3_KEYWORD_CATEGORIES = {
    "Eviction details": [
        "nonpayment",
        "notice to quit",
        "eviction record",
        "court eviction",
        "emergency rental assistance",
    ],
    "Tenant protections": [
        "tenant union",
        "code violation",
        "anti harassment",
        "unsafe housing",
        "habitable",
    ],
    "Fees and deposits details": [
        "application fee",
        "screening fee",
        "rent reporting",
        "deposit limit",
    ],
    "Voucher and discrimination details": [
        "housing choice voucher",
        "section 8",
        "lawful source of income",
    ],
    "Rent regulation details": [
        "no fault eviction",
        "rent cap",
        "just cause eviction",
    ],
}

DEFAULT_TENANT_RELEVANCE_DEFINITION = """Bills that are relevant to the Tenant Protections Database are bills that create, expand, reduce, clarify, or affect legal protections, procedures, rights, remedies, or obligations related to residential tenants, renters, landlords, rental housing, eviction, habitability, rent regulation, tenant screening, security deposits, fees, fair housing, source of income protections, lease termination, notice requirements, or other renter-facing housing protections. Include bills that are clearly housing-related and may materially affect tenant stability, access, affordability, or legal protections. Exclude bills that are purely about homeownership, construction, zoning, taxation, or administrative government operations unless they directly affect tenant protections or renter rights."""

defaults = {
    "bills": [],
    "base_results": [],
    "second_layer_results": [],
    "third_layer_results": [],
    "status_filtered_results": [],
    "first_filter_text": "",
    "second_filter_text": "",
    "third_filter_text": "",
    "jurisdiction_text": "",
    "all_jurisdictions_mode": False,
    "selected_status_labels": [],
    "open_layer1_category": None,
    "open_layer2_category": None,
    "open_layer3_category": None,
    "open_focus_outer": False,
    "open_precision_outer": False,
    "open_jurisdiction_expander": False,
    "general_search_ran": False,
    "focus_search_ran": False,
    "precision_search_ran": False,
    "status_filter_ran": False,
    "api_total_calls": 0,
    "api_calls_session_lookup": 0,
    "api_calls_bill_list_lookup": 0,
    "api_calls_bill_details_lookup": 0,
    "api_calls_bill_text_lookup": 0,
    "display_sort_option": "Original order",
    "display_results_per_page": 25,
    "display_current_page": 1,
    "cart_sort_option": "Original order",
    "cart_results_per_page": 10,
    "cart_current_page": 1,
    "prepared_export_data": None,
    "prepared_export_count": 0,
    "results_displayed_expanded": False,
    "results_cart_expanded": False,
    "tenant_relevance_definition": DEFAULT_TENANT_RELEVANCE_DEFINITION,
    "ai_provider": "Mock",
    "ollama_base_url": "http://localhost:11434",
    "ollama_model_name": "gemma3",
    "ai_scoring_results": {},
    "ai_scoring_ran": False,
    "ai_scoring_in_progress": False,
    "ai_last_scored_count": 0,
    "ai_score_threshold": 0,
    "ai_show_only_above_threshold": False,
    "ai_full_text_results": {},
    "ai_full_text_ran": False,
    "ai_full_text_in_progress": False,
    "ai_full_text_last_scored_count": 0,
    "ui_message_type": "",
    "ui_message_text": "",
}

for key, value in defaults.items():
    if key not in st.session_state:
        st.session_state[key] = value

if not st.session_state.get("tenant_relevance_definition", "").strip():
    st.session_state["tenant_relevance_definition"] = DEFAULT_TENANT_RELEVANCE_DEFINITION

# Refill Ollama fields if Streamlit session state already contains blank values.
# This preserves user-entered non-blank values while preventing empty fields from
# overriding the intended defaults.
if not st.session_state.get("ollama_base_url", "").strip():
    st.session_state["ollama_base_url"] = "http://localhost:11434"

if not st.session_state.get("ollama_model_name", "").strip():
    st.session_state["ollama_model_name"] = "gemma3"

if "active_page" not in st.session_state:
    st.session_state["active_page"] = "home"

PAGE_OPTIONS = {
    "Homepage": "home",
    "Tenant Protections Database": "tenant_protections",
    "Housing Trust Fund Database": "housing_trust_fund",
}



HTF_GOVERNMENT_SOURCE_TARGETS = [
    "Housing department",
    "Community development department",
    "Planning department",
    "Finance or budget office",
    "Mayor or council pages",
    "Redevelopment authority",
    "Municipal code",
]

HTF_SOURCE_TARGET_DISPLAY_ROWS = [
    {
        "select": True,
        "priority": 1,
        "source_target": "Housing department",
        "what_this_search_may_find": "Program pages, guidelines, eligible uses, administering agency details, awards, or fund descriptions.",
    },
    {
        "select": True,
        "priority": 2,
        "source_target": "Municipal code",
        "what_this_search_may_find": "Legal creation language, fund definitions, revenue rules, governance structure, and eligible uses.",
    },
    {
        "select": True,
        "priority": 3,
        "source_target": "Finance or budget office",
        "what_this_search_may_find": "Budget line items, annual appropriations, fund balances, revenue sources, and dedicated funding mechanisms.",
    },
    {
        "select": True,
        "priority": 4,
        "source_target": "Mayor or council pages",
        "what_this_search_may_find": "Ordinances, resolutions, agenda packets, meeting materials, staff reports, and announcements.",
    },
    {
        "select": True,
        "priority": 5,
        "source_target": "Community development department",
        "what_this_search_may_find": "Affordable housing program details, CDBG/HOME connections, neighborhood investment plans, and local funding activities.",
    },
    {
        "select": True,
        "priority": 6,
        "source_target": "Planning department",
        "what_this_search_may_find": "Housing plans, zoning-related funding, inclusionary housing requirements, linkage fees, impact fees, and housing elements.",
    },
    {
        "select": True,
        "priority": 7,
        "source_target": "Redevelopment authority",
        "what_this_search_may_find": "Public authority pages, redevelopment agency programs, affordable housing funds, and project financing details.",
    },
]

def get_source_target_table_widths(rows):
    """Approximate content-fit column widths for the source target selector table."""
    source_target_max_chars = max(len(str(row.get("source_target", ""))) for row in rows)
    details_max_chars = max(len(str(row.get("what_this_search_may_find", ""))) for row in rows)

    return {
        "Select": 74,
        "Priority": 88,
        "Source Target": max(190, min(300, source_target_max_chars * 9 + 52)),
        "What this search may find": max(740, min(1050, details_max_chars * 7 + 90)),
    }


def get_jurisdiction_suggestion_table_widths(rows):
    """Approximate content-fit column widths for the jurisdiction clarification selector table."""
    if not rows:
        return {
            "Select": 74,
            "Suggested jurisdiction": 240,
            "Type": 170,
            "State": 90,
            "Why it may match": 520,
            "Source": 110,
        }

    suggested_max_chars = max(len(str(row.get("Suggested jurisdiction", ""))) for row in rows)
    type_max_chars = max(len(str(row.get("Type", ""))) for row in rows)
    state_max_chars = max(len(str(row.get("State", ""))) for row in rows)
    reason_max_chars = max(len(str(row.get("Why it may match", ""))) for row in rows)
    source_max_chars = max(len(str(row.get("Source", ""))) for row in rows)

    return {
        "Select": 74,
        "Suggested jurisdiction": max(230, min(380, suggested_max_chars * 9 + 60)),
        "Type": max(150, min(260, type_max_chars * 9 + 58)),
        "State": max(80, min(150, state_max_chars * 9 + 46)),
        "Why it may match": max(500, min(900, reason_max_chars * 7 + 90)),
        "Source": max(100, min(180, source_max_chars * 9 + 50)),
    }

HTF_GOVERNMENT_QUERY_TEMPLATES = {
    # One query row per source target, but written as concise natural-language
    # Tavily queries instead of Boolean/OR strings. Tavily performs better with
    # focused natural-language search text than long Boolean expressions, and
    # this still keeps each selected source target to one API call.
    "Housing department": {
        "query": "{jurisdiction} housing trust fund affordable housing trust fund official housing department details guidelines",
        "included_terms": "housing trust fund; affordable housing trust fund; housing department; details; guidelines",
        "search_purpose": "Find official HTF detail pages from a housing department or equivalent agency.",
    },
    "Community development department": {
        "query": "{jurisdiction} housing trust fund affordable housing fund community development eligible uses funding details",
        "included_terms": "housing trust fund; affordable housing fund; community development; eligible uses; funding details",
        "search_purpose": "Find HTF pages tied to local community development or housing program administration.",
    },
    "Planning department": {
        "query": "{jurisdiction} housing trust fund affordable housing fund planning linkage fee impact fee housing element",
        "included_terms": "housing trust fund; affordable housing fund; planning; linkage fee; impact fee; housing element",
        "search_purpose": "Find HTF references in planning, housing element, linkage fee, or impact fee materials.",
    },
    "Finance or budget office": {
        "query": "{jurisdiction} housing trust fund affordable housing fund revenue source fund balance adopted budget appropriation",
        "included_terms": "housing trust fund; affordable housing fund; revenue source; fund balance; adopted budget; appropriation",
        "search_purpose": "Find fund details, appropriations, balances, and revenue sources in finance or budget materials.",
    },
    "Mayor or council pages": {
        "query": "{jurisdiction} housing trust fund affordable housing fund council agenda staff report resolution ordinance",
        "included_terms": "housing trust fund; affordable housing fund; council; agenda; staff report; resolution; ordinance",
        "search_purpose": "Find official council, mayoral, agenda, resolution, or staff report references to an HTF.",
    },
    "Redevelopment authority": {
        "query": "{jurisdiction} housing trust fund affordable housing fund redevelopment authority housing authority public agency",
        "included_terms": "housing trust fund; affordable housing fund; redevelopment authority; housing authority; public agency",
        "search_purpose": "Find HTF details from related public agencies or quasi-public redevelopment entities.",
    },
    "Municipal code": {
        "query": "{jurisdiction} housing trust fund affordable housing trust fund municipal code code of ordinances ordinance chapter",
        "included_terms": "housing trust fund; affordable housing trust fund; municipal code; code of ordinances; ordinance; chapter",
        "search_purpose": "Find legal authority, ordinance text, or municipal code sections that establish or govern an HTF.",
    },
}
HTF_TAVILY_NEGATIVE_TERMS = [
    '-section8',
    '-"section 8"',
    '-voucher',
    '-"housing choice voucher"',
    '-waitlist',
    '-"waiting list"',
    '-lottery',
    '-portal',
    '-login',
    '-"sign in"',
    '-"apply online"',
    '-"application portal"',
]

HTF_RESULT_POSITIVE_TERMS = [
    "housing trust fund",
    "affordable housing trust fund",
    "local housing trust fund",
    "revenue source",
    "dedicated revenue",
    "administered by",
    "eligible uses",
    "ordinance",
    "municipal code",
    "annual report",
    "fund balance",
    "appropriation",
    "adopted budget",
    "guidelines",
]

HTF_RESULT_NEGATIVE_TERMS = [
    "section 8",
    "section8",
    "housing choice voucher",
    "voucher",
    "waitlist",
    "waiting list",
    "lottery",
    "portal",
    "login",
    "sign in",
    "application portal",
    "apply online",
    "rental assistance application",
    "tenant portal",
]


HTF_JURISDICTION_TYPE_OPTIONS = [
    "Unknown / auto-detect later",
    "State",
    "County",
    "City",
    "Town",
    "Regional or multi-jurisdictional",
]

HTF_KNOWN_JURISDICTION_SUGGESTIONS = [
    {"display_name": "Westchester County, NY", "type": "County", "state": "NY", "aliases": ["westchester", "westchester county"]},
    {"display_name": "West Chester, PA", "type": "Municipality", "state": "PA", "aliases": ["west chester", "west chester pa", "westchester pa"]},
    {"display_name": "West Chester Township, OH", "type": "Township", "state": "OH", "aliases": ["west chester ohio", "west chester oh", "westchester ohio", "westchester oh"]},
    {"display_name": "New York State", "type": "State", "state": "NY", "aliases": ["new york", "ny", "new york state"]},
    {"display_name": "New York City, NY", "type": "City", "state": "NY", "aliases": ["nyc", "new york city", "new york, ny"]},
    {"display_name": "Philadelphia, PA", "type": "City", "state": "PA", "aliases": ["philadelphia", "philadelphia pa", "philly"]},
    {"display_name": "Washington, DC", "type": "District", "state": "DC", "aliases": ["washington dc", "washington, dc", "dc", "district of columbia"]},
]

for _state_code, _state_name in JURISDICTION_OPTIONS.items():
    if _state_code not in {"US", "DC"}:
        HTF_KNOWN_JURISDICTION_SUGGESTIONS.append({
            "display_name": f"{_state_name} State",
            "type": "State",
            "state": _state_code,
            "aliases": [_state_name.lower(), _state_code.lower(), f"{_state_name.lower()} state"],
        })

HTF_JURISDICTION_SUGGESTION_SCHEMA = {
    "type": "object",
    "properties": {
        "suggestions": {
            "type": "array",
            "items": {
                "type": "object",
                "properties": {
                    "display_name": {"type": "string"},
                    "jurisdiction_type": {"type": "string"},
                    "state": {"type": "string"},
                    "reason": {"type": "string"},
                    "confidence": {"type": "string"}
                },
                "required": ["display_name", "jurisdiction_type", "state", "reason", "confidence"]
            }
        }
    },
    "required": ["suggestions"]
}


def normalize_jurisdiction_lookup_text(value):
    return re.sub(r"[^a-z0-9]+", " ", str(value or "").lower()).strip()


def get_builtin_htf_jurisdiction_suggestions(raw_query):
    cleaned = normalize_jurisdiction_lookup_text(raw_query)
    if len(cleaned) < 3:
        return []

    suggestions = []
    seen = set()

    def add_suggestion(item, reason, confidence):
        display_name = item.get("display_name", "").strip()
        if not display_name or display_name.lower() in seen:
            return
        seen.add(display_name.lower())
        suggestions.append({
            "display_name": display_name,
            "jurisdiction_type": item.get("type", "Unknown"),
            "state": item.get("state", ""),
            "reason": reason,
            "confidence": confidence,
            "source": "Built-in lookup",
        })

    for item in HTF_KNOWN_JURISDICTION_SUGGESTIONS:
        aliases = [normalize_jurisdiction_lookup_text(alias) for alias in item.get("aliases", [])]
        if cleaned in aliases:
            add_suggestion(item, "Exact or common-name match.", "High")

    if suggestions:
        return suggestions[:6]

    alias_index = []
    for item in HTF_KNOWN_JURISDICTION_SUGGESTIONS:
        for alias in item.get("aliases", []):
            alias_cleaned = normalize_jurisdiction_lookup_text(alias)
            if alias_cleaned:
                alias_index.append((alias_cleaned, item))

    close_aliases = difflib.get_close_matches(
        cleaned,
        [alias for alias, _ in alias_index],
        n=6,
        cutoff=0.78,
    )

    for alias in close_aliases:
        item = next((candidate for alias_value, candidate in alias_index if alias_value == alias), None)
        if item:
            add_suggestion(item, f"Possible spelling or spacing match for '{alias}'.", "Medium")

    return suggestions[:6]


def get_ollama_htf_jurisdiction_suggestions(raw_query, base_url, model_name):
    raw_query = str(raw_query or "").strip()
    if not raw_query:
        return []

    base_url = (base_url or "http://localhost:11434").strip().rstrip("/")
    model_name = (model_name or "gemma3").strip()

    prompt = f"""
You are helping an NLIHC housing trust fund research tool clarify a user-entered U.S. jurisdiction name.

User entry: {raw_query}

Return likely U.S. state, county, city, town, township, village, borough, or regional jurisdiction interpretations.
Use the user's entry as an ambiguous place-name clue, not as a final verified jurisdiction.
Include multiple options when the entry is ambiguous, misspelled, spaced differently, or incomplete.
For example, if the user enters "Westchester", include plausible options such as "Westchester County, NY" and "Westchester, IL". Also include similar-name options when useful, such as "West Chester, PA" or "West Chester Township, OH".
Only return U.S. jurisdictions.
Do not include non-government organizations, private entities, or generic neighborhoods unless they are commonly used as municipal jurisdictions.
Do not invent certainty. If unsure, provide a small set of plausible clarifications.
Return no more than 8 suggestions.
Return only valid JSON matching the schema.
""".strip()

    try:
        response = requests.post(
            f"{base_url}/api/generate",
            json={
                "model": model_name,
                "prompt": prompt,
                "format": HTF_JURISDICTION_SUGGESTION_SCHEMA,
                "stream": False,
            },
            timeout=120,
        )
        response.raise_for_status()
        data = response.json()
        parsed = json.loads(data.get("response", "{}"))
        rows = []
        seen = set()
        for item in parsed.get("suggestions", []):
            display_name = str(item.get("display_name", "")).strip()
            if not display_name or display_name.lower() in seen:
                continue
            seen.add(display_name.lower())
            rows.append({
                "display_name": display_name,
                "jurisdiction_type": str(item.get("jurisdiction_type", "Unknown")).strip() or "Unknown",
                "state": str(item.get("state", "")).strip(),
                "reason": str(item.get("reason", "Suggested by local model.")).strip(),
                "source": "Ollama",
            })
        return rows[:8]
    except requests.exceptions.RequestException as exc:
        st.warning(f"Ollama could not generate jurisdiction suggestions. Confirm Ollama is running locally and the model name is correct. Details: {exc}")
        return []
    except json.JSONDecodeError:
        st.warning("Ollama returned jurisdiction suggestions that could not be parsed as JSON.")
        return []


def render_htf_jurisdiction_clarifier(jurisdiction_name):
    jurisdiction_name = str(jurisdiction_name or "").strip()

    if not jurisdiction_name:
        st.caption("Enter a jurisdiction above, then click Clarify Jurisdiction before generating search queries.")
        st.session_state["htf_gov_resolved_jurisdiction_name"] = ""
        st.session_state["htf_gov_resolved_jurisdiction_type"] = ""
        return "", "", []

    last_input = st.session_state.get("htf_gov_last_clarified_input", "")
    if jurisdiction_name != last_input:
        st.session_state["htf_gov_ollama_jurisdiction_suggestions"] = []
        st.session_state["htf_gov_resolved_jurisdiction_name"] = ""
        st.session_state["htf_gov_resolved_jurisdiction_type"] = ""

    st.markdown("#### Jurisdiction clarification")
    st.caption(
        "Ollama is used first to suggest possible U.S. jurisdiction matches. "
        "Select one suggestion or use the manual override before generating candidate search queries."
    )

    if st.button("Clarify Jurisdiction", key="htf_clarify_jurisdiction_with_ollama", use_container_width=True):
        with st.spinner("Asking Ollama for jurisdiction clarification suggestions..."):
            ollama_suggestions = get_ollama_htf_jurisdiction_suggestions(
                jurisdiction_name,
                st.session_state.get("ollama_base_url", "http://localhost:11434"),
                st.session_state.get("ollama_model_name", "gemma3"),
            )
        st.session_state["htf_gov_ollama_jurisdiction_suggestions"] = ollama_suggestions
        st.session_state["htf_gov_last_clarified_input"] = jurisdiction_name
        st.session_state["htf_gov_resolved_jurisdiction_name"] = ""
        st.session_state["htf_gov_resolved_jurisdiction_type"] = ""

    suggestions = st.session_state.get("htf_gov_ollama_jurisdiction_suggestions", [])
    selected_name = ""
    selected_type = ""

    if suggestions:
        suggestion_rows = []
        previously_selected = st.session_state.get("htf_gov_resolved_jurisdiction_name", "")

        for index, item in enumerate(suggestions):
            display_name = item.get("display_name", "")
            suggestion_rows.append({
                "Select": display_name == previously_selected if previously_selected else index == 0,
                "Suggested jurisdiction": display_name,
                "Type": item.get("jurisdiction_type", "Unknown"),
                "State": item.get("state", ""),
                "Why it may match": item.get("reason", ""),
                "Source": item.get("source", "Ollama"),
            })

        st.caption("Check the jurisdiction you want to use. Select only one row before generating candidate search queries.")

        st.markdown(
            """
            <style>
            div[data-testid="stDataFrame"] [role="columnheader"] {
                text-align: center !important;
                justify-content: center !important;
            }
            div[data-testid="stDataFrame"] [role="columnheader"] * {
                text-align: center !important;
                justify-content: center !important;
            }
            </style>
            """,
            unsafe_allow_html=True,
        )

        jurisdiction_widths = get_jurisdiction_suggestion_table_widths(suggestion_rows)
        jurisdiction_table_width = sum(jurisdiction_widths.values()) + 40

        edited_suggestions_df = st.data_editor(
            pd.DataFrame(suggestion_rows),
            key="htf_gov_jurisdiction_suggestion_editor",
            use_container_width=False,
            width=jurisdiction_table_width,
            hide_index=True,
            row_height=38,
            column_config={
                "Select": st.column_config.CheckboxColumn(
                    "Select",
                    help="Choose this jurisdiction for query generation. Select only one row.",
                    default=False,
                    width=jurisdiction_widths["Select"],
                ),
                "Suggested jurisdiction": st.column_config.TextColumn(
                    "Suggested jurisdiction",
                    disabled=True,
                    width=jurisdiction_widths["Suggested jurisdiction"],
                ),
                "Type": st.column_config.TextColumn(
                    "Type",
                    disabled=True,
                    width=jurisdiction_widths["Type"],
                ),
                "State": st.column_config.TextColumn(
                    "State",
                    disabled=True,
                    width=jurisdiction_widths["State"],
                ),
                "Why it may match": st.column_config.TextColumn(
                    "Why it may match",
                    disabled=True,
                    width=jurisdiction_widths["Why it may match"],
                ),
                "Source": st.column_config.TextColumn(
                    "Source",
                    disabled=True,
                    width=jurisdiction_widths["Source"],
                ),
            },
            disabled=["Suggested jurisdiction", "Type", "State", "Why it may match", "Source"],
        )

        selected_rows = edited_suggestions_df[edited_suggestions_df["Select"] == True]

        if len(selected_rows) > 1:
            st.warning("Select only one jurisdiction. The first checked row is being used for now.")

        if not selected_rows.empty:
            selected_row = selected_rows.iloc[0]
            selected_name = str(selected_row.get("Suggested jurisdiction", "")).strip()
            selected_type = str(selected_row.get("Type", "")).strip()
            st.session_state["htf_gov_resolved_jurisdiction_name"] = selected_name
            st.session_state["htf_gov_resolved_jurisdiction_type"] = selected_type
        else:
            st.session_state["htf_gov_resolved_jurisdiction_name"] = ""
            st.session_state["htf_gov_resolved_jurisdiction_type"] = ""
    with st.expander("Manual override", expanded=False):
        st.caption(
            "Use this if the Ollama suggestions are incomplete or wrong. "
            "The manually confirmed jurisdiction will override the selected suggestion."
        )
        use_manual_override = st.checkbox(
            "Use a manually corrected jurisdiction",
            key="htf_gov_use_manual_jurisdiction_override",
        )
        manual_name = st.text_input(
            "Manual corrected jurisdiction",
            key="htf_gov_manual_jurisdiction_name",
            placeholder="Example: Westchester, IL or Westchester County, NY",
            disabled=not use_manual_override,
        )
        manual_type = st.selectbox(
            "Manual jurisdiction type",
            HTF_JURISDICTION_TYPE_OPTIONS,
            key="htf_gov_manual_jurisdiction_type",
            index=0,
            disabled=not use_manual_override,
        )
        if use_manual_override and manual_name.strip():
            selected_name = manual_name.strip()
            selected_type = manual_type
            st.session_state["htf_gov_resolved_jurisdiction_name"] = selected_name
            st.session_state["htf_gov_resolved_jurisdiction_type"] = selected_type

    if selected_name:
        st.success(f"Confirmed jurisdiction for query generation: {selected_name}")
    elif st.session_state.get("htf_gov_last_clarified_input") == jurisdiction_name and not suggestions:
        st.warning(
            "Ollama did not return usable suggestions. Use the manual override to confirm the jurisdiction before generating queries."
        )
    else:
        st.info("Click Clarify Jurisdiction to generate possible matches with Ollama.")

    return selected_name, selected_type, suggestions

def build_htf_government_website_queries(jurisdiction_name, jurisdiction_type, source_targets):
    jurisdiction_name = str(jurisdiction_name or "").strip()
    source_targets = source_targets or []

    if not jurisdiction_name:
        return []

    rows = []
    seen_queries = set()

    for source_target in source_targets:
        template_info = HTF_GOVERNMENT_QUERY_TEMPLATES.get(source_target, {})
        template = template_info.get("query", "")
        if not template:
            continue

        query = template.format(jurisdiction=jurisdiction_name).strip()
        query_key = query.lower()
        if query_key in seen_queries:
            continue

        seen_queries.add(query_key)
        rows.append({
            "select": True,
            "jurisdiction": jurisdiction_name,
            "jurisdiction_type": jurisdiction_type,
            "source_target": source_target,
            "candidate_search_query": query,
            "included_search_terms": template_info.get("included_terms", ""),
            "search_purpose": template_info.get("search_purpose", ""),
            "expected_result_type": get_htf_expected_result_type(source_target),
            "estimated_tavily_calls": 1,
            "workflow_stage": "Candidate URL discovery",
        })

    return rows

def get_htf_expected_result_type(source_target):
    expected_types = {
        "Housing department": "Official HTF detail page, department guidance, or program description",
        "Community development department": "HTF program page, funding detail page, or local housing policy page",
        "Planning department": "Housing plan, development fee page, staff report, or policy page",
        "Finance or budget office": "Budget page, fund balance detail, revenue source page, or financial report",
        "Mayor or council pages": "Announcement, agenda, staff report, resolution, ordinance, or council packet",
        "Redevelopment authority": "Public agency program page, funding notice, or project funding page",
        "Municipal code": "Code section, ordinance text, or legal authority for the fund",
    }
    return expected_types.get(source_target, "Official or public agency page with HTF details")



def get_domain_from_url(url):
    try:
        parsed = urlparse(str(url or ""))
        return parsed.netloc.replace("www.", "")
    except Exception:
        return ""

def score_official_source_match(title, url, snippet):
    """Score whether a Tavily result looks like an official government or public-agency source."""
    title = str(title or "")
    url = str(url or "")
    snippet = str(snippet or "")
    domain = get_domain_from_url(url).lower()
    combined = f"{title} {url} {snippet}".lower()

    strong_signals = []
    medium_signals = []
    weak_signals = []

    official_domain_patterns = [
        ".gov", ".us", ".ca.gov", "govdelivery", "county", "cityof", "townof",
        "villageof", "municipal", "council", "planning", "housing", "finance",
    ]
    public_portal_patterns = [
        "municode", "ecode360", "amlegal", "americanlegal", "civicplus",
        "civicclerk", "legistar", "granicus", "boarddocs", "iqm2",
        "opengov", "cleargov", "revize", "laserfiche",
    ]
    official_content_terms = [
        "official website", "department of housing", "housing department",
        "community development", "planning department", "finance department",
        "municipal code", "ordinance", "resolution", "adopted budget",
        "annual budget", "city council", "county board", "board of supervisors",
        "redevelopment authority", "housing authority",
    ]
    secondary_or_private_patterns = [
        "zillow", "apartments.com", "rent.com", "realtor.com", "redfin",
        "facebook", "linkedin", "wikipedia", "yelp", "lawfirm", "blog",
        "news", "newspaper", "times", "tribune", "patch.com",
    ]

    if ".gov" in domain:
        strong_signals.append(".gov domain")
    if domain.endswith(".us") or ".us/" in url.lower():
        medium_signals.append(".us public-domain pattern")

    for pattern in public_portal_patterns:
        if pattern in domain or pattern in combined:
            strong_signals.append(f"public document/code portal: {pattern}")

    for pattern in official_domain_patterns:
        if pattern in domain and pattern not in {".gov", ".us", ".ca.gov"}:
            medium_signals.append(f"official-looking domain term: {pattern}")

    for term in official_content_terms:
        if term in combined:
            medium_signals.append(term)

    for pattern in secondary_or_private_patterns:
        if pattern in domain:
            weak_signals.append(f"secondary/private domain: {pattern}")

    score = 15 + len(strong_signals) * 30 + len(medium_signals) * 12 - len(weak_signals) * 25
    score = max(0, min(100, score))

    if score >= 70:
        match = "Strong"
    elif score >= 40:
        match = "Medium"
    elif score >= 20:
        match = "Weak"
    else:
        match = "No Match"

    all_signals = []
    for item in strong_signals + medium_signals + weak_signals:
        if item not in all_signals:
            all_signals.append(item)

    if match in {"Strong", "Medium"}:
        source_guess = "Likely official or public-agency source"
    elif weak_signals:
        source_guess = "Likely secondary/private source"
    else:
        source_guess = "Unclear source type"

    return {
        "official_source_match": match,
        "official_source_score": score,
        "official_source_signals": ", ".join(all_signals[:6]),
        "source_type_guess": source_guess,
        "is_gov_domain": ".gov" in domain,
    }


def should_keep_by_official_source_filter(official_quality, filter_mode):
    """Return True when a result should be shown under the selected official-source filter."""
    filter_mode = str(filter_mode or "Show all results")
    if filter_mode == "Show likely official sources only":
        return official_quality.get("official_source_match") in {"Strong", "Medium"}
    if filter_mode == "Show .gov only":
        return bool(official_quality.get("is_gov_domain"))
    return True


def calculate_overall_result_score(result_quality_score, jurisdiction_score, official_source_score):
    """Weighted score for sorting candidate URLs for HTF staff review.

    Component scores remain visible. This composite score helps users quickly
    prioritize results that are HTF-relevant, jurisdiction-specific, and likely
    official or public-agency sources.
    """
    try:
        htf_score = float(result_quality_score or 0)
    except (TypeError, ValueError):
        htf_score = 0
    try:
        jurisdiction = float(jurisdiction_score or 0)
    except (TypeError, ValueError):
        jurisdiction = 0
    try:
        official = float(official_source_score or 0)
    except (TypeError, ValueError):
        official = 0

    weighted_score = (htf_score * 0.50) + (jurisdiction * 0.30) + (official * 0.20)
    return round(max(0, min(100, weighted_score)), 1)


def build_tavily_htf_query(query):
    """Prepare a concise Tavily query while avoiding overly strict Boolean syntax.

    Negative terms are intentionally not appended to the Tavily query because
    they can over-constrain recall or be interpreted inconsistently by search
    providers. Instead, generic housing results are down-ranked after results
    are returned by score_htf_candidate_url_quality().
    """
    query = str(query or "").strip()
    return re.sub(r"\s+", " ", query)


def score_htf_candidate_url_quality(title, url, snippet):
    """Rule-based quality score before any Ollama URL classification."""
    combined = f"{title or ''} {url or ''} {snippet or ''}".lower()

    positive_hits = [
        term for term in HTF_RESULT_POSITIVE_TERMS
        if term in combined
    ]
    negative_hits = [
        term for term in HTF_RESULT_NEGATIVE_TERMS
        if term in combined
    ]

    score = 20 + (len(positive_hits) * 18) - (len(negative_hits) * 25)

    if "housing trust fund" in combined:
        score += 25
    if "affordable housing trust fund" in combined:
        score += 20
    if any(term in combined for term in ["section 8", "section8", "housing choice voucher"]):
        score -= 50
    if any(term in combined for term in ["portal", "login", "waitlist", "waiting list"]):
        score -= 35

    score = max(0, min(100, score))

    if score >= 75:
        bucket = "Strong"
    elif score >= 45:
        bucket = "Medium"
    else:
        bucket = "Weak"

    return {
        "result_quality_score": score,
        "result_quality": bucket,
        "positive_signals": ", ".join(positive_hits[:5]),
        "negative_signals": ", ".join(negative_hits[:5]),
    }


def normalize_text_for_jurisdiction_match(value):
    """Normalize text for simple jurisdiction matching."""
    value = str(value or "").lower()
    value = re.sub(r"https?://", " ", value)
    value = re.sub(r"[^a-z0-9]+", " ", value)
    return re.sub(r"\s+", " ", value).strip()


def build_jurisdiction_match_terms(jurisdiction_name, jurisdiction_type=""):
    """Build jurisdiction-specific terms from the confirmed place name."""
    jurisdiction_name = str(jurisdiction_name or "").strip()
    jurisdiction_type = str(jurisdiction_type or "").strip()
    if not jurisdiction_name:
        return []

    terms = []

    def add(term, weight=10, label=None):
        term = str(term or "").strip()
        if not term:
            return
        normalized = normalize_text_for_jurisdiction_match(term)
        if not normalized:
            return
        existing = {item["normalized"] for item in terms}
        if normalized not in existing:
            terms.append({"term": term, "normalized": normalized, "weight": weight, "label": label or term})

    add(jurisdiction_name, 45, jurisdiction_name)

    parts = [part.strip() for part in jurisdiction_name.split(",") if part.strip()]
    primary_part = parts[0] if parts else jurisdiction_name
    state_part = parts[1] if len(parts) > 1 else ""

    add(primary_part, 30, primary_part)

    suffix_patterns = [
        r"\bcounty\b", r"\bcity\b", r"\btownship\b", r"\btown\b", r"\bvillage\b",
        r"\bborough\b", r"\bparish\b", r"\bmunicipality\b", r"\bstate\b"
    ]
    plain_primary = primary_part
    for pattern in suffix_patterns:
        plain_primary = re.sub(pattern, "", plain_primary, flags=re.IGNORECASE)
    plain_primary = re.sub(r"\s+", " ", plain_primary).strip()
    if plain_primary and plain_primary.lower() != primary_part.lower():
        add(plain_primary, 22, plain_primary)

    state_abbrev = ""
    state_name = ""
    if state_part:
        cleaned_state = state_part.strip().replace(".", "")
        if len(cleaned_state) == 2:
            state_abbrev = cleaned_state.upper()
            state_name = JURISDICTION_OPTIONS.get(state_abbrev, "")
        else:
            state_name = cleaned_state
            for code, name in JURISDICTION_OPTIONS.items():
                if name.lower() == cleaned_state.lower():
                    state_abbrev = code
                    break

    if not state_abbrev:
        tokens = jurisdiction_name.replace(".", "").split()
        if tokens:
            possible_state = tokens[-1].upper().strip(",")
            if possible_state in JURISDICTION_OPTIONS:
                state_abbrev = possible_state
                state_name = JURISDICTION_OPTIONS.get(state_abbrev, "")

    if state_abbrev:
        add(state_abbrev, 14, state_abbrev)
    if state_name:
        add(state_name, 10, state_name)

    compact_primary = normalize_text_for_jurisdiction_match(primary_part).replace(" ", "")
    if compact_primary:
        add(compact_primary, 18, compact_primary)
    if plain_primary:
        compact_plain = normalize_text_for_jurisdiction_match(plain_primary).replace(" ", "")
        if compact_plain:
            add(compact_plain, 15, compact_plain)

    return terms


def score_htf_candidate_url_jurisdiction_match(title, url, snippet, jurisdiction_name, jurisdiction_type=""):
    """Score whether a Tavily result appears tied to the selected jurisdiction."""
    combined = normalize_text_for_jurisdiction_match(f"{title or ''} {url or ''} {snippet or ''}")
    terms = build_jurisdiction_match_terms(jurisdiction_name, jurisdiction_type)

    if not combined or not terms:
        return {
            "jurisdiction_match": "No Match",
            "jurisdiction_score": 0,
            "jurisdiction_signals": "",
            "jurisdiction_filter_note": "No confirmed jurisdiction was available for matching.",
        }

    score = 0
    matched_labels = []
    for item in terms:
        normalized = item["normalized"]
        if normalized and normalized in combined:
            score += item["weight"]
            matched_labels.append(item["label"])

    full_normalized = normalize_text_for_jurisdiction_match(jurisdiction_name)
    if full_normalized and full_normalized in combined:
        score += 25

    state_codes = {code.lower() for code in JURISDICTION_OPTIONS.keys()}
    state_names = {name.lower() for name in JURISDICTION_OPTIONS.values()}
    matched_normalized = {normalize_text_for_jurisdiction_match(label) for label in matched_labels}
    has_state_signal = bool(matched_normalized.intersection(state_codes) or matched_normalized.intersection(state_names))
    has_place_signal = any(
        len(label) > 2 and normalize_text_for_jurisdiction_match(label) not in state_codes
        for label in matched_labels
    )
    if has_place_signal and has_state_signal:
        score += 15

    score = max(0, min(100, score))

    if score >= 70:
        bucket = "Strong"
    elif score >= 40:
        bucket = "Medium"
    elif score >= 15:
        bucket = "Weak"
    else:
        bucket = "No Match"

    seen = set()
    unique_signals = []
    for label in matched_labels:
        key = label.lower()
        if key not in seen:
            seen.add(key)
            unique_signals.append(label)

    note = (
        "Matches selected jurisdiction signals."
        if unique_signals
        else "No clear selected-jurisdiction signal found in the title, URL, or snippet."
    )

    return {
        "jurisdiction_match": bucket,
        "jurisdiction_score": score,
        "jurisdiction_signals": ", ".join(unique_signals[:6]),
        "jurisdiction_filter_note": note,
    }



def _execute_tavily_search_request(tavily_query, max_results_per_query=3):
    """Execute one Tavily search request and return a structured response."""
    headers = {
        "Authorization": f"Bearer {TAVILY_API_KEY}",
        "Content-Type": "application/json",
    }
    try:
        response = requests.post(
            "https://api.tavily.com/search",
            headers=headers,
            json={
                "query": tavily_query,
                "search_depth": "basic",
                "max_results": int(max_results_per_query),
                "include_answer": False,
                "include_raw_content": False,
                "include_images": False,
                "include_usage": True,
            },
            timeout=45,
        )
        response.raise_for_status()
        return {"data": response.json(), "error": ""}
    except requests.exceptions.RequestException as exc:
        return {"data": {}, "error": f"Search failed for query '{tavily_query}': {exc}"}
    except json.JSONDecodeError:
        return {"data": {}, "error": f"Tavily returned an unreadable response for query '{tavily_query}'."}


@st.cache_data(ttl=604800, show_spinner=False)
def cached_tavily_search_request(tavily_query, max_results_per_query=3):
    """Cache Tavily search responses for 7 days to conserve monthly API calls."""
    return _execute_tavily_search_request(tavily_query, max_results_per_query)


def uncached_tavily_search_request(tavily_query, max_results_per_query=3):
    """Run Tavily without cache. Useful when the user intentionally wants fresh results."""
    return _execute_tavily_search_request(tavily_query, max_results_per_query)


def get_tavily_cache_key(tavily_query, max_results_per_query=3):
    return f"tavily|basic|{int(max_results_per_query)}|{str(tavily_query).strip().lower()}"

def get_source_target_for_candidate_query(query):
    """Return the source target associated with a generated candidate search query."""
    query_key = str(query or "").strip()
    for row in st.session_state.get("htf_gov_query_candidates", []) or []:
        if str(row.get("candidate_search_query", "")).strip() == query_key:
            return str(row.get("source_target", "")).strip()
    return ""


def search_tavily_for_htf_candidate_urls(selected_queries, max_results_per_query=5, hide_weak_results=True, jurisdiction_name="", jurisdiction_type="", hide_nonmatching_jurisdiction=True, use_tavily_cache=True, official_source_filter_mode="Show all results"):
    """Search Tavily for candidate government website URLs for the HTF workflow."""
    selected_queries = [str(query).strip() for query in (selected_queries or []) if str(query).strip()]
    # Do not apply an app-level upper cap to Tavily results per selected query.
    # Tavily may still enforce provider-side limits. We keep only a lower bound
    # so the request remains valid.
    max_results_per_query = int(max(1, max_results_per_query))

    if not selected_queries:
        return [], []

    rows = []
    errors = []
    seen_urls = set()
    cache_seen_keys = st.session_state.setdefault("htf_tavily_seen_cache_keys", set())
    cache_stats = {
        "tavily_api_calls_made": 0,
        "cached_queries_reused": 0,
        "estimated_tavily_calls_saved": 0,
    }

    for query in selected_queries:
        tavily_query = build_tavily_htf_query(query)
        cache_key = get_tavily_cache_key(tavily_query, max_results_per_query)

        if use_tavily_cache:
            cache_source = "Cache" if cache_key in cache_seen_keys else "Tavily API"
            response_payload = cached_tavily_search_request(tavily_query, max_results_per_query)
            if cache_source == "Cache":
                cache_stats["cached_queries_reused"] += 1
                cache_stats["estimated_tavily_calls_saved"] += 1
            else:
                cache_stats["tavily_api_calls_made"] += 1
                cache_seen_keys.add(cache_key)
        else:
            cache_source = "Tavily API"
            response_payload = uncached_tavily_search_request(tavily_query, max_results_per_query)
            cache_stats["tavily_api_calls_made"] += 1

        if response_payload.get("error"):
            errors.append(response_payload.get("error"))
            continue

        data = response_payload.get("data", {}) or {}

        for rank, item in enumerate(data.get("results", []) or [], start=1):
            url = str(item.get("url", "")).strip()
            if not url:
                continue
            url_key = url.lower().rstrip("/")
            if url_key in seen_urls:
                continue
            seen_urls.add(url_key)

            title = str(item.get("title", "")).strip()
            snippet = str(item.get("content", "")).strip()
            quality = score_htf_candidate_url_quality(title, url, snippet)
            jurisdiction_quality = score_htf_candidate_url_jurisdiction_match(
                title=title,
                url=url,
                snippet=snippet,
                jurisdiction_name=jurisdiction_name,
                jurisdiction_type=jurisdiction_type,
            )
            official_quality = score_official_source_match(title, url, snippet)
            overall_result_score = calculate_overall_result_score(
                quality.get("result_quality_score", 0),
                jurisdiction_quality.get("jurisdiction_score", 0),
                official_quality.get("official_source_score", 0),
            )

            if hide_weak_results and quality["result_quality"] == "Weak":
                continue
            if hide_nonmatching_jurisdiction and jurisdiction_quality["jurisdiction_match"] in {"Weak", "No Match"}:
                continue
            if not should_keep_by_official_source_filter(official_quality, official_source_filter_mode):
                continue

            rows.append({
                "select": False,
                "source_target": get_source_target_for_candidate_query(query),
                "query_used": query,
                "tavily_query_used": tavily_query,
                "post_search_filter_note": "Generic housing results are scored after retrieval rather than excluded inside the Tavily query.",
                "result_rank": rank,
                "title": title,
                "url": url,
                "domain": get_domain_from_url(url),
                "snippet": snippet,
                "jurisdiction_match": jurisdiction_quality["jurisdiction_match"],
                "jurisdiction_score": jurisdiction_quality["jurisdiction_score"],
                "jurisdiction_signals": jurisdiction_quality["jurisdiction_signals"],
                "jurisdiction_filter_note": jurisdiction_quality["jurisdiction_filter_note"],
                "official_source_match": official_quality["official_source_match"],
                "official_source_score": official_quality["official_source_score"],
                "official_source_signals": official_quality["official_source_signals"],
                "source_type_guess": official_quality["source_type_guess"],
                "overall_result_score": overall_result_score,
                "result_quality": quality["result_quality"],
                "result_quality_score": quality["result_quality_score"],
                "positive_signals": quality["positive_signals"],
                "negative_signals": quality["negative_signals"],
                "tavily_score": item.get("score", ""),
                "search_provider": "Tavily",
                "result_source": cache_source,
                "workflow_stage": "Candidate URL review",
            })

    official_priority = {"Strong": 0, "Medium": 1, "Weak": 2, "No Match": 3}
    quality_priority = {"Strong": 0, "Medium": 1, "Weak": 2}
    jurisdiction_priority = {"Strong": 0, "Medium": 1, "Weak": 2, "No Match": 3}
    rows = sorted(
        rows,
        key=lambda row: (
            -float(row.get("overall_result_score", 0) or 0),
            official_priority.get(row.get("official_source_match", "No Match"), 3),
            jurisdiction_priority.get(row.get("jurisdiction_match", "No Match"), 3),
            quality_priority.get(row.get("result_quality", "Weak"), 2),
            row.get("query_used", ""),
            row.get("result_rank", 999),
        ),
    )

    return rows, errors, cache_stats


def get_htf_url_key(url):
    """Normalize URLs so Candidate URLs and Review Cart can move rows reliably."""
    return str(url or "").strip().lower().rstrip("/")


def get_htf_candidate_url_visible_columns():
    return [
        "select",
        "overall_result_score",
        "title",
        "url",
        "snippet",
        "domain",
        "jurisdiction_match",
        "jurisdiction_score",
        "official_source_signals",
        "source_type_guess",
        "official_source_match",
        "official_source_score",
        "result_quality",
        "result_quality_score",
    ]


def get_htf_candidate_url_column_config(select_label="Select", select_help="Move this URL forward for later scraping and extraction."):
    return {
        "select": st.column_config.CheckboxColumn(
            select_label,
            help=select_help,
            default=False,
            width="small",
        ),
        "overall_result_score": st.column_config.NumberColumn(
            "Overall Result Score",
            help="Weighted score: 50% HTF quality, 30% jurisdiction match, and 20% official source match.",
            disabled=True,
        ),
        "result_quality": st.column_config.TextColumn("Result Quality", disabled=True),
        "result_quality_score": st.column_config.NumberColumn("Quality Score", disabled=True),
        "jurisdiction_match": st.column_config.TextColumn("Jurisdiction Match", disabled=True),
        "jurisdiction_score": st.column_config.NumberColumn("Jurisdiction Score", disabled=True),
        "official_source_match": st.column_config.TextColumn("Official Source Match", disabled=True),
        "official_source_score": st.column_config.NumberColumn("Official Source Score", disabled=True),
        "official_source_signals": st.column_config.TextColumn("Official Source Signal", width="medium", disabled=True),
        "source_type_guess": st.column_config.TextColumn("Source Type Guess", width="medium", disabled=True),
        "title": st.column_config.TextColumn("Page Title", width="large", disabled=True),
        "url": st.column_config.LinkColumn("URL", width="large", disabled=True),
        "domain": st.column_config.TextColumn("Domain", disabled=True),
        "snippet": st.column_config.TextColumn("Snippet", width="large", disabled=True),
    }


def move_urls_to_review_cart(selected_urls):
    """Add selected URLs to the review cart without deleting them from the master candidate list.

    Candidate URLs are hidden from the Candidate URLs table while they are in
    the review cart by filtering at render time. Keeping the master list intact
    prevents the Candidate URLs section from disappearing when every row is
    moved into the cart.
    """
    selected_keys = {get_htf_url_key(url) for url in selected_urls if str(url or "").strip()}
    if not selected_keys:
        return 0

    candidate_urls = st.session_state.get("htf_gov_candidate_urls", []) or []
    review_cart = st.session_state.setdefault("htf_gov_url_review_cart", [])
    existing_cart_keys = {get_htf_url_key(row.get("url")) for row in review_cart}

    moved_rows = []
    for row in candidate_urls:
        row_key = get_htf_url_key(row.get("url"))
        if row_key in selected_keys and row_key not in existing_cart_keys:
            cart_row = dict(row)
            cart_row["select"] = True
            moved_rows.append(cart_row)
            existing_cart_keys.add(row_key)

    st.session_state["htf_gov_url_review_cart"] = review_cart + moved_rows
    return len(moved_rows)


def move_urls_from_review_cart_back_to_candidates(urls_to_return):
    """Remove URLs from the review cart so they reappear in Candidate URLs.

    The master candidate URL list is preserved, so returning a URL simply means
    removing it from the cart.
    """
    return_keys = {get_htf_url_key(url) for url in urls_to_return if str(url or "").strip()}
    if not return_keys:
        return 0

    review_cart = st.session_state.get("htf_gov_url_review_cart", []) or []
    remaining_cart = []
    removed_count = 0

    for row in review_cart:
        row_key = get_htf_url_key(row.get("url"))
        if row_key in return_keys:
            removed_count += 1
        else:
            cart_row = dict(row)
            cart_row["select"] = True
            remaining_cart.append(cart_row)

    st.session_state["htf_gov_url_review_cart"] = remaining_cart
    return removed_count




HTF_ATTACHMENT_FILE_EXTENSIONS = {
    ".pdf": "PDF",
    ".doc": "Word",
    ".docx": "Word",
    ".xls": "Excel",
    ".xlsx": "Excel",
    ".csv": "CSV",
}

HTF_ATTACHMENT_RELEVANCE_KEYWORDS = [
    "housing trust fund",
    "affordable housing trust fund",
    "local housing trust fund",
    "affordable housing fund",
    "budget",
    "annual report",
    "ordinance",
    "resolution",
    "guidelines",
    "funding",
    "revenue",
    "caper",
    "consolidated plan",
    "action plan",
    "appropriation",
    "fund balance",
    "eligible uses",
    "municipal code",
    "staff report",
    "agenda packet",
]

HTF_EVIDENCE_KEYWORDS = [
    "housing trust fund",
    "affordable housing trust fund",
    "local housing trust fund",
    "affordable housing fund",
    "housing fund",
    "dedicated revenue",
    "revenue source",
    "funding source",
    "fund balance",
    "eligible uses",
    "administered by",
    "appropriation",
    "ordinance",
    "resolution",
    "municipal code",
    "annual report",
    "budget",
    "guidelines",
    "caper",
    "consolidated plan",
    "action plan",
]

HTF_EVIDENCE_FULL_TEXT_CHAR_LIMIT = 20000
HTF_EVIDENCE_WINDOW_BEFORE = 8000
HTF_EVIDENCE_WINDOW_AFTER = 12000
HTF_EVIDENCE_MAX_CHARS = 100000
HTF_EVIDENCE_MIN_SECTION_CHARS = 1000
HTF_EVIDENCE_MAX_DISPLAY_SECTIONS = 5


class HTFVisibleTextAndLinkParser(HTMLParser):
    """Lightweight HTML text/link extractor using only the Python standard library."""

    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.skip_depth = 0
        self.text_parts = []
        self.links = []
        self._current_link_href = None
        self._current_link_text_parts = []
        self._in_title = False
        self.title_parts = []

    def handle_starttag(self, tag, attrs):
        tag = tag.lower()
        attrs = dict(attrs or [])
        if tag in {"script", "style", "noscript", "svg", "canvas"}:
            self.skip_depth += 1
            return
        if tag == "title":
            self._in_title = True
        if tag == "a":
            self._current_link_href = attrs.get("href")
            self._current_link_text_parts = []
        if tag in {"p", "div", "section", "article", "br", "li", "tr", "h1", "h2", "h3", "h4", "h5", "h6"}:
            self.text_parts.append("\n")

    def handle_endtag(self, tag):
        tag = tag.lower()
        if tag in {"script", "style", "noscript", "svg", "canvas"} and self.skip_depth > 0:
            self.skip_depth -= 1
            return
        if tag == "title":
            self._in_title = False
        if tag == "a" and self._current_link_href:
            link_text = " ".join(part.strip() for part in self._current_link_text_parts if part.strip())
            self.links.append({"href": self._current_link_href, "text": link_text})
            self._current_link_href = None
            self._current_link_text_parts = []
        if tag in {"p", "div", "section", "article", "li", "tr", "h1", "h2", "h3", "h4", "h5", "h6"}:
            self.text_parts.append("\n")

    def handle_data(self, data):
        if self.skip_depth > 0:
            return
        cleaned = re.sub(r"\s+", " ", data or "").strip()
        if not cleaned:
            return
        if self._in_title:
            self.title_parts.append(cleaned)
        if self._current_link_href:
            self._current_link_text_parts.append(cleaned)
        self.text_parts.append(cleaned)

    def get_text(self):
        raw_text = " ".join(self.text_parts)
        raw_text = re.sub(r"[ \t\r\f\v]+", " ", raw_text)
        raw_text = re.sub(r"\s*\n\s*", "\n", raw_text)
        raw_text = re.sub(r"\n{3,}", "\n\n", raw_text)
        return raw_text.strip()

    def get_title(self):
        return " ".join(self.title_parts).strip()


def get_htf_scrape_headers():
    return {
        "User-Agent": (
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
            "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0 Safari/537.36"
        ),
        "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,application/pdf,*/*;q=0.8",
        "Accept-Language": "en-US,en;q=0.9",
    }


def htf_clean_url_for_display(url):
    return unquote(str(url or "").strip())


def htf_get_file_extension_from_url(url):
    path = urlparse(str(url or "")).path.lower()
    for ext in HTF_ATTACHMENT_FILE_EXTENSIONS:
        if path.endswith(ext):
            return ext
    return ""


def htf_is_probably_pdf_url(url, content_type=""):
    lowered_url = str(url or "").lower()
    lowered_type = str(content_type or "").lower()
    return "application/pdf" in lowered_type or lowered_url.split("?", 1)[0].endswith(".pdf")


def htf_extract_pdf_text_from_bytes(pdf_bytes):
    if PdfReader is None:
        return "[PDF text extraction unavailable: install pypdf with 'python3 -m pip install pypdf']"
    try:
        reader = PdfReader(BytesIO(pdf_bytes))
        pages = [page.extract_text() or "" for page in reader.pages]
        extracted = "\n\n".join(pages).strip()
        return extracted if extracted else "[PDF returned but no readable text could be extracted]"
    except Exception as exc:
        return f"[Unable to extract text from PDF: {exc}]"


def htf_score_attachment_candidate(link_text, attachment_url):
    combined = f"{link_text or ''} {attachment_url or ''}".lower()
    signals = [keyword for keyword in HTF_ATTACHMENT_RELEVANCE_KEYWORDS if keyword in combined]
    score = len(signals) * 20
    ext = htf_get_file_extension_from_url(attachment_url)
    if ext == ".pdf":
        score += 15
    elif ext in {".doc", ".docx", ".xls", ".xlsx", ".csv"}:
        score += 10

    if score >= 60:
        relevance = "Strong"
    elif score >= 25:
        relevance = "Medium"
    else:
        relevance = "Weak"

    if signals:
        why = "Matched: " + ", ".join(signals[:5])
    elif ext:
        why = f"Document link detected ({HTF_ATTACHMENT_FILE_EXTENSIONS.get(ext, ext.upper())}), but no strong HTF keywords were found in the link text or URL."
    else:
        why = "Potential related link, but no strong HTF attachment signals were found."

    return {
        "attachment_relevance": relevance,
        "attachment_score": score,
        "attachment_signals": ", ".join(signals[:8]),
        "why_it_may_matter": why,
    }


def htf_discover_attachment_links(html_text, base_url, parent_title, parent_url):
    parser = HTFVisibleTextAndLinkParser()
    try:
        parser.feed(html_text or "")
    except Exception:
        pass

    attachment_rows = []
    seen = set()
    for link in parser.links:
        href = str(link.get("href") or "").strip()
        if not href or href.startswith("#") or href.lower().startswith(("mailto:", "tel:", "javascript:")):
            continue
        full_url = urljoin(base_url, href)
        clean_full_url = htf_clean_url_for_display(full_url)
        key = clean_full_url.lower().rstrip("/")
        if key in seen:
            continue
        seen.add(key)

        ext = htf_get_file_extension_from_url(clean_full_url)
        combined = f"{link.get('text', '')} {clean_full_url}".lower()
        has_relevant_keyword = any(keyword in combined for keyword in HTF_ATTACHMENT_RELEVANCE_KEYWORDS)
        if not ext and not has_relevant_keyword:
            continue

        file_type = HTF_ATTACHMENT_FILE_EXTENSIONS.get(ext, "HTML / Related Link")
        scoring = htf_score_attachment_candidate(link.get("text", ""), clean_full_url)
        attachment_rows.append({
            "select": False,
            "parent_page_title": parent_title or "Untitled page",
            "parent_url": parent_url,
            "attachment_title": link.get("text") or clean_full_url.rsplit("/", 1)[-1] or "Untitled attachment",
            "attachment_url": clean_full_url,
            "file_type": file_type,
            "attachment_relevance": scoring["attachment_relevance"],
            "attachment_score": scoring["attachment_score"],
            "why_it_may_matter": scoring["why_it_may_matter"],
            "attachment_signals": scoring["attachment_signals"],
            "scrape_status": "Not scraped",
        })

    relevance_priority = {"Strong": 0, "Medium": 1, "Weak": 2}
    return sorted(
        attachment_rows,
        key=lambda row: (
            relevance_priority.get(row.get("attachment_relevance", "Weak"), 2),
            -int(row.get("attachment_score", 0) or 0),
            row.get("attachment_title", ""),
        ),
    )


def htf_count_words(text):
    return len(re.findall(r"\b\w+\b", str(text or "")))


def htf_normalize_extracted_text(text):
    text = str(text or "")
    text = re.sub(r"\r\n?", "\n", text)
    text = re.sub(r"[ \t\f\v]+", " ", text)
    text = re.sub(r"\n[ \t]+", "\n", text)
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text.strip()


def htf_try_trafilatura_extract_html(html_text, source_url):
    if trafilatura is None:
        return "", "Trafilatura not installed; used standard visible text extraction."
    try:
        extracted = trafilatura.extract(
            html_text or "",
            url=source_url,
            include_comments=False,
            include_tables=True,
            favor_precision=True,
        )
        extracted = htf_normalize_extracted_text(extracted)
        if extracted and htf_count_words(extracted) >= 50:
            return extracted, "Main content extracted with trafilatura."
        return "", "Trafilatura returned limited text; used standard visible text extraction."
    except Exception as exc:
        return "", f"Trafilatura extraction failed: {exc}"


def htf_find_evidence_keyword_hits(text):
    lowered = str(text or "").lower()
    hits = []
    for keyword in HTF_EVIDENCE_KEYWORDS:
        start = 0
        keyword_lower = keyword.lower()
        while True:
            idx = lowered.find(keyword_lower, start)
            if idx == -1:
                break
            hits.append({"index": idx, "keyword": keyword})
            start = idx + max(1, len(keyword_lower))
    return sorted(hits, key=lambda row: row["index"])


def htf_merge_evidence_windows(windows):
    if not windows:
        return []
    windows = sorted(windows, key=lambda row: row["start"])
    merged = [dict(windows[0])]
    for window in windows[1:]:
        current = merged[-1]
        if window["start"] <= current["end"] + 500:
            current["end"] = max(current["end"], window["end"])
            current["terms"] = sorted(set(current.get("terms", []) + window.get("terms", [])))
        else:
            merged.append(dict(window))
    return merged


def htf_build_adaptive_evidence_text(text):
    raw_text = htf_normalize_extracted_text(text)
    text_len = len(raw_text)
    if not raw_text:
        return {
            "evidence_text": "",
            "evidence_mode": "No text",
            "context_completeness": "Limited",
            "evidence_sections": [],
            "evidence_sections_count": 0,
            "evidence_note": "No readable text was available for evidence extraction.",
            "evidence_truncated": False,
        }

    hits = htf_find_evidence_keyword_hits(raw_text)

    if text_len <= HTF_EVIDENCE_FULL_TEXT_CHAR_LIMIT:
        terms = sorted({hit["keyword"] for hit in hits})
        return {
            "evidence_text": raw_text,
            "evidence_mode": "Full page",
            "context_completeness": "Full",
            "evidence_sections": [{
                "section_number": 1,
                "trigger_terms": ", ".join(terms[:8]) if terms else "No HTF-specific terms found",
                "section_length": text_len,
                "why_included": "Full text was short enough to keep complete.",
            }],
            "evidence_sections_count": 1 if raw_text else 0,
            "evidence_note": "Full extracted text is available for review.",
            "evidence_truncated": False,
        }

    if not hits:
        evidence_text = raw_text[:HTF_EVIDENCE_FULL_TEXT_CHAR_LIMIT]
        return {
            "evidence_text": evidence_text,
            "evidence_mode": "Limited evidence",
            "context_completeness": "Limited",
            "evidence_sections": [{
                "section_number": 1,
                "trigger_terms": "No HTF-specific terms found",
                "section_length": len(evidence_text),
                "why_included": "The page was long and no HTF-specific evidence terms were found, so only the beginning of the text is shown.",
            }],
            "evidence_sections_count": 1,
            "evidence_note": "Long page with no HTF keyword hits. Review raw text or try enhanced cleanup if this source is important.",
            "evidence_truncated": True,
        }

    windows = []
    text_length = len(raw_text)
    for hit in hits:
        start = max(0, hit["index"] - HTF_EVIDENCE_WINDOW_BEFORE)
        end = min(text_length, hit["index"] + len(hit["keyword"]) + HTF_EVIDENCE_WINDOW_AFTER)
        windows.append({"start": start, "end": end, "terms": [hit["keyword"]]})

    merged = htf_merge_evidence_windows(windows)

    sections = []
    evidence_parts = []
    total_chars = 0
    for idx, window in enumerate(merged, start=1):
        if total_chars >= HTF_EVIDENCE_MAX_CHARS:
            break
        section_text = raw_text[window["start"]:window["end"]].strip()
        if len(section_text) < HTF_EVIDENCE_MIN_SECTION_CHARS and len(merged) > 1:
            continue
        remaining = HTF_EVIDENCE_MAX_CHARS - total_chars
        if len(section_text) > remaining:
            section_text = section_text[:remaining].rsplit("\n", 1)[0] or section_text[:remaining]
        terms = sorted(set(window.get("terms", [])))
        evidence_parts.append(
            f"[Evidence Section {len(sections) + 1} | Trigger terms: {', '.join(terms[:8])}]\n{section_text}"
        )
        sections.append({
            "section_number": len(sections) + 1,
            "trigger_terms": ", ".join(terms[:8]),
            "section_length": len(section_text),
            "why_included": "Relevant terms appeared in or near this section.",
        })
        total_chars += len(section_text)

    if not evidence_parts:
        fallback_hit = hits[0]
        start = max(0, fallback_hit["index"] - HTF_EVIDENCE_WINDOW_BEFORE)
        end = min(text_length, fallback_hit["index"] + HTF_EVIDENCE_WINDOW_AFTER)
        section_text = raw_text[start:end].strip()
        evidence_parts = [section_text]
        sections = [{
            "section_number": 1,
            "trigger_terms": fallback_hit["keyword"],
            "section_length": len(section_text),
            "why_included": "Fallback section around the first HTF-related keyword hit.",
        }]

    evidence_text = "\n\n---\n\n".join(evidence_parts)
    was_truncated = len(evidence_text) < text_len
    return {
        "evidence_text": evidence_text,
        "evidence_mode": "Relevant evidence sections",
        "context_completeness": "Partial" if was_truncated else "Mostly complete",
        "evidence_sections": sections,
        "evidence_sections_count": len(sections),
        "evidence_note": (
            "The source was long, so the app extracted focused evidence sections around HTF-related terms. "
            "The full raw text remains stored in session state."
        ),
        "evidence_truncated": was_truncated,
    }


def htf_prepare_scraped_text_versions(raw_text, main_text="", extraction_method_note=""):
    raw_text = htf_normalize_extracted_text(raw_text)
    main_text = htf_normalize_extracted_text(main_text) or raw_text
    evidence = htf_build_adaptive_evidence_text(main_text)

    return {
        "raw_text": raw_text,
        "main_text": main_text,
        "extracted_text": evidence["evidence_text"],
        "evidence_text": evidence["evidence_text"],
        "raw_word_count": htf_count_words(raw_text),
        "main_word_count": htf_count_words(main_text),
        "evidence_word_count": htf_count_words(evidence["evidence_text"]),
        "evidence_mode": evidence["evidence_mode"],
        "context_completeness": evidence["context_completeness"],
        "evidence_sections": evidence["evidence_sections"],
        "evidence_sections_count": evidence["evidence_sections_count"],
        "evidence_note": evidence["evidence_note"],
        "evidence_truncated": evidence["evidence_truncated"],
        "extraction_method": extraction_method_note or "Standard extraction",
    }


def htf_extract_text_and_links_from_html(html_text, base_url, parent_title, parent_url, include_attachment_discovery=True):
    parser = HTFVisibleTextAndLinkParser()
    parser.feed(html_text or "")
    visible_text = parser.get_text()
    page_title = parser.get_title() or parent_title or "Untitled page"
    trafilatura_text, trafilatura_note = htf_try_trafilatura_extract_html(html_text, base_url)
    main_text = trafilatura_text if trafilatura_text else visible_text
    extraction_method = "Main-content extraction" if trafilatura_text else "Standard visible-text extraction"
    if trafilatura_note:
        extraction_method = f"{extraction_method}; {trafilatura_note}"
    text_versions = htf_prepare_scraped_text_versions(
        raw_text=visible_text,
        main_text=main_text,
        extraction_method_note=extraction_method,
    )
    attachments = htf_discover_attachment_links(html_text, base_url, page_title, parent_url) if include_attachment_discovery else []
    return page_title, text_versions, attachments


def htf_scrape_single_url(row, include_attachment_discovery=True, timeout_seconds=25):
    url = str(row.get("url") or "").strip()
    title = str(row.get("title") or "").strip() or "Untitled page"
    result = {
        "page_title": title,
        "url": url,
        "source_target": row.get("source_target", ""),
        "source_type_guess": row.get("source_type_guess", ""),
        "scrape_status": "Not started",
        "word_count": 0,
        "raw_word_count": 0,
        "main_word_count": 0,
        "evidence_word_count": 0,
        "evidence_mode": "",
        "context_completeness": "",
        "evidence_sections_count": 0,
        "evidence_sections": [],
        "evidence_note": "",
        "evidence_truncated": False,
        "extraction_method": "",
        "attachments_found": 0,
        "attachment_status": "None found",
        "error_note": "",
        "raw_text": "",
        "main_text": "",
        "evidence_text": "",
        "extracted_text": "",
        "content_type": "",
    }

    if not url:
        result["scrape_status"] = "Failed"
        result["error_note"] = "Missing URL."
        return result, []

    try:
        response = requests.get(
            url,
            headers=get_htf_scrape_headers(),
            timeout=timeout_seconds,
            allow_redirects=True,
        )
        response.raise_for_status()
    except requests.exceptions.RequestException as exc:
        result["scrape_status"] = "Failed"
        result["error_note"] = f"Request failed: {exc}"
        return result, []

    content_type = response.headers.get("Content-Type", "")
    result["content_type"] = content_type

    if htf_is_probably_pdf_url(url, content_type):
        text = htf_extract_pdf_text_from_bytes(response.content)
        text_versions = htf_prepare_scraped_text_versions(
            raw_text=text,
            main_text=text,
            extraction_method_note="Direct PDF text extraction",
        )
        word_count = text_versions["raw_word_count"]
        result.update(text_versions)
        result.update({
            "scrape_status": "PDF scraped" if word_count > 0 else "PDF scraped, no readable text",
            "word_count": word_count,
            "attachments_found": 0,
            "attachment_status": "None found",
        })
        return result, []

    lowered_type = content_type.lower()
    if "text/html" in lowered_type or "application/xhtml" in lowered_type or not lowered_type:
        encoding = response.encoding or response.apparent_encoding or "utf-8"
        html_text = response.content.decode(encoding, errors="ignore")
        page_title, text_versions, attachments = htf_extract_text_and_links_from_html(
            html_text,
            response.url or url,
            title,
            url,
            include_attachment_discovery=include_attachment_discovery,
        )
        word_count = text_versions["raw_word_count"]
        evidence_word_count = text_versions["evidence_word_count"]
        if word_count < 100:
            status = "Success, low text"
        elif text_versions.get("evidence_mode") == "Relevant evidence sections":
            status = "Success, adaptive evidence extracted"
        elif text_versions.get("evidence_mode") == "Limited evidence":
            status = "Low-quality extraction"
        elif "Main-content extraction" in text_versions.get("extraction_method", ""):
            status = "Success, main content extracted"
        else:
            status = "Success"
        if evidence_word_count == 0 and word_count > 0:
            status = "Low-quality extraction"
        result.update(text_versions)
        result.update({
            "page_title": page_title,
            "scrape_status": status,
            "word_count": word_count,
            "attachments_found": len(attachments),
            "attachment_status": "Found, not scraped" if attachments else "None found",
        })
        return result, attachments

    # Basic support for plain text and XML-like documents.
    if "text/plain" in lowered_type or "xml" in lowered_type or "json" in lowered_type:
        text = response.text.strip()
        text_versions = htf_prepare_scraped_text_versions(
            raw_text=text,
            main_text=text,
            extraction_method_note="Plain text/XML extraction",
        )
        word_count = text_versions["raw_word_count"]
        result.update(text_versions)
        result.update({
            "scrape_status": "Success" if word_count >= 100 else "Success, low text",
            "word_count": word_count,
            "attachments_found": 0,
            "attachment_status": "None found",
        })
        return result, []

    result["scrape_status"] = "Unsupported content type"
    result["error_note"] = f"Content type not supported in standard scraper: {content_type or 'unknown'}"
    return result, []




def _execute_tavily_extract_request(url, extract_depth="basic"):
    """Use Tavily Extract as a fallback when the standard scraper is blocked or returns no useful text."""
    url = str(url or "").strip()
    extract_depth = "advanced" if str(extract_depth).lower() == "advanced" else "basic"
    headers = {
        "Authorization": f"Bearer {TAVILY_API_KEY}",
        "Content-Type": "application/json",
    }
    try:
        response = requests.post(
            "https://api.tavily.com/extract",
            headers=headers,
            json={
                "urls": [url],
                "extract_depth": extract_depth,
                "include_images": False,
            },
            timeout=90,
        )
        response.raise_for_status()
        return {"data": response.json(), "error": ""}
    except requests.exceptions.RequestException as exc:
        return {"data": {}, "error": f"Tavily Extract failed for '{url}': {exc}"}
    except json.JSONDecodeError:
        return {"data": {}, "error": f"Tavily Extract returned an unreadable response for '{url}'."}


@st.cache_data(ttl=604800, show_spinner=False)
def cached_tavily_extract_request(url, extract_depth="basic"):
    """Cache Tavily Extract responses for 7 days to avoid spending credits on repeat fallback attempts."""
    return _execute_tavily_extract_request(url, extract_depth)


def htf_extract_content_from_tavily_extract_response(response_payload, requested_url):
    """Normalize Tavily Extract responses across possible response shapes."""
    if response_payload.get("error"):
        return "", "", response_payload.get("error")

    data = response_payload.get("data", {}) or {}
    results = data.get("results") or []
    failed_results = data.get("failed_results") or []

    if isinstance(results, dict):
        results = [results]

    selected_result = None
    requested_key = get_htf_url_key(requested_url)
    for result in results:
        if not isinstance(result, dict):
            continue
        result_url = result.get("url") or result.get("source_url") or ""
        if get_htf_url_key(result_url) == requested_key:
            selected_result = result
            break
    if selected_result is None and results:
        selected_result = results[0] if isinstance(results[0], dict) else None

    if not selected_result:
        failure_note = "Tavily Extract did not return extracted content for this URL."
        if failed_results:
            failure_note = f"Tavily Extract reported failed result(s): {failed_results}"
        return "", "", failure_note

    content = (
        selected_result.get("raw_content")
        or selected_result.get("content")
        or selected_result.get("text")
        or selected_result.get("markdown")
        or ""
    )
    title = selected_result.get("title") or selected_result.get("url") or ""
    content = htf_normalize_extracted_text(content)
    if not content:
        return "", title, "Tavily Extract returned the URL but did not include readable content."
    return content, title, ""


def htf_should_default_tavily_extract(row):
    """Default fallback selection for rows that clearly need rescue."""
    status = str(row.get("scrape_status", "") or "").lower()
    evidence_word_count = int(row.get("evidence_word_count", 0) or 0)
    raw_word_count = int(row.get("word_count", 0) or 0)
    if status.startswith("failed") or "unsupported" in status:
        return True
    if "low" in status and evidence_word_count < 100:
        return True
    stored_text = str(row.get("evidence_text") or row.get("extracted_text") or row.get("main_text") or row.get("raw_text") or "").strip()
    if raw_word_count == 0 or evidence_word_count == 0:
        return True
    if (raw_word_count > 0 or evidence_word_count > 0) and not stored_text:
        return True
    return False


def htf_apply_tavily_extract_to_scraped_result(row, extract_depth="basic"):
    """Return an updated scraped result row after attempting Tavily Extract fallback."""
    updated = dict(row)
    url = str(updated.get("url") or "").strip()
    if not url:
        updated["scrape_status"] = "Tavily Extract failed"
        updated["error_note"] = "Missing URL."
        return updated

    previous_error = str(updated.get("error_note") or "").strip()
    response_payload = cached_tavily_extract_request(url, extract_depth)
    extracted_text, extracted_title, error_note = htf_extract_content_from_tavily_extract_response(response_payload, url)

    if error_note or not extracted_text:
        updated["scrape_status"] = "Tavily Extract failed"
        updated["error_note"] = error_note or "Tavily Extract did not return readable text."
        if previous_error and previous_error not in updated["error_note"]:
            updated["error_note"] = f"Standard scraper error: {previous_error}\nTavily Extract error: {updated['error_note']}"
        updated["extraction_method"] = "Tavily Extract fallback attempted"
        return updated

    text_versions = htf_prepare_scraped_text_versions(
        raw_text=extracted_text,
        main_text=extracted_text,
        extraction_method_note=f"Tavily Extract fallback ({extract_depth})",
    )
    evidence_word_count = int(text_versions.get("evidence_word_count", 0) or 0)
    raw_word_count = int(text_versions.get("raw_word_count", 0) or 0)
    status = "Success via Tavily Extract" if evidence_word_count > 0 else "Tavily Extract returned limited text"

    # Preserve the actual text returned by Tavily Extract in the row object.
    # This makes the text available to the evidence preview, raw preview, and later AI extraction.
    evidence_text = text_versions.get("evidence_text") or text_versions.get("extracted_text") or extracted_text

    updated.update(text_versions)
    updated.update({
        "page_title": extracted_title or updated.get("page_title") or "Untitled page",
        "scrape_status": status,
        "word_count": raw_word_count,
        "raw_word_count": raw_word_count,
        "main_word_count": int(text_versions.get("main_word_count", 0) or raw_word_count),
        "evidence_word_count": evidence_word_count,
        "raw_text": text_versions.get("raw_text") or extracted_text,
        "main_text": text_versions.get("main_text") or extracted_text,
        "evidence_text": evidence_text,
        "extracted_text": evidence_text,
        "content_type": "Tavily Extract content",
        "error_note": "",
        "attachment_status": updated.get("attachment_status", "None found"),
    })
    return updated



def htf_get_best_text_for_preview(row):
    """Return the best available text for preview/extraction display."""
    for key in ["evidence_text", "extracted_text", "main_text", "raw_text"]:
        value = str(row.get(key) or "").strip()
        if value:
            return value
    return ""


def htf_get_best_raw_text_for_preview(row):
    """Return raw text when available, falling back to main/evidence text."""
    for key in ["raw_text", "main_text", "evidence_text", "extracted_text"]:
        value = str(row.get(key) or "").strip()
        if value:
            return value
    return ""


def htf_make_preview_widget_key(prefix, idx, text_value):
    """Build a Streamlit widget key that changes when preview text changes.

    Streamlit preserves widget state by key. If a preview text_area first renders
    with a placeholder such as 'No evidence text available,' later Tavily Extract
    updates can leave the old placeholder visible even though the row now has
    text and word counts. Including a short hash of the current text forces the
    preview widget to refresh whenever the underlying scraped text changes.
    """
    text_value = str(text_value or "")
    text_hash = hashlib.md5(text_value.encode("utf-8")).hexdigest()[:10] if text_value else "empty"
    return f"{prefix}_{idx}_{text_hash}"


def htf_run_tavily_extract_for_selected_scraped_urls(scraped_results, selected_urls, extract_depth="basic"):
    """Apply Tavily Extract fallback only to user-selected scraped result rows."""
    selected_keys = {get_htf_url_key(url) for url in selected_urls if str(url or "").strip()}
    if not selected_keys:
        return scraped_results, 0

    updated_rows = []
    attempted = 0
    for row in scraped_results:
        if get_htf_url_key(row.get("url")) in selected_keys:
            updated_rows.append(htf_apply_tavily_extract_to_scraped_result(row, extract_depth=extract_depth))
            attempted += 1
        else:
            updated_rows.append(row)
    return updated_rows, attempted



def htf_run_attachment_scrape(selected_attachments):
    """Scrape user-selected attachment candidates with the standard scraper.

    Attachment text is stored separately and displayed under the scraped page
    expander that originally linked to the attachment.
    """
    results = []
    for attachment in selected_attachments or []:
        scrape_input = {
            "url": attachment.get("attachment_url", ""),
            "title": attachment.get("attachment_title", "Untitled attachment"),
            "source_target": attachment.get("source_target", "Attachment"),
            "source_type_guess": attachment.get("file_type", "Attachment"),
        }
        scraped_result, _ = htf_scrape_single_url(scrape_input, include_attachment_discovery=False)
        scraped_result.update({
            "attachment_title": attachment.get("attachment_title", "Untitled attachment"),
            "attachment_url": attachment.get("attachment_url", ""),
            "parent_page_title": attachment.get("parent_page_title", ""),
            "parent_url": attachment.get("parent_url", ""),
            "file_type": attachment.get("file_type", ""),
            "attachment_relevance": attachment.get("attachment_relevance", ""),
            "why_it_may_matter": attachment.get("why_it_may_matter", ""),
        })
        results.append(scraped_result)
    return results


HTF_STRUCTURED_EXTRACTION_SCHEMA = {
    "type": "object",
    "properties": {
        "source_relevance": {"type": "string"},
        "no_findings_reason": {"type": "string"},
        "findings": {
            "type": "array",
            "items": {
                "type": "object",
                "properties": {
                    "jurisdiction": {"type": "string"},
                    "fund_name": {"type": "string"},
                    "fund_status": {"type": "string"},
                    "administering_agency": {"type": "string"},
                    "legal_authority": {"type": "string"},
                    "revenue_source": {"type": "string"},
                    "eligible_uses": {"type": "string"},
                    "target_population": {"type": "string"},
                    "funding_amount": {"type": "string"},
                    "key_dates": {"type": "string"},
                    "evidence_quote": {"type": "string"},
                    "missing_fields": {"type": "string"},
                    "confidence": {"type": "string"},
                    "ai_review_notes": {"type": "string"}
                },
                "required": [
                    "jurisdiction", "fund_name", "fund_status", "administering_agency",
                    "legal_authority", "revenue_source", "eligible_uses", "target_population",
                    "funding_amount", "key_dates", "evidence_quote", "missing_fields",
                    "confidence", "ai_review_notes"
                ]
            }
        }
    },
    "required": ["source_relevance", "no_findings_reason", "findings"]
}


def htf_should_default_structured_extraction(row):
    """Default structured extraction selection for rows with usable scraped text."""
    status = str(row.get("scrape_status", "") or "").lower()
    text_available = bool(htf_get_best_text_for_preview(row).strip())
    if not text_available:
        return False
    if status.startswith("failed") or "unsupported" in status:
        return False
    return True


def htf_get_text_for_structured_extraction(row, source_mode="Evidence first, fallback to raw text"):
    """Choose the source text that Ollama should read for structured HTF extraction."""
    mode = str(source_mode or "Evidence first, fallback to raw text")
    evidence_text = str(row.get("evidence_text") or row.get("extracted_text") or "").strip()
    raw_text = str(row.get("raw_text") or row.get("main_text") or "").strip()

    if mode == "Evidence text only":
        return evidence_text, "Evidence text"
    if mode == "Raw scraped text only":
        return raw_text, "Raw scraped text"
    if evidence_text:
        return evidence_text, "Evidence text"
    return raw_text, "Raw scraped text fallback"


def htf_call_ollama_structured_htf_extraction(row, source_text, source_text_label, base_url, model_name):
    """Ask Ollama to extract reviewable HTF details from scraped source text."""
    base_url = (base_url or "http://localhost:11434").strip().rstrip("/")
    model_name = (model_name or "gemma3").strip()
    page_title = str(row.get("page_title") or "Untitled page").strip()
    url = str(row.get("url") or "").strip()
    source_target = str(row.get("source_target") or "").strip()

    prompt = f"""
You are helping NLIHC staff review public-source evidence about housing trust funds.

Task:
Extract structured housing trust fund findings from the provided source text.

Strict rules:
- Use only the provided source text.
- Do not use outside knowledge.
- Do not infer details that are not supported by the text.
- Use "Not found" for fields that are not stated.
- Return an empty findings array if the text is not about a housing trust fund or affordable housing trust fund.
- If a page mentions multiple funds or materially separate findings, return multiple findings.
- Every finding must include a short evidence_quote copied from the provided text.
- Confidence must be High, Medium, or Low.
- Return only valid JSON matching the schema.

Source metadata:
Page title: {page_title}
Source URL: {url}
Source target: {source_target}
Source text used: {source_text_label}

Source text:
{source_text}
""".strip()

    try:
        response = requests.post(
            f"{base_url}/api/generate",
            json={
                "model": model_name,
                "prompt": prompt,
                "format": HTF_STRUCTURED_EXTRACTION_SCHEMA,
                "stream": False,
            },
            timeout=180,
        )
        response.raise_for_status()
        data = response.json()
        parsed = json.loads(data.get("response", "{}"))
        return parsed, ""
    except requests.exceptions.RequestException as exc:
        return {}, f"Ollama extraction request failed. Confirm Ollama is running locally and the model name is correct. Details: {exc}"
    except json.JSONDecodeError:
        return {}, "Ollama returned a response that could not be parsed as JSON."


def htf_normalize_structured_extraction_results(row, parsed_response, source_text_label, source_text_char_count, error_note=""):
    """Convert an Ollama extraction response into flat rows for staff review."""
    page_title = str(row.get("page_title") or "Untitled page").strip()
    url = str(row.get("url") or "").strip()
    source_relevance = str(parsed_response.get("source_relevance") or "Unclear").strip() if parsed_response else "Extraction failed"
    no_findings_reason = str(parsed_response.get("no_findings_reason") or "").strip() if parsed_response else error_note
    findings = parsed_response.get("findings") if isinstance(parsed_response, dict) else []
    if not isinstance(findings, list):
        findings = []

    normalized_rows = []
    if error_note:
        result_seed = f"{url}|error|{time.time()}"
        normalized_rows.append({
            "result_id": hashlib.md5(result_seed.encode("utf-8")).hexdigest()[:12],
            "staff_review_status": "Needs review",
            "staff_notes": "",
            "source_relevance": "Extraction failed",
            "page_title": page_title,
            "source_url": url,
            "source_text_used": source_text_label,
            "source_text_char_count": source_text_char_count,
            "jurisdiction": "Not found",
            "fund_name": "Extraction failed",
            "fund_status": "Unclear",
            "administering_agency": "Not found",
            "legal_authority": "Not found",
            "revenue_source": "Not found",
            "eligible_uses": "Not found",
            "target_population": "Not found",
            "funding_amount": "Not found",
            "key_dates": "Not found",
            "evidence_quote": "Not found",
            "missing_fields": "Not found",
            "confidence": "Low",
            "ai_review_notes": error_note,
            "no_findings_reason": no_findings_reason,
        })
        return normalized_rows

    if not findings:
        result_seed = f"{url}|no_findings|{source_relevance}|{no_findings_reason}"
        normalized_rows.append({
            "result_id": hashlib.md5(result_seed.encode("utf-8")).hexdigest()[:12],
            "staff_review_status": "Needs review",
            "staff_notes": "",
            "source_relevance": source_relevance,
            "page_title": page_title,
            "source_url": url,
            "source_text_used": source_text_label,
            "source_text_char_count": source_text_char_count,
            "jurisdiction": "Not found",
            "fund_name": "No HTF finding extracted",
            "fund_status": "Unclear",
            "administering_agency": "Not found",
            "legal_authority": "Not found",
            "revenue_source": "Not found",
            "eligible_uses": "Not found",
            "target_population": "Not found",
            "funding_amount": "Not found",
            "key_dates": "Not found",
            "evidence_quote": "Not found",
            "missing_fields": "Not found",
            "confidence": "Low",
            "ai_review_notes": no_findings_reason or "No structured HTF findings were returned for this source.",
            "no_findings_reason": no_findings_reason,
        })
        return normalized_rows

    for index, finding in enumerate(findings, start=1):
        if not isinstance(finding, dict):
            continue
        fund_name = str(finding.get("fund_name") or "Not found").strip() or "Not found"
        result_seed = f"{url}|{index}|{fund_name}|{finding.get('evidence_quote', '')}"
        normalized_rows.append({
            "result_id": hashlib.md5(result_seed.encode("utf-8")).hexdigest()[:12],
            "staff_review_status": "Needs review",
            "staff_notes": "",
            "source_relevance": source_relevance,
            "page_title": page_title,
            "source_url": url,
            "source_text_used": source_text_label,
            "source_text_char_count": source_text_char_count,
            "jurisdiction": str(finding.get("jurisdiction") or "Not found").strip() or "Not found",
            "fund_name": fund_name,
            "fund_status": str(finding.get("fund_status") or "Unclear").strip() or "Unclear",
            "administering_agency": str(finding.get("administering_agency") or "Not found").strip() or "Not found",
            "legal_authority": str(finding.get("legal_authority") or "Not found").strip() or "Not found",
            "revenue_source": str(finding.get("revenue_source") or "Not found").strip() or "Not found",
            "eligible_uses": str(finding.get("eligible_uses") or "Not found").strip() or "Not found",
            "target_population": str(finding.get("target_population") or "Not found").strip() or "Not found",
            "funding_amount": str(finding.get("funding_amount") or "Not found").strip() or "Not found",
            "key_dates": str(finding.get("key_dates") or "Not found").strip() or "Not found",
            "evidence_quote": str(finding.get("evidence_quote") or "Not found").strip() or "Not found",
            "missing_fields": str(finding.get("missing_fields") or "Not found").strip() or "Not found",
            "confidence": str(finding.get("confidence") or "Low").strip() or "Low",
            "ai_review_notes": str(finding.get("ai_review_notes") or "").strip(),
            "no_findings_reason": no_findings_reason,
        })
    return normalized_rows


def htf_run_structured_extraction_for_selected_urls(scraped_results, selected_urls, source_mode, max_source_chars):
    """Run Ollama structured extraction for selected scraped URL rows."""
    selected_keys = {get_htf_url_key(url) for url in selected_urls if str(url or "").strip()}
    if not selected_keys:
        return [], 0

    all_rows = []
    attempted_count = 0
    for row in scraped_results or []:
        if get_htf_url_key(row.get("url")) not in selected_keys:
            continue
        source_text, source_text_label = htf_get_text_for_structured_extraction(row, source_mode=source_mode)
        source_text = str(source_text or "").strip()
        if not source_text:
            normalized = htf_normalize_structured_extraction_results(
                row,
                {},
                source_text_label or "No source text",
                0,
                error_note="No evidence or raw scraped text is available for this URL.",
            )
            all_rows.extend(normalized)
            attempted_count += 1
            continue

        limited_source_text = source_text[:int(max_source_chars)]
        parsed_response, error_note = htf_call_ollama_structured_htf_extraction(
            row=row,
            source_text=limited_source_text,
            source_text_label=source_text_label,
            base_url=st.session_state.get("ollama_base_url", "http://localhost:11434"),
            model_name=st.session_state.get("ollama_model_name", "gemma3"),
        )
        normalized = htf_normalize_structured_extraction_results(
            row,
            parsed_response,
            source_text_label,
            len(limited_source_text),
            error_note=error_note,
        )
        all_rows.extend(normalized)
        attempted_count += 1
    return all_rows, attempted_count


def htf_get_structured_extraction_csv(results):
    if not results:
        return b""
    return pd.DataFrame(results).to_csv(index=False).encode("utf-8")

def htf_docx_clean_text(value, max_chars=None):
    """Clean text so it is safe and readable in a Word report."""
    text_value = str(value or "")
    text_value = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", " ", text_value)
    text_value = re.sub(r"\r\n?", "\n", text_value)
    text_value = re.sub(r"[ \t]+", " ", text_value)
    text_value = re.sub(r"\n{3,}", "\n\n", text_value).strip()
    if max_chars is not None and len(text_value) > int(max_chars):
        return text_value[:int(max_chars)].rstrip() + "\n\n[Evidence text truncated for report readability.]"
    return text_value


def htf_docx_add_hyperlink(paragraph, url, display_text=None):
    """Add a clickable hyperlink to a python-docx paragraph."""
    display_text = display_text or url
    if not url:
        paragraph.add_run(display_text or "")
        return
    try:
        part = paragraph.part
        r_id = part.relate_to(
            url,
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
            is_external=True,
        )
        hyperlink = OxmlElement("w:hyperlink")
        hyperlink.set(qn("r:id"), r_id)
        run = OxmlElement("w:r")
        rPr = OxmlElement("w:rPr")
        color = OxmlElement("w:color")
        color.set(qn("w:val"), "0563C1")
        rPr.append(color)
        underline = OxmlElement("w:u")
        underline.set(qn("w:val"), "single")
        rPr.append(underline)
        run.append(rPr)
        text_node = OxmlElement("w:t")
        text_node.text = display_text
        run.append(text_node)
        hyperlink.append(run)
        paragraph._p.append(hyperlink)
    except Exception:
        paragraph.add_run(display_text or url)


def htf_docx_set_cell_text(cell, text_value, bold=False):
    cell.text = ""
    paragraph = cell.paragraphs[0]
    run = paragraph.add_run(htf_docx_clean_text(text_value))
    run.bold = bold
    if Pt:
        run.font.size = Pt(9)
    if WD_CELL_VERTICAL_ALIGNMENT:
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.TOP


def htf_docx_add_key_value_table(document, rows):
    table = document.add_table(rows=1, cols=2)
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER if WD_TABLE_ALIGNMENT else None
    hdr = table.rows[0].cells
    htf_docx_set_cell_text(hdr[0], "Field", bold=True)
    htf_docx_set_cell_text(hdr[1], "Value", bold=True)
    for field, value in rows:
        cells = table.add_row().cells
        htf_docx_set_cell_text(cells[0], field, bold=True)
        htf_docx_set_cell_text(cells[1], value)
    return table


def htf_docx_add_simple_table(document, columns, rows):
    table = document.add_table(rows=1, cols=len(columns))
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER if WD_TABLE_ALIGNMENT else None
    for idx, column in enumerate(columns):
        htf_docx_set_cell_text(table.rows[0].cells[idx], column, bold=True)
    for row in rows:
        cells = table.add_row().cells
        for idx, column in enumerate(columns):
            htf_docx_set_cell_text(cells[idx], row.get(column, ""))
    return table


def htf_get_report_jurisdiction(results):
    for result in results or []:
        value = str(result.get("jurisdiction") or "").strip()
        if value and value.lower() != "not found":
            return value
    return (
        st.session_state.get("htf_gov_resolved_jurisdiction_name")
        or st.session_state.get("htf_gov_jurisdiction_text")
        or "Not specified"
    )


def htf_is_successful_scrape_status(status):
    status = str(status or "").lower()
    return status.startswith("success") or status.startswith("pdf scraped")


def htf_get_scraped_row_by_url(scraped_results):
    return {get_htf_url_key(row.get("url")): row for row in scraped_results or []}


def htf_build_word_report_docx(
    results,
    scraped_results,
    include_source_review=True,
    include_evidence_appendix=True,
    include_attachment_summary=True,
    include_only_actionable=False,
    evidence_chars_per_finding=5000,
):
    """Build a readable Word report for staff review of structured HTF findings."""
    if Document is None:
        raise RuntimeError("python-docx is not installed. Install it with: pip install python-docx")

    results = list(results or [])
    scraped_results = list(scraped_results or [])
    attachment_candidates = st.session_state.get("htf_attachment_candidates", []) or []
    attachment_results = st.session_state.get("htf_scraped_attachment_results", []) or []

    if include_only_actionable:
        keep_statuses = {"Needs review", "Likely relevant", "Possible update", "Needs more research"}
        results = [row for row in results if row.get("staff_review_status", "Needs review") in keep_statuses]

    document = Document()
    section = document.sections[0]
    section.top_margin = Inches(0.6)
    section.bottom_margin = Inches(0.6)
    section.left_margin = Inches(0.65)
    section.right_margin = Inches(0.65)

    styles = document.styles
    styles["Normal"].font.name = "Aptos"
    styles["Normal"].font.size = Pt(10)
    styles["Title"].font.name = "Aptos Display"
    styles["Title"].font.size = Pt(20)
    styles["Heading 1"].font.name = "Aptos Display"
    styles["Heading 1"].font.size = Pt(16)
    styles["Heading 2"].font.name = "Aptos Display"
    styles["Heading 2"].font.size = Pt(13)

    title = document.add_paragraph(style="Title")
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title.add_run("Housing Trust Fund Database Update Research Report")

    generated_at = datetime.now().strftime("%B %d, %Y at %I:%M %p")
    jurisdiction = htf_get_report_jurisdiction(results)
    successful_scrapes = sum(1 for row in scraped_results if htf_is_successful_scrape_status(row.get("scrape_status")))
    likely_count = sum(1 for row in results if row.get("staff_review_status") == "Likely relevant")
    needs_review_count = sum(1 for row in results if row.get("staff_review_status") == "Needs review")
    possible_update_count = sum(1 for row in results if row.get("staff_review_status") == "Possible update")

    htf_docx_add_key_value_table(document, [
        ("Jurisdiction searched", jurisdiction),
        ("Report generated", generated_at),
        ("Discovery source", "Web Extraction Tool"),
        ("URLs reviewed", len(scraped_results)),
        ("URLs successfully scraped", successful_scrapes),
        ("Structured findings generated", len(results)),
        ("Staff review status", "Draft / Needs Review"),
    ])

    document.add_heading("Executive Summary", level=1)
    summary = (
        f"This report summarizes potential housing trust fund information identified from public government and public-source web pages for {jurisdiction}. "
        f"The tool reviewed {len(scraped_results)} source URL(s), successfully scraped {successful_scrapes}, and generated {len(results)} structured finding(s) for staff review. "
        f"The current review set includes {likely_count} finding(s) marked likely relevant, {possible_update_count} possible update(s), and {needs_review_count} finding(s) that still need review. "
        "This report is a review aid only. It does not determine whether the NLIHC database should be updated."
    )
    document.add_paragraph(summary)

    document.add_heading("Research Summary Table", level=1)
    if results:
        summary_rows = []
        for idx, result in enumerate(results, start=1):
            summary_rows.append({
                "#": idx,
                "Fund Name": result.get("fund_name", ""),
                "Jurisdiction": result.get("jurisdiction", ""),
                "Status": result.get("fund_status", ""),
                "Confidence": result.get("confidence", ""),
                "Staff Review Status": result.get("staff_review_status", ""),
                "Source": result.get("page_title", "") or result.get("source_url", ""),
            })
        htf_docx_add_simple_table(
            document,
            ["#", "Fund Name", "Jurisdiction", "Status", "Confidence", "Staff Review Status", "Source"],
            summary_rows,
        )
    else:
        document.add_paragraph("No structured findings were available when this report was generated.")

    document.add_heading("Detailed Findings", level=1)
    if not results:
        document.add_paragraph("No detailed findings to display.")
    for idx, result in enumerate(results, start=1):
        heading_text = result.get("fund_name") or f"Finding {idx}"
        document.add_heading(f"Finding {idx}: {htf_docx_clean_text(heading_text)}", level=2)
        source_paragraph = document.add_paragraph()
        source_paragraph.add_run("Source URL: ").bold = True
        htf_docx_add_hyperlink(source_paragraph, result.get("source_url", ""), result.get("source_url", ""))
        document.add_paragraph(f"Page title: {htf_docx_clean_text(result.get('page_title', ''))}")
        document.add_paragraph(f"Source text used: {htf_docx_clean_text(result.get('source_text_used', ''))} ({result.get('source_text_char_count', 0):,} characters sent)")
        document.add_paragraph(f"Confidence: {htf_docx_clean_text(result.get('confidence', ''))}")
        document.add_paragraph(f"Staff review status: {htf_docx_clean_text(result.get('staff_review_status', ''))}")

        htf_docx_add_key_value_table(document, [
            ("Jurisdiction", result.get("jurisdiction", "")),
            ("Fund name", result.get("fund_name", "")),
            ("Fund status", result.get("fund_status", "")),
            ("Administering agency", result.get("administering_agency", "")),
            ("Legal authority", result.get("legal_authority", "")),
            ("Revenue source", result.get("revenue_source", "")),
            ("Eligible uses", result.get("eligible_uses", "")),
            ("Target population", result.get("target_population", "")),
            ("Funding amount", result.get("funding_amount", "")),
            ("Key dates", result.get("key_dates", "")),
            ("Missing fields", result.get("missing_fields", "")),
        ])

        if result.get("evidence_quote"):
            document.add_paragraph("Evidence Quote", style="Heading 2")
            document.add_paragraph(htf_docx_clean_text(result.get("evidence_quote")))
        if result.get("ai_review_notes"):
            document.add_paragraph("AI Review Notes", style="Heading 2")
            document.add_paragraph(htf_docx_clean_text(result.get("ai_review_notes")))
        if result.get("staff_notes"):
            document.add_paragraph("Staff Notes", style="Heading 2")
            document.add_paragraph(htf_docx_clean_text(result.get("staff_notes")))
        if result.get("no_findings_reason"):
            document.add_paragraph("No-Findings Reason", style="Heading 2")
            document.add_paragraph(htf_docx_clean_text(result.get("no_findings_reason")))

    if include_source_review:
        document.add_heading("Source Review Appendix", level=1)
        if scraped_results:
            source_rows = []
            for row in scraped_results:
                source_rows.append({
                    "Source": row.get("page_title", "") or row.get("url", ""),
                    "URL": row.get("url", ""),
                    "Scrape Status": row.get("scrape_status", ""),
                    "Extraction Method": row.get("extraction_method", ""),
                    "Evidence Words": row.get("evidence_word_count", 0),
                    "Attachments Found": row.get("attachments_found", 0),
                })
            htf_docx_add_simple_table(
                document,
                ["Source", "URL", "Scrape Status", "Extraction Method", "Evidence Words", "Attachments Found"],
                source_rows,
            )
        else:
            document.add_paragraph("No scraped source records were available.")

    if include_attachment_summary:
        document.add_heading("Attachment Summary Appendix", level=1)
        if attachment_candidates:
            attachment_rows = []
            scraped_status_map = htf_get_attachment_scrape_status_map()
            for attachment in attachment_candidates:
                attachment_url = attachment.get("attachment_url") or attachment.get("url") or ""
                attachment_rows.append({
                    "Parent Source": attachment.get("parent_title", "") or attachment.get("parent_url", ""),
                    "Attachment": attachment.get("attachment_text", "") or attachment_url,
                    "URL": attachment_url,
                    "Type": attachment.get("file_type", ""),
                    "Relevance Score": attachment.get("attachment_relevance_score", ""),
                    "Scrape Status": scraped_status_map.get(get_htf_url_key(attachment_url), "Not scraped"),
                })
            htf_docx_add_simple_table(
                document,
                ["Parent Source", "Attachment", "URL", "Type", "Relevance Score", "Scrape Status"],
                attachment_rows,
            )
        elif attachment_results:
            attachment_rows = []
            for attachment in attachment_results:
                attachment_rows.append({
                    "Parent Source": attachment.get("parent_title", "") or attachment.get("parent_url", ""),
                    "Attachment": attachment.get("page_title", "") or attachment.get("attachment_url", ""),
                    "URL": attachment.get("attachment_url", "") or attachment.get("url", ""),
                    "Type": attachment.get("content_type", ""),
                    "Relevance Score": "",
                    "Scrape Status": attachment.get("scrape_status", ""),
                })
            htf_docx_add_simple_table(
                document,
                ["Parent Source", "Attachment", "URL", "Type", "Relevance Score", "Scrape Status"],
                attachment_rows,
            )
        else:
            document.add_paragraph("No attachment candidates or attachment scrape results were available.")

    if include_evidence_appendix:
        document.add_heading("Evidence Appendix", level=1)
        scraped_by_url = htf_get_scraped_row_by_url(scraped_results)
        for idx, result in enumerate(results, start=1):
            document.add_heading(f"Finding {idx} Evidence Text Used", level=2)
            document.add_paragraph(f"Fund name: {htf_docx_clean_text(result.get('fund_name', ''))}")
            source_paragraph = document.add_paragraph()
            source_paragraph.add_run("Source URL: ").bold = True
            htf_docx_add_hyperlink(source_paragraph, result.get("source_url", ""), result.get("source_url", ""))
            row = scraped_by_url.get(get_htf_url_key(result.get("source_url")), {})
            evidence_text = htf_get_best_text_for_preview(row) if row else result.get("evidence_quote", "")
            if evidence_text:
                document.add_paragraph(htf_docx_clean_text(evidence_text, max_chars=evidence_chars_per_finding))
            else:
                document.add_paragraph("No evidence text was available for this finding.")

    bio = BytesIO()
    document.save(bio)
    bio.seek(0)
    return bio.getvalue()


def htf_render_word_report_export_controls(results, scraped_results):
    """Render Word report export options and download button."""
    if Document is None:
        st.warning("Word report export requires python-docx. Install it with: pip install python-docx")
        return
    with st.container(border=True):
    
        st.markdown("###### Word Report Export Options")
        st.caption("Create a staff-facing Word report with summary tables, detailed findings, source review, and capped evidence text.")
        col1, col2 = st.columns(2)
        with col1:
            include_source_review = st.checkbox(
                "Include source review appendix",
                value=True,
                key="htf_word_report_include_source_review",
            )
            include_evidence_appendix = st.checkbox(
                "Include evidence appendix",
                value=False,
                key="htf_word_report_include_evidence_appendix",
            )
            include_attachment_summary = st.checkbox(
                "Include attachment summary",
                value=True,
                key="htf_word_report_include_attachment_summary",
            )
        with col2:
            include_only_actionable = st.checkbox(
                "Exclude findings marked Not relevant",
                value=False,
                key="htf_word_report_only_actionable",
            )
            evidence_chars_per_finding = st.selectbox(
                "Evidence appendix length per finding",
                [2000, 5000, 10000],
                index=1,
                key="htf_word_report_evidence_chars",
                disabled=not include_evidence_appendix,
            )
    
        try:
            report_bytes = htf_build_word_report_docx(
                results=results,
                scraped_results=scraped_results,
                include_source_review=include_source_review,
                include_evidence_appendix=include_evidence_appendix,
                include_attachment_summary=include_attachment_summary,
                include_only_actionable=include_only_actionable,
                evidence_chars_per_finding=evidence_chars_per_finding,
            )
            st.download_button(
                "Download Word Research Report",
                data=report_bytes,
                file_name="housing_trust_fund_research_report.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                use_container_width=True,
            )
        except Exception as exc:
            st.error(f"Could not build Word report: {exc}")
    
def render_htf_structured_extraction_section(scraped_results, selected_extraction_urls):
    with st.container(border=True):
        st.markdown("##### Structured HTF Extraction")
        st.caption(
            "Use Ollama to convert scraped evidence into reviewable housing trust fund findings. "
            "This creates a staff review table; it does not update the NLIHC database."
        )
    
        if not scraped_results:
            st.caption("Scrape at least one URL before running structured extraction.")
            return
    
        selected_extraction_urls = selected_extraction_urls or []
        with st.container(border=True):
            source_mode = st.selectbox(
                "Source text for extraction",
                ["Evidence first, fallback to raw text", "Evidence text only", "Raw scraped text only"],
                index=0,
                key="htf_structured_extraction_source_mode",
                help="Evidence text is cleaner. Raw scraped text is broader but can include navigation or boilerplate."
            )
            max_source_chars = st.number_input(
                "Maximum characters sent to Ollama per URL",
                min_value=5000,
                max_value=100000,
                value=60000,
                step=5000,
                key="htf_structured_extraction_max_source_chars",
                help="Keeps local model prompts manageable. Increase this if key evidence is being cut off."
            )
            st.caption(
                "Default uses focused evidence first, then raw scraped text only if evidence is empty. "
                "Use a higher character limit for long code, budget, or report pages."
            )
    
            if selected_extraction_urls:
                st.info(f"{len(selected_extraction_urls)} URL(s) selected for structured HTF extraction.")
            else:
                st.caption("Check 'Extract HTF Details' in the Scraped URL Results table above to enable this step.")
    
            run_structured_extraction = st.button(
                "Extract HTF Details from Selected URLs",
                key="htf_extract_structured_details_from_selected_urls",
                use_container_width=True,
                disabled=not bool(selected_extraction_urls),
            )
    
        if run_structured_extraction:
            with st.spinner("Extracting structured HTF details with Ollama..."):
                new_results, attempted_count = htf_run_structured_extraction_for_selected_urls(
                    scraped_results=scraped_results,
                    selected_urls=selected_extraction_urls,
                    source_mode=source_mode,
                    max_source_chars=max_source_chars,
                )
    
            selected_keys = {get_htf_url_key(url) for url in selected_extraction_urls}
            existing_results = st.session_state.get("htf_structured_extraction_results", []) or []
            kept_existing = [
                result for result in existing_results
                if get_htf_url_key(result.get("source_url")) not in selected_keys
            ]
            st.session_state["htf_structured_extraction_results"] = kept_existing + new_results
            st.success(f"Structured extraction attempted for {attempted_count} selected URL(s).")
            st.rerun()
    
        results = st.session_state.get("htf_structured_extraction_results", []) or []
        if not results:
            st.caption("No structured HTF extraction results yet.")
            return
    
        st.markdown("###### Structured Findings for Staff Review")
        results_df = pd.DataFrame(results)
        visible_columns = [
            "staff_review_status",
            "confidence",
            "source_relevance",
            "fund_name",
            "jurisdiction",
            "fund_status",
            "administering_agency",
            "revenue_source",
            "legal_authority",
            "funding_amount",
            "source_url",
            "staff_notes",
        ]
        visible_columns = [column for column in visible_columns if column in results_df.columns]
        edited_results_df = st.data_editor(
            results_df[visible_columns].copy(),
            key="htf_structured_extraction_results_editor",
            use_container_width=True,
            hide_index=True,
            column_config={
                "staff_review_status": st.column_config.SelectboxColumn(
                    "Staff Review Status",
                    options=["Needs review", "Likely relevant", "Possible update", "Not relevant", "Needs more research"],
                    required=True,
                    width="medium",
                ),
                "confidence": st.column_config.TextColumn("Confidence", disabled=True),
                "source_relevance": st.column_config.TextColumn("Source Relevance", disabled=True),
                "fund_name": st.column_config.TextColumn("Fund Name", disabled=True, width="medium"),
                "jurisdiction": st.column_config.TextColumn("Jurisdiction", disabled=True, width="medium"),
                "fund_status": st.column_config.TextColumn("Fund Status", disabled=True),
                "administering_agency": st.column_config.TextColumn("Administering Agency", disabled=True, width="medium"),
                "revenue_source": st.column_config.TextColumn("Revenue Source", disabled=True, width="large"),
                "legal_authority": st.column_config.TextColumn("Legal Authority", disabled=True, width="large"),
                "funding_amount": st.column_config.TextColumn("Funding Amount", disabled=True),
                "source_url": st.column_config.LinkColumn("Source URL", disabled=True, width="large"),
                "staff_notes": st.column_config.TextColumn("Staff Notes", width="large"),
            },
            row_height=64,
        )
    
        if len(edited_results_df) == len(results):
            for idx, edited_row in edited_results_df.iterrows():
                if idx < len(results):
                    results[idx]["staff_review_status"] = edited_row.get("staff_review_status", results[idx].get("staff_review_status", "Needs review"))
                    results[idx]["staff_notes"] = edited_row.get("staff_notes", results[idx].get("staff_notes", ""))
            st.session_state["htf_structured_extraction_results"] = results
    
        st.download_button(
            "Download Structured HTF Findings as CSV",
            data=htf_get_structured_extraction_csv(st.session_state.get("htf_structured_extraction_results", []) or []),
            file_name="structured_htf_findings.csv",
            mime="text/csv",
            use_container_width=True,
        )
    
        st.markdown("###### Finding Details")
        for idx, result in enumerate(st.session_state.get("htf_structured_extraction_results", []) or [], start=1):
            label = shorten_text(result.get("fund_name") or result.get("source_url") or f"Finding {idx}", 90)
            with st.expander(f"Structured finding: {label}", expanded=False):
                st.markdown(f"**Source URL:** {result.get('source_url', '')}")
                st.markdown(f"**Page title:** {result.get('page_title', '')}")
                st.markdown(f"**Source text used:** {result.get('source_text_used', '')} ({result.get('source_text_char_count', 0):,} characters sent)")
                st.markdown(f"**Staff review status:** {result.get('staff_review_status', '')}")
                st.markdown(f"**Source relevance:** {result.get('source_relevance', '')}")
                st.markdown(f"**Confidence:** {result.get('confidence', '')}")
                st.markdown(f"**Jurisdiction:** {result.get('jurisdiction', '')}")
                st.markdown(f"**Fund name:** {result.get('fund_name', '')}")
                st.markdown(f"**Fund status:** {result.get('fund_status', '')}")
                st.markdown(f"**Administering agency:** {result.get('administering_agency', '')}")
                st.markdown(f"**Legal authority:** {result.get('legal_authority', '')}")
                st.markdown(f"**Revenue source:** {result.get('revenue_source', '')}")
                st.markdown(f"**Eligible uses:** {result.get('eligible_uses', '')}")
                st.markdown(f"**Target population:** {result.get('target_population', '')}")
                st.markdown(f"**Funding amount:** {result.get('funding_amount', '')}")
                st.markdown(f"**Key dates:** {result.get('key_dates', '')}")
                if result.get("evidence_quote"):
                    st.markdown("**Evidence quote**")
                    st.info(result.get("evidence_quote"))
                if result.get("missing_fields"):
                    st.markdown(f"**Missing fields:** {result.get('missing_fields')}")
                if result.get("ai_review_notes"):
                    st.markdown(f"**AI review notes:** {result.get('ai_review_notes')}")
                if result.get("no_findings_reason"):
                    st.markdown(f"**No-findings reason:** {result.get('no_findings_reason')}")
                if result.get("staff_notes"):
                    st.markdown(f"**Staff notes:** {result.get('staff_notes')}")
    
    
def htf_get_attachment_results_for_parent(parent_url):
    parent_key = get_htf_url_key(parent_url)
    return [
        row for row in (st.session_state.get("htf_scraped_attachment_results", []) or [])
        if get_htf_url_key(row.get("parent_url")) == parent_key
    ]


def htf_get_attachment_scrape_status_map():
    status_map = {}
    for row in st.session_state.get("htf_scraped_attachment_results", []) or []:
        key = get_htf_url_key(row.get("attachment_url") or row.get("url"))
        if key:
            status_map[key] = row.get("scrape_status", "Scraped")
    return status_map


def htf_run_review_cart_scrape(review_cart, include_attachment_discovery=True):
    scraped_results = []
    all_attachments = []
    for row in review_cart:
        scraped_result, attachments = htf_scrape_single_url(row, include_attachment_discovery=include_attachment_discovery)
        scraped_results.append(scraped_result)
        all_attachments.extend(attachments)
    return scraped_results, all_attachments


def render_htf_review_cart_scraping_section():
    review_cart = st.session_state.get("htf_gov_url_review_cart", []) or []
    with st.container(border=True):
        st.markdown("#### Scrape Review Cart URLs")
        st.caption(
            "Scraping the URLs in the review cart retrieves text from the page itself. "
            "If a page links to PDFs, reports, budgets, ordinances, or other attachments, those files will be listed separately and will not be scraped unless you choose to scrape them in the next stage."
        )
    
        if not review_cart:
            st.caption("Move URLs into the review cart before scraping.")
            return
    
        with st.container(border=True):
            include_attachment_discovery = st.checkbox(
                "Discover linked attachments while scraping pages",
                value=True,
                key="htf_scrape_discover_attachments",
                help="Find linked PDFs, Word files, Excel files, and highly relevant document links. Attachments will be listed but not scraped in this step."
            )
            preview_chars = st.number_input(
                "Text preview length",
                min_value=500,
                value=20000,
                step=500,
                key="htf_scrape_preview_chars",
                help="Controls how many characters are shown in each scraped content preview. Full extracted text stays in session state for later extraction."
            )
    
            if st.button("Scrape URLs in Review Cart", key="htf_scrape_review_cart_urls", use_container_width=True):
                with st.spinner("Scraping URLs in the review cart with the standard scraper..."):
                    scraped_results, attachment_candidates = htf_run_review_cart_scrape(
                        review_cart,
                        include_attachment_discovery=include_attachment_discovery,
                    )
                st.session_state["htf_scraped_url_results"] = scraped_results
                st.session_state["htf_attachment_candidates"] = attachment_candidates
                st.session_state["htf_selected_attachment_candidates"] = []
                st.session_state["htf_scraped_attachment_results"] = []
    
    scraped_results = st.session_state.get("htf_scraped_url_results", []) or []
    attachment_candidates = st.session_state.get("htf_attachment_candidates", []) or []
    scraped_attachment_results = st.session_state.get("htf_scraped_attachment_results", []) or []

    if not scraped_results:
        st.caption("No URL scrape results yet.")
        return

    with st.container(border=True):
        st.markdown("#### Scraped URL Results")
        successful_count = sum(1 for row in scraped_results if str(row.get("scrape_status", "")).lower().startswith(("success", "pdf scraped")))
        failed_count = sum(1 for row in scraped_results if str(row.get("scrape_status", "")).lower().startswith("failed"))
        attachments_found_count = len(attachment_candidates)
        attachments_scraped_count = len(scraped_attachment_results)
        evidence_sections_count = sum(int(row.get("evidence_sections_count", 0) or 0) for row in scraped_results)
        long_pages_truncated_count = sum(1 for row in scraped_results if row.get("evidence_truncated"))
    
        summary_col1, summary_col2, summary_col3, summary_col4, summary_col5, summary_col6 = st.columns(6)
        with summary_col1:
            st.metric("URLs scraped successfully", successful_count)
        with summary_col2:
            st.metric("URLs failed", failed_count)
        with summary_col3:
            st.metric("Attachments found", attachments_found_count)
        with summary_col4:
            st.metric("Attachments scraped", attachments_scraped_count)
        with summary_col5:
            st.metric("Evidence sections extracted", evidence_sections_count)
        with summary_col6:
            st.metric("Long pages truncated", long_pages_truncated_count)
    
        if attachments_found_count:
            st.info(
                f"{attachments_found_count} attachment candidate(s) were found on the scraped pages. "
                "These attachments were not scraped yet unless they appear in the scraped attachment results under their parent page below."
            )
    
        st.markdown("##### Scraped URL Results Table")
        tavily_extract_selection_map = st.session_state.setdefault("htf_tavily_extract_selection_map", {})
        scrape_summary_rows = []
        for row in scraped_results:
            row_url = row.get("url", "")
            row_key = get_htf_url_key(row_url)
            selected_value = tavily_extract_selection_map.get(row_key)
            if selected_value is None:
                selected_value = htf_should_default_tavily_extract(row)
            htf_extraction_selection_map = st.session_state.setdefault("htf_structured_extraction_selection_map", {})
            extraction_selected_value = htf_extraction_selection_map.get(row_key)
            if extraction_selected_value is None:
                extraction_selected_value = htf_should_default_structured_extraction(row)
            scrape_summary_rows.append({
                "Try Tavily Extract": bool(selected_value),
                "Extract HTF Details": bool(extraction_selected_value),
                "Page Title": row.get("page_title", ""),
                "URL": row.get("url", ""),
                "Scrape Status": row.get("scrape_status", ""),
                "Word Count": row.get("word_count", 0),
                "Evidence Word Count": row.get("evidence_word_count", 0),
                "Extraction Method": row.get("extraction_method", ""),
                "Evidence Mode": row.get("evidence_mode", ""),
                "Evidence Sections": row.get("evidence_sections_count", 0),
                "Context Completeness": row.get("context_completeness", ""),
                "Attachments Found": row.get("attachments_found", 0),
                "Attachment Status": row.get("attachment_status", ""),
                "Error Note": row.get("error_note", ""),
            })
        scrape_summary_df = pd.DataFrame(scrape_summary_rows)
        edited_scrape_summary_df = st.data_editor(
            scrape_summary_df,
            key="htf_scraped_url_results_editor",
            use_container_width=True,
            hide_index=True,
            column_config={
                "Try Tavily Extract": st.column_config.CheckboxColumn(
                    "Try Tavily Extract",
                    help="Select failed, blocked, unsupported, or low-text URLs that should be retried with Tavily Extract.",
                    default=False,
                    width="small",
                ),
                "Extract HTF Details": st.column_config.CheckboxColumn(
                    "Extract HTF Details",
                    help="Select scraped URLs that should be sent to Ollama for structured housing trust fund extraction.",
                    default=False,
                    width="small",
                ),
                "URL": st.column_config.LinkColumn("URL", disabled=True),
                "Page Title": st.column_config.TextColumn("Page Title", disabled=True, width="medium"),
                "Scrape Status": st.column_config.TextColumn("Scrape Status", disabled=True),
                "Word Count": st.column_config.NumberColumn("Word Count", disabled=True),
                "Evidence Word Count": st.column_config.NumberColumn("Evidence Word Count", disabled=True),
                "Extraction Method": st.column_config.TextColumn("Extraction Method", disabled=True, width="medium"),
                "Evidence Mode": st.column_config.TextColumn("Evidence Mode", disabled=True),
                "Evidence Sections": st.column_config.NumberColumn("Evidence Sections", disabled=True),
                "Context Completeness": st.column_config.TextColumn("Context Completeness", disabled=True),
                "Attachments Found": st.column_config.NumberColumn("Attachments Found", disabled=True),
                "Attachment Status": st.column_config.TextColumn("Attachment Status", disabled=True),
                "Error Note": st.column_config.TextColumn("Error Note", disabled=True, width="large"),
            },
            row_height=52,
        )
    
        selected_tavily_extract_urls = []
        if not edited_scrape_summary_df.empty and "Try Tavily Extract" in edited_scrape_summary_df.columns:
            updated_tavily_extract_selection_map = {}
            for _, edited_row in edited_scrape_summary_df.iterrows():
                edited_url = edited_row.get("URL", "")
                edited_key = get_htf_url_key(edited_url)
                if edited_key:
                    updated_tavily_extract_selection_map[edited_key] = bool(edited_row.get("Try Tavily Extract", False))
            st.session_state["htf_tavily_extract_selection_map"] = updated_tavily_extract_selection_map
    
            selected_tavily_extract_urls = edited_scrape_summary_df.loc[
                edited_scrape_summary_df["Try Tavily Extract"] == True, "URL"
            ].tolist()
    
        selected_structured_extraction_urls = []
        if not edited_scrape_summary_df.empty and "Extract HTF Details" in edited_scrape_summary_df.columns:
            updated_structured_extraction_selection_map = {}
            for _, edited_row in edited_scrape_summary_df.iterrows():
                edited_url = edited_row.get("URL", "")
                edited_key = get_htf_url_key(edited_url)
                if edited_key:
                    updated_structured_extraction_selection_map[edited_key] = bool(edited_row.get("Extract HTF Details", False))
            st.session_state["htf_structured_extraction_selection_map"] = updated_structured_extraction_selection_map
            selected_structured_extraction_urls = edited_scrape_summary_df.loc[
                edited_scrape_summary_df["Extract HTF Details"] == True, "URL"
            ].tolist()
    
        if selected_tavily_extract_urls:
            st.caption(
                f"{len(selected_tavily_extract_urls)} URL(s) selected for Tavily Extract fallback. "
                "This uses Tavily Extract only for the rows you select. Results are cached for 7 days when the same URL is retried."
            )
    
        tavily_extract_depth = st.selectbox(
            "Extract depth",
            ["basic", "advanced"],
            index=1,
            key="htf_tavily_extract_depth",
            help="Basic is lighter. Advanced is better for blocked, complex, or low-text pages but may use more Tavily credits.",
        )
        st.caption("Basic is lighter; advanced is better for blocked, complex, or low-text pages and may use more Tavily credits.")
        run_tavily_extract = st.button(
            "Run Tavily Extract for Selected URLs",
            key="htf_run_tavily_extract_for_selected_scraped_urls",
            use_container_width=True,
            disabled=not bool(selected_tavily_extract_urls),
        )
    
        if run_tavily_extract:
            with st.spinner("Running Tavily Extract for selected URLs..."):
                updated_results, attempted_count = htf_run_tavily_extract_for_selected_scraped_urls(
                    scraped_results,
                    selected_tavily_extract_urls,
                    extract_depth=tavily_extract_depth,
                )
            st.session_state["htf_scraped_url_results"] = updated_results
            st.success(f"Tavily Extract attempted for {attempted_count} selected URL(s).")
            st.rerun()
    
        st.markdown("##### Attachment Candidates")
        st.caption(
            "These files or highly relevant links were found on scraped pages. They are not scraped automatically. "
            "Select the attachments that should be scraped, then run the attachment scraper."
        )
    
        if not attachment_candidates:
            st.caption("No attachment candidates found.")
        else:
            attachment_status_map = htf_get_attachment_scrape_status_map()
            attachment_selection_map = st.session_state.setdefault("htf_attachment_selection_map", {})
            attachment_display_rows = []
            for attachment in attachment_candidates:
                row = dict(attachment)
                attachment_key = get_htf_url_key(row.get("attachment_url"))
                if attachment_key in attachment_selection_map:
                    row["select"] = bool(attachment_selection_map.get(attachment_key))
                else:
                    row["select"] = bool(row.get("select", False))
                if attachment_key in attachment_status_map:
                    row["scrape_status"] = attachment_status_map[attachment_key]
                attachment_display_rows.append(row)
    
            attachment_df = pd.DataFrame(attachment_display_rows)
            visible_attachment_columns = [
                "select",
                "parent_page_title",
                "attachment_title",
                "attachment_url",
                "file_type",
                "attachment_relevance",
                "why_it_may_matter",
                "scrape_status",
            ]
            visible_attachment_columns = [col for col in visible_attachment_columns if col in attachment_df.columns]
            attachment_display_df = attachment_df[visible_attachment_columns].copy()
    
            edited_attachment_df = st.data_editor(
                attachment_display_df,
                key="htf_attachment_candidate_editor",
                use_container_width=True,
                hide_index=True,
                column_config={
                    "select": st.column_config.CheckboxColumn("Select", help="Select this attachment to scrape.", default=False, width="small"),
                    "parent_page_title": st.column_config.TextColumn("Parent Page Title", disabled=True, width="medium"),
                    "attachment_title": st.column_config.TextColumn("Attachment Title", disabled=True, width="large"),
                    "attachment_url": st.column_config.LinkColumn("Attachment URL", disabled=True, width="large"),
                    "file_type": st.column_config.TextColumn("File Type", disabled=True),
                    "attachment_relevance": st.column_config.TextColumn("Attachment Relevance", disabled=True),
                    "why_it_may_matter": st.column_config.TextColumn("Why it may matter", disabled=True, width="large"),
                    "scrape_status": st.column_config.TextColumn("Attachment Status", disabled=True),
                },
                row_height=72,
            )
    
            updated_attachment_selection_map = {}
            if not edited_attachment_df.empty and "select" in edited_attachment_df.columns:
                for _, edited_row in edited_attachment_df.iterrows():
                    edited_attachment_url = edited_row.get("attachment_url", "")
                    edited_attachment_key = get_htf_url_key(edited_attachment_url)
                    if edited_attachment_key:
                        updated_attachment_selection_map[edited_attachment_key] = bool(edited_row.get("select", False))
                st.session_state["htf_attachment_selection_map"] = updated_attachment_selection_map
    
            selected_attachment_urls = set(edited_attachment_df.loc[edited_attachment_df["select"] == True, "attachment_url"].tolist())
            selected_attachments = [
                attachment for attachment in attachment_candidates
                if attachment.get("attachment_url") in selected_attachment_urls
            ]
            st.session_state["htf_selected_attachment_candidates"] = selected_attachments
            st.metric("Selected attachments for scraping", len(selected_attachments))
    
            if st.button(
                "Scrape Selected Attachments",
                key="htf_scrape_selected_attachments",
                use_container_width=True,
                disabled=not bool(selected_attachments),
            ):
                with st.spinner("Scraping selected attachments..."):
                    new_attachment_results = htf_run_attachment_scrape(selected_attachments)
    
                existing_results = st.session_state.get("htf_scraped_attachment_results", []) or []
                existing_by_key = {get_htf_url_key(row.get("attachment_url") or row.get("url")): row for row in existing_results}
                for result in new_attachment_results:
                    result_key = get_htf_url_key(result.get("attachment_url") or result.get("url"))
                    if result_key:
                        existing_by_key[result_key] = result
                st.session_state["htf_scraped_attachment_results"] = list(existing_by_key.values())
                st.success(f"Scraped {len(new_attachment_results)} selected attachment(s).")
                st.rerun()
    
        st.markdown("##### Scraped Content Preview")
        st.caption(
            "The evidence preview shows the text the app will use in the next extraction stage. "
            "For long or noisy pages, the app may show focused evidence sections while retaining the full raw text in session state."
        )
        for idx, row in enumerate(scraped_results, start=1):
            label_title = shorten_text(row.get("page_title") or row.get("url") or f"Scraped URL {idx}", 90)
            with st.expander(f"Scraped content preview: {label_title}", expanded=False):
                st.markdown(f"**URL:** {row.get('url', '')}")
                st.markdown(f"**Scrape status:** {row.get('scrape_status', '')}")
                st.markdown(f"**Extraction method:** {row.get('extraction_method', 'Standard extraction')}")
                st.markdown(f"**Evidence mode:** {row.get('evidence_mode', 'N/A')}")
                st.markdown(f"**Context completeness:** {row.get('context_completeness', 'N/A')}")
                st.markdown(f"**Raw word count:** {row.get('word_count', 0)}")
                st.markdown(f"**Evidence word count:** {row.get('evidence_word_count', 0)}")
                if row.get("source_target"):
                    st.markdown(f"**Source target:** {row.get('source_target')}")
                if row.get("source_type_guess"):
                    st.markdown(f"**Source type guess:** {row.get('source_type_guess')}")
                if row.get("evidence_note"):
                    st.info(row.get("evidence_note"))
                if row.get("attachments_found", 0):
                    st.warning("Attachments were found on this page, but they were not included in the evidence text unless you selected and scraped them below.")
                if row.get("error_note"):
                    st.error(row.get("error_note"))
    
                sections = row.get("evidence_sections", []) or []
                if sections:
                    st.markdown("**Evidence sections**")
                    sections_df = pd.DataFrame(sections[:HTF_EVIDENCE_MAX_DISPLAY_SECTIONS])
                    st.dataframe(
                        sections_df,
                        use_container_width=True,
                        hide_index=True,
                        column_config={
                            "section_number": st.column_config.NumberColumn("Section"),
                            "trigger_terms": st.column_config.TextColumn("Trigger Terms"),
                            "section_length": st.column_config.NumberColumn("Section Length"),
                            "why_included": st.column_config.TextColumn("Why Included"),
                        },
                    )
    
                preview_text = htf_get_best_text_for_preview(row)[:int(preview_chars)]
                st.text_area(
                    "Evidence text used for review",
                    value=preview_text if preview_text else "No evidence text available.",
                    height=260,
                    key=htf_make_preview_widget_key("htf_scraped_text_preview", idx, preview_text),
                    disabled=True,
                )
    
                with st.expander("View raw scraped text preview", expanded=False):
                    raw_preview = htf_get_best_raw_text_for_preview(row)[:int(preview_chars)]
                    st.text_area(
                        "Raw scraped text preview",
                        value=raw_preview if raw_preview else "No raw scraped text available.",
                        height=220,
                        key=htf_make_preview_widget_key("htf_raw_text_preview", idx, raw_preview),
                        disabled=True,
                    )
    
                parent_attachment_results = htf_get_attachment_results_for_parent(row.get("url"))
                if parent_attachment_results:
                    st.markdown("**Scraped attachments from this page**")
                    for attachment_idx, attachment_row in enumerate(parent_attachment_results, start=1):
                        attachment_label = shorten_text(
                            attachment_row.get("attachment_title") or attachment_row.get("page_title") or attachment_row.get("attachment_url") or f"Attachment {attachment_idx}",
                            90,
                        )
                        with st.expander(f"Attachment content preview: {attachment_label}", expanded=False):
                            st.markdown(f"**Attachment URL:** {attachment_row.get('attachment_url') or attachment_row.get('url', '')}")
                            st.markdown(f"**File type:** {attachment_row.get('file_type', '')}")
                            st.markdown(f"**Scrape status:** {attachment_row.get('scrape_status', '')}")
                            st.markdown(f"**Evidence mode:** {attachment_row.get('evidence_mode', 'N/A')}")
                            st.markdown(f"**Context completeness:** {attachment_row.get('context_completeness', 'N/A')}")
                            st.markdown(f"**Raw word count:** {attachment_row.get('word_count', 0)}")
                            st.markdown(f"**Evidence word count:** {attachment_row.get('evidence_word_count', 0)}")
                            if attachment_row.get("why_it_may_matter"):
                                st.caption(attachment_row.get("why_it_may_matter"))
                            if attachment_row.get("error_note"):
                                st.error(attachment_row.get("error_note"))
    
                            attachment_preview_text = htf_get_best_text_for_preview(attachment_row)[:int(preview_chars)]
                            st.text_area(
                                "Attachment evidence text used for review",
                                value=attachment_preview_text if attachment_preview_text else "No attachment evidence text available.",
                                height=220,
                                key=htf_make_preview_widget_key("htf_attachment_text_preview", f"{idx}_{attachment_idx}", attachment_preview_text),
                                disabled=True,
                            )
    
    render_htf_structured_extraction_section(scraped_results, selected_structured_extraction_urls)

    if st.session_state.get("htf_structured_extraction_results", []) or []:
        htf_render_word_report_export_controls(
            st.session_state.get("htf_structured_extraction_results", []) or [],
            scraped_results,
        )

def render_htf_url_review_cart():
    review_cart = st.session_state.get("htf_gov_url_review_cart", []) or []
    with st.container(border=True):
        st.markdown("#### URLs for Review Cart")
        if not review_cart:
            st.caption("No URLs have been moved to the review cart yet.")
            return
    
        st.caption("URLs selected from Candidate URLs appear here. Uncheck a row to move it back to the Candidate URLs table.")
    
        cart_df = pd.DataFrame(review_cart)
        visible_columns = [column for column in get_htf_candidate_url_visible_columns() if column in cart_df.columns]
        cart_display_df = cart_df[visible_columns].copy()
        cart_display_df["select"] = True
    
        edited_cart_df = st.data_editor(
            cart_display_df,
            key="htf_gov_url_review_cart_editor",
            use_container_width=True,
            hide_index=True,
            column_config=get_htf_candidate_url_column_config(
                select_label="Keep",
                select_help="Keep this URL in the review cart. Uncheck to move it back to Candidate URLs.",
            ),
        )
    
        urls_to_return = edited_cart_df.loc[edited_cart_df["select"] == False, "url"].tolist()
        if urls_to_return:
            moved_count = move_urls_from_review_cart_back_to_candidates(urls_to_return)
            if moved_count:
                st.rerun()
    
        st.metric("URLs in review cart", len(st.session_state.get("htf_gov_url_review_cart", []) or []))
    
    
def render_htf_tavily_candidate_url_discovery(selected_queries, jurisdiction_name="", jurisdiction_type=""):
    with st.container(border=True):
        st.markdown("#### Candidate URL Discovery")
        st.caption(
            "Search the selected candidate queries with Tavily and return URLs for staff review. "
            "Ollama classification of these URLs can be added after this step."
        )
    
        if not selected_queries:
            st.info("Select at least one candidate search query before running Tavily URL discovery.")
            return
    
        with st.container(border=True):
            max_results_per_query = st.number_input(
                "Tavily results per selected query",
                min_value=1,
                value=3,
                step=1,
                key="htf_tavily_max_results_per_query",
                help=(
                    "Controls how many URLs Tavily should return for each selected query. "
                    "There is no app-level maximum, but Tavily may enforce its own provider-side limit."
                )
            )
    
            official_source_filter_mode = st.selectbox(
                "Official source filtering",
                [
                    "Show all results",
                    "Prefer likely official sources",
                    "Show likely official sources only",
                    "Show .gov only",
                ],
                index=1,
                key="htf_tavily_official_source_filter_mode",
                help=(
                    "Use this to control how strongly the app prioritizes official sources. "
                    "'.gov only' is strict. 'Likely official sources' keeps public-agency, municipal code, "
                    "agenda, and document portal results that may not use a .gov domain."
                ),
            )
            if official_source_filter_mode == "Prefer likely official sources":
                st.caption(
                    "Likely official sources will be ranked higher, but non-official matches will still be shown for review."
                )
            elif official_source_filter_mode == "Show likely official sources only":
                st.caption(
                    "Only results that look like government, public-agency, municipal code, agenda, or official document sources will be shown."
                )
            elif official_source_filter_mode == "Show .gov only":
                st.caption("Only URLs with .gov in the domain will be shown.")
    
            hide_weak_results = st.checkbox(
                "Hide weak or housing-adjacent results",
                value=False,
                key="htf_tavily_hide_weak_results",
                help="When checked, weak results are hidden. Leave unchecked while testing so the app does not silently hide all Tavily results."
            )
    
            hide_nonmatching_jurisdiction = st.checkbox(
                "Hide results that do not clearly match the selected jurisdiction",
                value=True,
                key="htf_tavily_hide_nonmatching_jurisdiction",
                help="When checked, results must show a medium or strong match to the confirmed jurisdiction in the title, URL, or snippet."
            )
    
            if jurisdiction_name:
                st.caption(f"Jurisdiction filter: results are scored against **{jurisdiction_name}**.")
    
            with st.expander("Tavily cache settings", expanded=False):
                use_tavily_cache = st.checkbox(
                    "Use cached Tavily search results",
                    value=True,
                    key="htf_use_tavily_cache",
                    help="When checked, repeated searches for the same query, requested result count, and search depth reuse cached results for 7 days instead of spending another Tavily API call."
                )
                if st.button("Clear Tavily search cache", key="htf_clear_tavily_cache"):
                    cached_tavily_search_request.clear()
                    st.session_state["htf_tavily_seen_cache_keys"] = set()
                    st.session_state["htf_gov_tavily_cache_stats"] = {
                        "tavily_api_calls_made": 0,
                        "cached_queries_reused": 0,
                        "estimated_tavily_calls_saved": 0,
                    }
                    st.success("Tavily search cache cleared.")
            if "use_tavily_cache" not in locals():
                use_tavily_cache = True
    
            estimated_calls = len(selected_queries)
            st.metric("Estimated Tavily API calls if none are cached", estimated_calls)
            if estimated_calls > 10:
                st.warning(
                    "More than 10 queries are selected. To conserve your monthly Tavily limit, "
                    "consider selecting only the strongest source-target searches before running Tavily."
                )
    
            if st.button("Search Selected Queries with Tavily", key="htf_search_selected_queries_tavily", use_container_width=True):
                if estimated_calls > 10:
                    st.error("Reduce selected queries to 10 or fewer before running Tavily search.")
                else:
                    with st.spinner("Searching selected precision queries with Tavily..."):
                        candidate_urls, tavily_errors, cache_stats = search_tavily_for_htf_candidate_urls(
                            selected_queries=selected_queries,
                            max_results_per_query=max_results_per_query,
                            hide_weak_results=hide_weak_results,
                            jurisdiction_name=jurisdiction_name,
                            jurisdiction_type=jurisdiction_type,
                            hide_nonmatching_jurisdiction=hide_nonmatching_jurisdiction,
                            use_tavily_cache=use_tavily_cache,
                            official_source_filter_mode=official_source_filter_mode,
                        )
                    st.session_state["htf_gov_candidate_urls"] = candidate_urls
                    st.session_state["htf_gov_url_review_cart"] = []
                    st.session_state["htf_scraped_url_results"] = []
                    st.session_state["htf_attachment_candidates"] = []
                    st.session_state["htf_selected_attachment_candidates"] = []
                    st.session_state["htf_scraped_attachment_results"] = []
                    st.session_state["htf_gov_tavily_errors"] = tavily_errors
                    st.session_state["htf_gov_tavily_cache_stats"] = cache_stats
    
        tavily_errors = st.session_state.get("htf_gov_tavily_errors", [])
        if tavily_errors:
            with st.expander("Tavily search warnings", expanded=False):
                for error in tavily_errors:
                    st.warning(error)
    
        cache_stats = st.session_state.get("htf_gov_tavily_cache_stats", {}) or {}
        if cache_stats:
            stat_col1, stat_col2, stat_col3 = st.columns(3)
            with stat_col1:
                st.metric("Tavily API calls made", cache_stats.get("tavily_api_calls_made", 0))
            with stat_col2:
                st.metric("Cached queries reused", cache_stats.get("cached_queries_reused", 0))
            with stat_col3:
                st.metric("Estimated Tavily calls saved", cache_stats.get("estimated_tavily_calls_saved", 0))
    
    candidate_urls = st.session_state.get("htf_gov_candidate_urls", []) or []
    review_cart = st.session_state.get("htf_gov_url_review_cart", []) or []
    if not candidate_urls and not review_cart:
        st.caption("No candidate URLs returned yet.")
        return

    with st.container(border=True):
        st.markdown("#### Candidate URLs")
        st.caption("Select the URLs that should move forward to the future scrape-and-extract workflow.")
        st.caption("Overall Result Score uses a weighted formula: 50% HTF quality, 30% jurisdiction match, and 20% official source match.")
    
        review_cart = st.session_state.get("htf_gov_url_review_cart", []) or []
        cart_url_keys = {get_htf_url_key(row.get("url")) for row in review_cart}
        available_candidate_urls = []
        for row in candidate_urls:
            row_key = get_htf_url_key(row.get("url"))
            if row_key not in cart_url_keys:
                candidate_row = dict(row)
                candidate_row["select"] = False
                available_candidate_urls.append(candidate_row)
    
        if available_candidate_urls:
            url_df = pd.DataFrame(available_candidate_urls)
            visible_url_columns = [column for column in get_htf_candidate_url_visible_columns() if column in url_df.columns]
            url_display_df = url_df[visible_url_columns].copy()
            url_display_df["select"] = False
    
            edited_url_df = st.data_editor(
                url_display_df,
                key="htf_gov_candidate_url_editor",
                use_container_width=True,
                hide_index=True,
                column_config=get_htf_candidate_url_column_config(),
            )
    
            selected_urls_to_move = edited_url_df.loc[edited_url_df["select"] == True, "url"].tolist()
            if selected_urls_to_move:
                moved_count = move_urls_to_review_cart(selected_urls_to_move)
                if moved_count:
                    st.rerun()
        else:
            st.info("All candidate URLs are currently in the review cart.")
    
        summary_col1, summary_col2 = st.columns(2)
        with summary_col1:
            st.metric("Candidate URLs available", len(available_candidate_urls))
        with summary_col2:
            st.metric("URLs in review cart", len(review_cart))
    
        export_df = pd.DataFrame(available_candidate_urls)
        if not export_df.empty:
            visible_export_columns = [column for column in get_htf_candidate_url_visible_columns() if column in export_df.columns]
            export_df = export_df[visible_export_columns].copy()
        csv_data = export_df.to_csv(index=False).encode("utf-8")
        st.download_button(
            "Download Candidate URLs as CSV",
            data=csv_data,
            file_name="housing_trust_fund_candidate_urls.csv",
            mime="text/csv",
            key="download_htf_candidate_urls",
            use_container_width=True,
        )
    
    render_htf_url_review_cart()
    render_htf_review_cart_scraping_section()


def render_htf_government_websites_layer():
    with st.container(border=True):
        st.markdown("#### Jurisdiction to Search")

        jurisdiction_name = st.text_input(
            "Enter one state, city, town, county, or local jurisdiction",
            key="htf_gov_jurisdiction_name",
            placeholder="Example: Philadelphia, PA or Westchester County, NY",
            help="Use one jurisdiction at a time for this first version."
        )

        jurisdiction_type = st.selectbox(
            "Jurisdiction type",
            HTF_JURISDICTION_TYPE_OPTIONS,
            key="htf_gov_jurisdiction_type",
            index=0,
            help="This will help classify search queries and later candidate URLs."
        )

        resolved_jurisdiction_name, resolved_jurisdiction_type, jurisdiction_suggestions = render_htf_jurisdiction_clarifier(jurisdiction_name)

    with st.container(border=True):
        st.markdown("#### Source Targets")
        st.caption(
            "Select the source types the app should search for candidate Housing Trust Fund URLs. "
            "Each selected source target will generate one Tavily search query."
        )

        st.markdown(
            """
            <style>
            div[data-testid="stDataFrame"] [role="columnheader"],
            div[data-testid="stDataFrame"] [role="columnheader"] * {
                text-align: center !important;
                justify-content: center !important;
            }
            </style>
            """,
            unsafe_allow_html=True,
        )

        source_target_rows = []
        for row in HTF_SOURCE_TARGET_DISPLAY_ROWS:
            source_target = row["source_target"]
            checkbox_key = f"htf_source_target_select_{source_target.lower().replace(' ', '_').replace('/', '_')}"
            if checkbox_key not in st.session_state:
                st.session_state[checkbox_key] = bool(row.get("select", True))

            source_target_rows.append({
                "Select": st.session_state.get(checkbox_key, bool(row.get("select", True))),
                "Priority": row["priority"],
                "Source Target": source_target,
                "What this search may find": row["what_this_search_may_find"],
            })

        source_target_df = pd.DataFrame(source_target_rows)

        source_target_widths = get_source_target_table_widths(HTF_SOURCE_TARGET_DISPLAY_ROWS)
        source_target_table_width = sum(source_target_widths.values()) + 40

        edited_source_target_df = st.data_editor(
            source_target_df,
            key="htf_source_target_editor",
            use_container_width=False,
            width=source_target_table_width,
            hide_index=True,
            row_height=38,
            column_config={
                "Select": st.column_config.CheckboxColumn(
                    "Select",
                    help="Choose this source target for candidate URL discovery.",
                    default=True,
                    width=source_target_widths["Select"],
                ),
                "Priority": st.column_config.NumberColumn(
                    "Priority",
                    help="Recommended search priority based on expected usefulness.",
                    disabled=True,
                    width=source_target_widths["Priority"],
                ),
                "Source Target": st.column_config.TextColumn(
                    "Source Target",
                    disabled=True,
                    width=source_target_widths["Source Target"],
                ),
                "What this search may find": st.column_config.TextColumn(
                    "What this search may find",
                    disabled=True,
                    width=source_target_widths["What this search may find"],
                ),
            },
            disabled=["Priority", "Source Target", "What this search may find"],
        )

        source_targets = []
        for _, edited_row in edited_source_target_df.iterrows():
            source_target = str(edited_row.get("Source Target", "")).strip()
            checkbox_key = f"htf_source_target_select_{source_target.lower().replace(' ', '_').replace('/', '_')}"
            is_selected = bool(edited_row.get("Select", False))
            st.session_state[checkbox_key] = is_selected
            if is_selected:
                source_targets.append(source_target)

        st.info(
            "The search is not limited to .gov domains. Each selected source target produces one combined HTF-specific Tavily query. "
            "The app uses concise HTF-specific queries, then scores returned URLs so generic housing results such as Section 8, voucher, waitlist, portal, login, and application pages are marked weak rather than silently treated as strong candidates."
        )

    generate_queries = st.button(
        "Generate Candidate Search Queries",
        key="htf_generate_gov_queries",
        use_container_width=True,
    )

    if generate_queries:
        query_jurisdiction_name = (resolved_jurisdiction_name or "").strip()
        if not query_jurisdiction_name:
            st.warning("Clarify the jurisdiction with Ollama or use the manual override before generating candidate search queries.")
        elif not source_targets:
            st.warning("Select at least one source target.")
        else:
            st.session_state["htf_gov_query_candidates"] = build_htf_government_website_queries(
                jurisdiction_name=query_jurisdiction_name,
                jurisdiction_type=(resolved_jurisdiction_type or jurisdiction_type),
                source_targets=source_targets,
            )
            st.session_state["htf_gov_selected_queries"] = [
                row["candidate_search_query"]
                for row in st.session_state["htf_gov_query_candidates"]
            ]

    query_candidates = st.session_state.get("htf_gov_query_candidates", [])

    if query_candidates:
        with st.container(border=True):
            st.markdown("#### Candidate Search Queries")
            st.caption(
                "Each source target now generates one combined precision query to conserve Tavily calls. "
                "Select the source-target searches that should be used to pull candidate URLs."
            )
    
            query_df = pd.DataFrame(query_candidates)
    
            visible_query_columns = [
                "select",
                "source_target",
                "candidate_search_query",
                "included_search_terms",
                "search_purpose",
                "expected_result_type",
            ]
            query_display_df = query_df[visible_query_columns].copy()
    
            edited_df = st.data_editor(
                query_display_df,
                key="htf_gov_query_editor",
                use_container_width=True,
                hide_index=True,
                column_config={
                    "select": st.column_config.CheckboxColumn(
                        "Select",
                        help="Include this query in the later candidate URL discovery step.",
                        default=True,
                        width="small",
                    ),
                    "source_target": st.column_config.TextColumn("Source Target", disabled=True, width="medium"),
                    "candidate_search_query": st.column_config.TextColumn(
                        "Combined Candidate Search Query",
                        width="large",
                        disabled=True,
                        help="The exact Tavily query that will be used for this source target.",
                    ),
                    "included_search_terms": st.column_config.TextColumn(
                        "Included Search Terms",
                        width="large",
                        disabled=True,
                        help="The main HTF terms and source-specific terms included in the query.",
                    ),
                    "search_purpose": st.column_config.TextColumn("Search Purpose", width="large", disabled=True),
                    "expected_result_type": st.column_config.TextColumn("Expected Result Type", width="large", disabled=True),
                },
                row_height=72,
            )
    
    
            selected_queries = edited_df.loc[
                edited_df["select"] == True, "candidate_search_query"
            ].tolist()
            st.session_state["htf_gov_selected_queries"] = selected_queries
    
            summary_col1, summary_col2, summary_col3 = st.columns(3)
            with summary_col1:
                st.metric("Generated combined queries", len(query_candidates))
            with summary_col2:
                st.metric("Selected Tavily calls", len(selected_queries))
            with summary_col3:
                st.metric("Source targets", len(source_targets))
    
            with st.expander("View selected queries for next workflow step", expanded=False):
                if selected_queries:
                    for query in selected_queries:
                        st.code(query)
                else:
                    st.warning("No queries selected.")
    
            csv_data = edited_df.to_csv(index=False).encode("utf-8")
            st.download_button(
                "Download Query List as CSV",
                data=csv_data,
                file_name="housing_trust_fund_government_website_queries.csv",
                mime="text/csv",
                key="download_htf_gov_queries",
                use_container_width=True,
            )
    
        render_htf_tavily_candidate_url_discovery(selected_queries, resolved_jurisdiction_name, resolved_jurisdiction_type)
    else:
        st.caption("No government website search queries generated yet.")


def render_housing_trust_fund_tool_intro():
    st.markdown(
        "This tool helps identify potential state and local housing trust fund leads for staff review. "
        "It does not compare against the current NLIHC database and does not directly update the public database."
    )
    st.markdown("---")



def parse_keywords(text):
    return [k.strip().lower() for k in text.split(",") if k.strip()]


def normalize_keywords_for_display(keywords):
    seen = set()
    ordered = []
    for k in keywords:
        cleaned = k.strip()
        lowered = cleaned.lower()
        if cleaned and lowered not in seen:
            seen.add(lowered)
            ordered.append(cleaned)
    return ordered


def format_filter_value(value_list):
    if not value_list:
        return "Not applied"
    return ", ".join(value_list)


def increment_api_counter(counter_key):
    st.session_state.api_total_calls += 1
    st.session_state[counter_key] += 1


def clear_ai_scores():
    st.session_state["ai_scoring_results"] = {}
    st.session_state["ai_scoring_ran"] = False
    st.session_state["ai_scoring_in_progress"] = False
    st.session_state["ai_last_scored_count"] = 0
    st.session_state["ai_score_threshold"] = 0
    st.session_state["ai_show_only_above_threshold"] = False
    st.session_state["ai_full_text_results"] = {}
    st.session_state["ai_full_text_ran"] = False
    st.session_state["ai_full_text_in_progress"] = False
    st.session_state["ai_full_text_last_scored_count"] = 0


def reset_display_pagination():
    st.session_state["display_current_page"] = 1


def reset_cart_pagination():
    st.session_state["cart_current_page"] = 1


def reset_all_pagination():
    reset_display_pagination()
    reset_cart_pagination()


def parse_jurisdiction_input(text):
    if not text:
        return []

    raw_parts = [p.strip() for p in text.split(",") if p.strip()]
    name_to_code = {name.lower(): code for code, name in JURISDICTION_OPTIONS.items()}
    extra_aliases = {
        "washington dc": "DC",
        "washington, dc": "DC",
        "district of columbia": "DC",
        "u.s. congress": "US",
        "us congress": "US",
        "congress": "US",
        "united states": "US",
    }

    selected_codes = []
    seen = set()

    for part in raw_parts:
        normalized = part.strip().upper()
        lowered = part.strip().lower()

        code = None
        if normalized in JURISDICTION_OPTIONS:
            code = normalized
        elif lowered in name_to_code:
            code = name_to_code[lowered]
        elif lowered in extra_aliases:
            code = extra_aliases[lowered]

        if code and code not in seen:
            selected_codes.append(code)
            seen.add(code)

    return selected_codes


def get_active_jurisdictions():
    if st.session_state.get("all_jurisdictions_mode", False):
        return ALL_JURISDICTION_CODES
    return parse_jurisdiction_input(st.session_state.get("jurisdiction_text", ""))


def toggle_jurisdiction(code):
    st.session_state["all_jurisdictions_mode"] = False
    current_codes = parse_jurisdiction_input(st.session_state.get("jurisdiction_text", ""))

    if code in current_codes:
        updated_codes = [c for c in current_codes if c != code]
    else:
        updated_codes = current_codes + [code]

    st.session_state["jurisdiction_text"] = ", ".join(updated_codes)
    st.session_state["open_jurisdiction_expander"] = True


def add_jurisdiction_group(codes):
    st.session_state["all_jurisdictions_mode"] = False
    current_codes = parse_jurisdiction_input(st.session_state.get("jurisdiction_text", ""))
    updated_codes = list(current_codes)

    for code in codes:
        if code not in updated_codes:
            updated_codes.append(code)

    st.session_state["jurisdiction_text"] = ", ".join(updated_codes)
    st.session_state["open_jurisdiction_expander"] = True


def remove_jurisdiction_group(codes):
    st.session_state["all_jurisdictions_mode"] = False
    current_codes = parse_jurisdiction_input(st.session_state.get("jurisdiction_text", ""))
    updated_codes = [code for code in current_codes if code not in codes]
    st.session_state["jurisdiction_text"] = ", ".join(updated_codes)
    st.session_state["open_jurisdiction_expander"] = True


def clear_all_selected_jurisdictions():
    st.session_state["all_jurisdictions_mode"] = False
    st.session_state["jurisdiction_text"] = ""
    st.session_state["open_jurisdiction_expander"] = True


def activate_all_jurisdictions_mode():
    st.session_state["all_jurisdictions_mode"] = True
    st.session_state["jurisdiction_text"] = ""
    st.session_state["open_jurisdiction_expander"] = False


def clear_filters_and_results():
    st.session_state["first_filter_text"] = ""
    st.session_state["second_filter_text"] = ""
    st.session_state["third_filter_text"] = ""
    st.session_state["jurisdiction_text"] = ""
    st.session_state["all_jurisdictions_mode"] = False
    st.session_state["selected_status_labels"] = []

    st.session_state["display_sort_option"] = "Original order"
    st.session_state["display_results_per_page"] = 25
    st.session_state["display_current_page"] = 1

    st.session_state["cart_sort_option"] = "Original order"
    st.session_state["cart_results_per_page"] = 10
    st.session_state["cart_current_page"] = 1

    st.session_state["prepared_export_data"] = None
    st.session_state["prepared_export_count"] = 0
    clear_ai_scores()

    st.session_state["bills"] = []
    st.session_state["base_results"] = []
    st.session_state["second_layer_results"] = []
    st.session_state["third_layer_results"] = []
    st.session_state["status_filtered_results"] = []

    st.session_state["open_layer1_category"] = None
    st.session_state["open_layer2_category"] = None
    st.session_state["open_layer3_category"] = None
    st.session_state["open_focus_outer"] = False
    st.session_state["open_precision_outer"] = False
    st.session_state["open_jurisdiction_expander"] = False

    st.session_state["general_search_ran"] = False
    st.session_state["focus_search_ran"] = False
    st.session_state["precision_search_ran"] = False
    st.session_state["status_filter_ran"] = False

    st.session_state["results_displayed_expanded"] = False
    st.session_state["results_cart_expanded"] = False
    st.session_state["ui_message_type"] = ""
    st.session_state["ui_message_text"] = ""

    keys_to_remove = [
        key for key in list(st.session_state.keys())
        if key.startswith("select_bill_widget_")
        or key.startswith("selected_bill_")
        or key.startswith("show_bill_text_")
        or key.startswith("bill_text_viewer_")
    ]
    for key in keys_to_remove:
        del st.session_state[key]


def clear_selected_bills():
    keys_to_remove = [
        key for key in list(st.session_state.keys())
        if key.startswith("select_bill_widget_") or key.startswith("selected_bill_")
    ]
    for key in keys_to_remove:
        del st.session_state[key]

    st.session_state["prepared_export_data"] = None
    st.session_state["prepared_export_count"] = 0
    st.session_state["ai_full_text_results"] = {}
    st.session_state["ai_full_text_ran"] = False
    st.session_state["ai_full_text_in_progress"] = False
    st.session_state["ai_full_text_last_scored_count"] = 0
    st.session_state["results_cart_expanded"] = True


def go_previous_display_page():
    if st.session_state.display_current_page > 1:
        st.session_state.display_current_page -= 1
    st.session_state["results_displayed_expanded"] = True


def go_next_display_page(total_pages):
    if st.session_state.display_current_page < total_pages:
        st.session_state.display_current_page += 1
    st.session_state["results_displayed_expanded"] = True


def go_previous_cart_page():
    if st.session_state.cart_current_page > 1:
        st.session_state.cart_current_page -= 1
    st.session_state["results_cart_expanded"] = True


def go_next_cart_page(total_pages):
    if st.session_state.cart_current_page < total_pages:
        st.session_state.cart_current_page += 1
    st.session_state["results_cart_expanded"] = True


def toggle_first_filter_keyword(phrase, category):
    existing_display = normalize_keywords_for_display(
        [k.strip() for k in st.session_state.first_filter_text.split(",") if k.strip()]
    )
    existing_lower = [k.lower() for k in existing_display]

    if phrase.lower() in existing_lower:
        updated = [k for k in existing_display if k.lower() != phrase.lower()]
    else:
        updated = existing_display + [phrase]

    st.session_state.first_filter_text = ", ".join(updated)
    st.session_state.open_layer1_category = category


def toggle_second_filter_keyword(phrase, category):
    existing_display = normalize_keywords_for_display(
        [k.strip() for k in st.session_state.second_filter_text.split(",") if k.strip()]
    )
    existing_lower = [k.lower() for k in existing_display]

    if phrase.lower() in existing_lower:
        updated = [k for k in existing_display if k.lower() != phrase.lower()]
    else:
        updated = existing_display + [phrase]

    st.session_state.second_filter_text = ", ".join(updated)
    st.session_state.open_layer2_category = category
    st.session_state.open_focus_outer = True


def toggle_third_filter_keyword(phrase, category):
    existing_display = normalize_keywords_for_display(
        [k.strip() for k in st.session_state.third_filter_text.split(",") if k.strip()]
    )
    existing_lower = [k.lower() for k in existing_display]

    if phrase.lower() in existing_lower:
        updated = [k for k in existing_display if k.lower() != phrase.lower()]
    else:
        updated = existing_display + [phrase]

    st.session_state.third_filter_text = ", ".join(updated)
    st.session_state.open_layer3_category = category
    st.session_state.open_precision_outer = True


def get_category_selection_status(phrases, selected_text):
    selected_keywords = parse_keywords(selected_text)
    selected_count = sum(1 for phrase in phrases if phrase.lower() in selected_keywords)
    total_count = len(phrases)
    return selected_count, total_count


def apply_status_filter(bills, selected_status_labels):
    if not selected_status_labels:
        return bills

    allowed_status_codes = {
        code for code, label in BILL_STATUS_OPTIONS.items()
        if label in selected_status_labels
    }

    return [bill for bill in bills if bill.get("status") in allowed_status_codes]


def highlight_keywords(text, keywords):
    if not text:
        return "No text available."

    highlighted_text = text
    for keyword in keywords:
        if keyword:
            pattern = re.compile(re.escape(keyword), re.IGNORECASE)
            highlighted_text = pattern.sub(
                lambda match: (
                    f"<span style='background-color: #fff176; "
                    f"font-weight: 700; padding: 0 3px; border-radius: 3px;'>"
                    f"{match.group(0)}</span>"
                ),
                highlighted_text
            )
    return highlighted_text


def shorten_text(text, max_len=85):
    if not text:
        return ""
    text = str(text).strip()
    if len(text) <= max_len:
        return text
    shortened = text[:max_len].rsplit(" ", 1)[0]
    if not shortened:
        shortened = text[:max_len]
    return shortened + "..."


def get_priority_bucket(score):
    if score >= 85:
        return "High"
    if score >= 60:
        return "Medium"
    if score >= 35:
        return "Low"
    return "Not Relevant"


def build_bill_scoring_payload(bill):
    return {
        "bill_id": bill.get("bill_id"),
        "state": bill.get("search_state", ""),
        "bill_number": bill.get("bill_number") or bill.get("number") or "",
        "title": bill.get("title", ""),
        "description": bill.get("description", ""),
    }


OLLAMA_SCORE_SCHEMA = {
    "type": "object",
    "properties": {
        "relevance_score": {"type": "integer"},
        "priority_bucket": {"type": "string"},
        "confidence": {"type": "string"},
        "include_recommendation": {"type": "string"},
        "reasoning": {"type": "array", "items": {"type": "string"}},
        "ambiguity_flags": {"type": "array", "items": {"type": "string"}}
    },
    "required": [
        "relevance_score",
        "priority_bucket",
        "confidence",
        "include_recommendation",
        "reasoning",
        "ambiguity_flags"
    ]
}

FULL_TEXT_TOPIC_OPTIONS = [
    "ERA Related Protections",
    "Eviction Moratorium",
    "Allows Payment to Stop Eviction",
    "Right to Counsel",
    "Eviction Legal Defense Fund",
    "Landlord and Tenant Mediation",
    "Source of Income Protection",
    "Just Cause Standards",
    "Code Enforcement/Strengthening Habitability Standards",
    "Rent Stabilization Standards",
    "Anti-Retaliation",
    "Expunge/Seal Eviction Records",
    "Limits Fees",
    "Strengthens Written Notice or Summons Process",
    "Notice Period, Nonpayment of Rent",
    "Preemption",
    "None of the Above",
]

OLLAMA_FULL_TEXT_SCHEMA = {
    "type": "object",
    "properties": {
        "full_text_relevance_score": {"type": "integer"},
        "full_text_priority_bucket": {"type": "string"},
        "full_text_confidence": {"type": "string"},
        "full_text_include_recommendation": {"type": "string"},
        "full_text_reasoning": {"type": "array", "items": {"type": "string"}},
        "full_text_ambiguity_flags": {"type": "array", "items": {"type": "string"}},
        "key_provisions_summary": {"type": "array", "items": {"type": "string"}},
        "tenant_protection_topics": {"type": "array", "items": {"type": "string", "enum": FULL_TEXT_TOPIC_OPTIONS}},
        "manual_review_points": {"type": "array", "items": {"type": "string"}},
    },
    "required": [
        "full_text_relevance_score",
        "full_text_priority_bucket",
        "full_text_confidence",
        "full_text_include_recommendation",
        "full_text_reasoning",
        "full_text_ambiguity_flags",
        "key_provisions_summary",
        "tenant_protection_topics",
        "manual_review_points",
    ]
}



def normalize_ai_score_result(result):
    score = result.get("relevance_score", 0)
    try:
        score = int(float(score))
    except (TypeError, ValueError):
        score = 0
    score = max(0, min(100, score))

    bucket = result.get("priority_bucket") or get_priority_bucket(score)
    if bucket not in {"High", "Medium", "Low", "Not Relevant"}:
        bucket = get_priority_bucket(score)

    confidence = str(result.get("confidence", "Low") or "Low").strip().title()
    if confidence not in {"High", "Medium", "Low"}:
        confidence = "Low"

    recommendation = str(result.get("include_recommendation", "No") or "No").strip().title()
    if recommendation not in {"Review", "Maybe", "No"}:
        recommendation = "No"

    reasoning = result.get("reasoning", [])
    if isinstance(reasoning, str):
        reasoning = [reasoning]
    reasoning = [str(item).strip() for item in reasoning if str(item).strip()]

    ambiguity_flags = result.get("ambiguity_flags", [])
    if isinstance(ambiguity_flags, str):
        ambiguity_flags = [ambiguity_flags]
    ambiguity_flags = [str(item).strip() for item in ambiguity_flags if str(item).strip()]

    return {
        "relevance_score": score,
        "priority_bucket": bucket,
        "confidence": confidence,
        "include_recommendation": recommendation,
        "reasoning": reasoning[:4],
        "ambiguity_flags": ambiguity_flags[:4],
    }


def normalize_full_text_ai_result(result):
    score = result.get("full_text_relevance_score", 0)
    try:
        score = int(float(score))
    except (TypeError, ValueError):
        score = 0
    score = max(0, min(100, score))

    bucket = result.get("full_text_priority_bucket") or get_priority_bucket(score)
    if bucket not in {"High", "Medium", "Low", "Not Relevant"}:
        bucket = get_priority_bucket(score)

    confidence = str(result.get("full_text_confidence", "Low") or "Low").strip().title()
    if confidence not in {"High", "Medium", "Low"}:
        confidence = "Low"

    recommendation = str(result.get("full_text_include_recommendation", "No") or "No").strip().title()
    if recommendation not in {"Review", "Maybe", "No"}:
        recommendation = "No"

    def clean_list(value, max_items):
        if isinstance(value, str):
            value = [value]
        value = [str(item).strip() for item in (value or []) if str(item).strip()]
        return value[:max_items]

    reasoning = clean_list(result.get("full_text_reasoning", []), 4)
    ambiguity_flags = clean_list(result.get("full_text_ambiguity_flags", []), 4)
    key_provisions_summary = clean_list(result.get("key_provisions_summary", []), 5)
    tenant_protection_topics = clean_list(result.get("tenant_protection_topics", []), 4)
    tenant_protection_topics = [topic for topic in tenant_protection_topics if topic in FULL_TEXT_TOPIC_OPTIONS]
    if not tenant_protection_topics:
        tenant_protection_topics = ["None of the Above"]
    manual_review_points = clean_list(result.get("manual_review_points", []), 4)

    if tenant_protection_topics == ["None of the Above"]:
        score = min(score, 35)
        bucket = get_priority_bucket(score)
        if recommendation == "Review":
            recommendation = "Maybe" if score >= 35 else "No"
        none_of_above_note = "The model selected 'None of the Above' for tenant-protection topics, which is a strong signal that the bill may be out of scope unless a clear residential landlord-tenant mechanism is identified."
        if none_of_above_note not in ambiguity_flags:
            ambiguity_flags = [none_of_above_note] + ambiguity_flags

    return {
        "full_text_relevance_score": score,
        "full_text_priority_bucket": bucket,
        "full_text_confidence": confidence,
        "full_text_include_recommendation": recommendation,
        "full_text_reasoning": reasoning,
        "full_text_ambiguity_flags": ambiguity_flags[:4],
        "key_provisions_summary": key_provisions_summary,
        "tenant_protection_topics": tenant_protection_topics,
        "manual_review_points": manual_review_points,
    }


def get_full_text_review_unavailable_result(reason):
    return {
        "full_text_relevance_score": 0,
        "full_text_priority_bucket": "Not Relevant",
        "full_text_confidence": "Low",
        "full_text_include_recommendation": "Maybe",
        "full_text_reasoning": [reason],
        "full_text_ambiguity_flags": ["Full-text AI review could not be completed for this bill."],
        "key_provisions_summary": [],
        "tenant_protection_topics": ["None of the Above"],
        "manual_review_points": ["Retrieve or verify the latest bill text manually before relying on the full-text assessment."],
        "review_status": "unavailable",
    }


def truncate_text_for_llm(text_value, max_chars=24000):
    text_value = str(text_value or "").strip()
    if len(text_value) <= max_chars:
        return text_value
    return text_value[:max_chars] + "\n\n[Truncated for model input due to length.]"

def detect_scope_guard_signals(text_value):
    text_value = str(text_value or "")
    lowered = f" {text_value.lower()} "

    residential_patterns = [
        r"\blandlord\b", r"\btenant\b", r"\btenants\b", r"\brenter\b", r"\brenters\b",
        r"\brental\b", r"\brent\b", r"\blease\b", r"\beviction\b", r"\bevict\b",
        r"security deposit", r"source of income", r"habitability", r"rent stabilization", r"rent control",
        r"nonpayment of rent", r"notice to quit", r"right to counsel", r"late fee", r"screening fee",
        r"just cause", r"retaliation", r"mobile home"
    ]
    residential_count = sum(1 for pattern in residential_patterns if re.search(pattern, lowered))

    out_of_scope_patterns = [
        r"lieutenant governor", r"governor and lieutenant governor", r"correctional facilit",
        r"\bincarcerated\b", r"\binmate\b", r"\bprison\b", r"\bjail\b", r"\bparole\b",
        r"work release", r"department of corrections", r"community supervision", r"police officer",
        r"attorney-general", r"firefighters", r"court of claims", r"trial and grand jurors",
        r"legislature", r"gun violence", r"body-worn cameras"
    ]
    out_of_scope_count = sum(1 for pattern in out_of_scope_patterns if re.search(pattern, lowered))

    strong_lieutenant_signal = bool(re.search(r"lieutenant governor", lowered)) and residential_count == 0
    strong_out_of_scope = strong_lieutenant_signal or (out_of_scope_count >= 3 and residential_count == 0) or (out_of_scope_count >= 5 and residential_count <= 1)

    return {
        "residential_count": residential_count,
        "out_of_scope_count": out_of_scope_count,
        "strong_out_of_scope": strong_out_of_scope,
        "strong_lieutenant_signal": strong_lieutenant_signal,
    }


def apply_scope_guard_to_first_pass_result(result, bill):
    combined = " ".join([
        str(bill.get("title", "") or ""),
        str(bill.get("description", "") or "")
    ])
    signals = detect_scope_guard_signals(combined)
    if not signals["strong_out_of_scope"]:
        return result

    updated = dict(result)
    updated["relevance_score"] = min(int(updated.get("relevance_score", 0) or 0), 25)
    updated["priority_bucket"] = get_priority_bucket(updated["relevance_score"])
    updated["confidence"] = "Medium" if updated["relevance_score"] > 0 else "Low"
    updated["include_recommendation"] = "No"

    reasoning = list(updated.get("reasoning", []))
    ambiguity_flags = list(updated.get("ambiguity_flags", []))
    guard_reason = "The bill appears primarily focused on correctional, governmental, or other non-residential contexts rather than residential landlord-tenant protections in the rental market."
    if signals["strong_lieutenant_signal"]:
        guard_reason = "The text appears to use phrases like 'lieutenant governor' rather than residential landlord-tenant terminology, so it should not be treated as a tenant-protection bill."
    if guard_reason not in reasoning:
        reasoning = [guard_reason] + reasoning
    ambiguity_note = "Strong scope guard applied because the text is dominated by non-residential landlord-tenant context signals."
    if ambiguity_note not in ambiguity_flags:
        ambiguity_flags = [ambiguity_note] + ambiguity_flags

    updated["reasoning"] = reasoning[:4]
    updated["ambiguity_flags"] = ambiguity_flags[:4]
    return updated


def apply_scope_guard_to_full_text_result(result, bill, full_text):
    combined = " ".join([
        str(bill.get("title", "") or ""),
        str(bill.get("description", "") or ""),
        str(full_text or "")
    ])
    signals = detect_scope_guard_signals(combined)
    if not signals["strong_out_of_scope"]:
        return result

    updated = dict(result)
    updated["full_text_relevance_score"] = min(int(updated.get("full_text_relevance_score", 0) or 0), 20)
    updated["full_text_priority_bucket"] = get_priority_bucket(updated["full_text_relevance_score"])
    updated["full_text_confidence"] = "Medium" if updated["full_text_relevance_score"] > 0 else "Low"
    updated["full_text_include_recommendation"] = "No"

    reasoning = list(updated.get("full_text_reasoning", []))
    ambiguity_flags = list(updated.get("full_text_ambiguity_flags", []))
    key_provisions = list(updated.get("key_provisions_summary", []))
    manual_review = list(updated.get("manual_review_points", []))

    guard_reason = "The bill text is primarily about correctional, governmental, or other non-residential contexts rather than residential landlord-tenant protections in the rental market."
    if signals["strong_lieutenant_signal"]:
        guard_reason = "The bill text includes 'lieutenant governor' in a governmental-office context, which is not evidence of tenant-protection relevance."
    if guard_reason not in reasoning:
        reasoning = [guard_reason] + reasoning
    guard_flag = "Strong scope guard applied because the primary context is not the residential landlord-tenant rental market."
    if guard_flag not in ambiguity_flags:
        ambiguity_flags = [guard_flag] + ambiguity_flags

    if not key_provisions:
        key_provisions = ["No clear residential landlord-tenant protection mechanism was identified in the retrieved bill text."]
    else:
        key_provisions = ["No clear residential landlord-tenant protection mechanism was identified in the retrieved bill text."] + key_provisions

    manual_point = "Confirm manually only if a specific residential rental landlord-tenant provision is suspected despite the bill's broader non-residential context."
    if manual_point not in manual_review:
        manual_review = [manual_point] + manual_review

    updated["tenant_protection_topics"] = ["None of the Above"]
    updated["full_text_reasoning"] = reasoning[:4]
    updated["full_text_ambiguity_flags"] = ambiguity_flags[:4]
    updated["key_provisions_summary"] = key_provisions[:5]
    updated["manual_review_points"] = manual_review[:4]
    return updated


def map_full_text_topics_from_text(combined_text):
    topic_keywords = {
        "ERA Related Protections": ["emergency rental assistance", "era", "rental assistance"],
        "Eviction Moratorium": ["moratorium", "temporary halt on evictions"],
        "Allows Payment to Stop Eviction": ["pay to stay", "cure", "payment to stop eviction", "tender rent"],
        "Right to Counsel": ["right to counsel", "appointed counsel", "civil legal counsel"],
        "Eviction Legal Defense Fund": ["legal defense fund", "eviction defense fund"],
        "Landlord and Tenant Mediation": ["mediation", "landlord and tenant mediation"],
        "Source of Income Protection": ["source of income", "lawful source of income", "voucher discrimination"],
        "Just Cause Standards": ["just cause", "good cause", "no fault eviction"],
        "Code Enforcement/Strengthening Habitability Standards": ["habitability", "code enforcement", "health and safety", "repair and deduct", "substandard housing"],
        "Rent Stabilization Standards": ["rent stabilization", "rent control", "rent cap"],
        "Anti-Retaliation": ["retaliation", "retaliatory"],
        "Expunge/Seal Eviction Records": ["seal eviction", "expunge eviction", "eviction records", "record sealing"],
        "Limits Fees": ["late fee", "application fee", "screening fee", "fee cap", "limits fees"],
        "Strengthens Written Notice or Summons Process": ["written notice", "summons", "service of process", "notice requirements"],
        "Notice Period, Nonpayment of Rent": ["nonpayment", "notice period", "notice to quit", "days notice"],
        "Preemption": ["preempt", "preemption"],
    }
    topics = []
    for topic, keywords in topic_keywords.items():
        if any(keyword in combined_text for keyword in keywords):
            topics.append(topic)
    return topics[:4] if topics else ["None of the Above"]


def build_full_text_review_payload(bill, full_text):
    payload = build_bill_scoring_payload(bill)
    payload["full_text"] = full_text
    return payload


def score_bill_with_ollama(bill, relevance_definition, base_url, model_name):
    payload = build_bill_scoring_payload(bill)
    base_url = (base_url or "http://localhost:11434").strip().rstrip("/")
    model_name = (model_name or "gemma3").strip()

    prompt = f"""
You are assisting a housing policy research team reviewing legislation for potential inclusion in a Tenant Protections Database.

Tenant protections relevance definition:
{relevance_definition}

Instructions:
- Use only the bill title and description.
- Score relevance for inclusion, tracking, or review in the NLIHC Tenant Protections Database, not for housing or protections policy generally.
- Focus on the residential landlord-tenant rental market.
- Do not treat the substring "tenant" inside unrelated phrases like "lieutenant governor" as evidence of tenant-protection relevance.
- Bills are not in scope merely because they mention housing, residents, protections, law enforcement, prior incarceration, or public institutions; those are relevant only if the bill materially changes protections, rights, procedures, or obligations in the residential landlord-tenant context.
- If the primary context is governmental offices, corrections, prisons, jails, policing, courts, pensions, or other non-residential systems, score low unless the title/description clearly indicates a residential rental landlord-tenant mechanism.
- Return only valid JSON that matches the requested schema.
- Keep reasoning concise and specific.
- Use score ranges consistently: 85-100 High, 60-84 Medium, 35-59 Low, 0-34 Not Relevant.
- Confidence must be High, Medium, or Low.
- Include recommendation must be Review, Maybe, or No.

Bill:
State: {payload['state']}
Bill number: {payload['bill_number']}
Title: {payload['title']}
Description: {payload['description']}

Return only valid JSON matching this schema:
{json.dumps(OLLAMA_SCORE_SCHEMA)}
""".strip()

    try:
        response = requests.post(
            f"{base_url}/api/generate",
            json={
                "model": model_name,
                "prompt": prompt,
                "format": OLLAMA_SCORE_SCHEMA,
                "stream": False,
            },
            timeout=180,
        )
        response.raise_for_status()
        data = response.json()
        raw_content = data.get("response", "{}")
        parsed = json.loads(raw_content)
        normalized = normalize_ai_score_result(parsed)
        return apply_scope_guard_to_first_pass_result(normalized, bill)
    except requests.exceptions.RequestException as exc:
        return {
            "relevance_score": 0,
            "priority_bucket": "Not Relevant",
            "confidence": "Low",
            "include_recommendation": "No",
            "reasoning": [f"Ollama request failed: {exc}"],
            "ambiguity_flags": ["Local model response could not be retrieved."],
        }
    except json.JSONDecodeError:
        return {
            "relevance_score": 0,
            "priority_bucket": "Not Relevant",
            "confidence": "Low",
            "include_recommendation": "No",
            "reasoning": ["Ollama returned a response that could not be parsed into structured fields."],
            "ambiguity_flags": ["Local model response was not valid JSON."],
        }


def score_bill_full_text_with_ollama(bill, full_text, relevance_definition, base_url, model_name):
    payload = build_full_text_review_payload(bill, full_text)
    base_url = (base_url or "http://localhost:11434").strip().rstrip("/")
    model_name = (model_name or "gemma3").strip()
    allowed_topics = ", ".join(FULL_TEXT_TOPIC_OPTIONS)

    prompt = f"""
You are assisting a housing policy research team reviewing legislation for potential inclusion in a Tenant Protections Database.

Tenant protections relevance definition:
{relevance_definition}

Instructions:
- Use the bill title, description, and full bill text.
- Score relevance for inclusion, tracking, or review in the NLIHC Tenant Protections Database, not for housing or protections policy generally.
- Focus on whether the bill's primary regulated context is the residential landlord-tenant rental market.
- Do not treat the substring "tenant" inside unrelated phrases like "lieutenant governor" as evidence of tenant-protection relevance.
- Law enforcement, prior incarceration, criminal-record, or public-safety language does not make a bill out of scope by itself; it matters only if the bill materially changes protections, rights, procedures, or obligations in the residential landlord-tenant context.
- If the bill's primary context is governmental offices, corrections, prisons, jails, policing, courts, pensions, or other non-residential systems, score low unless the full text clearly establishes a residential rental landlord-tenant mechanism.
- Choosing "None of the Above" for tenant_protection_topics should be a strong signal that the bill is likely out of scope unless the reasoning clearly identifies a residential landlord-tenant protection mechanism.
- Return only valid JSON matching the schema.
- Keep reasoning concise and specific.
- Keep key_provisions_summary as a bullet-list style array with 2 to 5 concise bullets when possible.
- tenant_protection_topics must use only these labels: {allowed_topics}
- manual_review_points must always be present and may be an empty list.
- Use score ranges consistently: 85-100 High, 60-84 Medium, 35-59 Low, 0-34 Not Relevant.
- Confidence must be High, Medium, or Low.
- Include recommendation must be Review, Maybe, or No.

Bill:
State: {payload['state']}
Bill number: {payload['bill_number']}
Title: {payload['title']}
Description: {payload['description']}

Full bill text:
{truncate_text_for_llm(payload['full_text'])}

Return only valid JSON matching this schema:
{json.dumps(OLLAMA_FULL_TEXT_SCHEMA)}
""".strip()

    try:
        response = requests.post(
            f"{base_url}/api/generate",
            json={
                "model": model_name,
                "prompt": prompt,
                "format": OLLAMA_FULL_TEXT_SCHEMA,
                "stream": False,
            },
            timeout=240,
        )
        response.raise_for_status()
        data = response.json()
        raw_content = data.get("response", "{}")
        parsed = json.loads(raw_content)
        normalized = normalize_full_text_ai_result(parsed)
        normalized["review_status"] = "completed"
        return normalized
    except requests.exceptions.RequestException as exc:
        result = get_full_text_review_unavailable_result(f"Ollama full-text request failed: {exc}")
        result["manual_review_points"] = ["Retry the full-text review after confirming Ollama is running locally and the model is loaded."]
        return result
    except json.JSONDecodeError:
        result = get_full_text_review_unavailable_result("Ollama returned a full-text response that could not be parsed into structured fields.")
        result["manual_review_points"] = ["Retry the full-text review or inspect the bill manually because the model output could not be parsed."]
        return result


def mock_score_bill_full_text(bill, full_text, relevance_definition):
    payload = build_full_text_review_payload(bill, full_text)
    combined = f"{payload.get('title', '')} {payload.get('description', '')} {payload.get('full_text', '')}".lower()

    positive_terms = [
        "tenant", "renter", "landlord", "eviction", "rent", "rental",
        "habitability", "security deposit", "notice", "lease",
        "source of income", "fair housing", "voucher", "retaliation",
        "discrimination", "housing", "unlawful detainer", "just cause",
        "mediation", "counsel", "fee", "nonpayment", "preemption"
    ]
    strong_terms = [
        "eviction", "just cause", "source of income", "habitability",
        "retaliation", "rent stabilization", "right to counsel", "nonpayment"
    ]

    matches = sum(1 for term in positive_terms if term in combined)
    strong_matches = sum(1 for term in strong_terms if term in combined)
    score = min(100, 18 + matches * 4 + strong_matches * 9)
    bucket = get_priority_bucket(score)

    reasoning = []
    if any(term in combined for term in ["eviction", "unlawful detainer", "nonpayment"]):
        reasoning.append("The full bill text appears to regulate eviction procedures, nonpayment issues, or related tenant defenses.")
    if any(term in combined for term in ["notice", "summons", "service of process"]):
        reasoning.append("The bill text appears to affect notice requirements or the process for serving summonses or eviction notices.")
    if any(term in combined for term in ["habitability", "code enforcement", "repair"]):
        reasoning.append("The bill text appears to address habitability standards, repairs, or code enforcement that affect tenants.")
    if any(term in combined for term in ["fee", "security deposit", "screening"]):
        reasoning.append("The bill text appears to regulate fees, deposits, or tenant screening practices.")
    if not reasoning:
        reasoning.append("The full bill text does not show strong obvious tenant-protection language, although some housing-related content may still be present.")

    ambiguity_flags = []
    if len(full_text or "") < 200:
        ambiguity_flags.append("The retrieved bill text is short or incomplete, so the full-text assessment may be less reliable.")
    if score < 60:
        ambiguity_flags.append("The bill may still require manual review because the full text is not clearly focused on tenant protections.")

    key_provisions = []
    if "nonpayment" in combined or "notice to quit" in combined:
        key_provisions.append("Addresses notice timing, nonpayment procedures, or conditions tied to eviction for unpaid rent.")
    if "retaliation" in combined:
        key_provisions.append("Includes language related to retaliation protections for tenants asserting rights or reporting conditions.")
    if "security deposit" in combined or "late fee" in combined or "application fee" in combined:
        key_provisions.append("Regulates deposits or tenant-facing fees such as late fees, application fees, or similar charges.")
    if "source of income" in combined or "voucher" in combined:
        key_provisions.append("Includes language affecting voucher holders or source-of-income protections in rental housing.")
    if "rent stabilization" in combined or "rent control" in combined or "rent cap" in combined:
        key_provisions.append("Contains rent regulation language such as stabilization, control, or caps on rent increases.")
    if not key_provisions:
        key_provisions.append("No clearly targeted tenant-protection provision was identified from the retrieved full text in this mock review.")

    manual_review_points = []
    if any(term in combined for term in ["shall", "may", "except", "unless"]):
        manual_review_points.append("Verify the scope, exceptions, and effective applicability in the bill text before deciding whether to include it in the database.")
    if "preempt" in combined or "preemption" in combined:
        manual_review_points.append("Confirm whether the bill limits local tenant-protection ordinances through preemption language.")

    topics = map_full_text_topics_from_text(combined)

    return {
        "full_text_relevance_score": score,
        "full_text_priority_bucket": bucket,
        "full_text_confidence": "High" if score >= 85 else "Medium" if score >= 45 else "Low",
        "full_text_include_recommendation": "Review" if score >= 60 else "Maybe" if score >= 35 else "No",
        "full_text_reasoning": reasoning[:4],
        "full_text_ambiguity_flags": ambiguity_flags[:4],
        "key_provisions_summary": key_provisions[:5],
        "tenant_protection_topics": topics[:4],
        "manual_review_points": manual_review_points[:4],
        "review_status": "completed",
    }


def get_bill_details_and_full_text_for_review(bill):
    details = get_bill_details(bill.get("bill_id"), API_KEY)
    if not details:
        return {}, {}, ""
    latest_text_record = get_latest_text_record(details, API_KEY)
    full_text = extract_full_bill_text(latest_text_record)
    return details, latest_text_record, full_text


def run_full_text_ai_review_on_cart(cart_bills):
    relevance_definition = st.session_state.get("tenant_relevance_definition", "").strip()
    provider = st.session_state.get("ai_provider", "Mock")
    base_url = st.session_state.get("ollama_base_url", "http://localhost:11434")
    model_name = st.session_state.get("ollama_model_name", "gemma3")

    results = {}
    st.session_state["ai_full_text_in_progress"] = True

    for bill in cart_bills:
        bill_id = bill.get("bill_id")
        if not bill_id:
            continue

        _, latest_text_record, full_text = get_bill_details_and_full_text_for_review(bill)

        unavailable_markers = [
            "[No bill text available]",
            "[No bill text document returned]",
            "[Unable to decode base64 bill document]",
            "[Unable to extract text from PDF bill document]",
        ]
        if (not full_text) or any(full_text.startswith(marker) for marker in unavailable_markers) or full_text.startswith("[Unsupported bill text format") or full_text.startswith("[PDF text extraction unavailable"):
            results[bill_id] = get_full_text_review_unavailable_result(f"Full bill text was unavailable for {bill.get('search_state', '')} {bill.get('bill_number') or bill.get('number') or bill_id}.")
            continue

        if provider == "Ollama":
            results[bill_id] = score_bill_full_text_with_ollama(bill, full_text, relevance_definition, base_url, model_name)
        else:
            results[bill_id] = mock_score_bill_full_text(bill, full_text, relevance_definition)

    st.session_state["ai_full_text_results"] = results
    st.session_state["ai_full_text_ran"] = True
    st.session_state["ai_full_text_in_progress"] = False
    st.session_state["ai_full_text_last_scored_count"] = len(results)


def mock_score_bill_for_tenant_relevance(bill, relevance_definition):
    payload = build_bill_scoring_payload(bill)
    title = (payload.get("title") or "").lower()
    description = (payload.get("description") or "").lower()
    combined = f"{title} {description}".strip()

    positive_terms = [
        "tenant", "renter", "landlord", "eviction", "rent", "rental",
        "habitability", "security deposit", "notice", "lease",
        "source of income", "fair housing", "voucher", "retaliation",
        "discrimination", "housing", "unlawful detainer", "just cause"
    ]

    strong_terms = [
        "eviction", "tenant", "renter", "habitability", "security deposit",
        "just cause", "source of income", "unlawful detainer"
    ]

    matches = sum(1 for term in positive_terms if term in combined)
    strong_matches = sum(1 for term in strong_terms if term in combined)
    score = min(100, 10 + matches * 8 + strong_matches * 10)
    bucket = get_priority_bucket(score)

    reasoning = []
    ambiguity_flags = []

    if "eviction" in combined or "unlawful detainer" in combined:
        reasoning.append("The bill appears related to eviction processes or procedural tenant protections.")
    if "rent" in combined or "rental" in combined or "lease" in combined:
        reasoning.append("The bill appears to affect rental housing, rent-related issues, or lease terms.")
    if "tenant" in combined or "renter" in combined:
        reasoning.append("The title or description explicitly references tenants or renters.")
    if "security deposit" in combined or "fee" in combined or "screening" in combined:
        reasoning.append("The bill may affect deposits, fees, or tenant screening practices.")
    if "fair housing" in combined or "source of income" in combined or "discrimination" in combined:
        reasoning.append("The bill may affect anti-discrimination or housing access protections.")

    if not reasoning:
        reasoning.append("The title and description show limited direct tenant-protection language.")

    if len(combined) < 40:
        ambiguity_flags.append("Title/description is brief, so the relevance estimate may be less reliable.")
    if score < 60:
        ambiguity_flags.append("The bill may be housing-adjacent but not clearly tenant-protection specific from the available summary.")

    return {
        "relevance_score": score,
        "priority_bucket": bucket,
        "confidence": "High" if score >= 85 else "Medium" if score >= 45 else "Low",
        "include_recommendation": "Review" if score >= 60 else "Maybe" if score >= 35 else "No",
        "reasoning": reasoning[:3],
        "ambiguity_flags": ambiguity_flags[:2],
    }


def run_ai_scoring_on_displayed_bills(display_bills):
    relevance_definition = st.session_state.get("tenant_relevance_definition", "").strip()
    provider = st.session_state.get("ai_provider", "Mock")
    base_url = st.session_state.get("ollama_base_url", "http://localhost:11434")
    model_name = st.session_state.get("ollama_model_name", "gemma3")
    results = {}

    st.session_state["ai_scoring_in_progress"] = True

    for bill in display_bills:
        bill_id = bill.get("bill_id")
        if not bill_id:
            continue
        if provider == "Ollama":
            results[bill_id] = score_bill_with_ollama(bill, relevance_definition, base_url, model_name)
        else:
            results[bill_id] = mock_score_bill_for_tenant_relevance(bill, relevance_definition)

    st.session_state["ai_scoring_results"] = results
    st.session_state["ai_scoring_ran"] = True
    st.session_state["ai_scoring_in_progress"] = False
    st.session_state["ai_last_scored_count"] = len(results)



def filter_bills_by_ai_score(bills):
    if not st.session_state.get("ai_show_only_above_threshold", False):
        return bills

    threshold = st.session_state.get("ai_score_threshold", 0)
    ai_results = st.session_state.get("ai_scoring_results", {})

    filtered = []
    for bill in bills:
        bill_id = bill.get("bill_id")
        result = ai_results.get(bill_id)
        if result and result.get("relevance_score", 0) >= threshold:
            filtered.append(bill)

    return filtered


def make_unique_sheet_name(base_name, used_names):
    invalid_chars = ['\\', '/', '*', '?', ':', '[', ']']
    for ch in invalid_chars:
        base_name = base_name.replace(ch, "_")
    base_name = base_name.strip() or "Bill"
    base_name = base_name[:31]

    candidate = base_name
    counter = 2
    while candidate in used_names:
        suffix = f"_{counter}"
        max_base_len = 31 - len(suffix)
        candidate = f"{base_name[:max_base_len]}{suffix}"
        counter += 1

    used_names.add(candidate)
    return candidate


def split_text_for_excel(text, max_chunk_size=5000):
    if not text:
        return [""]
    text = str(text)
    return [text[start:start + max_chunk_size] for start in range(0, len(text), max_chunk_size)]


def build_bill_text_sheet(details, latest_text_record, full_text):
    text_chunks = split_text_for_excel(full_text, max_chunk_size=5000)
    rows = []
    for i, chunk in enumerate(text_chunks, start=1):
        rows.append({
            "bill_id": details.get("bill_id") if i == 1 else "",
            "state": details.get("search_state") if i == 1 else "",
            "bill_number": details.get("bill_number") if i == 1 else "",
            "title": details.get("title") if i == 1 else "",
            "bill_text_date": latest_text_record.get("date") if i == 1 else "",
            "bill_text_type": latest_text_record.get("type") if i == 1 else "",
            "bill_text_mime": latest_text_record.get("mime") if i == 1 else "",
            "text_part": i,
            "full_bill_text": chunk
        })

    return pd.DataFrame(rows, columns=[
        "bill_id", "state", "bill_number", "title", "bill_text_date",
        "bill_text_type", "bill_text_mime", "text_part", "full_bill_text"
    ])


def apply_filter(bills, phrases):
    if not phrases:
        return bills

    filtered = []
    for bill in bills:
        title = bill.get("title", "").lower()
        desc = bill.get("description", "").lower()
        if any(phrase.lower() in title or phrase.lower() in desc for phrase in phrases):
            filtered.append(bill)
    return filtered


def bill_number_sort_key(bill):
    bill_number = str(bill.get("bill_number") or bill.get("number") or "").strip().upper()
    match = re.match(r"([A-Z]+)\s*0*([0-9]+)", bill_number)
    if match:
        prefix = match.group(1)
        number = int(match.group(2))
        return (prefix, number, bill_number)
    return (bill_number, float("inf"), bill_number)


def get_ai_priority_icon(priority_bucket):
    bucket = str(priority_bucket or "").strip().lower()
    if bucket == "high":
        return "🟢"
    if bucket == "medium":
        return "🟡"
    if bucket == "low":
        return "🟠"
    if bucket == "not relevant":
        return "🔴"
    return "⚪"


def build_bill_expander_label(bill, is_selected=False, context_suffix=""):
    bill_state = bill.get("search_state", "")
    bill_number = bill.get("bill_number") or bill.get("number") or "No Bill Number"
    bill_title = bill.get("title", "No Title")
    bill_status_code = bill.get("status")
    bill_status_label = BILL_STATUS_OPTIONS.get(bill_status_code, f"Status {bill_status_code}")
    short_title = shorten_text(bill_title, 85)

    score_prefix = ""
    if context_suffix == "display":
        ai_result = st.session_state.get("ai_scoring_results", {}).get(bill.get("bill_id"))
        if ai_result:
            score = ai_result.get("relevance_score", 0)
            bucket = ai_result.get("priority_bucket", "Not Relevant")
            score_prefix = f"{get_ai_priority_icon(bucket)} {bucket} {score}% | "
        else:
            score_prefix = "⚪ Not scored | "
    elif context_suffix == "cart":
        full_text_result = st.session_state.get("ai_full_text_results", {}).get(bill.get("bill_id"))
        if full_text_result:
            score = full_text_result.get("full_text_relevance_score", 0)
            bucket = full_text_result.get("full_text_priority_bucket", "Not Relevant")
            score_prefix = f"{get_ai_priority_icon(bucket)} {bucket} {score}% | "

    base_label = f"{score_prefix}{bill_state} | {bill_number} | {bill_status_label} | {short_title}"
    return f"✅ {base_label}" if is_selected else base_label


def sort_bills(bills, sort_option):
    if sort_option == "Original order":
        return list(bills)

    bills_copy = list(bills)

    if sort_option == "AI relevance score":
        ai_results = st.session_state.get("ai_scoring_results", {})

        def ai_sort_key(bill):
            result = ai_results.get(bill.get("bill_id"), {})
            score = result.get("relevance_score", -1)
            return (
                -score,
                str(bill.get("search_state", "")),
                bill_number_sort_key(bill)
            )

        return sorted(bills_copy, key=ai_sort_key)

    if sort_option == "Status":
        return sorted(
            bills_copy,
            key=lambda bill: (
                STATUS_SORT_PRIORITY.get(BILL_STATUS_OPTIONS.get(bill.get("status"), ""), 999),
                str(bill.get("search_state", "")),
                bill_number_sort_key(bill)
            )
        )

    if sort_option == "Bill number":
        return sorted(
            bills_copy,
            key=lambda bill: (str(bill.get("search_state", "")), bill_number_sort_key(bill))
        )

    if sort_option == "Title A–Z":
        return sorted(
            bills_copy,
            key=lambda bill: (str(bill.get("search_state", "")), str(bill.get("title") or "").lower())
        )

    return bills_copy


def get_status_filter_source():
    if st.session_state.precision_search_ran and st.session_state.third_layer_results:
        return st.session_state.third_layer_results
    if st.session_state.focus_search_ran and st.session_state.second_layer_results:
        return st.session_state.second_layer_results
    if st.session_state.general_search_ran and st.session_state.base_results:
        return st.session_state.base_results
    return []


def get_selected_bill_ids_in_current_results(bills):
    selected_ids = []
    for bill in bills:
        bill_id = bill.get("bill_id")
        if st.session_state.get(f"selected_bill_{bill_id}", False):
            selected_ids.append(bill_id)
    return selected_ids


def get_selected_bill_ids_global():
    selected_ids = []
    for key, value in st.session_state.items():
        if key.startswith("selected_bill_") and value is True:
            try:
                selected_ids.append(int(key.replace("selected_bill_", "")))
            except ValueError:
                pass
    return selected_ids


def paginate_bills(bills, per_page, current_page):
    total_results = len(bills)
    total_pages = max(1, (total_results + per_page - 1) // per_page) if total_results > 0 else 1
    current_page = min(current_page, total_pages)
    current_page = max(1, current_page)
    start_idx = (current_page - 1) * per_page
    end_idx = min(start_idx + per_page, total_results)
    page_bills = bills[start_idx:end_idx]
    return {
        "page_bills": page_bills,
        "total_results": total_results,
        "total_pages": total_pages,
        "current_page": current_page,
        "start_idx": start_idx,
        "end_idx": end_idx,
    }


@st.cache_data(ttl=86400)
def get_active_session(state, api_key):
    increment_api_counter("api_calls_session_lookup")
    url = f"https://api.legiscan.com/?key={api_key}&op=getSessionList&state={state}"
    response = requests.get(url)
    data = response.json()

    if data.get("status") != "OK":
        return None, None

    for session in data.get("sessions", []):
        if session.get("sine_die") == 0 and session.get("special") == 0:
            return session.get("session_id"), session.get("session_name")

    return None, None


@st.cache_data(ttl=86400)
def get_master_list(session_id, api_key):
    increment_api_counter("api_calls_bill_list_lookup")
    url = f"https://api.legiscan.com/?key={api_key}&op=getMasterList&id={session_id}"
    response = requests.get(url)
    data = response.json()

    if data.get("status") != "OK":
        return []

    masterlist = data.get("masterlist", {})
    bills = []
    for key, value in masterlist.items():
        if key != "session":
            bills.append(value)
    return bills


@st.cache_data(ttl=86400)
def get_bill_details(bill_id, api_key):
    increment_api_counter("api_calls_bill_details_lookup")
    url = f"https://api.legiscan.com/?key={api_key}&op=getBill&id={bill_id}"
    response = requests.get(url)
    data = response.json()

    if data.get("status") != "OK":
        return {}
    return data.get("bill", {})


@st.cache_data(ttl=86400)
def get_bill_text(doc_id, api_key):
    increment_api_counter("api_calls_bill_text_lookup")
    url = f"https://api.legiscan.com/?key={api_key}&op=getBillText&id={doc_id}"
    response = requests.get(url)
    data = response.json()

    if data.get("status") != "OK":
        return {}
    return data.get("text", {})


def get_latest_text_record(details, api_key):
    texts = details.get("texts") or []
    if not texts:
        return {}

    sorted_texts = sorted(texts, key=lambda x: (x.get("date") or "", x.get("doc_id") or 0))
    latest_text_meta = sorted_texts[-1]
    doc_id = latest_text_meta.get("doc_id")

    if not doc_id:
        return {}

    return get_bill_text(doc_id, api_key)


def extract_full_bill_text(text_record):
    if not text_record:
        return "[No bill text available]"

    encoded_doc = text_record.get("doc")
    mime_type = (text_record.get("mime") or "").lower()

    if not encoded_doc:
        return "[No bill text document returned]"

    try:
        decoded_bytes = base64.b64decode(encoded_doc)
    except Exception:
        return "[Unable to decode base64 bill document]"

    if "pdf" in mime_type:
        if PdfReader is None:
            return "[PDF text extraction unavailable: install pypdf with 'python3 -m pip install pypdf']"
        try:
            reader = PdfReader(BytesIO(decoded_bytes))
            pages = [page.extract_text() or "" for page in reader.pages]
            extracted = "\n\n".join(pages).strip()
            return extracted if extracted else "[PDF returned but no readable text could be extracted]"
        except Exception:
            return "[Unable to extract text from PDF bill document]"

    if "html" in mime_type or "text" in mime_type or "xml" in mime_type:
        try:
            decoded_text = decoded_bytes.decode("utf-8", errors="ignore").strip()
            return decoded_text if decoded_text else "[Text document returned but empty after decoding]"
        except Exception:
            return "[Unable to decode text bill document]"

    return f"[Unsupported bill text format: {mime_type}]"


def build_export_package(export_sorted, include_full_text):
    output_data = []
    bill_text_sheets = {}
    used_sheet_names = set()

    for bill in export_sorted:
        details = get_bill_details(bill["bill_id"], API_KEY)
        details["search_state"] = bill.get("search_state", "")

        output_data.append({
            "bill_id": details.get("bill_id"),
            "state": bill.get("search_state", ""),
            "session_id": details.get("session_id"),
            "bill_number": details.get("bill_number"),
            "status": details.get("status"),
            "status_date": details.get("status_date"),
            "title": details.get("title"),
            "description": details.get("description"),
            "url": details.get("url"),
            "state_link": details.get("state_link")
        })

        if include_full_text:
            latest_text_record = get_latest_text_record(details, API_KEY)
            full_text = extract_full_bill_text(latest_text_record)

            bill_number_for_sheet = details.get("bill_number", f"bill_{details.get('bill_id')}")
            sheet_bill_number = f"{bill.get('search_state', '')}_{bill_number_for_sheet}"
            sheet_name = make_unique_sheet_name(str(sheet_bill_number), used_sheet_names)

            bill_text_sheets[sheet_name] = build_bill_text_sheet(
                details, latest_text_record, full_text
            )

    summary_df = pd.DataFrame(output_data, columns=[
        "bill_id", "state", "session_id", "bill_number", "status",
        "status_date", "title", "description", "url", "state_link"
    ])

    excel_buffer = BytesIO()
    with pd.ExcelWriter(excel_buffer, engine="openpyxl") as writer:
        summary_df.to_excel(writer, sheet_name="Summary", index=False)

        if include_full_text:
            for sheet_name, text_df in bill_text_sheets.items():
                text_df.to_excel(writer, sheet_name=sheet_name, index=False)

    excel_buffer.seek(0)
    return excel_buffer.getvalue(), len(export_sorted)



def tenant_docx_list_to_text(value):
    """Return a readable string for list-like AI review fields."""
    if isinstance(value, list):
        cleaned = [str(item).strip() for item in value if str(item).strip()]
        return "; ".join(cleaned) if cleaned else "Not available"
    text_value = str(value or "").strip()
    return text_value if text_value else "Not available"


def tenant_get_bill_ai_summary(bill_id):
    """Collect title/description and full-text AI results for one bill."""
    return {
        "first_pass": st.session_state.get("ai_scoring_results", {}).get(bill_id, {}) or {},
        "full_text": st.session_state.get("ai_full_text_results", {}).get(bill_id, {}) or {},
    }


def tenant_get_bill_detail_record(bill):
    """Fetch LegiScan bill details and merge with the lightweight bill row."""
    bill_id = bill.get("bill_id")
    details = get_bill_details(bill_id, API_KEY) if bill_id else {}
    merged = dict(details or {})
    for key, value in (bill or {}).items():
        if value not in (None, ""):
            merged.setdefault(key, value)
    merged["search_state"] = bill.get("search_state", merged.get("state", ""))
    return merged


def tenant_get_bill_full_text_for_report(details):
    """Fetch latest bill text for the Word report when the user requests excerpts or appendix text."""
    latest_text_record = get_latest_text_record(details, API_KEY)
    full_text = extract_full_bill_text(latest_text_record)
    return latest_text_record, full_text


def tenant_get_bill_categories(bill_id):
    """Return tenant-protection categories from full-text review when available."""
    full_text_result = st.session_state.get("ai_full_text_results", {}).get(bill_id, {}) or {}
    topics = full_text_result.get("tenant_protection_topics", []) or []
    if isinstance(topics, str):
        topics = [topics]
    cleaned = [str(topic).strip() for topic in topics if str(topic).strip()]
    cleaned = [topic for topic in cleaned if topic.lower() != "none of the above"]
    return cleaned


def tenant_build_word_report_docx(
    selected_bills,
    include_executive_summary=True,
    include_category_summary=True,
    include_status_jurisdiction_summary=True,
    include_relevance_definition=True,
    include_bill_text_excerpts=True,
    include_full_bill_text_appendix=False,
    bill_text_excerpt_chars=5000,
):
    """Build a staff-facing Word report for selected Tenant Protections bills."""
    if Document is None:
        return None

    selected_bills = selected_bills or []
    generated_at = datetime.now().strftime("%B %d, %Y %I:%M %p")
    ai_provider = st.session_state.get("ai_provider", "Mock")
    relevance_definition = st.session_state.get("tenant_relevance_definition", "").strip()
    jurisdictions = sorted({str(bill.get("search_state", "")).strip() for bill in selected_bills if str(bill.get("search_state", "")).strip()})

    details_rows = []
    full_text_cache = {}
    for bill in selected_bills:
        details = tenant_get_bill_detail_record(bill)
        bill_id = details.get("bill_id") or bill.get("bill_id")
        ai_summary = tenant_get_bill_ai_summary(bill_id)
        categories = tenant_get_bill_categories(bill_id)
        details_rows.append({
            "bill": bill,
            "details": details,
            "bill_id": bill_id,
            "ai_first": ai_summary["first_pass"],
            "ai_full": ai_summary["full_text"],
            "categories": categories,
        })

        if include_bill_text_excerpts or include_full_bill_text_appendix:
            latest_text_record, full_text = tenant_get_bill_full_text_for_report(details)
            full_text_cache[bill_id] = {
                "latest_text_record": latest_text_record,
                "full_text": full_text,
            }

    document = Document()
    section = document.sections[0]
    section.top_margin = Inches(0.65)
    section.bottom_margin = Inches(0.65)
    section.left_margin = Inches(0.65)
    section.right_margin = Inches(0.65)

    document.add_heading("Tenant Protections Database Bill Review Report", level=0)
    document.add_paragraph("Staff-facing report for bills selected in the Download Cart.")

    htf_docx_add_key_value_table(document, [
        ("Report generated", generated_at),
        ("Jurisdictions searched", ", ".join(jurisdictions) if jurisdictions else "Not available"),
        ("Selected bills for review", len(selected_bills)),
        ("AI provider", ai_provider),
        ("Report status", "Draft for staff review"),
    ])

    if include_executive_summary:
        document.add_heading("Executive Summary", level=1)
        score_results = st.session_state.get("ai_scoring_results", {}) or {}
        full_text_results = st.session_state.get("ai_full_text_results", {}) or {}
        scored_count = sum(1 for row in details_rows if row["bill_id"] in score_results)
        full_text_count = sum(1 for row in details_rows if row["bill_id"] in full_text_results)
        document.add_paragraph(
            htf_docx_clean_text(
                f"This report summarizes {len(selected_bills)} bill(s) selected for staff review as potential updates to the Tenant Protections Database. "
                f"The selected bills were identified through the legislative bill screener and may include title/description AI scoring, full-text AI review, or both. "
                f"{scored_count} selected bill(s) have title/description AI scoring available, and {full_text_count} selected bill(s) have full-text AI review available. "
                "Staff should review each bill's metadata, AI rationale, category tags, and bill text excerpts before deciding whether the database should be updated."
            )
        )

    document.add_heading("Review Summary Table", level=1)
    if details_rows:
        summary_rows = []
        for idx, row in enumerate(details_rows, start=1):
            details = row["details"]
            bill_id = row["bill_id"]
            bill_number = details.get("bill_number") or details.get("number") or ""
            status_code = details.get("status")
            status_label = BILL_STATUS_OPTIONS.get(status_code, f"Status {status_code}" if status_code else "Not available")
            ai_score = row["ai_first"].get("relevance_score", "")
            full_text_score = row["ai_full"].get("full_text_relevance_score", "")
            best_score = full_text_score if full_text_score not in (None, "") else ai_score
            summary_rows.append({
                "#": idx,
                "State": details.get("search_state", ""),
                "Bill": bill_number,
                "Status": status_label,
                "AI Score": best_score if best_score not in (None, "") else "Not scored",
                "Categories": tenant_docx_list_to_text(row["categories"]),
                "Staff Review Status": "Needs review",
            })
        htf_docx_add_simple_table(
            document,
            ["#", "State", "Bill", "Status", "AI Score", "Categories", "Staff Review Status"],
            summary_rows,
        )
    else:
        document.add_paragraph("No selected bills were available when this report was generated.")

    if include_category_summary:
        document.add_heading("Category Summary", level=1)
        category_counts = {}
        for row in details_rows:
            for category in row["categories"]:
                category_counts[category] = category_counts.get(category, 0) + 1
        if category_counts:
            category_rows = [
                {"Category": category, "Selected Bills": count}
                for category, count in sorted(category_counts.items(), key=lambda item: (-item[1], item[0]))
            ]
            htf_docx_add_simple_table(document, ["Category", "Selected Bills"], category_rows)
        else:
            document.add_paragraph("No tenant-protection category tags were available. Run Full-Text AI Review for the Download Cart to populate category tags.")

    if include_status_jurisdiction_summary:
        document.add_heading("Status and Jurisdiction Summary", level=1)
        status_counts = {}
        jurisdiction_counts = {}
        for row in details_rows:
            details = row["details"]
            status_code = details.get("status")
            status_label = BILL_STATUS_OPTIONS.get(status_code, f"Status {status_code}" if status_code else "Not available")
            state = details.get("search_state", "Not available") or "Not available"
            status_counts[status_label] = status_counts.get(status_label, 0) + 1
            jurisdiction_counts[state] = jurisdiction_counts.get(state, 0) + 1
        if status_counts:
            document.add_paragraph("Status summary")
            htf_docx_add_simple_table(
                document,
                ["Status", "Selected Bills"],
                [{"Status": key, "Selected Bills": value} for key, value in sorted(status_counts.items())],
            )
        if jurisdiction_counts:
            document.add_paragraph("Jurisdiction summary")
            htf_docx_add_simple_table(
                document,
                ["Jurisdiction", "Selected Bills"],
                [{"Jurisdiction": key, "Selected Bills": value} for key, value in sorted(jurisdiction_counts.items())],
            )

    document.add_heading("Detailed Bill Review", level=1)
    if not details_rows:
        document.add_paragraph("No detailed bills to display.")
    for idx, row in enumerate(details_rows, start=1):
        details = row["details"]
        bill_id = row["bill_id"]
        ai_first = row["ai_first"]
        ai_full = row["ai_full"]
        bill_number = details.get("bill_number") or details.get("number") or f"Bill {bill_id}"
        title = details.get("title", "No title available")
        status_code = details.get("status")
        status_label = BILL_STATUS_OPTIONS.get(status_code, f"Status {status_code}" if status_code else "Not available")
        document.add_heading(f"Bill {idx}: {htf_docx_clean_text(details.get('search_state', ''))} {htf_docx_clean_text(bill_number)}", level=2)
        document.add_paragraph(f"Title: {htf_docx_clean_text(title)}")
        document.add_paragraph(f"Status: {htf_docx_clean_text(status_label)}")
        document.add_paragraph(f"Status date: {htf_docx_clean_text(details.get('status_date', ''))}")
        document.add_paragraph(f"Last action: {htf_docx_clean_text(details.get('last_action', ''))}")

        source_url = details.get("url") or row["bill"].get("url", "")
        state_link = details.get("state_link") or row["bill"].get("state_link", "")
        if source_url:
            source_paragraph = document.add_paragraph()
            source_paragraph.add_run("Bill URL: ").bold = True
            htf_docx_add_hyperlink(source_paragraph, source_url, source_url)
        if state_link:
            state_link_paragraph = document.add_paragraph()
            state_link_paragraph.add_run("State link: ").bold = True
            htf_docx_add_hyperlink(state_link_paragraph, state_link, state_link)

        htf_docx_add_key_value_table(document, [
            ("Bill ID", bill_id),
            ("Session ID", details.get("session_id", "")),
            ("Bill number", bill_number),
            ("State", details.get("search_state", "")),
            ("Committee", details.get("committee", "")),
            ("Title/description AI relevance score", ai_first.get("relevance_score", "Not scored")),
            ("Title/description AI recommendation", ai_first.get("include_recommendation", "Not available")),
            ("Title/description AI confidence", ai_first.get("confidence", "Not available")),
            ("Full-text AI relevance score", ai_full.get("full_text_relevance_score", "Not scored")),
            ("Full-text AI recommendation", ai_full.get("full_text_include_recommendation", "Not available")),
            ("Full-text AI confidence", ai_full.get("full_text_confidence", "Not available")),
            ("Tenant protection categories", tenant_docx_list_to_text(row["categories"])),
            ("Staff review status", "Needs review"),
        ])

        document.add_heading("Bill Description", level=3)
        document.add_paragraph(htf_docx_clean_text(details.get("description", row["bill"].get("description", "No description available."))))

        document.add_heading("AI Review Explanation", level=3)
        reasoning = ai_first.get("reasoning", []) or []
        if reasoning:
            document.add_paragraph("Title/description review:")
            for item in reasoning:
                document.add_paragraph(htf_docx_clean_text(item), style="List Bullet")
        full_text_reasoning = ai_full.get("full_text_reasoning", []) or []
        key_provisions = ai_full.get("key_provisions_summary", []) or []
        if key_provisions:
            document.add_paragraph("Full-text key provisions:")
            for item in key_provisions:
                document.add_paragraph(htf_docx_clean_text(item), style="List Bullet")
        if full_text_reasoning:
            document.add_paragraph("Full-text review rationale:")
            for item in full_text_reasoning:
                document.add_paragraph(htf_docx_clean_text(item), style="List Bullet")
        ambiguity_flags = (ai_first.get("ambiguity_flags", []) or []) + (ai_full.get("full_text_ambiguity_flags", []) or [])
        manual_review_points = ai_full.get("manual_review_points", []) or []
        if ambiguity_flags:
            document.add_paragraph("Ambiguity flags:")
            for item in ambiguity_flags:
                document.add_paragraph(htf_docx_clean_text(item), style="List Bullet")
        if manual_review_points:
            document.add_paragraph("Manual review points:")
            for item in manual_review_points:
                document.add_paragraph(htf_docx_clean_text(item), style="List Bullet")
        if not reasoning and not key_provisions and not full_text_reasoning and not ambiguity_flags and not manual_review_points:
            document.add_paragraph("No AI review explanation was available for this bill.")

        if include_bill_text_excerpts:
            document.add_heading("Bill Text Excerpt", level=3)
            full_text = full_text_cache.get(bill_id, {}).get("full_text", "")
            if full_text:
                document.add_paragraph(htf_docx_clean_text(full_text, max_chars=int(bill_text_excerpt_chars)))
            else:
                document.add_paragraph("No bill text was available for this bill.")

    if include_relevance_definition:
        document.add_heading("Relevance Definition Used", level=1)
        document.add_paragraph(htf_docx_clean_text(relevance_definition or "No relevance definition was available."))

    if include_full_bill_text_appendix:
        document.add_heading("Full Bill Text Appendix", level=1)
        for idx, row in enumerate(details_rows, start=1):
            details = row["details"]
            bill_id = row["bill_id"]
            bill_number = details.get("bill_number") or details.get("number") or f"Bill {bill_id}"
            document.add_heading(f"Appendix Text {idx}: {htf_docx_clean_text(details.get('search_state', ''))} {htf_docx_clean_text(bill_number)}", level=2)
            full_text = full_text_cache.get(bill_id, {}).get("full_text", "")
            if full_text:
                document.add_paragraph(htf_docx_clean_text(full_text, max_chars=120000))
            else:
                document.add_paragraph("No full bill text was available for this bill.")

    bio = BytesIO()
    document.save(bio)
    bio.seek(0)
    return bio.getvalue()


def render_tenant_word_report_export_controls(selected_bills):
    """Render Word report export options for the Tenant Protections download cart."""
    st.markdown("#### Word Report Export Options")
    st.caption("Create a staff-facing Word report for bills selected in the Download Cart.")

    if Document is None:
        st.warning("Word report export requires python-docx. Install it with: pip install python-docx")
        return

    col1, col2 = st.columns(2)
    with col1:
        include_executive_summary = st.checkbox(
            "Include executive summary",
            value=True,
            key="tenant_word_report_include_executive_summary",
        )
        include_category_summary = st.checkbox(
            "Include category summary",
            value=True,
            key="tenant_word_report_include_category_summary",
        )
        include_status_jurisdiction_summary = st.checkbox(
            "Include status and jurisdiction summary",
            value=True,
            key="tenant_word_report_include_status_jurisdiction_summary",
        )
        include_relevance_definition = st.checkbox(
            "Include relevance definition appendix",
            value=True,
            key="tenant_word_report_include_relevance_definition",
        )
    with col2:
        include_bill_text_excerpts = st.checkbox(
            "Include bill text excerpts",
            value=True,
            key="tenant_word_report_include_bill_text_excerpts",
        )
        include_full_bill_text_appendix = st.checkbox(
            "Include full bill text appendix",
            value=False,
            key="tenant_word_report_include_full_text_appendix",
        )
        bill_text_excerpt_chars = st.selectbox(
            "Bill text excerpt length",
            [2000, 5000, 10000],
            index=1,
            key="tenant_word_report_excerpt_chars",
            disabled=not include_bill_text_excerpts,
        )

    if include_bill_text_excerpts or include_full_bill_text_appendix:
        st.caption("Expected LegiScan API cost for Word report text: up to 2 calls per selected bill, usually served from cache after the first retrieval.")
    else:
        st.caption("This report will use selected bill metadata and available AI review results without adding bill text excerpts.")

    queued_count = len(selected_bills or [])
    if queued_count == 0:
        st.info("Select bills into the Download Cart before generating a Word report.")
        st.download_button(
            "Download Tenant Protections Word Report",
            data=b"",
            file_name="tenant_protections_bill_review_report.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            disabled=True,
            use_container_width=True,
        )
        return

    try:
        report_bytes = tenant_build_word_report_docx(
            selected_bills=selected_bills,
            include_executive_summary=include_executive_summary,
            include_category_summary=include_category_summary,
            include_status_jurisdiction_summary=include_status_jurisdiction_summary,
            include_relevance_definition=include_relevance_definition,
            include_bill_text_excerpts=include_bill_text_excerpts,
            include_full_bill_text_appendix=include_full_bill_text_appendix,
            bill_text_excerpt_chars=bill_text_excerpt_chars,
        )
        st.download_button(
            "Download Tenant Protections Word Report",
            data=report_bytes or b"",
            file_name="tenant_protections_bill_review_report.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            disabled=report_bytes is None,
            use_container_width=True,
        )
    except Exception as exc:
        st.error(f"Could not build the Tenant Protections Word report: {exc}")


def update_bill_selection_from_widget(bill_id, context_suffix):
    widget_key = f"select_bill_widget_{bill_id}_{context_suffix}"
    selected_value = st.session_state.get(widget_key, False)
    st.session_state[f"selected_bill_{bill_id}"] = selected_value

    if context_suffix == "display":
        st.session_state["results_displayed_expanded"] = True
    elif context_suffix == "cart":
        st.session_state["results_cart_expanded"] = True


def render_bill_expander(bill, highlight_terms, context_suffix=""):
    bill_state = bill.get("search_state", "")
    bill_number = bill.get("bill_number") or bill.get("number") or "No Bill Number"
    bill_title = bill.get("title", "No Title")
    bill_desc = bill.get("description", "No Description")
    bill_id = bill.get("bill_id")
    bill_status_code = bill.get("status")
    bill_status_label = BILL_STATUS_OPTIONS.get(bill_status_code, f"Status {bill_status_code}")

    short_title = shorten_text(bill_title, 85)

    selected_key = f"selected_bill_{bill_id}"
    widget_key = f"select_bill_widget_{bill_id}_{context_suffix}"
    st.session_state[widget_key] = st.session_state.get(selected_key, False)

    text_checkbox_key = f"show_bill_text_{bill_id}_{context_suffix}" if context_suffix else f"show_bill_text_{bill_id}"

    is_selected = st.session_state.get(selected_key, False)
    expander_label = build_bill_expander_label(bill, is_selected=is_selected, context_suffix=context_suffix)

    with st.expander(expander_label, expanded=False):
        st.checkbox(
            f"Select {bill_state} {bill_number} for download",
            key=widget_key,
            on_change=update_bill_selection_from_widget,
            args=(bill_id, context_suffix),
        )
        st.caption("Expected API cost: 0 calls")

        st.markdown(f"**Jurisdiction:** {bill_state}")
        st.markdown(f"**Bill Status:** {bill_status_label}")

        st.markdown("**Title Preview**", unsafe_allow_html=True)
        st.markdown(
            highlight_keywords(bill_title, highlight_terms),
            unsafe_allow_html=True
        )

        st.markdown("**Description Preview**", unsafe_allow_html=True)
        st.markdown(
            highlight_keywords(bill_desc, highlight_terms),
            unsafe_allow_html=True
        )

        ai_result = st.session_state.get("ai_scoring_results", {}).get(bill_id)
        if context_suffix == "display" and ai_result:
            st.markdown("**Title/Description AI Assessment**")
            st.caption(f"Provider used: {st.session_state.get('ai_provider', 'Mock')}")
            metric_col1, metric_col2, metric_col3 = st.columns(3)
            with metric_col1:
                st.metric("Relevance", f"{ai_result.get('relevance_score', 0)}%")
            with metric_col2:
                st.metric("Priority", ai_result.get("priority_bucket", "N/A"))
            with metric_col3:
                st.metric("Confidence", ai_result.get("confidence", "N/A"))

            st.markdown(f"**Recommendation:** {ai_result.get('include_recommendation', 'N/A')}")

            reasoning = ai_result.get("reasoning", [])
            if reasoning:
                st.markdown("**Why AI flagged this**")
                for reason in reasoning:
                    st.markdown(f"- {reason}")

            ambiguity_flags = ai_result.get("ambiguity_flags", [])
            if ambiguity_flags:
                st.markdown("**Ambiguity flags**")
                for flag in ambiguity_flags:
                    st.markdown(f"- {flag}")

        if context_suffix == "cart":
            full_text_result = st.session_state.get("ai_full_text_results", {}).get(bill_id)
            if full_text_result:
                st.markdown("**Full-Text AI Assessment**")
                ft_col1, ft_col2, ft_col3 = st.columns(3)
                with ft_col1:
                    st.metric("Full-Text Relevance", f"{full_text_result.get('full_text_relevance_score', 0)}%")
                with ft_col2:
                    st.metric("Priority", full_text_result.get("full_text_priority_bucket", "N/A"))
                with ft_col3:
                    st.metric("Confidence", full_text_result.get("full_text_confidence", "N/A"))

                st.markdown(f"**Recommendation:** {full_text_result.get('full_text_include_recommendation', 'N/A')}")

                key_provisions = full_text_result.get("key_provisions_summary", [])
                if key_provisions:
                    st.markdown("**Key Provisions Summary**")
                    for item in key_provisions:
                        st.markdown(f"- {item}")

                topics = full_text_result.get("tenant_protection_topics", [])
                if topics:
                    st.markdown("**Tenant Protection Topics**")
                    st.markdown(", ".join(topics))

                full_text_reasoning = full_text_result.get("full_text_reasoning", [])
                if full_text_reasoning:
                    st.markdown("**Why AI flagged this**")
                    for reason in full_text_reasoning:
                        st.markdown(f"- {reason}")

                full_text_ambiguity = full_text_result.get("full_text_ambiguity_flags", [])
                if full_text_ambiguity:
                    st.markdown("**Ambiguity flags**")
                    for flag in full_text_ambiguity:
                        st.markdown(f"- {flag}")

                manual_review_points = full_text_result.get("manual_review_points", [])
                if manual_review_points:
                    st.markdown("**Manual review points**")
                    for item in manual_review_points:
                        st.markdown(f"- {item}")
                else:
                    st.markdown("**Manual review points:** None")

        show_text = st.checkbox(
            f"Show bill text for {bill_state} {bill_number}",
            key=text_checkbox_key
        )
        st.caption("Expected API cost: up to 2 calls (1 bill details lookup + 1 bill text lookup)")

        if show_text:
            details = get_bill_details(bill_id, API_KEY)
            latest_text_record = get_latest_text_record(details, API_KEY)
            full_text = extract_full_bill_text(latest_text_record)
            bill_text_date = latest_text_record.get("date", "Unknown date")

            st.markdown("**Bill Text Metadata**")
            st.markdown(f"- Bill text date: {bill_text_date}")
            st.markdown(f"- Bill text type: {latest_text_record.get('type', 'Unknown')}")
            st.markdown(f"- Bill text mime: {latest_text_record.get('mime', 'Unknown')}")

            st.text_area(
                label=f"Bill text for {bill_state} {bill_number}",
                value=full_text,
                height=500,
                key=f"bill_text_viewer_{bill_id}_{context_suffix}" if context_suffix else f"bill_text_viewer_{bill_id}"
            )


def run_general_search():
    reset_all_pagination()
    st.session_state.general_search_ran = True
    st.session_state.focus_search_ran = False
    st.session_state.precision_search_ran = False
    st.session_state.status_filter_ran = False

    st.session_state.bills = []
    st.session_state.base_results = []
    st.session_state.second_layer_results = []
    st.session_state.third_layer_results = []
    st.session_state.status_filtered_results = []
    st.session_state.prepared_export_data = None
    st.session_state.prepared_export_count = 0
    clear_ai_scores()
    st.session_state.results_displayed_expanded = False
    st.session_state.results_cart_expanded = False

    selected_jurisdictions = get_active_jurisdictions()
    first_keywords = parse_keywords(st.session_state.get("first_filter_text", ""))

    if not selected_jurisdictions:
        st.session_state["ui_message_type"] = "warning"
        st.session_state["ui_message_text"] = "Please enter at least one valid jurisdiction, or use the nationwide option."
        return

    combined_bills = []
    jurisdictions_with_active_sessions = []
    jurisdictions_without_active_sessions = []

    for jurisdiction in selected_jurisdictions:
        session_id, session_name = get_active_session(jurisdiction, API_KEY)

        if not session_id:
            jurisdictions_without_active_sessions.append(jurisdiction)
            continue

        display_name = JURISDICTION_OPTIONS.get(jurisdiction, jurisdiction)
        jurisdictions_with_active_sessions.append(f"{jurisdiction} ({display_name} — {session_name})")
        jurisdiction_bills = get_master_list(session_id, API_KEY)

        for bill in jurisdiction_bills:
            bill["search_state"] = jurisdiction

        combined_bills.extend(jurisdiction_bills)

    deduped_bills = []
    seen_bill_ids = set()
    for bill in combined_bills:
        bill_id = bill.get("bill_id")
        if bill_id not in seen_bill_ids:
            deduped_bills.append(bill)
            seen_bill_ids.add(bill_id)

    filtered = apply_filter(deduped_bills, first_keywords)

    st.session_state.base_results = filtered
    st.session_state.bills = filtered

    if jurisdictions_with_active_sessions and jurisdictions_without_active_sessions:
        st.session_state["ui_message_type"] = "info"
        st.session_state["ui_message_text"] = (
            f"Using active sessions for: {', '.join(jurisdictions_with_active_sessions)}. "
            f"No active regular session found for: {', '.join(jurisdictions_without_active_sessions)}."
        )
    elif jurisdictions_with_active_sessions:
        st.session_state["ui_message_type"] = "success"
        st.session_state["ui_message_text"] = (
            f"Using active sessions for: {', '.join(jurisdictions_with_active_sessions)}"
        )
    else:
        st.session_state["ui_message_type"] = "error"
        st.session_state["ui_message_text"] = "No active regular sessions found for the selected jurisdictions."


def run_focus_search():
    if not st.session_state.base_results:
        st.session_state["ui_message_type"] = "warning"
        st.session_state["ui_message_text"] = "Run the General Search first."
        return

    reset_all_pagination()
    st.session_state.focus_search_ran = True
    st.session_state.precision_search_ran = False
    st.session_state.status_filter_ran = False
    st.session_state.prepared_export_data = None
    st.session_state.prepared_export_count = 0
    clear_ai_scores()
    st.session_state.results_displayed_expanded = False
    st.session_state.results_cart_expanded = False

    second_keywords = parse_keywords(st.session_state.get("second_filter_text", ""))
    second_filtered = apply_filter(st.session_state.base_results, second_keywords)

    st.session_state.second_layer_results = second_filtered
    st.session_state.third_layer_results = []
    st.session_state.status_filtered_results = []
    st.session_state.bills = second_filtered
    st.session_state["ui_message_type"] = "info"
    st.session_state["ui_message_text"] = "Focus Search applied."


def run_precision_search():
    if not st.session_state.second_layer_results:
        st.session_state["ui_message_type"] = "warning"
        st.session_state["ui_message_text"] = "Run the Focus Search first."
        return

    reset_all_pagination()
    st.session_state.precision_search_ran = True
    st.session_state.status_filter_ran = False
    st.session_state.prepared_export_data = None
    st.session_state.prepared_export_count = 0
    clear_ai_scores()
    st.session_state.results_displayed_expanded = False
    st.session_state.results_cart_expanded = False

    third_keywords = parse_keywords(st.session_state.get("third_filter_text", ""))
    third_filtered = apply_filter(st.session_state.second_layer_results, third_keywords)

    st.session_state.third_layer_results = third_filtered
    st.session_state.status_filtered_results = []
    st.session_state.bills = third_filtered
    st.session_state["ui_message_type"] = "info"
    st.session_state["ui_message_text"] = "Precision Search applied."


def run_status_search():
    source_bills = get_status_filter_source()
    if not source_bills:
        st.session_state["ui_message_type"] = "warning"
        st.session_state["ui_message_text"] = "Run the General Search first."
        return

    reset_all_pagination()
    st.session_state.status_filter_ran = True
    st.session_state.prepared_export_data = None
    st.session_state.prepared_export_count = 0
    clear_ai_scores()
    st.session_state.results_displayed_expanded = False
    st.session_state.results_cart_expanded = False

    selected_status_labels = st.session_state.get("selected_status_labels", [])
    status_filtered = apply_status_filter(source_bills, selected_status_labels)
    st.session_state.status_filtered_results = status_filtered
    st.session_state.bills = status_filtered
    st.session_state["ui_message_type"] = "info"
    st.session_state["ui_message_text"] = "Bill Status filter applied."


def set_active_page(page_name):
    st.session_state["active_page"] = page_name
    sidebar_label = next((label for label, value in PAGE_OPTIONS.items() if value == page_name), "Home")
    st.session_state["sidebar_page_navigation"] = sidebar_label


def render_app_header(title_text, subtitle_text=None):
    st.image("nlihc_logo.svg", width=220)
    st.markdown(f"## {title_text}")
    if subtitle_text:
        st.caption(subtitle_text)


def render_home_page():
    render_app_header("NLIHC Database Update Tools")
    st.markdown("")

    card_col1, card_col2 = st.columns(2, gap="large")

    with card_col1:
        with st.container(border=True):
            st.markdown("### Tenant Protections Database")
            st.markdown("""<div style="display:flex;justify-content:center;margin:0.5rem 0 0.85rem 0;"><div style="background-color:#d1fae5;color:#065f46;padding:0.35rem 0.9rem;border-radius:999px;font-weight:700;text-align:center;display:inline-block;">Active</div></div>""", unsafe_allow_html=True)
            st.button(
                "Launch Tool",
                key="launch_tenant_protections_tool",
                on_click=set_active_page,
                args=("tenant_protections",),
                use_container_width=True,
            )

    with card_col2:
        with st.container(border=True):
            st.markdown("### Housing Trust Fund")
            st.markdown("""<div style="display:flex;justify-content:center;margin:0.5rem 0 0.85rem 0;"><div style="background-color:#d1fae5;color:#065f46;padding:0.35rem 0.9rem;border-radius:999px;font-weight:700;text-align:center;display:inline-block;">Active</div></div>""", unsafe_allow_html=True)
            st.button(
                "Launch Tool",
                key="launch_housing_trust_fund_tool",
                on_click=set_active_page,
                args=("housing_trust_fund",),
                use_container_width=True,
            )


def render_placeholder_page(page_title):
    render_app_header("Tenant Protections Database")
    st.markdown(f"### {page_title}")


def render_housing_trust_fund_page():
    render_app_header("Housing Trust Fund Database")
    render_housing_trust_fund_tool_intro()

    st.markdown("## Web Extraction Tool")
    render_htf_government_websites_layer()

def render_tenant_protections_page():
    render_app_header("Tenant Protections Database")
    left_col, right_col = st.columns([4, 1], gap="large")

    with left_col:
        all_mode_active = st.session_state.get("all_jurisdictions_mode", False)

        st.text_input(
            "Select jurisdiction(s) (comma separated codes or names)",
            key="jurisdiction_text",
            placeholder="Example: NY, CA, US",
            disabled=all_mode_active
        )

        current_jurisdictions = get_active_jurisdictions()

        with st.expander("Jurisdiction Options", expanded=st.session_state.open_jurisdiction_expander):
            st.caption("Click a jurisdiction to add or remove it from the field above, or use subgroup actions.")

            for region_name, subgroups in JURISDICTION_GROUPS.items():
                region_codes = [code for subgroup_codes in subgroups.values() for code in subgroup_codes]
                region_selected_count = sum(1 for code in region_codes if code in current_jurisdictions)
                region_total_count = len(region_codes)
                region_prefix = "✅ " if region_selected_count > 0 else ""

                with st.expander(f"{region_prefix}{region_name} ({region_selected_count}/{region_total_count})", expanded=False):
                    for subgroup_name, codes in subgroups.items():
                        subgroup_selected_count = sum(1 for code in codes if code in current_jurisdictions)
                        subgroup_total_count = len(codes)
                        subgroup_prefix = "✅ " if subgroup_selected_count > 0 else ""

                        with st.expander(f"{subgroup_prefix}{subgroup_name} ({subgroup_selected_count}/{subgroup_total_count})", expanded=False):
                            action_col1, action_col2, action_col3 = st.columns([1.1, 1.1, 2.3])
                            with action_col1:
                                st.button(
                                    "Select All",
                                    key=f"select_all_{region_name}_{subgroup_name}",
                                    on_click=add_jurisdiction_group,
                                    args=(codes,),
                                    use_container_width=True
                                )
                            with action_col2:
                                st.button(
                                    "Deselect All",
                                    key=f"deselect_all_{region_name}_{subgroup_name}",
                                    on_click=remove_jurisdiction_group,
                                    args=(codes,),
                                    use_container_width=True
                                )
                            with action_col3:
                                st.caption(f"Manage all jurisdictions in {subgroup_name}")

                            cols = st.columns(2)
                            for idx, code in enumerate(codes):
                                with cols[idx % 2]:
                                    name = JURISDICTION_OPTIONS[code]
                                    is_selected = code in current_jurisdictions
                                    button_label = f"✅ {code} — {name}" if is_selected else f"{code} — {name}"
                                    st.button(
                                        button_label,
                                        key=f"jurisdiction_option_{region_name}_{subgroup_name}_{code}",
                                        on_click=toggle_jurisdiction,
                                        args=(code,),
                                        use_container_width=True,
                                        disabled=all_mode_active
                                    )

            clear_jur_col1, clear_jur_col2 = st.columns([1.4, 3])
            with clear_jur_col1:
                st.button(
                    "Clear All Selected Jurisdictions",
                    on_click=clear_all_selected_jurisdictions,
                    use_container_width=True,
                    key="clear_all_selected_jurisdictions_button"
                )
            with clear_jur_col2:
                st.caption("Remove every manually selected jurisdiction and re-enable custom selection.")

        top_jur_col1, top_jur_col2 = st.columns([2.2, 3])
        with top_jur_col1:
            st.button(
                "Search All 50 States, Washington, D.C., and U.S. Congress",
                on_click=activate_all_jurisdictions_mode,
                use_container_width=True,
                key="activate_all_jurisdictions_mode_button"
            )
            st.caption("Expected API cost: up to 104 calls")
        with top_jur_col2:
            if all_mode_active:
                st.success("Nationwide jurisdiction mode is active.")
            else:
                st.caption("Use this to search across every state plus D.C. and Congress.")

        SELECTED_JURISDICTIONS = current_jurisdictions

        st.markdown("### General Search")
        first_filter_input = st.text_input(
            "Enter general search keywords (comma separated)",
            key="first_filter_text",
            on_change=run_general_search
        )
        FIRST_FILTER_KEYWORDS = parse_keywords(first_filter_input)
        st.caption("Click a suggested keyword to add or remove it from the General Search box.")

        selected_layer1_keywords = parse_keywords(st.session_state.first_filter_text)

        for category, phrases in LAYER_1_KEYWORD_CATEGORIES.items():
            selected_count, total_count = get_category_selection_status(phrases, st.session_state.first_filter_text)
            prefix = "✅ " if selected_count > 0 else ""
            expander_label = f"{prefix}{category} ({selected_count}/{total_count})"
            keep_open = st.session_state.open_layer1_category == category

            with st.expander(expander_label, expanded=keep_open):
                cols = st.columns(2)
                for idx, phrase in enumerate(phrases):
                    with cols[idx % 2]:
                        is_selected = phrase.lower() in selected_layer1_keywords
                        button_label = f"✅ {phrase}" if is_selected else phrase
                        st.button(
                            button_label,
                            key=f"layer1_filter_{category}_{phrase}",
                            on_click=toggle_first_filter_keyword,
                            args=(phrase, category)
                        )

        st.button("Run General Search", on_click=run_general_search)
        st.caption("Expected API cost: 2 calls per selected jurisdiction (1 session lookup + 1 bill list lookup)")

        st.markdown("### Focus Search")
        second_filter_input = st.text_input(
            "Enter focus search keywords to narrow the results (comma separated)",
            key="second_filter_text",
            on_change=run_focus_search
        )
        SECOND_FILTER_KEYWORDS = parse_keywords(second_filter_input)

        with st.expander("Focus Search Suggested Keywords", expanded=st.session_state.open_focus_outer):
            st.caption("Click a suggested keyword to add or remove it from the Focus Search box.")
            selected_layer2_keywords = parse_keywords(st.session_state.second_filter_text)

            for category, phrases in LAYER_2_KEYWORD_CATEGORIES.items():
                selected_count, total_count = get_category_selection_status(phrases, st.session_state.second_filter_text)
                prefix = "✅ " if selected_count > 0 else ""
                expander_label = f"{prefix}{category} ({selected_count}/{total_count})"
                keep_open = st.session_state.open_layer2_category == category

                with st.expander(expander_label, expanded=keep_open):
                    cols = st.columns(2)
                    for idx, phrase in enumerate(phrases):
                        with cols[idx % 2]:
                            is_selected = phrase.lower() in selected_layer2_keywords
                            button_label = f"✅ {phrase}" if is_selected else phrase
                            st.button(
                                button_label,
                                key=f"layer2_filter_{category}_{phrase}",
                                on_click=toggle_second_filter_keyword,
                                args=(phrase, category)
                            )

        st.button("Run Focus Search", on_click=run_focus_search)
        st.caption("Expected API cost: 0 calls (local filtering only)")

        st.markdown("### Precision Search")
        third_filter_input = st.text_input(
            "Enter precision search keywords to refine the results further (comma separated)",
            key="third_filter_text",
            on_change=run_precision_search
        )
        THIRD_FILTER_KEYWORDS = parse_keywords(third_filter_input)

        with st.expander("Precision Search Suggested Keywords", expanded=st.session_state.open_precision_outer):
            st.caption("Click a suggested keyword to add or remove it from the Precision Search box.")
            selected_layer3_keywords = parse_keywords(st.session_state.third_filter_text)

            for category, phrases in LAYER_3_KEYWORD_CATEGORIES.items():
                selected_count, total_count = get_category_selection_status(phrases, st.session_state.third_filter_text)
                prefix = "✅ " if selected_count > 0 else ""
                expander_label = f"{prefix}{category} ({selected_count}/{total_count})"
                keep_open = st.session_state.open_layer3_category == category

                with st.expander(expander_label, expanded=keep_open):
                    cols = st.columns(2)
                    for idx, phrase in enumerate(phrases):
                        with cols[idx % 2]:
                            is_selected = phrase.lower() in selected_layer3_keywords
                            button_label = f"✅ {phrase}" if is_selected else phrase
                            st.button(
                                button_label,
                                key=f"layer3_filter_{category}_{phrase}",
                                on_click=toggle_third_filter_keyword,
                                args=(phrase, category)
                            )

        st.button("Run Precision Search", on_click=run_precision_search)
        st.caption("Expected API cost: 0 calls (local filtering only)")

        st.markdown("### Bill Status")
        st.pills(
            "Select bill statuses to filter results",
            options=list(BILL_STATUS_OPTIONS.values()),
            default=st.session_state.selected_status_labels,
            selection_mode="multi",
            key="selected_status_labels",
        )

        st.button("Run Bill Status Filter", on_click=run_status_search)
        st.caption("Expected API cost: 0 calls (local filtering only)")

        st.button("Clear Filters and Results", on_click=clear_filters_and_results)

        if st.session_state["ui_message_text"]:
            message_type = st.session_state.get("ui_message_type", "info")
            message_text = st.session_state.get("ui_message_text", "")

            if message_type == "success":
                st.success(message_text)
            elif message_type == "warning":
                st.warning(message_text)
            elif message_type == "error":
                st.error(message_text)
            else:
                st.info(message_text)

        highlight_terms = FIRST_FILTER_KEYWORDS + SECOND_FILTER_KEYWORDS + THIRD_FILTER_KEYWORDS

        selected_bill_ids = set(get_selected_bill_ids_in_current_results(st.session_state.bills))
        selected_bill_ids_global = set(get_selected_bill_ids_global())

        display_pool = [bill for bill in st.session_state.bills if bill.get("bill_id") not in selected_bill_ids]
        cart_pool = [bill for bill in st.session_state.bills if bill.get("bill_id") in selected_bill_ids]

        display_pool_filtered = filter_bills_by_ai_score(display_pool)
        display_sorted = sort_bills(display_pool_filtered, st.session_state.display_sort_option)
        cart_sorted = sort_bills(cart_pool, st.session_state.cart_sort_option)

        display_page = paginate_bills(
            display_sorted,
            int(st.session_state.display_results_per_page),
            st.session_state.display_current_page
        )
        st.session_state.display_current_page = display_page["current_page"]

        cart_page = paginate_bills(
            cart_sorted,
            int(st.session_state.cart_results_per_page),
            st.session_state.cart_current_page
        )
        st.session_state.cart_current_page = cart_page["current_page"]

        st.markdown("### Selection Summary")
        summary_col1, summary_col2 = st.columns([1, 1])
        with summary_col1:
            st.metric("Selected bills", len(selected_bill_ids_global))
        with summary_col2:
            st.metric("Current displayed results", len(display_pool_filtered))

        filter_col1, filter_col2, filter_col3, filter_col4 = st.columns(4)
        with filter_col1:
            st.markdown("**General Search**")
            st.caption(format_filter_value(FIRST_FILTER_KEYWORDS))
        with filter_col2:
            st.markdown("**Focus Search**")
            st.caption(format_filter_value(SECOND_FILTER_KEYWORDS))
        with filter_col3:
            st.markdown("**Precision Search**")
            st.caption(format_filter_value(THIRD_FILTER_KEYWORDS))
        with filter_col4:
            st.markdown("**Bill Status**")
            st.caption(format_filter_value(st.session_state.selected_status_labels))

        st.markdown("### AI Scoring Summary")
        if st.session_state.get("ai_scoring_ran", False):
            ai_summary_col1, ai_summary_col2 = st.columns([1, 1])
            with ai_summary_col1:
                st.metric("Bills scored", st.session_state.get("ai_last_scored_count", 0))
            with ai_summary_col2:
                st.metric("Minimum score filter", st.session_state.get("ai_score_threshold", 0))
        else:
            st.caption("AI relevance scoring has not been run yet.")

        st.markdown("### Results")

        with st.expander(
            f"Displayed Bills ({len(display_pool_filtered)})",
            expanded=st.session_state.results_displayed_expanded
        ):
            controls_col1, controls_col2 = st.columns([6, 3], gap="small")
            with controls_col1:
                st.pills(
                    "Sort results by",
                    options=SORT_OPTIONS,
                    default=st.session_state.display_sort_option,
                    selection_mode="single",
                    key="display_sort_option",
                )
            with controls_col2:
                st.markdown(
                    """
                    <style>
                    .results-per-page-center-display label {
                        text-align: center !important;
                        width: 100%;
                        display: block;
                    }
                    </style>
                    <div class="results-per-page-center-display">
                    """,
                    unsafe_allow_html=True,
                )
                st.pills(
                    "Results per page",
                    options=RESULTS_PER_PAGE_OPTIONS,
                    default=st.session_state.display_results_per_page,
                    selection_mode="single",
                    key="display_results_per_page",
                )
                st.markdown("</div>", unsafe_allow_html=True)

            st.markdown("#### AI Relevance Scoring")
            st.text_area(
                "Tenant protections relevance definition",
                key="tenant_relevance_definition",
                height=180,
                help="This definition is pre-filled but can be edited before running AI scoring."
            )

            provider_col1, provider_col2, provider_col3 = st.columns([1, 1.4, 1.2])
            with provider_col1:
                st.selectbox(
                    "Scoring provider",
                    options=["Mock", "Ollama"],
                    key="ai_provider"
                )
            with provider_col2:
                if st.session_state.ai_provider == "Ollama":
                    st.text_input(
                        "Ollama base URL",
                        key="ollama_base_url",
                        help="Default local Ollama API URL."
                    )
                else:
                    st.text_input(
                        "Ollama base URL",
                        key="ollama_base_url",
                        disabled=True
                    )
            with provider_col3:
                if st.session_state.ai_provider == "Ollama":
                    st.text_input(
                        "Ollama model name",
                        key="ollama_model_name",
                        help="Example: gemma3"
                    )
                else:
                    st.text_input(
                        "Ollama model name",
                        key="ollama_model_name",
                        disabled=True
                    )

            ai_col1, ai_col2, ai_col3 = st.columns([1.4, 1, 1.2])
            with ai_col1:
                score_displayed_clicked = st.button(
                    "Score All Displayed Bills",
                    use_container_width=True,
                    key="score_all_displayed_bills_button"
                )
            with ai_col2:
                st.number_input(
                    "Minimum score",
                    min_value=0,
                    max_value=100,
                    step=5,
                    key="ai_score_threshold"
                )
            with ai_col3:
                st.checkbox(
                    "Show only bills above minimum score",
                    key="ai_show_only_above_threshold"
                )

            if st.session_state.ai_provider == "Ollama":
                st.caption("Ollama runs locally on your machine. Scoring speed depends on your local model and hardware.")
            else:
                st.caption("Mock scoring uses keyword-based rules so you can compare non-LLM scoring against Ollama results.")

            if score_displayed_clicked:
                if not display_pool:
                    st.session_state["ui_message_type"] = "warning"
                    st.session_state["ui_message_text"] = "No displayed bills available to score."
                elif st.session_state.ai_provider == "Ollama" and (not st.session_state.ollama_base_url.strip() or not st.session_state.ollama_model_name.strip()):
                    st.session_state["ui_message_type"] = "warning"
                    st.session_state["ui_message_text"] = "Enter both an Ollama base URL and model name before scoring with Ollama."
                else:
                    start_time = time.perf_counter()
                    if st.session_state.ai_provider == "Ollama":
                        with st.spinner("Scoring displayed bills with Ollama...", show_time=True):
                            run_ai_scoring_on_displayed_bills(display_pool)
                    else:
                        run_ai_scoring_on_displayed_bills(display_pool)
                    st.session_state["ollama_display_last_run_seconds"] = round(time.perf_counter() - start_time, 2) if st.session_state.ai_provider == "Ollama" else st.session_state.get("ollama_display_last_run_seconds")
                    st.session_state["results_displayed_expanded"] = True

            st.subheader(f"Displayed bills: {len(display_pool_filtered)}")
            if display_page["total_results"] > 0:
                st.write("Preview the matching bills below:")
                for bill in display_page["page_bills"]:
                    render_bill_expander(bill, highlight_terms, context_suffix="display")
            else:
                st.caption("No displayed bills yet.")

            nav_col1, nav_col2, nav_col3 = st.columns([1, 2, 1])
            with nav_col1:
                st.button(
                    "Previous",
                    on_click=go_previous_display_page,
                    disabled=display_page["current_page"] == 1,
                    use_container_width=True,
                    key="display_prev"
                )
            with nav_col2:
                if display_page["total_results"] > 0:
                    show_text = f"Showing {display_page['start_idx'] + 1}-{display_page['end_idx']} of {display_page['total_results']} bills"
                else:
                    show_text = "No bills to display"
                st.markdown(
                    f"<div style='text-align:center; padding-top:0.4rem;'>"
                    f"{show_text}<br>"
                    f"Page {display_page['current_page']} of {display_page['total_pages']}"
                    f"</div>",
                    unsafe_allow_html=True,
                )
            with nav_col3:
                st.button(
                    "Next",
                    on_click=go_next_display_page,
                    args=(display_page["total_pages"],),
                    disabled=display_page["current_page"] == display_page["total_pages"],
                    use_container_width=True,
                    key="display_next"
                )

        with st.expander(
            f"Download Cart ({len(cart_pool)})",
            expanded=st.session_state.results_cart_expanded
        ):
            cart_controls_col1, cart_controls_col2 = st.columns([6, 3], gap="small")
            with cart_controls_col1:
                st.pills(
                    "Sort results by",
                    options=SORT_OPTIONS,
                    default=st.session_state.cart_sort_option,
                    selection_mode="single",
                    key="cart_sort_option",
                )
            with cart_controls_col2:
                st.markdown(
                    """
                    <style>
                    .results-per-page-center-cart label {
                        text-align: center !important;
                        width: 100%;
                        display: block;
                    }
                    </style>
                    <div class="results-per-page-center-cart">
                    """,
                    unsafe_allow_html=True,
                )
                st.pills(
                    "Results per page",
                    options=RESULTS_PER_PAGE_OPTIONS,
                    default=st.session_state.cart_results_per_page,
                    selection_mode="single",
                    key="cart_results_per_page",
                )
                st.markdown("</div>", unsafe_allow_html=True)

            clear_col1, clear_col2 = st.columns([1.5, 3])
            with clear_col1:
                st.button(
                    "Clear Selected Bills",
                    on_click=clear_selected_bills,
                    use_container_width=True,
                    key="clear_selected_bills_button"
                )
            with clear_col2:
                st.markdown(f"**{len(selected_bill_ids_global)} bill(s) currently selected**")

            full_text_col1, full_text_col2 = st.columns([1.8, 3], gap="small")
            with full_text_col1:
                run_full_text_clicked = st.button(
                    "Run Full-Text AI Review for Download Cart",
                    use_container_width=True,
                    key="run_full_text_ai_review_button"
                )
            with full_text_col2:
                st.markdown(f"**{len(cart_pool)} bill(s) currently in the full-text review queue**")

            st.caption("Expected LegiScan API cost: up to 2 calls per selected bill for full-text retrieval.")
            if st.session_state.ai_provider == "Ollama":
                st.caption("Expected AI cost: local Ollama runtime only. Full-text review may take noticeably longer than title/description scoring.")
            else:
                st.caption("Mock full-text review uses keyword-based rules so you can compare non-LLM review against Ollama results.")

            if run_full_text_clicked:
                if not cart_pool:
                    st.session_state["ui_message_type"] = "warning"
                    st.session_state["ui_message_text"] = "No bills are currently in the Download Cart for full-text AI review."
                elif st.session_state.ai_provider == "Ollama" and (not st.session_state.ollama_base_url.strip() or not st.session_state.ollama_model_name.strip()):
                    st.session_state["ui_message_type"] = "warning"
                    st.session_state["ui_message_text"] = "Enter both an Ollama base URL and model name before running full-text AI review."
                else:
                    start_time = time.perf_counter()
                    if st.session_state.ai_provider == "Ollama":
                        with st.spinner("Running full-text AI review for download cart with Ollama...", show_time=True):
                            run_full_text_ai_review_on_cart(cart_pool)
                    else:
                        run_full_text_ai_review_on_cart(cart_pool)
                    st.session_state["ollama_full_text_last_run_seconds"] = round(time.perf_counter() - start_time, 2) if st.session_state.ai_provider == "Ollama" else st.session_state.get("ollama_full_text_last_run_seconds")
                    st.session_state["results_cart_expanded"] = True

            st.subheader(f"Bills in cart: {len(cart_pool)}")

            if cart_page["total_results"] > 0:
                st.write("Review the selected bills below:")

                for bill in cart_page["page_bills"]:
                    render_bill_expander(bill, highlight_terms, context_suffix="cart")

                cart_nav_col1, cart_nav_col2, cart_nav_col3 = st.columns([1, 2, 1])
                with cart_nav_col1:
                    st.button(
                        "Previous",
                        on_click=go_previous_cart_page,
                        disabled=cart_page["current_page"] == 1,
                        use_container_width=True,
                        key="cart_prev"
                    )
                with cart_nav_col2:
                    cart_show_text = f"Showing {cart_page['start_idx'] + 1}-{cart_page['end_idx']} of {cart_page['total_results']} bills"
                    st.markdown(
                        f"<div style='text-align:center; padding-top:0.4rem;'>"
                        f"{cart_show_text}<br>"
                        f"Page {cart_page['current_page']} of {cart_page['total_pages']}"
                        f"</div>",
                        unsafe_allow_html=True,
                    )
                with cart_nav_col3:
                    st.button(
                        "Next",
                        on_click=go_next_cart_page,
                        args=(cart_page["total_pages"],),
                        disabled=cart_page["current_page"] == cart_page["total_pages"],
                        use_container_width=True,
                        key="cart_next"
                    )
            else:
                st.caption("No bills in the cart yet.")

        st.markdown("### Export")

        include_full_text = st.checkbox("Include full bill text as separate Excel tabs for selected bills")

        if include_full_text:
            st.caption("Expected API cost for export: up to 2 calls per selected bill")
        else:
            st.caption("Expected API cost for export: up to 1 call per selected bill")

        export_selected_ids = get_selected_bill_ids_in_current_results(st.session_state.bills)
        export_selected_set = set(export_selected_ids)
        export_sorted = sort_bills(
            [bill for bill in st.session_state.bills if bill.get("bill_id") in export_selected_set],
            st.session_state.cart_sort_option
        )

        prepare_col1, prepare_col2 = st.columns([1.3, 2], gap="small")
        with prepare_col1:
            prepare_clicked = st.button("Prepare Selected Bill Information", use_container_width=True)
        with prepare_col2:
            st.markdown(f"**{len(export_sorted)} bill(s) queued for export**")

        if prepare_clicked:
            if export_sorted:
                prepared_bytes, prepared_count = build_export_package(export_sorted, include_full_text)
                st.session_state.prepared_export_data = prepared_bytes
                st.session_state.prepared_export_count = prepared_count
            else:
                st.session_state.prepared_export_data = None
                st.session_state.prepared_export_count = 0

        download_col1, download_col2 = st.columns([1.3, 2], gap="small")
        with download_col1:
            st.download_button(
                label="Download Excel File",
                data=st.session_state.prepared_export_data or b"",
                file_name="selected_bill_details.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                disabled=st.session_state.prepared_export_data is None,
                use_container_width=True,
            )
        with download_col2:
            st.markdown(f"**{st.session_state.prepared_export_count} bill(s) in current export file**")

        st.markdown("---")
        render_tenant_word_report_export_controls(export_sorted)

    with right_col:
        st.markdown("### Search Status")

        if st.session_state.general_search_ran:
            st.metric("General Search", len(st.session_state.base_results))
        else:
            st.caption("General Search has not been run yet.")

        if st.session_state.focus_search_ran:
            st.metric("Focus Search", len(st.session_state.second_layer_results))
        else:
            st.caption("Run Focus Search to narrow the results.")

        if st.session_state.precision_search_ran:
            st.metric("Precision Search", len(st.session_state.third_layer_results))
        else:
            st.caption("Run Precision Search to refine the results.")

        if st.session_state.status_filter_ran:
            st.metric("Bill Status", len(st.session_state.status_filtered_results))
        else:
            st.caption("Run Bill Status to filter by legislative status.")

        st.markdown("---")
        st.markdown("### Current Filters")
        if st.session_state.get("all_jurisdictions_mode", False):
            st.markdown("**Jurisdictions:** All 50 states, Washington, D.C., and U.S. Congress")
        else:
            st.markdown(f"**Jurisdictions:** {format_filter_value(SELECTED_JURISDICTIONS)}")
        st.markdown(f"**General Search:** {format_filter_value(FIRST_FILTER_KEYWORDS)}")
        st.markdown(f"**Focus Search:** {format_filter_value(SECOND_FILTER_KEYWORDS)}")
        st.markdown(f"**Precision Search:** {format_filter_value(THIRD_FILTER_KEYWORDS)}")
        st.markdown(f"**Bill Status:** {format_filter_value(st.session_state.selected_status_labels)}")

        st.markdown("---")
        st.markdown("### API Calls")
        st.metric("Total API calls", st.session_state.api_total_calls)
        st.metric("Session lookup", st.session_state.api_calls_session_lookup)
        st.metric("Bill list lookup", st.session_state.api_calls_bill_list_lookup)
        st.metric("Bill details lookup", st.session_state.api_calls_bill_details_lookup)
        st.metric("Bill text lookup", st.session_state.api_calls_bill_text_lookup)

        st.markdown("#### Ollama Timers")
        display_time = st.session_state.get("ollama_display_last_run_seconds")
        full_text_time = st.session_state.get("ollama_full_text_last_run_seconds")
        timer_col1, timer_col2 = st.columns(2)
        with timer_col1:
            st.markdown("**Pass 1 Review**")
            if display_time is None:
                st.caption("Not run yet")
            else:
                st.markdown(f"<div style='font-size:1.4rem; font-weight:600; line-height:1.1;'>{display_time:.2f} sec</div>", unsafe_allow_html=True)
        with timer_col2:
            st.markdown("**Pass 2 Review**")
            if full_text_time is None:
                st.caption("Not run yet")
            else:
                st.markdown(f"<div style='font-size:1.4rem; font-weight:600; line-height:1.1;'>{full_text_time:.2f} sec</div>", unsafe_allow_html=True)


with st.sidebar:
    st.image("nlihc_logo.svg", width=180)
    st.markdown("### Navigation")
    current_page_label = next((label for label, value in PAGE_OPTIONS.items() if value == st.session_state.get("active_page")), "Homepage")
    selected_page_label = st.radio(
        "Go to",
        options=list(PAGE_OPTIONS.keys()),
        index=list(PAGE_OPTIONS.keys()).index(current_page_label),
        key="sidebar_page_navigation",
        label_visibility="collapsed",
    )
    st.session_state["active_page"] = PAGE_OPTIONS[selected_page_label]

if st.session_state["active_page"] == "home":
    render_home_page()
elif st.session_state["active_page"] == "tenant_protections":
    render_tenant_protections_page()
elif st.session_state["active_page"] == "housing_trust_fund":
    render_housing_trust_fund_page()
else:
    render_home_page()
