
from __future__ import annotations

import io
import json
import re
import time
from datetime import datetime
from typing import Any, Dict, List, Tuple

import pandas as pd
import requests
import streamlit as st
from docx import Document


APP_BUILD_ID = "countrywise-evidence-depth-ollama-v6"


# ============================================================
# COUNTRY STRUCTURE
# ============================================================

COUNTRY_MAP: Dict[str, Dict[str, str]] = {
    "North America": {
        "U.S.": "United States",
        "Canada": "Canada",
    },
    "Europe": {
        "Germany": "Germany",
        "UK": "United Kingdom",
        "France": "France",
        "Italy": "Italy",
        "Spain": "Spain",
        "Rest of Europe": (
            "the Netherlands, Switzerland, Poland, Ireland, Ukraine, Austria, Belgium, "
            "the Czech Republic, Denmark, Finland, Greece, Hungary, and other European countries"
        ),
    },
    "Asia-Pacific": {
        "China": "China",
        "India": "India",
        "Japan": "Japan",
        "South Korea": "South Korea",
        "Australia": "Australia",
        "Rest of APAC": (
            "Afghanistan, Bangladesh, Bhutan, Burma, Brunei, Cambodia, Indonesia, Malaysia, "
            "New Zealand, Pakistan, the Philippines, Singapore, Sri Lanka, Taiwan, Thailand, "
            "Vietnam, and other smaller Asia-Pacific countries"
        ),
    },
    "Middle East and Africa": {
        "GCC": "Gulf Cooperation Council countries, including Saudi Arabia, the United Arab Emirates, Qatar, Kuwait, Bahrain and Oman",
        "South Africa": "South Africa",
        "Rest of MEA": (
            "Iran, Iraq, Israel, Jordan, Turkey, Armenia, Azerbaijan, Yemen, Egypt, Nigeria, "
            "Mozambique, Namibia, Uganda, Ethiopia, and other Middle East and African countries"
        ),
    },
    "Latin America": {
        "Brazil": "Brazil",
        "Mexico": "Mexico",
        "Rest of Latin America": (
            "Argentina, Colombia, Chile, Costa Rica, Peru, Ecuador, Paraguay, Uruguay, "
            "Venezuela, Bolivia, and other Latin American countries"
        ),
    },
}

ALL_COUNTRY_ITEMS: List[Tuple[str, str]] = [
    (region, country)
    for region, countries in COUNTRY_MAP.items()
    for country in countries.keys()
]


# ============================================================
# VERIFIED SOURCE BANK
# ============================================================

GLOBAL_VERIFIED_SOURCES = [
    "https://www.sec.gov/edgar/search/",
    "https://www.sec.gov/search-filings",
    "https://www.iea.org/",
    "https://www.iea.org/data-and-statistics",
    "https://www.eia.gov/",
    "https://data.worldbank.org/",
    "https://www.oecd.org/",
    "https://stats.wto.org/",
    "https://comtradeplus.un.org/",
    "https://unctad.org/statistics",
    "https://www.unido.org/resources/statistics",
]

REGION_VERIFIED_SOURCES: Dict[str, List[str]] = {
    "North America": [
        "https://www.energy.gov/newsroom",
        "https://www.eia.gov/",
        "https://www.trade.gov/",
        "https://www.epa.gov/",
        "https://natural-resources.canada.ca/",
        "https://www.cer-rec.gc.ca/en/",
        "https://www150.statcan.gc.ca/n1/en/type/data",
    ],
    "Europe": [
        "https://commission.europa.eu/index_en",
        "https://ec.europa.eu/commission/presscorner/home/en",
        "https://ec.europa.eu/eurostat",
        "https://energy.ec.europa.eu/",
        "https://energy.ec.europa.eu/data-and-analysis_en",
        "https://data.europa.eu/en",
        "https://single-market-economy.ec.europa.eu/index_en",
        "https://transport.ec.europa.eu/index_en",
        "https://climate.ec.europa.eu/index_en",
    ],
    "Asia-Pacific": [
        "https://data.worldbank.org/",
        "https://www.adb.org/",
        "https://www.jetro.go.jp/en/",
        "https://www.austrade.gov.au/",
        "https://www.singstat.gov.sg/",
    ],
    "Middle East and Africa": [
        "https://www.opec.org/",
        "https://www.afdb.org/en",
        "https://www.afreximbank.com/",
        "https://www.statssa.gov.za/",
        "https://www.energy.gov.za/",
    ],
    "Latin America": [
        "https://www.cepal.org/en",
        "https://www.iadb.org/en",
        "https://www.gov.br/mdic/pt-br",
        "https://www.gob.mx/se",
        "https://www.dane.gov.co/",
    ],
}

COUNTRY_VERIFIED_SOURCES: Dict[str, List[str]] = {
    "U.S.": [
        "https://www.sec.gov/edgar/search/",
        "https://www.energy.gov/newsroom",
        "https://www.eia.gov/",
        "https://www.boem.gov/",
        "https://www.bsee.gov/",
        "https://www.noaa.gov/",
        "https://www.trade.gov/",
    ],
    "Canada": [
        "https://natural-resources.canada.ca/",
        "https://www.cer-rec.gc.ca/en/",
        "https://www.cnlopb.ca/",
        "https://www.cnsopb.ns.ca/",
        "https://www150.statcan.gc.ca/n1/en/type/data",
        "https://ised-isde.canada.ca/site/ised/en",
        "https://www.sedarplus.ca/",
        "https://www.tsx.com/",
    ],
    "Germany": [
        "https://www.bmwk.de/Navigation/EN/Home/home.html",
        "https://www.destatis.de/EN/Home/_node.html",
        "https://www.bundesnetzagentur.de/EN/Home/home_node.html",
    ],
    "UK": [
        "https://www.gov.uk/government/organisations/department-for-business-and-trade",
        "https://www.gov.uk/government/organisations/department-for-energy-security-and-net-zero",
        "https://www.ons.gov.uk/",
        "https://www.nstauthority.co.uk/",
        "https://www.londonstockexchange.com/news-article",
    ],
    "France": [
        "https://www.entreprises.gouv.fr/en",
        "https://www.insee.fr/en/accueil",
        "https://www.amf-france.org/en",
    ],
    "Italy": [
        "https://www.mimit.gov.it/en/",
        "https://www.istat.it/en/",
        "https://www.borsaitaliana.it/homepage/homepage.en.htm",
    ],
    "Spain": [
        "https://www.miteco.gob.es/en/",
        "https://www.ine.es/en/",
        "https://www.cnmv.es/portal/home.aspx",
    ],
    "China": [
        "https://english.www.gov.cn/",
        "https://www.ndrc.gov.cn/",
        "https://english.mofcom.gov.cn/",
        "https://www.stats.gov.cn/english/",
        "https://www.sse.com.cn/eng/",
        "https://www.szse.cn/English/",
    ],
    "India": [
        "https://www.pib.gov.in/",
        "https://www.commerce.gov.in/",
        "https://dpiit.gov.in/",
        "https://www.sebi.gov.in/",
        "https://www.bseindia.com/",
        "https://www.nseindia.com/",
        "https://mopng.gov.in/",
        "https://dghindia.gov.in/",
    ],
    "Japan": [
        "https://www.meti.go.jp/english/",
        "https://www.mlit.go.jp/en/",
        "https://www.stat.go.jp/english/",
        "https://www.jpx.co.jp/english/",
        "https://www.jetro.go.jp/en/",
    ],
    "South Korea": [
        "https://www.motie.go.kr/eng/index.do",
        "https://kostat.go.kr/ansk/",
        "https://global.krx.co.kr/",
        "https://www.kotra.or.kr/english/index.do",
    ],
    "Australia": [
        "https://www.industry.gov.au/",
        "https://www.energy.gov.au/",
        "https://www.abs.gov.au/",
        "https://www.asx.com.au/",
        "https://www.nopsema.gov.au/",
    ],
    "GCC": [
        "https://www.moenergy.gov.sa/en",
        "https://www.vision2030.gov.sa/",
        "https://www.tadawulgroup.sa/",
        "https://www.moenr.gov.ae/en/home.aspx",
        "https://www.adx.ae/",
        "https://www.dfm.ae/",
        "https://www.qe.com.qa/",
    ],
    "South Africa": [
        "https://www.dmre.gov.za/",
        "https://www.statssa.gov.za/",
        "https://www.energy.gov.za/",
        "https://www.jse.co.za/",
    ],
    "Brazil": [
        "https://www.gov.br/mdic/pt-br",
        "https://www.gov.br/mme/pt-br",
        "https://www.gov.br/anp/pt-br",
        "https://www.ibge.gov.br/en/home-eng.html",
        "https://www.b3.com.br/en_us/",
    ],
    "Mexico": [
        "https://www.gob.mx/se",
        "https://www.gob.mx/sener",
        "https://www.gob.mx/cnh",
        "https://www.inegi.org.mx/",
        "https://www.bmv.com.mx/en/markets",
    ],
}


COMPANY_HINT_SOURCES = [
    "https://investors.oceaneering.com/",
    "https://www.oceaneering.com/news/",
    "https://investors.technipfmc.com/",
    "https://www.technipfmc.com/media/news/",
    "https://www.subsea7.com/en/investors.html",
    "https://www.subsea7.com/en/media/news.html",
    "https://www.saab.com/newsroom",
    "https://www.saab.com/investors",
    "https://www.forumenergytechnologies.com/news",
    "https://www.f-e-t.com/investors/",
    "https://www.kongsberg.com/maritime/about-us/news-and-media/news-archive/",
    "https://www.kongsberg.com/investor-relations/",
    "https://www.fugro.com/media-centre",
    "https://www.fugro.com/investors",
    "https://www.boskalis.com/news",
    "https://www.boskalis.com/investors",
]


# ============================================================
# BLOCKED SOURCES
# ============================================================

BLOCKED_MARKET_RESEARCH_SOURCES = [
    "marketsandmarkets",
    "markets and markets",
    "fortune business insights",
    "fortunebusinessinsights",
    "grand view research",
    "grandviewresearch",
    "mordor intelligence",
    "mordorintelligence",
    "researchandmarkets",
    "research and markets",
    "global market insights",
    "gminsights",
    "precedence research",
    "precedenceresearch",
    "allied market research",
    "alliedmarketresearch",
    "marketresearch.com",
    "statista",
    "globaldata",
    "technavio",
    "imarc",
    "imarc group",
    "coherent market insights",
    "coherentmarketinsights",
    "verified market research",
    "verifiedmarketresearch",
    "data bridge market research",
    "databridgemarketresearch",
    "the business research company",
    "thebusinessresearchcompany",
    "spherical insights",
    "sphericalinsights",
    "exactitude consultancy",
    "exactitudeconsultancy",
    "future market insights",
    "futuremarketinsights",
    "transparency market research",
    "transparencymarketresearch",
    "rystad energy",
    "rystadenergy",
    "wood mackenzie",
    "woodmac",
]


# ============================================================
# HELPERS
# ============================================================

def init_state() -> None:
    defaults = {
        "outputs": {},
        "queue": [],
        "history": [],
        "logs": [],
        "last_raw_response": "",
    }
    for k, v in defaults.items():
        if k not in st.session_state:
            st.session_state[k] = v


def get_secret(name: str, default: str = "") -> str:
    try:
        value = st.secrets.get(name, default)
        return str(value).strip() if value is not None else default
    except Exception:
        return default


def get_secret_any(names: List[str]) -> str:
    for name in names:
        value = get_secret(name, "")
        if value:
            return value
    return ""


def safe_text(value: Any) -> str:
    return "" if value is None else str(value).strip()


def compact_text(value: str) -> str:
    return re.sub(r"[^a-z0-9.]+", "", value.lower())


def contains_blocked_source(value: Any) -> Tuple[bool, str]:
    text = safe_text(value).lower().replace("-", " ").replace("_", " ")
    compact = compact_text(text)
    for blocked in BLOCKED_MARKET_RESEARCH_SOURCES:
        b = blocked.lower().strip()
        if b and (b in text or compact_text(b) in compact):
            return True, blocked
    return False, ""


def assert_no_blocked_sources(value: Any, context: str) -> None:
    found, blocked = contains_blocked_source(value)
    if found:
        raise RuntimeError(
            f"Blocked market research source detected in {context}: {blocked}. "
            "Regenerate using only official government, regulator, company, filing, stock exchange or industry-body sources."
        )


def unique_list(values: List[str], limit: int | None = None) -> List[str]:
    seen = set()
    out = []
    for v in values:
        s = safe_text(v)
        if s and s not in seen:
            out.append(s)
            seen.add(s)
        if limit and len(out) >= limit:
            break
    return out


def extract_urls(text: str) -> List[str]:
    urls = []
    for token in re.split(r"[\s,\n]+", safe_text(text)):
        token = token.strip()
        if token.startswith("http://") or token.startswith("https://"):
            urls.append(token)
    return unique_list(urls)


def parse_company_names(text: str) -> List[str]:
    return unique_list([x.strip() for x in re.split(r"[,\n;]+", safe_text(text)) if x.strip()], limit=40)


def output_key(region: str, country: str) -> str:
    return f"{region}::{country}".lower()


def make_source_bank(
    region: str,
    country: str,
    extra_urls: str,
    include_company_hint_bank: bool,
) -> List[str]:
    urls = []
    urls.extend(GLOBAL_VERIFIED_SOURCES)
    urls.extend(REGION_VERIFIED_SOURCES.get(region, []))
    urls.extend(COUNTRY_VERIFIED_SOURCES.get(country, []))
    if include_company_hint_bank:
        urls.extend(COMPANY_HINT_SOURCES)
    urls.extend(extract_urls(extra_urls))
    return unique_list(urls, limit=55)


def safe_json_loads(raw: str) -> Dict[str, Any]:
    text = safe_text(raw)
    if not text:
        return {"json_parse_error": "Empty model response"}

    text = re.sub(r"^```(?:json)?", "", text.strip(), flags=re.I).strip()
    text = re.sub(r"```$", "", text.strip()).strip()

    start = text.find("{")
    end = text.rfind("}")
    if start != -1 and end != -1 and end > start:
        text = text[start : end + 1]

    try:
        return json.loads(text)
    except Exception as exc:
        return {"json_parse_error": str(exc), "raw": raw}


def validate_sources(rows: Any) -> List[Dict[str, str]]:
    if not isinstance(rows, list):
        return []

    cleaned = []
    for row in rows:
        if not isinstance(row, dict):
            continue

        joined = " ".join(str(v) for v in row.values())
        found, _ = contains_blocked_source(joined)
        if found:
            continue

        title = safe_text(row.get("title") or row.get("source_title") or row.get("name"))
        url = safe_text(row.get("url") or row.get("source_url") or row.get("link"))
        source_type = safe_text(row.get("source_type") or row.get("type"))
        date = safe_text(row.get("date") or row.get("published_date"))

        if not title and not url:
            continue
        if not url.startswith("http"):
            continue

        cleaned.append(
            {
                "title": title or "Official source",
                "source_type": source_type or "official source",
                "date": date or "NA",
                "url": url,
            }
        )

    return cleaned




def word_count_text(text: str) -> int:
    return len(re.findall(r"\b\w+\b", safe_text(text)))


def count_dated_examples(text: str) -> int:
    patterns = [
        r"\bon\s+\d{1,2}\s+[A-Z][a-z]+\s+20\d{2}\b",
        r"\b\d{1,2}\s+[A-Z][a-z]+\s+20\d{2}\b",
        r"\b(?:January|February|March|April|May|June|July|August|September|October|November|December)\s+20\d{2}\b",
        r"\b20(?:24|25|26)\b",
    ]
    return sum(len(re.findall(p, text)) for p in patterns)


def validate_report_depth(data: Dict[str, Any], market_topic: str, country: str) -> List[str]:
    """Return quality issues that make the country section too generic."""
    issues: List[str] = []
    body = data.get("report_body", []) or data.get("paragraphs", [])
    if isinstance(body, str):
        body = [body]
    body = [safe_text(p) for p in body if safe_text(p)]
    full = "\n\n".join(body)
    lower = full.lower()

    if len(body) < 3:
        issues.append("write at least three developed report-style paragraphs, not a short summary")
    if word_count_text(full) < 320:
        issues.append("expand the analysis to at least 320 words across flowing paragraphs")
    if count_dated_examples(full) < 2:
        issues.append("include at least two dated, official recent examples inside the prose")

    generic_bad = [
        "is driven by the need",
        "growing demand for",
        "major companies involved include",
        "the government has also been actively supporting",
        "industry reports",
        "several initiatives and funding programs",
        "recent developments include the deployment",
    ]
    for phrase in generic_bad:
        if phrase in lower:
            issues.append(f"avoid generic phrase: {phrase}")

    if "include oceaneering" in lower or "include technipfmc" in lower or "include subsea" in lower:
        if not any(x in lower for x in ["contract", "vessel", "gulf of mexico", "field", "project", "deployment", "inspection", "subsea", "operator"]):
            issues.append("explain why each named company/operator matters in the selected country")

    sources = data.get("sources_used", [])
    if isinstance(sources, list) and len(sources) < 3:
        issues.append("use at least three official sources when evidence exists")
    for s in sources if isinstance(sources, list) else []:
        url = safe_text(s.get("url") if isinstance(s, dict) else "")
        title = safe_text(s.get("title") if isinstance(s, dict) else "")
        if url and "example.com" in url:
            issues.append("remove fabricated placeholder source URLs")
        if "industry report" in title.lower():
            issues.append("do not use industry reports as sources")

    return unique_list(issues, limit=10)


def build_quality_retry_prompt(original_prompt: str, issues: List[str]) -> str:
    issue_text = "\n".join([f"- {x}" for x in issues])
    return original_prompt + """

QUALITY RETRY REQUIRED:
The previous draft was rejected because it was too generic or weak:
{issue_text}

Rewrite from scratch. Make it resemble the uploaded report's country analysis style:
- 3 to 5 substantial prose paragraphs after the heading.
- Blend demand drivers, projects, operators, policy, investments, contracts and launches into the narrative.
- Use specific named projects/operators/agencies/assets where official evidence supports them.
- Include dated examples inside prose.
- Do not fabricate exact press release titles or deep URLs. If the exact page is not verified, use the official organisation root/news/investor page from the source anchors and state the development cautiously.
- No tables, no bullet lists, no generic filler.
Return strict JSON only in the same schema.
""".format(issue_text=issue_text)

def clean_narrative(value: Any) -> str:
    text = safe_text(value)
    text = re.sub(r"^\s*paragraph\s*\d+\s*[:.\-–]\s*", "", text, flags=re.I).strip()
    # Remove accidental markdown table rows.
    lines = []
    for line in text.splitlines():
        stripped = line.strip()
        if stripped.startswith("|") and stripped.endswith("|"):
            continue
        lines.append(line)
    return "\n".join(lines).strip()


def clean_output(data: Dict[str, Any], region: str, country: str, coverage: str, provider: str, source_bank: List[str]) -> Dict[str, Any]:
    if not isinstance(data, dict):
        data = {}

    data.setdefault("region", region)
    data.setdefault("country", country)
    data.setdefault("coverage", coverage)

    heading = clean_narrative(data.get("report_heading")) or f"{country} Market Analysis"
    body = data.get("report_body", [])
    if isinstance(body, str):
        body = [p.strip() for p in re.split(r"\n\s*\n+", body) if p.strip()]
    if not isinstance(body, list):
        body = []

    cleaned_body = [clean_narrative(p) for p in body if clean_narrative(p)]

    if not cleaned_body:
        fallback_fields = [
            data.get("country_market_analysis"),
            data.get("recent_developments"),
            data.get("major_companies_projects_or_operators"),
            data.get("demand_drivers_and_applications"),
            data.get("policy_and_regulatory_updates"),
            data.get("company_investments_collaborations_contracts_and_launches"),
        ]
        cleaned_body = [clean_narrative(x) for x in fallback_fields if clean_narrative(x)]

    segment_lenses = data.get("segment_lenses", [])
    if isinstance(segment_lenses, str):
        segment_lenses = [x.strip("-• ").strip() for x in segment_lenses.splitlines() if x.strip()]
    if not isinstance(segment_lenses, list):
        segment_lenses = []

    cleaned = {
        "region": region,
        "country": country,
        "coverage": coverage,
        "topic_category": safe_text(data.get("topic_category")) or "Other",
        "market_definition": clean_narrative(data.get("market_definition")),
        "segment_lenses": [safe_text(x) for x in segment_lenses if safe_text(x)],
        "report_heading": heading,
        "report_body": cleaned_body,
        "country_market_analysis": cleaned_body[0] if cleaned_body else "",
        "paragraph": cleaned_body[0] if cleaned_body else "",
        "paragraphs": cleaned_body,
        "recent_developments": "",
        "major_companies_projects_or_operators": "",
        "demand_drivers_and_applications": "",
        "policy_and_regulatory_updates": "",
        "company_investments_collaborations_contracts_and_launches": "",
        "source_basis": "",
        "research_notes": clean_narrative(data.get("research_notes")),
        "sources_used": validate_sources(data.get("sources_used") or data.get("official_sources") or []),
        "provider": provider,
        "generated_at": datetime.now().isoformat(timespec="seconds"),
        "source_anchors_used": source_bank,
    }

    assert_no_blocked_sources(cleaned, "cleaned output")
    return cleaned


# ============================================================
# PROMPT
# ============================================================

def build_prompt(
    *,
    market_topic: str,
    region: str,
    country: str,
    coverage: str,
    company_names: List[str],
    source_bank: List[str],
    paragraph_count: int,
    word_count: int,
) -> str:
    company_hint = ""
    if company_names:
        company_hint = "\n".join([f"- {c}" for c in company_names])

    source_bank_text = "\n".join([f"- {u}" for u in source_bank])
    current_year = datetime.now().year
    recent_years = f"{current_year - 2}, {current_year - 1}, and {current_year}"

    return f"""
You are an investor-facing market report analyst writing a country analysis section in the same structure as a professional regional market report.

Market/topic:
{market_topic}

Selected country/bucket:
{country}

Region context:
{region}

Coverage:
{coverage}

Priority official source/search anchors:
{source_bank_text}

Company search hints, if relevant:
{company_hint or "No user-provided companies. Identify companies, agencies, projects, operators, contracts and developments only when official evidence supports them."}

Required output style:
- Start with a heading in this exact format: "{country} {market_topic} Analysis".
- Then write flowing report-style prose, like a country analysis section in a regional market report.
- Do not create tables.
- Do not use bullet lists in the final report body.
- Do not use separate labelled sections such as Recent Developments, Demand Drivers, Policy Updates, Products, News, or Source Basis.
- Do not label paragraphs as Paragraph 1, Paragraph 2, or Paragraph 3.
- Include specific dated examples inside the prose using wording such as "For instance, on 07 March 2025..." or "On 13 February 2026...".
- The result should look like the shared report style: country heading, 3-5 developed cohesive paragraphs, then official sources only inside the app's source list.
- Do not write short standalone sentences. Each paragraph must contain specific country evidence and explain its relevance to the selected topic.
- Avoid shallow wording such as "the market is driven by...", "major companies include...", or "the government supports..." unless followed by specific country-level evidence.

Core workflow you must follow before writing:
1. Identify the topic category.
2. Define the practical market boundary.
3. Identify the relevant segment lenses for this topic.
4. Select only country-specific evidence that is relevant to the selected topic.
5. Write a country narrative using those lenses.
6. Keep verified-source mode active.
7. Block market research websites.
8. Avoid market size and forecast content.

Topic relevance rules:
- Infrastructure/construction topics: focus on project type, infrastructure type, component, technology level, operators, public funding, concessions, modernisation, brownfield expansion, greenfield development, electrification and automation.
- Equipment/technology topics: focus on manufacturers, suppliers, product launches, technology deployments, certifications, applications, end users, procurement, contracts and service providers.
- Energy/offshore topics: focus on field development, offshore wind, subsea activity, inspection and maintenance, operators, vessels, licensing, regulators, engineering contractors and service contracts.
- Healthcare/pharmaceutical topics: focus on regulation, clinical activity, adoption, hospitals/providers, pharmaceutical sponsors, contract research organisations, digital platforms, reimbursement and compliance.
- Consumer/product topics: focus on brand launches, distribution, retail/e-commerce activity, consumer demand, regulation, product positioning and company expansion.
- If the topic does not fit these groups, infer the most relevant market structure from the topic.

Strict country relevance:
- Every paragraph must be about the selected country/bucket and selected topic.
- Do not write generic global statements.
- Do not mention companies unless their role is connected to the selected country/topic.
- Do not say "major companies include" without explaining why those companies matter in the selected country.
- Do not invent contracts, investments, launches, products or projects.
- If evidence is limited, say so briefly, but still explain adjacent official evidence relevant to the selected country/topic.

Strict recency requirement:
- Prioritise recent developments from {recent_years}.
- Use exact dates or month/year wherever available.
- Use older evidence only when it remains directly relevant and clearly label the year.
- Search for official/company items using terms such as latest news, press release, launch, product, contract, award, partnership, collaboration, investment, facility, project, regulatory update, policy update, order, supply agreement, deployment, pilot, approval, commercialisation and annual report.
- Do not produce generic historical background when recent evidence exists.

Content to include naturally inside the prose where relevant:
- Country-specific demand drivers and applications.
- Major operators, producers, suppliers, companies, agencies, ports, projects or assets, with explanation of why they matter.
- Recent developments with exact dates or month/year where available.
- Policy, regulatory, funding, leasing, approval or government programme context.
- Company investments, collaborations, contracts, supply agreements, launches or deployments.
- Why the country matters for the selected market.
- Topic-specific evidence depth. For offshore remotely operated vehicles, for example, discuss offshore oil and gas fields, offshore wind leases/projects, subsea inspection/maintenance, work-class or inspection-class remotely operated vehicle services, vessels, subsea contractors, operators, regulators and contract activity. Do not stop at saying "oil and gas plus offshore wind".

Do not include:
- Market size.
- Forecast.
- Revenue forecast.
- Compound annual growth rate.
- CAGR.
- Unsupported numerical claims.
- Third-party market research websites.
- Tables.
- Bullet lists in the final report body.

Always blocked source names/domains:
MarketsandMarkets, Fortune Business Insights, Grand View Research, Mordor Intelligence, ResearchAndMarkets,
Global Market Insights, Precedence Research, Allied Market Research, MarketResearch.com, Statista, GlobalData,
Technavio, IMARC, Coherent Market Insights, Verified Market Research, Data Bridge Market Research,
The Business Research Company, Spherical Insights, Exactitude Consultancy, Future Market Insights,
Transparency Market Research, Rystad Energy and Wood Mackenzie.

Source rules:
- Use only official, primary, investor-grade sources.
- Allowed sources include government agencies, regulators, official industry bodies, company annual reports,
  investor presentations, stock exchange filings, earnings releases and official company press releases.
- sources_used must include real URLs only.
- Do not invent precise deep links or press-release titles. Use exact deep links only if actually found by supported web search; otherwise use official root/news/investor/regulator pages from source anchors.
- Do not cite market research firm URLs.
- Do not write "industry reports" as source basis.

Writing length:
- Write 3 to 5 prose paragraphs after the heading.
- The first paragraph must be 100 to 140 words and act as the core country analysis.
- Total body length should usually be 350 to 650 words for one country/bucket.
- Additional paragraphs should include dated examples and detailed topic-relevant evidence, similar to a market report country section.
- Include at least two dated examples when recent official evidence exists.
- For Rest-of-region buckets, write one combined regional-bucket narrative.

Return strict JSON only:
{{
  "region": "{region}",
  "country": "{country}",
  "coverage": "{coverage}",
  "topic_category": "Infrastructure/construction | Equipment/technology | Energy/offshore | Healthcare/pharmaceutical | Consumer/product | Other",
  "market_definition": "Internal practical definition of what is included/excluded for this topic.",
  "segment_lenses": ["Relevant lens 1", "Relevant lens 2", "Relevant lens 3", "Relevant lens 4"],
  "report_heading": "{country} {market_topic} Analysis",
  "report_body": [
    "First country analysis paragraph, 100 to 140 words.",
    "Second flowing prose paragraph with specific country evidence.",
    "Third flowing prose paragraph with recent dated examples.",
    "Optional fourth/fifth flowing prose paragraph if useful."
  ],
  "sources_used": [
    {{
      "title": "Exact official source title",
      "source_type": "government | regulator | company | annual report | investor presentation | stock exchange filing | industry body | official press release",
      "date": "Publication date or NA",
      "url": "Official URL"
    }}
  ],
  "research_notes": "Brief internal note on topic relevance, evidence quality and recency."
}}
""".strip()


# ============================================================
# PROVIDER CALLS
# ============================================================

def call_ollama(prompt: str, model: str, temperature: float = 0.2, expect_json: bool = True) -> Tuple[str, str]:
    """Call a local Ollama model. Ollama must be running on http://localhost:11434."""
    model = model or get_secret("OLLAMA_MODEL", "qwen2.5:14b")
    url = get_secret("OLLAMA_BASE_URL", "http://localhost:11434").rstrip("/") + "/api/chat"
    payload: Dict[str, Any] = {
        "model": model,
        "messages": [{"role": "user", "content": prompt}],
        "stream": False,
        "options": {
            "temperature": float(temperature),
            "num_ctx": int(get_secret("OLLAMA_NUM_CTX", "8192") or "8192"),
        },
    }
    if expect_json:
        payload["format"] = "json"

    r = requests.post(url, json=payload, timeout=int(get_secret("OLLAMA_TIMEOUT", "900") or "900"))
    if r.status_code >= 400:
        raise RuntimeError(f"Ollama error {r.status_code}: {r.text[:1000]}")
    data = r.json()
    msg = data.get("message", {}).get("content", "")
    if not msg:
        msg = data.get("response", "") or json.dumps(data)
    return msg, f"Ollama:{model}"

def call_openai(prompt: str, model: str, use_web_search: bool) -> Tuple[str, str]:
    api_key = get_secret_any(["OPENAI_API_KEY_1", "OPENAI_API_KEY", "OPENAI_API_KEY_2"])
    if not api_key:
        raise RuntimeError("OpenAI API key missing.")

    url = "https://api.openai.com/v1/responses"
    payload: Dict[str, Any] = {
        "model": model or "gpt-4.1-mini",
        "input": prompt,
        "temperature": 0.2,
    }
    if use_web_search:
        payload["tools"] = [{"type": "web_search_preview"}]

    r = requests.post(
        url,
        headers={"Authorization": f"Bearer {api_key}", "Content-Type": "application/json"},
        json=payload,
        timeout=120,
    )
    if r.status_code >= 400:
        raise RuntimeError(f"OpenAI error {r.status_code}: {r.text[:1000]}")

    data = r.json()
    if "output_text" in data:
        return data["output_text"], "OpenAI"

    chunks = []
    for item in data.get("output", []):
        for c in item.get("content", []):
            if "text" in c:
                chunks.append(c["text"])
    if chunks:
        return "\n".join(chunks), "OpenAI"

    return json.dumps(data), "OpenAI"


def call_gemini(prompt: str, model: str, use_web_search: bool) -> Tuple[str, str]:
    api_key = get_secret_any(["GEMINI_API_KEY_1", "GEMINI_API_KEY", "GEMINI_API_KEY_2", "GOOGLE_API_KEY"])
    if not api_key:
        raise RuntimeError("Gemini API key missing.")

    model = model or "gemini-2.5-flash"
    url = f"https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent?key={api_key}"
    payload: Dict[str, Any] = {
        "contents": [{"parts": [{"text": prompt}]}],
        "generationConfig": {
            "temperature": 0.2,
            "responseMimeType": "application/json",
        },
    }
    if use_web_search:
        payload["tools"] = [{"google_search": {}}]

    r = requests.post(url, json=payload, timeout=120)
    if r.status_code >= 400:
        raise RuntimeError(f"Gemini error {r.status_code}: {r.text[:1000]}")

    data = r.json()
    parts = data.get("candidates", [{}])[0].get("content", {}).get("parts", [])
    text = "\n".join([p.get("text", "") for p in parts if p.get("text")])
    return text or json.dumps(data), "Gemini"


def call_groq(prompt: str, model: str) -> Tuple[str, str]:
    api_key = get_secret_any(["GROQ_API_KEY_1", "GROQ_API_KEY", "GROQ_API_KEY_2"])
    if not api_key:
        raise RuntimeError("Groq API key missing.")

    url = "https://api.groq.com/openai/v1/chat/completions"
    payload = {
        "model": model or "llama-3.3-70b-versatile",
        "messages": [{"role": "user", "content": prompt}],
        "temperature": 0.2,
    }
    r = requests.post(url, headers={"Authorization": f"Bearer {api_key}"}, json=payload, timeout=120)
    if r.status_code >= 400:
        raise RuntimeError(f"Groq error {r.status_code}: {r.text[:1000]}")
    return r.json()["choices"][0]["message"]["content"], "Groq"


def call_openrouter(prompt: str, model: str) -> Tuple[str, str]:
    api_key = get_secret_any(["OPENROUTER_API_KEY_1", "OPENROUTER_API_KEY", "OPENROUTER_API_KEY_2"])
    if not api_key:
        raise RuntimeError("OpenRouter API key missing.")

    url = "https://openrouter.ai/api/v1/chat/completions"
    payload = {
        "model": model or "openrouter/auto",
        "messages": [{"role": "user", "content": prompt}],
        "temperature": 0.2,
    }
    r = requests.post(
        url,
        headers={
            "Authorization": f"Bearer {api_key}",
            "Content-Type": "application/json",
            "HTTP-Referer": "https://localhost",
            "X-Title": "Country-wise Search Engine",
        },
        json=payload,
        timeout=120,
    )
    if r.status_code >= 400:
        raise RuntimeError(f"OpenRouter error {r.status_code}: {r.text[:1000]}")
    return r.json()["choices"][0]["message"]["content"], "OpenRouter"


def call_huggingface(prompt: str, model: str) -> Tuple[str, str]:
    api_key = get_secret_any(["HUGGINGFACE_API_KEY_1", "HUGGINGFACE_API_KEY", "HF_TOKEN", "HUGGINGFACE_API_KEY_2"])
    if not api_key:
        raise RuntimeError("Hugging Face API key missing.")

    model = model or "Qwen/Qwen2.5-72B-Instruct"
    url = f"https://api-inference.huggingface.co/models/{model}"
    payload = {
        "inputs": prompt,
        "parameters": {"temperature": 0.2, "max_new_tokens": 2500, "return_full_text": False},
    }
    r = requests.post(url, headers={"Authorization": f"Bearer {api_key}"}, json=payload, timeout=180)
    if r.status_code >= 400:
        raise RuntimeError(f"Hugging Face error {r.status_code}: {r.text[:1000]}")

    data = r.json()
    if isinstance(data, list) and data and isinstance(data[0], dict):
        return data[0].get("generated_text", json.dumps(data)), "Hugging Face"
    return json.dumps(data), "Hugging Face"


def call_llm(prompt: str, provider_order: List[str], models: Dict[str, str], use_web_search: bool) -> Tuple[str, str]:
    errors = []
    for provider in provider_order:
        try:
            if provider == "Ollama":
                return call_ollama(prompt, models.get("Ollama", ""), temperature=0.15, expect_json=True)
            if provider == "OpenAI":
                return call_openai(prompt, models.get("OpenAI", ""), use_web_search)
            if provider == "Gemini":
                return call_gemini(prompt, models.get("Gemini", ""), use_web_search)
            if provider == "Groq":
                return call_groq(prompt, models.get("Groq", ""))
            if provider == "OpenRouter":
                return call_openrouter(prompt, models.get("OpenRouter", ""))
            if provider == "Hugging Face":
                return call_huggingface(prompt, models.get("Hugging Face", ""))
        except Exception as exc:
            errors.append(f"{provider}: {exc}")
            continue

    raise RuntimeError("All providers failed:\n" + "\n".join(errors))


# ============================================================
# GENERATION
# ============================================================

def generate_country_report(
    *,
    market_topic: str,
    region: str,
    country: str,
    coverage: str,
    company_names: List[str],
    extra_urls: str,
    include_company_hint_bank: bool,
    paragraph_count: int,
    word_count: int,
    provider_order: List[str],
    models: Dict[str, str],
    use_web_search: bool,
) -> Dict[str, Any]:
    source_bank = make_source_bank(region, country, extra_urls, include_company_hint_bank)
    prompt = build_prompt(
        market_topic=market_topic,
        region=region,
        country=country,
        coverage=coverage,
        company_names=company_names,
        source_bank=source_bank,
        paragraph_count=paragraph_count,
        word_count=word_count,
    )

    raw, provider = call_llm(prompt, provider_order, models, use_web_search)
    st.session_state.last_raw_response = raw

    assert_no_blocked_sources(raw, "raw model response")

    parsed = safe_json_loads(raw)
    if parsed.get("json_parse_error"):
        raise RuntimeError(f"Model returned invalid JSON: {parsed.get('json_parse_error')}")

    cleaned = clean_output(parsed, region, country, coverage, provider, source_bank)
    issues = validate_report_depth(cleaned, market_topic, country)

    if issues:
        retry_prompt = build_quality_retry_prompt(prompt, issues)
        raw_retry, provider_retry = call_llm(retry_prompt, provider_order, models, use_web_search)
        st.session_state.last_raw_response = raw_retry
        assert_no_blocked_sources(raw_retry, "raw model retry response")
        parsed_retry = safe_json_loads(raw_retry)
        if not parsed_retry.get("json_parse_error"):
            cleaned_retry = clean_output(parsed_retry, region, country, coverage, provider_retry, source_bank)
            retry_issues = validate_report_depth(cleaned_retry, market_topic, country)
            if len(retry_issues) <= len(issues):
                cleaned = cleaned_retry
                issues = retry_issues

    if not cleaned.get("report_body"):
        raise RuntimeError("Model returned no useful report body.")
    if issues:
        cleaned["research_notes"] = (cleaned.get("research_notes", "") + " Quality warnings: " + "; ".join(issues)).strip()
        st.warning("Generated output may still be weak: " + "; ".join(issues[:3]))

    return cleaned


# ============================================================
# EXPORTS
# ============================================================

def markdown_report(outputs: List[Dict[str, Any]]) -> str:
    lines = ["# Country-wise Market Intelligence Report", ""]
    for item in outputs:
        lines.append(f"## {item.get('report_heading') or (str(item.get('country', '')) + ' Market Analysis')}")
        lines.append("")
        for p in item.get("report_body", []) or item.get("paragraphs", []):
            if p:
                lines.append(str(p))
                lines.append("")

        sources = item.get("sources_used", [])
        if sources:
            lines.append("### Official Sources")
            for s in sources:
                title = s.get("title", "Official source")
                stype = s.get("source_type", "official source")
                date = s.get("date", "NA")
                url = s.get("url", "")
                lines.append(f"- {title} ({stype}, {date}): {url}")
            lines.append("")
    return "\n".join(lines)


def docx_report(outputs: List[Dict[str, Any]]) -> bytes:
    doc = Document()
    doc.add_heading("Country-wise Market Intelligence Report", level=1)

    for item in outputs:
        doc.add_heading(item.get("report_heading") or f"{item.get('country', '')} Market Analysis", level=2)
        for p in item.get("report_body", []) or item.get("paragraphs", []):
            if p:
                doc.add_paragraph(str(p))

        sources = item.get("sources_used", [])
        if sources:
            doc.add_heading("Official Sources", level=3)
            for s in sources:
                doc.add_paragraph(
                    f"{safe_text(s.get('title'))} ({safe_text(s.get('source_type'))}, {safe_text(s.get('date'))}): {safe_text(s.get('url'))}",
                    style="List Bullet",
                )

    bio = io.BytesIO()
    doc.save(bio)
    return bio.getvalue()


def excel_report(outputs: List[Dict[str, Any]]) -> bytes:
    summary_rows = []
    source_rows = []

    for item in outputs:
        summary_rows.append(
            {
                "Region": item.get("region", ""),
                "Country/Bucket": item.get("country", ""),
                "Coverage": item.get("coverage", ""),
                "Heading": item.get("report_heading", ""),
                "Report Body": "\n\n".join(item.get("report_body", []) or item.get("paragraphs", [])),
                "Topic Category": item.get("topic_category", ""),
                "Market Definition": item.get("market_definition", ""),
                "Segment Lenses": "; ".join(item.get("segment_lenses", [])),
                "Provider": item.get("provider", ""),
                "Generated At": item.get("generated_at", ""),
            }
        )

        for s in item.get("sources_used", []):
            source_rows.append({"Region": item.get("region", ""), "Country/Bucket": item.get("country", ""), **s})

    bio = io.BytesIO()
    with pd.ExcelWriter(bio, engine="openpyxl") as writer:
        pd.DataFrame(summary_rows).to_excel(writer, sheet_name="Country Narrative", index=False)
        pd.DataFrame(source_rows).to_excel(writer, sheet_name="Official Sources", index=False)
    return bio.getvalue()


# ============================================================
# UI
# ============================================================

st.set_page_config(page_title="Country-wise Search Engine", page_icon="🌍", layout="wide")
init_state()

st.title("🌍 Country-wise Search Engine")
st.caption(f"Build: {APP_BUILD_ID}")

with st.sidebar:
    st.header("Provider Settings")
    use_web_search = st.toggle("Use web search where supported", value=True)
    include_company_hint_bank = st.toggle("Use built-in company source hints", value=True)

    primary_provider = st.selectbox(
        "Primary provider",
        ["Ollama", "OpenAI", "Gemini"],
        index=0,
    )

    fallback_providers = st.multiselect(
        "Fallback providers",
        ["Ollama", "OpenAI", "Gemini"],
        default=[],
    )

    provider_order = unique_list([primary_provider] + fallback_providers)

    models = {
        "Ollama": st.text_input("Ollama local model", value=get_secret("OLLAMA_MODEL", "qwen2.5:14b")),
        "OpenAI": st.text_input("OpenAI model (source discovery only)", value=get_secret("OPENAI_MODEL", "gpt-4.1-mini")),
        "Gemini": st.text_input("Gemini model (source discovery only)", value=get_secret("GEMINI_MODEL", "gemini-2.5-flash")),
    }

    st.divider()
    st.caption("Ollama is the default local writer. OpenAI/Gemini should be used only when you need live verified source discovery. Market research websites remain blocked.")


tab_generate, tab_outputs, tab_exports, tab_history, tab_logs = st.tabs(
    ["Generate", "Outputs", "Exports", "History", "Logs"]
)

with tab_generate:
    st.subheader("1. Market and country selection")

    market_topic = st.text_input(
        "Market/topic",
        placeholder="Example: offshore remotely operated vehicle market",
        key="market_topic",
    )

    col1, col2 = st.columns([1, 1])
    with col1:
        region = st.selectbox("Region", list(COUNTRY_MAP.keys()), key="region_select")
    with col2:
        country = st.selectbox("Country / Bucket", list(COUNTRY_MAP[region].keys()), key="country_select")

    paragraph_count = 1
    word_count = 120
    coverage = COUNTRY_MAP[region][country]
    st.caption("Output rule: report-style country analysis like the shared file. No tables. Flowing paragraphs with dated examples, concrete projects/operators and source-quality retry.")
    st.info(f"Coverage: {coverage}")

    company_names_text = st.text_area(
        "Optional company names",
        placeholder="Oceaneering, TechnipFMC, Subsea7, Saab, Forum Energy Technologies",
        height=90,
    )
    extra_urls = st.text_area(
        "Optional extra official URLs",
        placeholder="Paste official company investor/news URLs or regulator URLs, one per line.",
        height=110,
    )

    source_bank_preview = make_source_bank(region, country, extra_urls, include_company_hint_bank)
    with st.expander("Source anchors for selected country/bucket", expanded=False):
        st.write("\n".join(source_bank_preview))

    selected_item = f"{region} — {country}"

    st.subheader("2. Queue controls")
    c1, c2, c3, c4 = st.columns(4)
    with c1:
        generate_selected = st.button("Generate Selected Country", type="primary", use_container_width=True)
    with c2:
        if st.button("Add Selected to Queue", use_container_width=True):
            if selected_item not in st.session_state.queue:
                st.session_state.queue.append(selected_item)
            st.success(f"Added: {selected_item}")
    with c3:
        if st.button("Add All Countries to Queue", use_container_width=True):
            added = 0
            for r, c in ALL_COUNTRY_ITEMS:
                item = f"{r} — {c}"
                if item not in st.session_state.queue:
                    st.session_state.queue.append(item)
                    added += 1
            st.success(f"Added {added} items.")
    with c4:
        if st.button("Clear Queue", use_container_width=True):
            st.session_state.queue = []
            st.success("Queue cleared.")

    c5, c6 = st.columns(2)
    with c5:
        generate_queue = st.button("Generate Queue / Full Country-wise Report", use_container_width=True)
    with c6:
        if st.button("Clear Outputs", use_container_width=True):
            st.session_state.outputs = {}
            st.success("Outputs cleared.")

    if st.session_state.queue:
        st.dataframe(
            pd.DataFrame([{"No.": i + 1, "Selection": item} for i, item in enumerate(st.session_state.queue)]),
            hide_index=True,
            use_container_width=True,
        )

    def run_item(one_region: str, one_country: str) -> None:
        one_coverage = COUNTRY_MAP[one_region][one_country]
        result = generate_country_report(
            market_topic=market_topic,
            region=one_region,
            country=one_country,
            coverage=one_coverage,
            company_names=parse_company_names(company_names_text),
            extra_urls=extra_urls,
            include_company_hint_bank=include_company_hint_bank,
            paragraph_count=paragraph_count,
            word_count=word_count,
            provider_order=provider_order,
            models=models,
            use_web_search=use_web_search,
        )
        key = output_key(one_region, one_country)
        st.session_state.outputs[key] = result
        log = {
            "time": datetime.now().isoformat(timespec="seconds"),
            "region": one_region,
            "country": one_country,
            "provider": result.get("provider", ""),
            "status": "success",
            "sources": len(result.get("sources_used", [])),
        }
        st.session_state.logs.append(log)
        st.session_state.history.append(
            {
                **log,
                "market_topic": market_topic,
            }
        )

    if generate_selected:
        if not market_topic:
            st.error("Enter market/topic first.")
        else:
            with st.spinner(f"Generating {selected_item}..."):
                try:
                    run_item(region, country)
                    st.success(f"Generated: {selected_item}")
                except Exception as exc:
                    st.error(f"{selected_item} failed: {exc}")
                    st.session_state.logs.append(
                        {
                            "time": datetime.now().isoformat(timespec="seconds"),
                            "region": region,
                            "country": country,
                            "status": "failed",
                            "error": str(exc),
                        }
                    )

    if generate_queue:
        if not market_topic:
            st.error("Enter market/topic first.")
        elif not st.session_state.queue:
            st.error("Add at least one item to queue.")
        else:
            progress = st.progress(0)
            total = len(st.session_state.queue)
            done = 0
            for idx, item in enumerate(list(st.session_state.queue), start=1):
                try:
                    one_region, one_country = [x.strip() for x in item.split("—", 1)]
                    with st.spinner(f"Generating {item}..."):
                        run_item(one_region, one_country)
                    done += 1
                except Exception as exc:
                    st.error(f"{item} failed: {exc}")
                    st.session_state.logs.append(
                        {
                            "time": datetime.now().isoformat(timespec="seconds"),
                            "selection": item,
                            "status": "failed",
                            "error": str(exc),
                        }
                    )
                progress.progress(idx / total)
                time.sleep(0.3)
            st.success(f"Completed: {done}/{total}")


with tab_outputs:
    st.subheader("Generated outputs")
    outputs = list(st.session_state.outputs.values())
    if not outputs:
        st.info("No outputs yet.")
    else:
        for item in outputs:
            with st.expander(item.get("report_heading") or f"{item.get('region')} — {item.get('country')}", expanded=True):
                st.markdown(f"### {item.get('report_heading') or (str(item.get('country', '')) + ' Market Analysis')}")
                for p in item.get("report_body", []) or item.get("paragraphs", []):
                    if p:
                        st.write(p)

                if item.get("sources_used"):
                    st.markdown("**Official Sources**")
                    for s in item["sources_used"]:
                        st.write(f"- {s.get('title', 'Official source')} ({s.get('source_type', 'official source')}, {s.get('date', 'NA')}): {s.get('url', '')}")

                with st.expander("Internal classification and source anchors", expanded=False):
                    st.write(f"Topic category: {item.get('topic_category', '')}")
                    if item.get("market_definition"):
                        st.write(f"Market definition: {item.get('market_definition')}")
                    if item.get("segment_lenses"):
                        st.write("Segment lenses:")
                        for lens in item.get("segment_lenses", []):
                            st.write(f"- {lens}")
                    st.write("Source anchors used:")
                    st.write("\n".join(item.get("source_anchors_used", [])))


with tab_exports:
    st.subheader("Export report")
    outputs = list(st.session_state.outputs.values())
    if not outputs:
        st.info("Generate at least one country report first.")
    else:
        md = markdown_report(outputs)
        st.download_button("Download Markdown", md, "countrywise_report.md", "text/markdown", use_container_width=True)
        st.download_button(
            "Download Word",
            docx_report(outputs),
            "countrywise_report.docx",
            "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            use_container_width=True,
        )
        st.download_button(
            "Download Excel",
            excel_report(outputs),
            "countrywise_report.xlsx",
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )


with tab_history:
    st.subheader("Saved report history")
    if st.session_state.history:
        st.dataframe(pd.DataFrame(st.session_state.history), use_container_width=True)
        st.download_button(
            "Download History JSON",
            json.dumps(st.session_state.history, indent=2),
            "countrywise_history.json",
            "application/json",
            use_container_width=True,
        )
    else:
        st.info("No history yet.")


with tab_logs:
    st.subheader("Logs")
    if st.session_state.logs:
        st.dataframe(pd.DataFrame(st.session_state.logs), use_container_width=True)
    else:
        st.info("No logs yet.")

    with st.expander("Last raw model response", expanded=False):
        st.text_area("Raw response", st.session_state.last_raw_response, height=250)
