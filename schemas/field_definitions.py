import difflib
import json
import re
from pathlib import Path

# ============================================================
# ONE-PAGER FIELD DEFINITIONS
# ============================================================

# ------------------------------------------------------------
# Size of the text blocks in the one-pager template.
# Defaults match the current template (company block 6.15 x 1.5 in @13pt,
# product block 6.0 x 1.95 in @12pt). get_block_limits() below reads the real
# sizes from the template, so a changed template changes the limits automatically.
# ------------------------------------------------------------
OVERVIEW_MAX_CHARS = 330
PRODUCT_DESCRIPTION_MAX_CHARS = 520

FIELD_DEFINITIONS = {

    # ========================================================
    # COMPANY INFORMATION
    # ========================================================

    "company": {

        "company_name": {
            "display_name": "Company Name",
            "description": "The official name of the company being profiled.",
            "what_to_extract": "The company's official and complete name.",
            "what_not_to_extract": "Product names, brand names or names of partner companies unless they are also the actual company name.",
            "answer_format": "Company name only.",
            "source_guidance": "Prefer the official company website and explicit company identification in the questionnaire."
        },

        "overview": {
            "display_name": "Company Overview",
            "description": "A concise overview of what the company does, its business, purpose, technology, products and core capabilities.",
            # CHANGED: taken from the company website, written fresh, not shared with the product description
            "what_to_extract": "From the company's official website (home and about pages): the company's main business activities, the problems it solves, its technology and its important capabilities, written as a short summary in your own words at company level.",
            "what_not_to_extract": "An unrelated product-only description, the Product Description field or any text that repeats it, text copied word for word from the website, unsupported claims, marketing slogans or speculative future capabilities.",
            "answer_format": f"A short summary of 2-3 complete sentences, at most {OVERVIEW_MAX_CHARS} characters, so that it fits the one-pager block. Company level only.",
            "source_guidance": "Use the company's official website (home and about pages) as the source of the overview. If the questionnaire itself contains a company overview, that is acceptable too; the website version is preferred when both exist.",
            # used when the text comes from the questionnaire instead of the website
            "questionnaire_instruction": "Only if the questionnaire contains a description of the company (what the company does, its focus, technology and capabilities), summarise it as 2-3 complete sentences. Company level only; do not describe the product in detail. Otherwise return null."
        },

        "headquarters": {
            "display_name": "HQ",
            "description": "The actual headquarters location of the company.",
            "what_to_extract": "The city, state, region or country explicitly identified as the company's headquarters or primary headquarters.",
            "what_not_to_extract": "Registered office, branch office, regional office, mailing address, customer address or an address whose relationship to the company's headquarters is unclear.",
            "answer_format": "Location in a concise format, preserving the available city, state and country information.",
            "source_guidance": "Prefer an explicit headquarters statement from the official company website or questionnaire."
        },

        "employee_count": {
            "display_name": "Employees",
            "description": "The total number or range of employees working for the company.",
            "what_to_extract": "An explicitly stated company-wide employee count or employee-size range. Preserve the original range and any associated units.",
            "what_not_to_extract": "Number of LinkedIn profiles displayed, followers, team members listed on a webpage, job openings or employee counts belonging to another organization.",
            "answer_format": "Preserve the explicitly stated employee number or range.",
            "source_guidance": "Use explicit company-size statements, employee counts or reliable company profile information. Do not infer the count from unrelated people listings."
        },

        "funding": {
            "display_name": "Funding",
            "description": "The funding or investment capital raised by the company.",
            # CHANGED: value only
            "what_to_extract": "Only the total amount of funding or investment capital explicitly disclosed as raised, as one value with its currency.",
            "what_not_to_extract": "Company revenue, valuation, projected revenue, investment targets, funding requirements or unconfirmed investment discussions. Also leave out funding round or stage names, investor names, dates and any explanatory words.",
            "answer_format": "Only the disclosed amount, copied exactly as it is written in the source, with its currency. No words around it, no funding round or stage, no investors, no dates. If no amount is disclosed, return null. The amount is standardised afterwards.",
            "source_guidance": "Prefer explicit company disclosures, official announcements and credible funding reports."
        },

        # ====================================================
        # REMAINING COMPANY FIELDS
        # ====================================================

        "revenue": {
            "display_name": "Revenue",
            "description": "The company's actual reported or explicitly disclosed business revenue.",
            # CHANGED: value only, without the word "revenue"
            "what_to_extract": "Only the explicit revenue amount: annual revenue, recurring revenue or another clearly identified revenue figure, as one value with its currency.",
            "what_not_to_extract": "Funding, investment, valuation, profit, market size, transaction volume, projected revenue or customer spending unless explicitly identified as company revenue. Also leave out the word revenue or any other label, the reporting period and explanatory words.",
            "answer_format": "Only the amount, copied exactly as it is written in the source, with its currency. No label such as the word revenue, no words around it, no period. If no amount is disclosed, return null. The amount is tidied afterwards.",
            "source_guidance": "Prefer explicit financial disclosures, company statements and credible financial reporting."
        },

        "gtm_partners": {
            "display_name": "GTM Partners",
            "description": "Organizations that help the company commercialize, market, sell or distribute its products and services.",
            "what_to_extract": "Sales partners, distribution partners, reseller partners, channel partners and commercial go-to-market alliances.",
            "what_not_to_extract": "Technical integration partners, cloud infrastructure providers, research collaborators, investors or customers unless they are explicitly identified as commercial go-to-market partners.",
            "answer_format": "Partner organization names, optionally with their commercial relationship.",
            "source_guidance": "Require an explicit or clearly supported commercial relationship."
        },

        "key_customers": {
            "display_name": "Key Customers",
            "description": "Important organizations that purchase, use or are explicitly identified as customers of the company or its products.",
            "what_to_extract": "Named customers, enterprise clients, organizations using the product and publicly disclosed customer relationships.",
            "what_not_to_extract": "Partners, investors, suppliers, technology providers, research collaborators or potential customers unless they are explicitly identified as customers.",
            "answer_format": "Customer organization names, optionally with a brief description of their relationship.",
            "source_guidance": "Prefer explicit customer announcements, case studies and company disclosures."
        },

        "competitors": {
            "display_name": "Main Competitors",
            "description": "Companies offering competing products or solutions that address similar customer needs or markets.",
            "what_to_extract": "Direct competitors offering comparable products, services or technology solutions.",
            "what_not_to_extract": "Every company in the same industry, general technology providers, partners, suppliers or customers without a competitive relationship.",
            "answer_format": "Names of relevant competing companies.",
            "source_guidance": "Prefer explicit competitor identification or reliable comparisons demonstrating overlapping products and target markets."
        }
    },

    # ========================================================
    # PRODUCT INFORMATION
    # ========================================================

    "product": {

        "product_name": {
            "display_name": "Product Name",
            "description": "The name of the specific product being profiled.",
            "what_to_extract": "The official name of the product or solution provided as input or identified in the questionnaire.",
            "what_not_to_extract": "Company names, unrelated product names or generic technology names.",
            "answer_format": "Product name only.",
            "source_guidance": "Treat the explicitly supplied product name as authoritative unless the user corrects it."
        },

        "description": {
            "display_name": "Product Description",
            "description": "A description of the product's purpose, functionality, capabilities, technology and intended use cases.",
            # CHANGED: taken from the product page of the website, written fresh, not shared with the company overview
            "what_to_extract": "From the product or platform page of the official website: what the product does, the problem it solves, its main functionality and intended applications, written as a short summary in your own words at product level.",
            "what_not_to_extract": "The entire company overview or any text that repeats it, unrelated company activities, text copied word for word from the website, unsupported capabilities or future features presented as already implemented.",
            "answer_format": f"A short summary of 2-3 complete sentences, at most {PRODUCT_DESCRIPTION_MAX_CHARS} characters, so that it fits the one-pager block. Product level only.",
            "source_guidance": "Use the product or platform page of the official website as the source of the description. If the questionnaire itself contains a product description, that is acceptable too; the website version is preferred when both exist.",
            # used when the text comes from the questionnaire instead of the website
            "questionnaire_instruction": "Only if the questionnaire contains a description of the product (what it does, the problem it solves, main functionality and applications), summarise it as 2-3 complete sentences. Product level only; do not repeat the company overview. Otherwise return null."
        },

        "vertical_market": {
            "display_name": "Vertical Market",
            "description": "The industries, business sectors or application markets that the product serves or targets.",
            "what_to_extract": "Explicitly stated target industries, sectors and application domains. Relevant use cases may help identify a market when the questionnaire does not use the exact term vertical market.",
            "what_not_to_extract": "Programming languages, technology categories, deployment environments, customer names or broad industries that are not supported by the information.",
            "answer_format": "Concise industry or market-sector names.",
            "source_guidance": "Use explicit target-market statements and clearly supported product applications. Do not overstate the markets served."
        },

        "route_to_market": {
            "display_name": "Route to Market",
            "description": "The commercial strategy or channel through which the product is offered and reaches customers.",
            "what_to_extract": "Direct sales, indirect sales, channel partnerships, resellers, distributors, marketplaces, subscriptions or other explicitly stated commercial models.",
            "what_not_to_extract": "Cloud deployment, edge deployment, on-premises installation, technical architecture, infrastructure providers or development partnerships unless they also describe a commercial distribution channel.",
            "answer_format": "Concise description of the commercial sales or distribution model.",
            "source_guidance": "Require explicit information about how the product is sold, distributed, licensed or commercialized."
        },

        # ====================================================
        # REMAINING PRODUCT FIELDS
        # ====================================================

        "inference_hardware": {
            "display_name": "Current Inference Hardware",
            "description": "The hardware currently used to execute trained AI models and perform inference.",
            "what_to_extract": "Currently used CPUs, GPUs, AI accelerators, servers and cloud compute instance types associated with model inference or production model execution.",
            "what_not_to_extract": "Hardware used only for model training, future inference hardware targets, general hardware recommendations or hardware not associated with inference.",
            "answer_format": "Concise description preserving processor names, accelerator names, instance types and specifications.",
            "source_guidance": "Prioritize explicit statements about the current inference or production environment. Distinguish currently deployed hardware from planned optimization targets."
        },

        "deployment_type": {
            "display_name": "Deployment Type",
            "description": "The environment and deployment model through which the product is made available or operated.",
            "what_to_extract": "Cloud, on-premises, edge, mobile, desktop, hybrid or other explicitly described deployment environments. Include primary deployment and supported alternatives.",
            "what_not_to_extract": "Training hardware, inference hardware, operating systems, programming languages or cloud providers unless they provide evidence of a deployment model.",
            "answer_format": "Concise deployment model, including primary and optional deployment environments when stated.",
            "source_guidance": "Distinguish the current deployment model from optional, supported or future deployment arrangements."
        },

        "training_hardware": {
            "display_name": "Current Training Hardware",
            "description": "The hardware currently used to train or fine-tune the product's AI models.",
            "what_to_extract": "Currently used CPUs, GPUs, accelerators, training servers and cloud GPU instance types explicitly associated with model training or fine-tuning.",
            "what_not_to_extract": "Inference-only hardware, general deployment hardware, future training infrastructure or hardware mentioned without a training relationship.",
            "answer_format": "Concise description preserving GPU, CPU, accelerator and instance names and specifications.",
            "source_guidance": "Prioritize explicit model-training infrastructure. Distinguish current training hardware from planned hardware."
        },

        "models": {
            "display_name": "Models",
            "description": "The AI models, model families and model architectures used by the product.",
            # CHANGED: model names only
            "what_to_extract": "Only the names of the AI models used: named pretrained models, foundation models, language models, computer vision models and model architecture names. Give just the name; include a version only when it is part of the model's name.",
            "what_not_to_extract": "AI development frameworks, programming languages, databases, serving runtimes or general software tools unless they are themselves model names. Also leave out descriptions, purposes, training or fine-tuning methods, vendors and specifications.",
            "answer_format": "Model names only, separated by commas. No descriptions, no purposes, no specifications.",
            "source_guidance": "Preserve the exact model names as written. Do not add explanations or implementation details."
        },

        "ai_framework": {
            "display_name": "Current AI Framework",
            "description": "The AI and machine learning frameworks currently used to develop, train or fine-tune the product's models.",
            "what_to_extract": "Currently used AI development and training frameworks, machine learning libraries and model fine-tuning frameworks.",
            "what_not_to_extract": "Model names, hardware, databases, programming languages or inference runtimes unless they are explicitly being used as AI development or training frameworks.",
            "answer_format": "Framework and library names, preserving versions when available.",
            "source_guidance": "Prioritize explicitly identified frameworks currently used for model development, training or fine-tuning."
        },

        "serving_framework": {
            "display_name": "Current Serving Framework",
            "description": "The frameworks and runtimes currently used to deploy, serve, execute or optimize trained AI models for inference.",
            "what_to_extract": "Currently used model-serving frameworks, inference runtimes, model execution engines and inference optimization software.",
            "what_not_to_extract": "Training-only frameworks, model names, hardware, general-purpose cloud services or future serving targets presented as current implementations.",
            "answer_format": "Framework and runtime names. Clearly distinguish current implementations from planned or target tools.",
            "source_guidance": "Preserve implementation status. If a framework is described as a future target, do not present it as currently deployed."
        },

        "additional_ai_software_stack": {
            "display_name": "Additional AI Software Stack",
            "description": "Supporting AI, data and software technologies used alongside the main AI models and frameworks.",
            "what_to_extract": "Databases, vector databases, graph databases, data streaming platforms, message queues, data pipelines, MLOps tools, experiment tracking, model registries, CI/CD, orchestration, monitoring and observability technologies.",
            "what_not_to_extract": "Unnamed products invented from general categories, unrelated business software, hardware, model names or tools already better classified as the main AI framework or serving framework.",
            "answer_format": "Concise list of technology and tool names, optionally grouped by their purpose.",
            "source_guidance": "Preserve explicitly stated product and technology names. Generic categories may be included only when the questionnaire explicitly mentions those categories."
        }
    }
}


# ============================================================
# HELPER FUNCTIONS
# ============================================================

def get_field_definitions():
    """
    Return all company and product field definitions.
    """
    return FIELD_DEFINITIONS


def get_section_definitions(section_name):
    """
    Return definitions belonging to a specific section.
    """
    return FIELD_DEFINITIONS.get(section_name, {})


def get_all_field_names():
    """
    Return all internal schema field names.
    """
    field_names = []

    for section in FIELD_DEFINITIONS.values():
        field_names.extend(section.keys())

    return field_names


def get_field_definition(field_name):
    """
    Find a field definition using its internal schema name.
    """
    for section in FIELD_DEFINITIONS.values():

        if field_name in section:
            return section[field_name]

    return None


def get_field_section(field_name):
    """
    Return the section containing a field.
    """
    for section_name, section in FIELD_DEFINITIONS.items():

        if field_name in section:
            return section_name

    return None


# ============================================================
# FIELD RULES  (applied to the extracted values, after the model has answered)
#   overview / description : short, whole sentences, fitted to the template block, must differ
#   funding                : value only
#   models                 : model names only
# The prompt text above asks for this; these functions enforce it, because a model does not always obey.
# ============================================================

# one-pager / schema key names that mean the same field
FIELD_ALIASES = {
    "overview": ("overview", "company_overview", "company_description"),
    "description": ("description", "product_description"),
}


def max_chars_for_block(width_in, height_in, font_pt, safety=0.85):
    """How many characters fit a text block at a readable size."""
    w_pt = max(width_in * 72 - 14, 10)
    h_pt = max(height_in * 72 - 8, 10)
    chars_per_line = max(int(w_pt / (font_pt * 0.5)), 1)
    lines = max(int(h_pt / (font_pt * 1.2)), 1)
    return int(chars_per_line * lines * safety)


def get_block_limits(template_path=None, map_path=None, slide_index=0, mapping=None):
    """
    Character limits for the overview and product description blocks.
    With a template, the real block sizes are read from it (found by {{token}} or by the shape names in the
    template map), so a changed template changes the limits automatically.
    Section prefixes are ignored: {{company.overview}} and "company.overview" both mean "overview".
    """
    limits = {"overview": OVERVIEW_MAX_CHARS, "description": PRODUCT_DESCRIPTION_MAX_CHARS}
    if not template_path:
        return limits

    from pptx import Presentation  # only needed when a template is given

    slide = Presentation(str(template_path)).slides[slide_index]
    by_name = {}
    if mapping is not None:
        by_name = mapping.get("shapes", {})
    else:
        map_file = Path(map_path) if map_path else Path(template_path).with_suffix(".map.json")
        if map_file.exists():
            by_name = json.load(open(map_file, encoding="utf-8")).get("shapes", {})

    for field, names in FIELD_ALIASES.items():
        for shape in slide.shapes:
            if not shape.has_text_frame:
                continue
            text = shape.text_frame.text
            mapped = (by_name.get(shape.name) or "").split(".")[-1]
            token = any(re.search(r"\{\{\s*(?:\w+\.)?" + n + r"\s*\}\}", text) for n in names)
            if token or mapped in names:
                sizes = [r.font.size.pt for p in shape.text_frame.paragraphs for r in p.runs if r.font.size]
                limits[field] = max_chars_for_block(shape.width / 914400, shape.height / 914400,
                                                    max(sizes) if sizes else 12)
                break
    return limits


_SENTENCE_SPLIT = re.compile(r"(?<=[.!?])\s+(?=[A-Z0-9\"“(])")
_TRAILING_JUNK = re.compile(
    r"(?:[\s,;:\-–—(]+|\b(?:and|or|the|a|an|of|to|for|with|in|on|that|which|by)\b[\s,]*)+$", re.I)


def _plain(text):
    text = re.sub(r"https?://\S+|www\.\S+|\S+@\S+\.\S+", "", text)   # urls and emails
    text = re.sub(r"[*_`#>|]+|\[(.*?)\]\(.*?\)", r"\1", text)         # markdown
    return re.sub(r"\s+", " ", text).strip()


def fit_to_block(text, max_chars):
    """Short, clean text that fits the block: whole sentences first; if one sentence is too long, cut at a word."""
    text = _plain(text or "")
    if len(text) <= max_chars:
        return text
    kept = ""
    for sentence in _SENTENCE_SPLIT.split(text):
        candidate = (kept + " " + sentence).strip()
        if len(candidate) > max_chars:
            break
        kept = candidate
    if kept:
        return kept
    cut = text[:max_chars].rsplit(" ", 1)[0]
    return _TRAILING_JUNK.sub("", cut).rstrip(".") + "."


def text_similarity(a, b):
    words_a, words_b = set(re.findall(r"\w+", a.lower())), set(re.findall(r"\w+", b.lower()))
    jaccard = len(words_a & words_b) / max(len(words_a | words_b), 1)
    return max(jaccard, difflib.SequenceMatcher(None, a.lower(), b.lower()).ratio())


# ---------------------------------------------------------------- funding: value only
_AMOUNT = re.compile(
    r"(?P<cur>US\$|USD|EUR|GBP|INR|Rs\.?|[$€£₹])?\s*(?P<num>\d[\d,]*(?:\.\d+)?)\s*"
    r"(?P<unit>billion|bn|million|mn|mm|thousand|crores?|cr|lakhs?|lacs?|b|m|k|l)?\b"
    r"(?:\s*(?P<cur2>USD|EUR|GBP|INR|dollars?|euros?|rupees?))?", re.I)
_CURRENCY = {"$": "USD", "us$": "USD", "usd": "USD", "dollar": "USD", "dollars": "USD", "€": "EUR", "eur": "EUR",
             "euro": "EUR", "euros": "EUR", "£": "GBP", "gbp": "GBP", "₹": "INR", "rs": "INR", "rs.": "INR",
             "inr": "INR", "rupee": "INR", "rupees": "INR"}
_MULTIPLIER = {"b": 1e9, "bn": 1e9, "billion": 1e9, "m": 1e6, "mn": 1e6, "mm": 1e6, "million": 1e6, "k": 1e3,
               "thousand": 1e3, "cr": 1e7, "crore": 1e7, "crores": 1e7, "l": 1e5, "lakh": 1e5, "lakhs": 1e5,
               "lac": 1e5, "lacs": 1e5}


def _short_number(value):
    for divisor, suffix in ((1e9, "B"), (1e6, "M"), (1e3, "K")):
        if value >= divisor:
            return f"{value / divisor:.1f}".rstrip("0").rstrip(".") + suffix
    return f"{value:.0f}"


def normalize_funding(raw):
    """Keep only the value: '<number><K|M|B> <currency>', or Bootstrapped / Undisclosed / N/A."""
    text = _plain(str(raw or ""))
    if not text:
        return "N/A"
    if re.search(r"bootstrap|self[- ]funded", text, re.I):
        return "Bootstrapped"
    found = []
    for m in _AMOUNT.finditer(text):
        number = float(m.group("num").replace(",", ""))
        unit = (m.group("unit") or "").lower()
        currency = (m.group("cur") or m.group("cur2") or "").lower()
        if not (unit or currency) and (number < 1000 or 1900 <= number <= 2100):   # '4 rounds', '2022'
            continue
        if unit in ("l", "b", "m", "k") and not currency and not re.search(r"(raised|funding|usd|inr|\$|₹)", text, re.I):
            continue                                                               # a stray letter, not money
        near = text[max(0, m.start() - 25):m.start()].lower()
        found.append(("total" in near, number * _MULTIPLIER.get(unit, 1), number, unit, _CURRENCY.get(currency, "")))
    if not found:
        return "Undisclosed" if re.search(r"undisclosed|not (publicly )?disclosed|confidential", text, re.I) else "N/A"
    _, value, number, unit, currency = max(found, key=lambda f: (f[0], f[1]))   # the amount marked 'total', else the largest
    if unit.startswith("cr") or unit in ("l", "lakh", "lakhs", "lac", "lacs"):
        shown = f"{number:g}{'Cr' if unit.startswith('cr') else 'L'}"
        currency = currency or "INR"
    else:
        shown = _short_number(value)
    return f"{shown} {currency}".strip()


# ---------------------------------------------------------------- revenue: value only
_REVENUE_LABEL = re.compile(
    r"^(?:(?:total|annual|yearly|current|recurring|approx\.?|approximately|about|around|estimated|est\.?)\s+)*"
    r"(?:revenue|arr|mrr|turnover|sales|income)\b\s*(?:is|of|was|=|:|-|–|—)*\s*", re.I)
_UNIT_SHORT = {"billion": "B", "bn": "B", "b": "B", "million": "M", "mn": "M", "mm": "M", "m": "M", "thousand": "K",
               "k": "K", "crore": "Cr", "crores": "Cr", "cr": "Cr", "lakh": "L", "lakhs": "L", "lac": "L", "lacs": "L",
               "l": "L"}


def normalize_revenue(raw):
    """Keep only the amount as written: 'Revenue: 5.2M' -> '5.2M', 'Annual revenue is $3.4 million (FY24)' -> '$3.4M'."""
    text = _plain(str(raw or ""))
    for _ in range(3):                                   # 'Annual revenue: Revenue: 5.2M'
        text = _REVENUE_LABEL.sub("", text).strip()
    for m in _AMOUNT.finditer(text):
        number = m.group("num")
        value = float(number.replace(",", ""))
        unit = (m.group("unit") or "").lower()
        cur, cur2 = (m.group("cur") or "").strip(), (m.group("cur2") or "").strip()
        if not (unit or cur or cur2) and (value < 1000 or 1900 <= value <= 2100):   # 'FY24', '2023'
            continue
        prefix = cur if cur in ("$", "€", "£", "₹") else (_CURRENCY.get(cur.lower(), cur.upper()) + " " if cur else "")
        suffix = f" {_CURRENCY.get(cur2.lower(), cur2.upper())}" if cur2 and not cur else ""
        return f"{prefix}{number}{_UNIT_SHORT.get(unit, '')}{suffix}"
    return "N/A"


# ---------------------------------------------------------------- employees: number or range only
def normalize_employees(raw):
    """'120 employees' -> '120', 'between 11 and 50 staff' / '11-50 employees' -> '11-50', '1,000+' -> '1,000+'."""
    text = _plain(str(raw or ""))
    m = re.search(r"(\d[\d,]*)\s*(?:-|–|—|to|and)\s*(\d[\d,]*)", text, re.I)
    if m:
        return f"{m.group(1)}-{m.group(2)}"
    m = re.search(r"\d[\d,]*\+?", text)
    return m.group(0) if m else "N/A"


# ---------------------------------------------------------------- models: names only
_MODEL_PREFIX = re.compile(
    r"^(?:and\s+|also\s+|uses?\s+|using\s+|built\s+(?:on|with)\s+|based\s+on\s+|powered\s+by\s+|custom\s+|"
    r"proprietary\s+|in-house\s+|own\s+|our\s+|fine-?tuned\s+|pre-?trained\s+|open-source\s+)+", re.I)
_MODEL_TAIL = re.compile(
    r"\s+(?:for|to|that|which|used|trained|powered|running|via|across|using|fine-?tuned|pre-?trained|"
    r"deployed|hosted|from|by)\b.*$", re.I)
_MODEL_SUFFIX = re.compile(r"\s+(?:models?|architectures?|family|llms?)$", re.I)
_MODEL_SPLIT = re.compile(r"[,;/|\n•]|\band\b|&")
_NOT_A_MODEL = {"etc", "others", "other", "various", "more", "none", "n/a", "na", "tbd", "multiple", "several", ""}


def normalize_models(raw, max_items=6):
    """Keep only model names (a list). Descriptions, 'fine-tuned ... for ...' tails and duplicates are removed."""
    pieces = raw if isinstance(raw, list) else [raw]
    parts = [q for p in pieces for q in _MODEL_SPLIT.split(str(p or ""))]
    names = []
    for part in parts:
        part = re.sub(r"\([^)]*\)|\[[^\]]*\]", "", _plain(part))           # (explanations)
        part = _MODEL_PREFIX.sub("", part.strip())
        part = _MODEL_TAIL.sub("", part).strip(" .:-–—'\"")
        shorter = _MODEL_SUFFIX.sub("", part)
        if shorter and (re.search(r"[\d\-]", shorter) or len(shorter.split()) == 1):
            part = shorter                                                   # 'Llama 3 model' -> 'Llama 3'
        if part.lower() in _NOT_A_MODEL or len(part.split()) > 5 or len(part) < 2:
            continue
        if part.lower() not in {n.lower() for n in names}:
            names.append(part)
    return names[:max_items]


# ---------------------------------------------------------------- apply to extracted values
def apply_field_rules(values, limits=None):
    """
    values: flat dict of extracted values keyed by field name (internal names from FIELD_DEFINITIONS;
            one-pager names such as company_description / product_description are accepted too).
    Returns (cleaned copy, notes). Keys are not renamed and the original value types are kept.
    """
    limits = {**get_block_limits(), **(limits or {})}
    out, notes = dict(values), []

    def present(field):
        return next((k for k in FIELD_ALIASES[field] if isinstance(out.get(k), str) and out[k].strip()), None)

    for field in ("overview", "description"):
        key = present(field)
        if key is None:
            notes.append(f"{field}: MISSING - extract it from the website")
            continue
        fitted = fit_to_block(out[key], limits[field])
        if len(out[key]) > limits[field]:
            notes.append(f"{key}: shortened {len(out[key])} -> {len(fitted)} characters to fit the block (limit {limits[field]})")
        out[key] = fitted

    ov, de = present("overview"), present("description")
    if ov and de and text_similarity(out[ov], out[de]) > 0.6:
        notes.append("overview and product description are (almost) the same text - extract each from its own page")

    for key in ("employee_count", "employees"):
        if isinstance(out.get(key), (str, int)) and str(out[key]).strip():
            value = normalize_employees(out[key])
            if value != str(out[key]):
                notes.append(f"{key}: {out[key]!r} -> {value!r}")
            out[key] = value

    if isinstance(out.get("revenue"), str) and out["revenue"].strip():
        value = normalize_revenue(out["revenue"])
        if value != out["revenue"]:
            notes.append(f"revenue: {out['revenue']!r} -> {value!r}")
        out["revenue"] = value

    if "funding" in out:
        value = normalize_funding(out["funding"])
        if value != out["funding"]:
            notes.append(f"funding: {out['funding']!r} -> {value!r}")
        out["funding"] = value

    if "models" in out:
        names = normalize_models(out["models"])
        cleaned = ", ".join(names) if isinstance(out["models"], str) else names
        if cleaned != out["models"]:
            notes.append(f"models: {out['models']!r} -> {cleaned!r}")
        out["models"] = cleaned
    return out, notes


# These two are written from the official website. A questionnaire version is accepted when the website gives nothing.
WEBSITE_FIRST_FIELDS = ("overview", "description")


def pick_website_first(website_value, questionnaire_value):
    """Overview / product description: the website text wins; the questionnaire text is the fallback."""
    for value in (website_value, questionnaire_value):
        if isinstance(value, str) and value.strip():
            return value.strip()
    return None


def apply_rules_to_sections(data, limits=None):
    """
    Same as apply_field_rules(), for data grouped by section: {"company": {...}, "product": {...}}
    (the shape of the extraction output). The overview and product description are compared across sections.
    Returns (cleaned copy, notes).
    """
    flat, owner = {}, {}
    for section, fields in data.items():
        if isinstance(fields, dict):
            for key, value in fields.items():
                flat[key] = value
                owner[key] = section
    cleaned, notes = apply_field_rules(flat, limits)
    out = {section: (dict(fields) if isinstance(fields, dict) else fields) for section, fields in data.items()}
    for key, section in owner.items():
        out[section][key] = cleaned[key]
    return out, notes


# ============================================================
# Used by processing/missing_fields_detector.py (and the web extractor)
# ============================================================

def build_extraction_instruction(definition, include_source_guidance=True):
    """
    Combine the definition keys into one instruction text.
    """

    if not definition:
        return ""

    parts = [
        ("What to extract", definition.get("what_to_extract", "")),
        ("What NOT to extract", definition.get("what_not_to_extract", "")),
        ("Answer format", definition.get("answer_format", "")),
    ]

    if include_source_guidance:
        parts.append(
            ("Preferred sources", definition.get("source_guidance", ""))
        )

    return "\n".join(
        f"- {label}: {text}" for label, text in parts if text
    )
