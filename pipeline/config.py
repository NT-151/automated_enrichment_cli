"""Configuration: models, the standard column template, research steps and prompt loading.

Prompt wording, definitions and the source list live in ./prompts and can be edited
there or in the app's "Prompts" tab.
"""
from __future__ import annotations

import json
import os
import re
from pathlib import Path

# accept alternative key names people commonly use in .env
_ALIASES = {"OPENAI_API_KEY": ["CHATGPT_API_KEY", "CHAT_API_KEY"],
            "ANTHROPIC_API_KEY": ["CLAUDE_API_KEY"],
            "GEMINI_API_KEY": ["GOOGLE_API_KEY"]}


def apply_key_aliases():
    for real, alts in _ALIASES.items():
        if not os.environ.get(real):
            for a in alts:
                if os.environ.get(a):
                    os.environ[real] = os.environ[a]
                    break

from . import geo  # noqa: E402

PROMPTS = Path(__file__).resolve().parent.parent / "prompts"

MODELS = ["Claude", "Gemini", "Chat"]  # order used in the unified workbook

PROVIDER_OF = {"Chat": "OpenAI", "Claude": "Anthropic", "Gemini": "Google"}

# Profiles for the command-line tools (subscription mode). Nothing is billed per token here, but
# lighter models and fewer searches use up less of your plan's usage limits and finish faster.
# A model typed in Settings (MODEL_CLAUDE / MODEL_CHAT / MODEL_GEMINI in .env) overrides the profile.
# Claude Code accepts aliases (haiku / sonnet / opus); a blank model uses the tool's own default.
PROFILES = {
    "Economy (cheapest)": {
        "Claude": {"model": "haiku", "effort": "low"},
        "Chat": {"model": "gpt-6.2-sol", "reasoning": "medium"},
        "Gemini": {"model": "gemini-4-hydrogen-low"},
    },
    "Balanced": {
        "Claude": {"model": "sonnet", "effort": "low"},
        "Chat": {"model": "gpt-6.2-sol", "reasoning": "medium"},
        "Gemini": {"model": "gemini-4-hydrogen-medium"},
    },
    "Best quality": {
        "Claude": {"model": "opus", "effort": "medium"},
        "Chat": {"model": "gpt-6.3-astra", "reasoning": "high"},
        "Gemini": {"model": "gemini-4-hydrogen-high"},
    },
}
DEFAULT_PROFILE = "Economy (cheapest)"
DEFAULT_MODEL_IDS = {m: PROFILES["Best quality"][m]["model"] for m in ("Chat", "Claude", "Gemini")}

TEMPLATE_COLUMNS = [
    "Company Name", "Legal Name", "Status", "Website", "Decision", "Type", "Region",
    "Sub-region", "Country", "Description", "Service Lines", "Office Locations", "Funds Serviced",
    "Employee count", "Logo url", "Headquarters", "Source", "Source URL", "Source Date",
    "Confidence", "Verification",
]

REMOVED_COLUMNS = ["Address"]  # dropped from the template (Dec 2026); removed from older files when they are read

# Exact formats make the three models answer alike, which drives the match rate.
HEADER_LIBRARY = {
    "Company Name": "Trading name the firm is commonly known by, without legal suffixes.",
    "Legal Name": "Registered legal name of the serving entity, including the legal suffix (e.g. 'Albourne Partners Limited').",
    "Status": "Exactly 'Active' or 'Inactive'. Inactive = registered but not actively trading, or acquired and no longer operating under this trading name.",
    "Website": "Official homepage, root domain only, as 'https://www.example.com/'. Empty if none.",
    "Decision": "Exactly 'True', 'False' or 'Unsure'.",
    "Type": "The service provider type, exactly one of: {provider_types}.",
    "Region": "Leave blank: filled automatically from Country using the geographic hierarchy list.",
    "Sub-region": "Leave blank: filled automatically from Country using the geographic hierarchy list.",
    "Country": ("Country where the global headquarters (the Headquarters address) is located, written as its full name "
                "(not the two-letter code) exactly as one of: {countries}. If it is not in that list, give its English short name."),
    "Description": "One or two factual sentences describing what the firm does for private capital clients.",
    "Service Lines": "Functions the firm performs, separated by a pipe (|).",
    "Office Locations": ("Every office as 'City, Country': the city, a comma, then the country's full English name "
                         "(the same spelling as the Country column, never a two-letter code). A city on its own is not "
                         "allowed: always include the country. Sorted alphabetically by city and separated by a pipe (|), "
                         "e.g. 'Hong Kong, Hong Kong | London, United Kingdom | New York, United States'."),
    "Funds Serviced": "Names of private funds or fund managers the firm is publicly documented as serving, separated by a pipe (|).",
    "Employee count": "Approximate total number of employees as a plain integer.",
    "Logo url": "Direct URL of the firm's logo image (from its own website).",
    "Headquarters": ("Full street address of the global headquarters on one line, in this order: building or house number, "
                     "street name, unit / suite / apartment number (if any), city or town, state / province / county and "
                     "postal or ZIP code, then the country as its two-letter ISO code. Separate the parts with commas, "
                     "e.g. '1 Oakcroft Road, Surbiton, England KT9 1BD, GB'."),
    "Source": "Name of the public source used for verification (e.g. 'SEC Form ADV Part 1A', 'Company website').",
    "Source URL": "URL of that source.",
    "Source Date": "Publication or access date of that source as YYYY-MM-DD.",
    "Confidence": "Exactly 'High', 'Medium' or 'Low'.",
    "Verification": "One sentence stating the evidence for the verdict, including the URL.",
}

# Research steps: prompt template + columns it fills + label used in file names.
STEPS = {
    "Status & Service Lines": {"template": "status_service_lines.md", "columns": ["Status", "Service Lines"], "label": "Status"},
    "Location": {"template": "generic_enrichment.md",
                 "columns": ["Headquarters", "Country", "Office Locations"],
                 "label": "Location"},
    "Profile": {"template": "generic_enrichment.md",
                "columns": ["Website", "Type", "Description", "Funds Serviced", "Employee count", "Logo url"],
                "label": "Profile"},
    "Verification (Decision)": {"template": "verification.md", "columns": ["Decision", "Verification", "Confidence"],
                                "label": "Verification"},
    "Custom columns": {"template": "generic_enrichment.md", "columns": [], "label": "Enriched"},
}

DEFAULT_MATCH_COLUMNS = ["Company Name", "Status", "Website", "Country"]


def definitions() -> dict:
    return json.loads((PROMPTS / "definitions.json").read_text())


def read_prompt(name: str) -> str:
    return (PROMPTS / name).read_text()


def render(template: str, values: dict[str, str]) -> str:
    """Replace {placeholders} we know about; leave any other braces untouched."""
    return re.sub(r"\{(\w+)\}", lambda m: str(values.get(m.group(1), m.group(0))), template)


def context(asset_class: str, provider_type: str, target: int = 100) -> dict[str, str]:
    d = definitions()
    p = d["provider_types"][provider_type]
    return {
        "asset_class": asset_class,
        "provider_type": provider_type,
        "provider_definition": p["definition"],
        "service_line_examples": p["service_lines"],
        "asset_class_strategies": d["asset_classes"][asset_class]["strategies"],
        # every asset class with its strategies (used by the verification prompt, which is asset-class neutral)
        "private_capital": "\n".join(f"- {a}: {v['strategies']}" for a, v in d["asset_classes"].items()),
        "sources": read_prompt("sources.md").strip(),
        "provider_types": ", ".join(d["provider_types"]),
        "target": str(target),
        "countries": ", ".join(geo.countries()),
    }


def prices() -> dict:
    return json.loads((PROMPTS / "prices.json").read_text())
