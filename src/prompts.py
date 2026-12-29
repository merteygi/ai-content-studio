from __future__ import annotations

import re
from typing import Any

from .catalogue import (
    ADAPT_TEMPLATE,
    BUNDLE_TEMPLATE,
    LANGUAGES,
    TEMPLATES,
    TRANSLATED_HEADINGS,
    format_product_attributes,
)


def make_bundle_prompt(bundle, template_tips, extra_instructions, general_rules):
    title = bundle.get("titles", {}).get("nl")
    if not title or len(bundle.get("components", [])) < 2:
        raise RuntimeError(
            "Load a valid bundle with a Dutch title and at least two configurable products."
        )
    blocks = []
    for i, part in enumerate(bundle["components"], 1):
        blocks.append(
            f"ONDERDEEL {i}\n"
            f"Producttitel: {part['titles'].get('nl') or 'Niet beschikbaar'}\n"
            f"Productattributen:\n{format_product_attributes(part['product'])}\n"
            f"Bestaande Nederlandse PIM-omschrijving:\n{part.get('existing_description') or 'Niet beschikbaar; gebruik de betrouwbare attributen.'}"
        )
    component_text = "\n\n".join(blocks)
    rules = (template_tips or "").strip() or TEMPLATES[BUNDLE_TEMPLATE]
    structural_reference = next(
        (
            part.get("existing_description")
            for part in bundle["components"]
            if str(part.get("existing_description") or "").strip()
        ),
        "",
    )

    return f"""Schrijf één Nederlandse omschrijving voor {bundle["titles"]["nl"]}.
Geef ieder onderdeel een eigen alinea. Behoud de juiste kenmerken per onderdeel.
{rules}
{general_rules}
{extra_instructions}
Onderdelen:
{component_text}
Voorbeeld van de indeling:
{structural_reference}"""


def make_description_prompt(
    bundle: dict[str, Any],
    template: str,
    template_tips: str,
    extra_instructions: str,
    general_rules: str,
) -> str:
    title = bundle["titles"].get("nl")
    if not title:
        raise RuntimeError(
            "No Dutch product title (NL) is available in catalogue.name "
            "or the Netherlands market title in market.title."
        )
    if template in (BUNDLE_TEMPLATE, ADAPT_TEMPLATE):
        template, template_tips = "", ""
    template_text = (template_tips or "").strip() or TEMPLATES.get(template, "")

    return f"""Schrijf een Nederlandse productomschrijving voor {title}.
{general_rules}
{template_text}
{extra_instructions}
Productgegevens:
{format_product_attributes(bundle.get("product", {}))}"""


def matching_terminology_terms(
    terms: list[dict[str, str]],
    source_text: str,
) -> list[tuple[str, str, str]]:
    """
    Return only glossary entries that occur in the Dutch source.

    Matching is case-insensitive and uses whole words/phrases. Longer phrases
    take precedence over shorter overlapping terms (e.g. "Thuisshirt" before
    "shirt"). If the database contains case variants, the best matching
    capitalization variant is selected for the exact source occurrence.
    """
    if not source_text or not terms:
        return []

    occurrences: dict[tuple[int, int], dict[str, Any]] = {}

    def case_score(term_text: str, actual_text: str) -> int:
        if term_text == actual_text:
            return 4
        if term_text.islower() and actual_text.islower():
            return 3
        if term_text.isupper() and actual_text.isupper():
            return 3
        if term_text.istitle() and actual_text.istitle():
            return 3
        return 1

    for term in terms:
        dutch_term = str(term.get("nl") or "").strip()
        if not dutch_term:
            continue

        pattern = re.compile(
            r"(?<!\w)" + re.escape(dutch_term) + r"(?!\w)",
            flags=re.IGNORECASE | re.UNICODE,
        )
        for match in pattern.finditer(source_text):
            span = match.span()
            actual = source_text[span[0] : span[1]]
            candidate = {
                "actual": actual,
                "term": term,
                "score": case_score(dutch_term, actual),
                "length": span[1] - span[0],
            }
            existing = occurrences.get(span)
            if existing is None or candidate["score"] > existing["score"]:
                occurrences[span] = candidate

    # Resolve overlaps by accepting the longest matched phrase first.
    candidates = sorted(
        occurrences.items(),
        key=lambda item: (-item[1]["length"], item[0][0]),
    )
    accepted: list[tuple[tuple[int, int], dict[str, Any]]] = []
    occupied: list[tuple[int, int]] = []

    for span, candidate in candidates:
        overlaps = any(
            span[0] < other_end and other_start < span[1]
            for other_start, other_end in occupied
        )
        if overlaps:
            continue
        accepted.append((span, candidate))
        occupied.append(span)

    accepted.sort(key=lambda item: item[0][0])

    result: list[tuple[str, str, str]] = []
    seen: set[tuple[str, str]] = set()
    for _span, candidate in accepted:
        actual = candidate["actual"]
        term = candidate["term"]
        english = str(term.get("en") or "").strip()
        french = str(term.get("fr") or "").strip()
        key = (actual, str(term.get("id") or term.get("nl") or "").casefold())
        if key in seen:
            continue
        seen.add(key)
        result.append((actual, english, french))

    return result


def terminology_for_language(
    terms: list[dict[str, str]],
    language: str,
    source_text: str,
) -> str:
    """Format only glossary terms that actually occur in this source."""
    matched = matching_terminology_terms(terms, source_text)
    lines = []

    for dutch_source, english, french in matched:
        if language == "be":
            target = dutch_source
        elif language == "en":
            target = english
        elif language == "fr":
            target = french
        else:
            target = ""

        if target:
            lines.append(f"{dutch_source} => {target}")

    return "\n".join(lines)


def make_translation_prompt(
    bundle: dict[str, Any],
    source_text: str,
    language: str,
    extra_instructions: str = "",
) -> str:
    title = bundle["titles"].get(language)
    language_info = LANGUAGES[language]
    nl_title = bundle["titles"].get("nl", "")
    glossary_source = source_text if title else "\n".join((nl_title, source_text))
    glossary = terminology_for_language(
        bundle.get("terminology", []), language, glossary_source
    )
    if title:
        title_block = f"PRODUCTTITLE VOOR DEZE MARKT - EXACT OVERNEMEN:\n{title}\nGebruik deze titel exact. Vertaal, corrigeer of herschrijf de producttitel niet."
        title_instruction = "Use the exact market-specific product title supplied above wherever the full product title is required."
        output_instruction = (
            "Return only the finished product description, without commentary."
        )
    else:
        title_block = (
            f"PRODUCTTITLE FOR THIS MARKET - AI FALLBACK (NO PIM TITLE):\n{nl_title}"
        )
        title_instruction = "Derive a single-line title using only the source facts."
        output_instruction = (
            'Return strict JSON with exactly two strings, "title" and "description".'
        )
    return f"""Translate the entire Dutch copy to {language_info["language"]}.
{title_block}
{title_instruction}
Use this glossary where relevant:
{glossary}
Localise these headings when present: {TRANSLATED_HEADINGS[language]}
Keep square brackets, section order and every individual bullet. Preserve claims and numbers.
Editorial notes: {extra_instructions}
Source:
{source_text}
{output_instruction}"""


def make_adaptation_prompt(
    target, source, template_tips, extra_instructions, general_rules, reference_brand=""
):
    if not str(source or "").strip():
        raise ValueError(
            "Paste a reference description or load it from a Reference SKU."
        )
    brand_fact = (
        f"\nMERK REFERENTIEPRODUCT (PIM): {reference_brand}\n"
        if reference_brand
        else ""
    )

    return f"""Revise Dutch product copy with minimal exact edits. Use only confirmed facts.
Target: {target["titles"]["nl"]}
{format_product_attributes(target.get("product", {}))}
{brand_fact}
{general_rules}
{template_tips or TEMPLATES[ADAPT_TEMPLATE]}
{extra_instructions}
Source:
{source}
Return only JSON with one key "replacements", an array of objects with string fields "find" and "replace".
Use literal source phrases. A repeated phrase changes everywhere. Include more context for selective edits.
Skip uncertain changes. Leave unrelated punctuation and spacing intact."""
