from __future__ import annotations

import base64
import csv
import hashlib
import io
import json
import re
import threading
import time
from typing import Any

from dash import no_update
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill

from .catalogue import (
    ADAPT_WORKFLOW,
    BUNDLE_TEMPLATE,
    BUNDLE_WORKFLOW,
    CONTENT_ATTRIBUTE_FIELDS,
    GENERAL_RULES,
    LANGUAGES,
    TEMPLATES,
    fetch_bundle_creation,
    fetch_product_bundle,
    fetch_terminology,
    resolve_dutch_source,
    select_product_template,
)
from .prompts import (
    make_adaptation_prompt,
    make_bundle_prompt,
    make_description_prompt,
    make_translation_prompt,
)
from .provider import call_model


def parse_generated_translation(raw: str) -> tuple[str, str]:
    """Validate the fallback response before exposing it as a product result."""
    raw = raw.strip()
    if raw.startswith("```"):
        raw = re.sub(
            r"\A```(?:json)?\s*|\s*```\Z", "", raw, flags=re.IGNORECASE
        ).strip()
    try:
        data = json.loads(raw)
    except (ValueError, TypeError) as exc:
        raise RuntimeError(
            "AI title fallback returned invalid JSON; regenerate this language."
        ) from exc
    if not isinstance(data, dict) or set(data) != {"title", "description"}:
        raise RuntimeError(
            "AI title fallback did not return both title and description."
        )
    title, text = data["title"], data["description"]
    if (
        not isinstance(title, str)
        or not title.strip()
        or len(title.strip().splitlines()) != 1
    ):
        raise RuntimeError(
            "AI title fallback returned an empty or invalid product title."
        )
    if not isinstance(text, str) or not text.strip():
        raise RuntimeError("The model returned an empty translation.")
    return title.strip(), text.strip()


def translation_structure_issues(source_text: str, translated_text: str) -> list[str]:
    """Check that translation retained all standalone bracket headings and list items."""
    heading_pattern = re.compile(r"^\s*\[[^\]\r\n]+\]\s*$", re.MULTILINE)
    bullet_pattern = re.compile(r"^\s*[-*•–]\s+", re.MULTILINE)
    source_headings = len(heading_pattern.findall(source_text or ""))
    translated_headings = len(heading_pattern.findall(translated_text or ""))
    source_bullets = len(bullet_pattern.findall(source_text or ""))
    translated_bullets = len(bullet_pattern.findall(translated_text or ""))
    issues = []
    if translated_headings < source_headings:
        issues.append(
            f"missing bracketed headings: source {source_headings}, translation {translated_headings}"
        )
    if translated_bullets != source_bullets:
        issues.append(
            f"bullet count differs: source {source_bullets}, translation {translated_bullets}"
        )
    return issues


def translate_product_language(
    bundle,
    result,
    source,
    language,
    model,
    workflow,
    extra_instructions="",
    batch_id=None,
    prepared_prompt=None,
):
    """Translate without dropping source blocks; validate structure and retry once if needed."""
    existing_title = bundle["titles"].get(language)
    prompt = make_translation_prompt(bundle, source, language, extra_instructions)
    # The single-product workflow reloads live PIM data at generation time.
    # Ignore a stale preview if its title or title mode no longer matches.
    expected_header = (
        f"PRODUCTTITLE VOOR DEZE MARKT - EXACT OVERNEMEN:\n{existing_title}\n"
        if existing_title
        else "PRODUCTTITLE FOR THIS MARKET - AI FALLBACK (NO PIM TITLE):"
    )
    if prepared_prompt and expected_header in prepared_prompt:
        prompt = prepared_prompt

    def parse_output(raw_response):
        if existing_title:
            translated_title = existing_title
            translated_description = raw_response.strip()
        else:
            translated_title, translated_description = parse_generated_translation(
                raw_response
            )
        if not translated_description:
            raise RuntimeError("The model returned an empty translation.")
        return translated_title, translated_description

    raw = call_model(
        prompt,
        model,
        result["sku"],
        result["product_id"],
        existing_title or "",
        workflow,
        language,
        batch_id,
    )
    translated_title, translated_description = parse_output(raw)
    issues = translation_structure_issues(source, translated_description)
    if issues:
        correction_prompt = (
            prompt
            + "\n\nMANDATORY STRUCTURE CORRECTION — YOUR PREVIOUS OUTPUT WAS INCOMPLETE:\n"
            + "The source contains structural elements that were omitted or changed: "
            + "; ".join(issues)
            + ".\n"
            + "Regenerate the COMPLETE translation from the full source. Include every standalone square-bracket heading, "
            + "including custom headings such as [Onderhoud], and every bullet point. Do not skip, summarize or merge any source block. "
            + "Keep the original order and square brackets.\n"
            + "Return only the required final output in the exact output format specified above."
        )
        raw = call_model(
            correction_prompt,
            model,
            result["sku"],
            result["product_id"],
            existing_title or "",
            workflow,
            language,
            batch_id,
        )
        translated_title, translated_description = parse_output(raw)
        remaining_issues = translation_structure_issues(source, translated_description)
        if remaining_issues:
            raise RuntimeError(
                "Translation failed structural validation after one retry: "
                + "; ".join(remaining_issues)
                + ". The output was not marked Ready. Please retry or review the source manually."
            )

    if existing_title:
        result["texts"][language] = translated_description
        result["statuses"][language] = "Ready"
    else:
        result["titles"][language] = translated_title
        result["title_sources"][language] = "AI-generated title"
        result["texts"][language] = translated_description
        result["statuses"][language] = "Ready (AI-generated title)"
    if issues:
        result["statuses"][language] += " · structure repaired on retry"


TRANSLATION_LANGUAGES = ("be", "en", "fr")
DEFAULT_TRANSLATION_LANGUAGES = ("be", "en", "fr")


def selected_translation_languages(workflow, requested=None):
    """Normalize selection in market order; never translate in description-only mode."""
    if workflow == "Only Description":
        return ()
    if requested is None:
        requested = (
            ()
            if workflow in (BUNDLE_WORKFLOW, ADAPT_WORKFLOW)
            else DEFAULT_TRANSLATION_LANGUAGES
        )
    return tuple(code for code in TRANSLATION_LANGUAGES if code in requested)


ADAPT_ATTRIBUTE_LABELS = {
    "brand": "Merk",
    "main_category": "Hoofdcategorie",
    "product_type": "Producttype",
    "subtype": "Subtype",
    "league": "Competitie",
    "team": "Club",
    "is_teamwear": "Teamwear",
    "color": "Kleur",
    "collection": "Collectie",
    "model": "Model",
    "fit": "Pasvorm",
    "campaign": "Campagne",
    "audience": "Doelgroep",
    "ground": "Ondergrond",
    "features": "Kenmerken",
    "gender": "Geslacht",
    "purpose": "Gebruik",
    "players": "Spelers",
}


def adaptation_attribute_rows(reference, target):
    rows = []
    for field in CONTENT_ATTRIBUTE_FIELDS:
        a, b = [
            str((x.get("product") or {}).get(field) or "").strip()
            for x in (reference, target)
        ]
        if a or b:
            status = (
                "Not verified"
                if not a or not b
                else "Same"
                if a.casefold() == b.casefold()
                else "Different"
            )
            rows.append((field, a, b, status))
    return rows


def adaptation_pair_context(
    reference_method, reference_sku, reference, target_method, target_sku, target
):
    """Return a stable context only for current, successfully loaded PIM SKUs."""

    def valid(sku, data):
        return bool(
            str(sku or "").strip()
            and data
            and not data.get("is_bundle")
            and str(data.get("sku") or "").strip().casefold()
            == str(sku or "").strip().casefold()
        )

    if reference_method == "pim" and not valid(reference_sku, reference):
        return None
    if target_method == "pim" and not valid(target_sku, target):
        return None
    if reference_method not in ("pim", "manual") or target_method not in (
        "pim",
        "manual",
    ):
        return None
    both = reference_method == target_method == "pim"
    rows = adaptation_attribute_rows(reference, target) if both else []
    differences = [
        (field, a, b) for field, a, b, status in rows if status == "Different"
    ]
    automatic_fields = {"team", "color"}
    lines = [
        f"- {ADAPT_ATTRIBUTE_LABELS[field]}: {a} → {b}"
        for field, a, b in differences
        if field in automatic_fields
    ]
    other_lines = [
        f"- {ADAPT_ATTRIBUTE_LABELS[field]}: {a} → {b}"
        for field, a, b in differences
        if field not in automatic_fields
    ]
    payload = [
        reference_method,
        str(reference_sku or "").strip().casefold()
        if reference_method == "pim"
        else None,
        target_method,
        str(target_sku or "").strip().casefold() if target_method == "pim" else None,
        rows,
    ]
    key = hashlib.sha256(
        json.dumps(payload, ensure_ascii=False).encode("utf-8")
    ).hexdigest()
    return {
        "key": key,
        "lines": lines,
        "other_lines": other_lines,
        "both_pim": both,
        "brand_changed": any(f == "brand" for f, _, _ in differences),
        "type_changed": any(
            f in ("main_category", "product_type", "subtype", "model")
            for f, _, _ in differences
        ),
        "missing_brand": both
        and not all(
            str((x.get("product") or {}).get("brand") or "").strip()
            for x in (reference, target)
        ),
        "rows": rows,
    }


def adaptation_suggestion_indices(context):
    """Keep editorial suggestions, omit factual suggestions already covered by PIM.

    Missing values are not proof of equivalence. In manual mode offer the
    original seven choices. In incomplete/stale PIM mode wait for current data.
    Indices stay stable because the buttons are static Dash components.
    """
    if context is None:
        return ()
    if not context["both_pim"]:
        return tuple(range(7))
    rows = {field: (a, b, status) for field, a, b, status in context.get("rows", [])}

    def known(field):
        return rows.get(field, ("", "", "Not verified"))[2] in ("Same", "Different")

    result = []
    if not known("team"):
        result.append(0)
    if not known("audience"):
        a, b, _ = rows.get("audience", ("", "", "Not verified"))

        def audience_kind(value):
            kids = bool(
                re.search(
                    r"\b(kids?|children|child|youth|juniors?|jeugd|kinderen)\b",
                    value,
                    re.I,
                )
            )
            adults = bool(
                re.search(r"\b(adults?|volwassenen|volwassen|seniors?)\b", value, re.I)
            )
            return (
                "kids"
                if kids and not adults
                else "adults"
                if adults and not kids
                else ""
            )

        ref_kind, target_kind = audience_kind(a), audience_kind(b)
        if ref_kind != "adults" and target_kind != "kids":
            result.append(1)
        if ref_kind != "kids" and target_kind != "adults":
            result.append(2)
    if not known("color"):
        result.append(3)
    result.append(4)
    # A missing brand or product type is not sufficient for a same-specs shortcut.
    risk = (
        context["brand_changed"]
        or context["type_changed"]
        or context["missing_brand"]
        or not known("product_type")
    )
    if not risk:
        result.append(5)
    result.append(6)
    if risk:
        result.append(7)
    return tuple(result)


def adaptation_review_messages(context):
    """Explain what the mandatory human confirmation can and cannot establish."""
    if context is None:
        return True, [
            "Load the current reference and target before confirming compatibility."
        ]
    messages = []
    if not context["both_pim"]:
        messages.append(
            "Manual input: compare technical specifications yourself; a full PIM comparison is unavailable."
        )
    else:
        if context["brand_changed"]:
            messages.append(
                "Different brands detected. Only carry over materials, technologies, construction and brand-specific features explicitly verified for the target."
            )
        if context["type_changed"]:
            messages.append(
                "Product category, type, subtype or model differs. Check that the reference remains suitable."
            )
        if context["missing_brand"]:
            messages.append(
                "Brand could not be compared. Check brand-specific claims manually."
            )
        if not any(
            field == "product_type" and status != "Not verified"
            for field, _, _, status in context.get("rows", [])
        ):
            messages.append(
                "Product type could not be compared. Check that the products are comparable."
            )
    high_risk = bool(messages)
    messages.append(
        "Matching PIM attributes do not prove identical materials, technologies or construction. Review the reference, target and Additional instructions before generating."
    )
    return high_risk, messages


def manual_adaptation_notes(current, previous_lines):
    """Remove previous target-specific generated rows, including edited values with the same label.

    Other lines are user-authored and retained. The UI explains that an edited
    row should retain its label if it is still target-specific.
    """
    prefixes = {
        line.split(":", 1)[0].casefold() + ":" for line in previous_lines if ":" in line
    }
    return "\n".join(
        line
        for line in (current or "").splitlines()
        if not any(line.strip().casefold().startswith(prefix) for prefix in prefixes)
    ).strip()


def refresh_adaptation_notes(current, previous, context, reset=False):
    if context is None:
        return no_update, no_update
    previous = previous or {}
    if previous.get("key") == context["key"] and not reset:
        return no_update, no_update
    manual = manual_adaptation_notes(current, previous.get("lines", []))
    # On reset, avoid duplicating a manually typed row with the current generated label.
    if reset:
        manual = manual_adaptation_notes(manual, context["lines"])
    text = "\n\n".join(part for part in ("\n".join(context["lines"]), manual) if part)
    return text, {"key": context["key"], "lines": context["lines"]}


def adaptation_target(method, sku, loaded, nl, be, en, fr):
    """Resolve target without DB calls during prompt preview."""
    if method == "pim":
        wanted = str(sku or "").strip().casefold()
        if (
            not wanted
            or not loaded
            or loaded.get("is_bundle")
            or str(loaded.get("sku") or "").strip().casefold() != wanted
        ):
            raise ValueError("Load the current target SKU first.")
        target = loaded
    elif method == "manual":
        titles = {
            c: str(v or "").strip()
            for c, v in zip(LANGUAGES, (nl, be, en, fr))
            if str(v or "").strip()
        }
        target = {
            "sku": "",
            "product_id": None,
            "titles": titles,
            "product": {},
            "title_sources": {c: "Manual title" for c in titles},
            "manual_adaptation": True,
        }
    else:
        raise ValueError("Choose a target input method.")
    if not target.get("titles", {}).get("nl"):
        raise ValueError("Enter or load the exact Dutch target product title.")
    return target


def apply_adaptation_replacements(
    source: str, raw_plan: str, warnings: list[str] | None = None
) -> str:
    """Apply exact replacements; safely skip proposed source phrases that are absent."""
    warnings = warnings if warnings is not None else []
    raw = str(raw_plan or "").strip()
    if raw.startswith("```"):
        raw = re.sub(
            r"\A```(?:json)?\s*|\s*```\Z", "", raw, flags=re.IGNORECASE
        ).strip()
    try:
        payload = json.loads(raw)
    except (ValueError, TypeError) as exc:
        raise RuntimeError(
            "Adaptation model returned invalid JSON; no changes were applied."
        ) from exc
    if (
        not isinstance(payload, dict)
        or set(payload) != {"replacements"}
        or not isinstance(payload["replacements"], list)
    ):
        raise RuntimeError(
            "Adaptation response must contain only a replacements array; no changes were applied."
        )

    def is_word_char(char: str) -> bool:
        return char.isalnum() or char == "_"

    def exact_occurrences(haystack: str, needle: str) -> list[int]:
        """Find case-sensitive matches, requiring word boundaries around word-like edges."""
        positions = []
        cursor = 0
        while True:
            position = haystack.find(needle, cursor)
            if position < 0:
                break
            end = position + len(needle)
            left_ok = (
                not is_word_char(needle[0])
                or position == 0
                or not is_word_char(haystack[position - 1])
            )
            right_ok = (
                not is_word_char(needle[-1])
                or end == len(haystack)
                or not is_word_char(haystack[end])
            )
            if left_ok and right_ok:
                positions.append(position)
            cursor = position + 1
        return positions

    planned = []
    seen = {}
    for item in payload["replacements"]:
        if not isinstance(item, dict) or set(item) != {"find", "replace"}:
            raise RuntimeError("Invalid replacement entry; no changes were applied.")
        find_text, replace_text = item["find"], item["replace"]
        if (
            not isinstance(find_text, str)
            or not find_text
            or not isinstance(replace_text, str)
        ):
            raise RuntimeError(
                "Replacement text must contain non-empty find and string replace values."
            )
        if find_text == replace_text:
            continue
        if find_text in seen:
            if seen[find_text] != replace_text:
                raise RuntimeError(
                    "The same source text has conflicting replacements. No changes were applied."
                )
            continue
        seen[find_text] = replace_text
        positions = exact_occurrences(source, find_text)
        if not positions:
            # A colour may exist in PIM/title attributes but not in the description itself.
            # Skip that individual proposal instead of aborting otherwise valid adaptation.
            warnings.append(
                f'Proposed change skipped: "{find_text}" does not occur verbatim in the reference description. '
                "No matching text was changed."
            )
            continue
        if len(positions) > 1 and not (
            find_text[0].isalnum() and find_text[-1].isalnum()
        ):
            raise RuntimeError(
                "A repeated replacement must be a complete word or phrase. Use a more precise contextual passage. No changes were applied."
            )
        for start in positions:
            planned.append((start, start + len(find_text), find_text, replace_text))

    planned.sort(key=lambda row: row[0])
    for previous, current in zip(planned, planned[1:]):
        if current[0] < previous[1]:
            raise RuntimeError(
                "Proposed replacements overlap. No changes were applied. Use one consistent replacement per source passage."
            )

    result = source
    for start, end, find_text, replace_text in reversed(planned):
        result = result[:start] + replace_text + result[end:]
    return result


def adaptation_preview_key(target, prompt):
    payload = json.dumps(
        [target.get("sku"), target.get("product_id"), target.get("titles"), prompt],
        ensure_ascii=False,
        sort_keys=True,
    )
    return hashlib.sha256(payload.encode("utf-8")).hexdigest()


def process_adaptation(
    target,
    source,
    model,
    template_tips,
    extra_instructions,
    general_rules,
    target_languages=(),
    prepared_prompt=None,
    reference_brand="",
):
    targets = selected_translation_languages(ADAPT_WORKFLOW, target_languages)
    base_prompt = make_adaptation_prompt(
        target,
        source,
        template_tips,
        extra_instructions,
        general_rules,
        reference_brand,
    )
    titles = target["titles"]
    # Fetch the live glossary before paying for NL generation if translations are requested.
    translation_target = dict(target)
    if targets and "terminology" not in translation_target:
        translation_target["terminology"] = fetch_terminology()
    sku = target.get("sku") or ""
    product_id = target.get("product_id")
    replacement_plan = call_model(
        prepared_prompt if prepared_prompt and prepared_prompt.strip() else base_prompt,
        model,
        sku,
        product_id,
        titles["nl"],
        ADAPT_WORKFLOW,
        "nl",
    )
    adaptation_warnings = []
    nl_text = apply_adaptation_replacements(
        source, replacement_plan, adaptation_warnings
    )
    if not nl_text.strip():
        raise RuntimeError(
            "The adapted Dutch description is empty. No translations were generated."
        )
    result = {
        "sku": sku,
        "product_id": product_id,
        "titles": dict(titles),
        "title_sources": dict(target.get("title_sources", {})),
        "workflow": ADAPT_WORKFLOW,
        "texts": {c: nl_text if c == "nl" else "" for c in LANGUAGES},
        "statuses": {c: "Ready" if c == "nl" else "Not requested" for c in LANGUAGES},
        "requested_languages": list(targets),
        "translation_context": {
            "product": json.loads(json.dumps(target.get("product") or {}, default=str)),
            "terminology": list(translation_target.get("terminology") or []),
        },
        "translation_source_hashes": {},
        "source_hash_nl": hashlib.sha256(nl_text.encode("utf-8")).hexdigest(),
        "model": model,
        "error": "",
        "warnings": adaptation_warnings,
        "extra_notes": extra_instructions or "",
    }
    if adaptation_warnings:
        result["statuses"]["nl"] = "Ready (review warnings)"
    if target.get("manual_adaptation"):
        result["result_key"] = "manual-adaptation"
    for language in targets:
        try:
            translate_product_language(
                translation_target, result, nl_text, language, model, ADAPT_WORKFLOW
            )
            result["translation_source_hashes"][language] = hashlib.sha256(
                nl_text.encode("utf-8")
            ).hexdigest()
        except Exception as exc:
            result["statuses"][language] = "Error"
            result["error"] += f"{language.upper()}: {exc}\n"
    return result


def process_product(
    sku: str,
    workflow: str,
    model: str,
    template: str,
    template_tips: str,
    extra_instructions: str,
    general_rules: str,
    manual_source: str = "",
    batch_id: str | None = None,
    prepared_prompt: str | None = None,
    prepared_prompt_language: str | None = None,
    target_languages: list[str] | tuple[str, ...] | None = None,
    loaded_creation_bundle: dict[str, Any] | None = None,
) -> dict[str, Any]:
    if workflow not in (
        "Only Description",
        "Only Translation",
        "Description + Translation",
        BUNDLE_WORKFLOW,
    ):
        raise ValueError(f"Unknown content workflow: {workflow}")
    targets = selected_translation_languages(workflow, target_languages)
    if workflow not in ("Only Description", BUNDLE_WORKFLOW) and not targets:
        raise ValueError("Select at least one translation language.")
    include_description = workflow == "Only Translation"
    is_bundle = workflow == BUNDLE_WORKFLOW
    bundle = (
        (loaded_creation_bundle or fetch_bundle_creation(sku))
        if is_bundle
        else fetch_product_bundle(sku, include_description=include_description)
    )
    sku = bundle["sku"]
    titles = bundle["titles"]
    if is_bundle and (not titles.get("nl") or len(bundle.get("components", [])) < 2):
        raise RuntimeError("Load a valid bundle first.")
    if batch_id is not None:
        general_rules = GENERAL_RULES
        template = (
            BUNDLE_TEMPLATE
            if is_bundle
            else (select_product_template(sku, bundle.get("product") or {}) or "")
        )
        template_tips = TEMPLATES.get(template, "")
        prepared_prompt = None

    if workflow == "Only Translation":
        source = resolve_dutch_source(bundle, manual_source)
        if not source:
            detail = (
                bundle.get("description_error")
                or "No Dutch PIM description was returned."
            )
            raise RuntimeError(
                f"Could not retrieve the existing Dutch description for SKU {sku}. {detail} "
                "Paste the Dutch source description in the manual source field and try again."
            )
        nl_text = source
    else:
        prompt = (
            prepared_prompt
            if prepared_prompt and prepared_prompt.strip()
            else (
                make_bundle_prompt(
                    bundle,
                    template_tips if template == BUNDLE_TEMPLATE else "",
                    extra_instructions,
                    general_rules,
                )
                if is_bundle
                else make_description_prompt(
                    bundle, template, template_tips, extra_instructions, general_rules
                )
            )
        )
        nl_text = call_model(
            prompt,
            model,
            sku,
            bundle["product_id"],
            titles.get("nl", ""),
            workflow,
            "nl",
            batch_id,
        )

    result = {
        "sku": sku,
        "product_id": bundle["product_id"],
        "titles": dict(titles),
        "title_sources": dict(bundle.get("title_sources", {})),
        "texts": {"nl": nl_text, "be": "", "en": "", "fr": ""},
        "statuses": {
            "nl": (
                "Manual source"
                if manual_source
                and manual_source.strip()
                and manual_source != bundle.get("existing_description")
                else "PIM source"
            )
            if workflow == "Only Translation"
            else "Ready",
            "be": "Not requested",
            "en": "Not requested",
            "fr": "Not requested",
        },
        "workflow": workflow,
        "requested_languages": list(targets),
        "translation_context": {
            "product": json.loads(json.dumps(bundle.get("product") or {}, default=str)),
            "terminology": list(bundle.get("terminology") or []),
        },
        "translation_source_hashes": {},
        "model": model,
        "error": "",
        "warnings": list(bundle.get("warnings", [])),
        "component_skus": [part["sku"] for part in bundle.get("components", [])],
    }

    if bundle.get("title_sources", {}).get("nl") == "market.title":
        result["statuses"]["nl"] += " (fallback title)"

    result["source_hash_nl"] = hashlib.sha256(
        (nl_text or "").encode("utf-8")
    ).hexdigest()
    if workflow in ("Only Translation", "Description + Translation", BUNDLE_WORKFLOW):
        for language in targets:
            try:
                edited = (
                    prepared_prompt
                    if workflow == "Only Translation"
                    and language == prepared_prompt_language
                    else None
                )
                translate_product_language(
                    bundle,
                    result,
                    nl_text,
                    language,
                    model,
                    workflow,
                    extra_instructions,
                    batch_id,
                    edited,
                )
                result["translation_source_hashes"][language] = hashlib.sha256(
                    nl_text.encode("utf-8")
                ).hexdigest()
            except Exception as exc:
                result["statuses"][language] = "Error"
                result["texts"][language] = ""
                result["error"] += f"{language.upper()}: {exc}\n"

    return result


# -----------------------------------------------------------------------------
# Bulk job runner - sequential processing with live progress and ETA.
# -----------------------------------------------------------------------------

BATCH_JOBS: dict[str, dict[str, Any]] = {}
BATCH_LOCK = threading.Lock()


MAX_BULK_ROWS = 25
MAX_UPLOAD_BYTES = 5 * 1024 * 1024


def normalize_bulk_rows(rows):
    """Validate required SKUs; deduplicate without silently losing notes."""
    result = {}
    for number, sku, notes in rows:
        sku = str(sku if sku is not None else "").strip()
        notes = str(notes if notes is not None else "").strip()
        if not sku:
            if notes:
                raise ValueError(f"Row {number}: extra notes provided without a SKU.")
            continue
        if len(result) >= MAX_BULK_ROWS and sku.casefold() not in result:
            raise ValueError(f"Maximum {MAX_BULK_ROWS:,} unique SKUs per batch.")
        key = sku.casefold()
        if key in result:
            existing = result[key]
            if notes and existing["extra_notes"] and notes != existing["extra_notes"]:
                raise ValueError(
                    f"Row {number}: duplicate SKU {sku} has conflicting extra notes."
                )
            if notes:
                existing["extra_notes"] = notes
        else:
            result[key] = {"sku": sku, "extra_notes": notes}
    return list(result.values())


def parse_bulk_input(raw: str) -> list[dict[str, str]]:
    """Accept one SKU per line or two tab-separated Excel columns."""
    rows = []
    reader = csv.reader(io.StringIO(raw or ""), delimiter="\t", strict=True)
    for i, row in enumerate(reader, 1):
        if not row or not any(cell.strip() for cell in row):
            continue
        if (
            not rows
            and row[0].strip().casefold() in {"sku", "product code"}
            and (len(row) == 1 or row[1].strip().casefold() == "extra notes")
        ):
            continue
        if len(row) > 2 and any(cell.strip() for cell in row[2:]):
            raise ValueError(
                f"Row {i}: expected only SKU and optional extra notes columns."
            )
        rows.append((i, row[0], row[1] if len(row) > 1 else ""))
    return normalize_bulk_rows(rows)


def read_bulk_excel(contents: str, filename: str):
    if not filename or not filename.lower().endswith(".xlsx"):
        raise ValueError("Please upload an Excel .xlsx file.")
    if not contents or "," not in contents:
        raise ValueError("No Excel file received.")
    encoded = contents.split(",", 1)[1]
    if len(encoded) > (MAX_UPLOAD_BYTES * 4 // 3 + 8):
        raise ValueError("Excel file exceeds 5 MB.")
    payload = base64.b64decode(encoded, validate=True)
    if len(payload) > MAX_UPLOAD_BYTES:
        raise ValueError("Excel file exceeds 5 MB.")
    # Reject huge decompressed archives before openpyxl parses them.
    import zipfile

    with zipfile.ZipFile(io.BytesIO(payload)) as archive:
        if sum(item.file_size for item in archive.infolist()) > 50 * 1024 * 1024:
            raise ValueError("Excel file is too large when decompressed.")
    wb = load_workbook(io.BytesIO(payload), read_only=True, data_only=False)
    try:
        ws = wb.worksheets[0]
        if (ws.max_row or 0) > MAX_BULK_ROWS + 1 or (ws.max_column or 0) > 100:
            raise ValueError(
                f"Excel sheet exceeds {MAX_BULK_ROWS:,} data rows or 100 columns."
            )
        rows = ws.iter_rows()
        headers = next(rows, ())
        names = [str(c.value or "").strip().casefold() for c in headers]
        if names.count("sku") != 1 or names.count("extra notes") > 1:
            raise ValueError(
                "Excel needs exactly one 'sku' header and at most one 'extra notes' header."
            )
        si = names.index("sku")
        ni = names.index("extra notes") if "extra notes" in names else None
        values = []
        numeric_skus = 0
        for i, row in enumerate(rows, 2):
            sku_cell = row[si] if si < len(row) else None
            notes_cell = row[ni] if ni is not None and ni < len(row) else None
            for cell in (sku_cell, notes_cell):
                if cell is not None and cell.data_type in {"f", "e"}:
                    raise ValueError(
                        f"Row {i}: formulas and Excel errors are not supported in SKU or extra notes."
                    )
            sku = sku_cell.value if sku_cell is not None else None
            notes = notes_cell.value if notes_cell is not None else None
            if sku is not None and not isinstance(sku, str):
                if isinstance(sku, bool) or not isinstance(sku, (int, float)):
                    raise ValueError(f"Row {i}: SKU must be text or a number.")
                numeric_skus += 1
                if isinstance(sku, float) and sku.is_integer():
                    sku = int(sku)
            values.append((i, sku, notes))
        return normalize_bulk_rows(values), numeric_skus
    finally:
        wb.close()


def bulk_rows_to_tsv(rows):
    buffer = io.StringIO(newline="")
    writer = csv.writer(buffer, delimiter="\t", lineterminator="\r\n")
    writer.writerow(["sku", "extra notes"])
    for row in rows:
        writer.writerow([row["sku"], row["extra_notes"]])
    return buffer.getvalue()


def build_bulk_template() -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = "Bulk input"
    ws.append(["sku", "extra notes"])
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="2563EB")
    ws.column_dimensions["A"].width = 28
    ws.column_dimensions["A"].number_format = "@"
    ws.column_dimensions["B"].width = 80
    ws.column_dimensions["B"].number_format = "@"
    for row in ws.iter_rows(min_row=2, max_row=MAX_BULK_ROWS + 1, max_col=2):
        for cell in row:
            cell.number_format = "@"
    ws.freeze_panes = "A2"
    buffer = io.BytesIO()
    wb.save(buffer)
    wb.close()
    return buffer.getvalue()


def run_batch_job(
    job_id: str,
    products: list[dict[str, str]],
    workflow: str,
    model: str,
    target_languages=None,
):
    targets = selected_translation_languages(workflow, target_languages)
    for index, item in enumerate(products, start=1):
        sku = item["sku"]
        extra_notes = item["extra_notes"]
        with BATCH_LOCK:
            job = BATCH_JOBS.get(job_id)
            if not job or job.get("cancel_requested"):
                if job:
                    job["status"] = "Cancelled"
                    job["finished_at"] = time.time()
                return
            job["current_sku"] = sku

        started = time.monotonic()
        try:
            result = process_product(
                sku,
                workflow,
                model,
                "",
                "",
                extra_notes,
                GENERAL_RULES,
                manual_source="",
                batch_id=job_id,
                target_languages=targets,
            )
            result["batch_status"] = (
                "Completed"
                if not (result.get("error") or result.get("warnings"))
                else "Completed with warnings"
            )
        except Exception as exc:
            result = {
                "sku": sku,
                "product_id": None,
                "titles": {},
                "texts": {"nl": "", "be": "", "en": "", "fr": ""},
                "statuses": {
                    code: "Error"
                    if code == "nl" or code in targets
                    else "Not requested"
                    for code in LANGUAGES
                },
                "workflow": workflow,
                "requested_languages": list(targets),
                "translation_source_hashes": {},
                "model": model,
                "error": str(exc),
                "batch_status": "Failed",
            }
        result["extra_notes"] = extra_notes
        duration = max(0.01, time.monotonic() - started)

        with BATCH_LOCK:
            job = BATCH_JOBS.get(job_id)
            if not job:
                return
            job["durations"].append(duration)
            job["results"].append(result)
            job["completed"] = index
            job["success_count"] = sum(
                1
                for r in job["results"]
                if r.get("batch_status", "").startswith("Completed")
            )
            job["failed_count"] = sum(
                1 for r in job["results"] if r.get("batch_status") == "Failed"
            )

    with BATCH_LOCK:
        job = BATCH_JOBS.get(job_id)
        if job and job.get("status") != "Cancelled":
            job["status"] = "Completed"
            job["current_sku"] = ""
            job["finished_at"] = time.time()


# -----------------------------------------------------------------------------
# UI styles
# -----------------------------------------------------------------------------
