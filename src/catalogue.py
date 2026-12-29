from __future__ import annotations

import json
from pathlib import Path
from typing import Any

import pandas as pd

from .settings import INPUTS_FOLDER


def resolve_dutch_source(bundle, manual_source=""):
    """Preserve the exact text, including formatting, unless manually overridden."""
    stored = bundle.get("existing_description") or ""
    if manual_source and manual_source.strip():
        return manual_source
    return stored if stored.strip() else ""


# -----------------------------------------------------------------------------
# Content templates and prompts
# -----------------------------------------------------------------------------

# Keep display names aligned with categories.csv and the dropdown.
TEMPLATE_FILES = {
    "Football Boots": "football_boots.txt",
    "Clothing": "clothing.txt",
    "Goalkeeper gloves": "goalkeeper_gloves.txt",
    "Other Accessories": "other_accessories.txt",
    "Shin guards": "shin_guards.txt",
}


ADAPT_WORKFLOW = "Adapt Existing Description"
ADAPT_TEMPLATE = "Adapt Existing Description"
ADAPT_SUGGESTIONS = (
    ("Change club", "Pas ook clubbijnamen en nationaliteitsverwijzingen aan."),
    (
        "Kids → Adults",
        "Verwijder verwijzingen naar kinderen; het doelproduct is voor volwassenen.",
    ),
    ("Adults → Kids", "Richt de tekst op kinderen; het doelproduct is voor kids."),
    ("Different colourway", "Pas kleurverwijzingen aan waar nodig."),
    ("Update introduction", "Pas de introductie aan voor het nieuwe product."),
    (
        "Same specifications",
        "De overige gecontroleerde technische eigenschappen blijven gelijk.",
    ),
    ("Minimal changes", "Laat alle nog toepasselijke tekst ongewijzigd."),
    (
        "Verified specifications",
        "Neem uitsluitend gecontroleerde technische eigenschappen over.",
    ),
)


def append_adaptation_suggestion(current, index):
    text = ADAPT_SUGGESTIONS[index][1]
    current = current or ""
    if text in current:
        return current
    return "\n\n".join(part for part in (current.rstrip(), text) if part)


def validate_adaptation_reference(method, sku, loaded):
    if method == "pim" and (
        not str(sku or "").strip()
        or not loaded
        or str(loaded.get("sku") or "").strip().casefold()
        != str(sku or "").strip().casefold()
    ):
        raise ValueError(
            "Load the current Reference SKU first, or select manual reference input."
        )


BUNDLE_WORKFLOW = "Bundle Description Creation"
BUNDLE_TEMPLATE = "Bundle"


def read_instruction_file(path: Path) -> str:
    """Load a required UTF-8 instruction file without changing its content."""
    try:
        content = path.read_text(encoding="utf-8-sig")
    except (OSError, UnicodeError) as exc:
        raise RuntimeError(
            f"Cannot load required instruction file: {path}. {exc}"
        ) from exc
    if not content.strip():
        raise RuntimeError(f"Required instruction file is empty: {path}")
    return content


def load_instruction_files(inputs_folder: Path) -> tuple[str, dict[str, str]]:
    rules = read_instruction_file(inputs_folder / "general_rules.txt")
    templates = {
        name: read_instruction_file(inputs_folder / "templates" / filename)
        for name, filename in TEMPLATE_FILES.items()
    }
    bundle_path = inputs_folder / "templates" / "bundle.txt"
    templates[BUNDLE_TEMPLATE] = read_instruction_file(bundle_path)
    adapt_path = inputs_folder / "templates" / "adapt_existing_description_v3.txt"
    templates[ADAPT_TEMPLATE] = read_instruction_file(adapt_path)
    return rules, templates


# Read one consistent configuration snapshot at startup. Restart the dashboard
# after editing the files. Both single and bulk workflows use this snapshot.
GENERAL_RULES, TEMPLATES = load_instruction_files(INPUTS_FOLDER)


LANGUAGES = {
    "nl": {
        "flag": "\U0001f1f3\U0001f1f1",
        "label": "NL",
        "country": "Nederland",
        "language": "Nederlands",
    },
    "be": {
        "flag": "\U0001f1e7\U0001f1ea",
        "label": "BE",
        "country": "Belgi\u00eb",
        "language": "Belgisch Nederlands",
    },
    "en": {
        "flag": "\U0001f1ec\U0001f1e7",
        "label": "EN",
        "country": "United Kingdom",
        "language": "English (UK)",
    },
    "fr": {
        "flag": "\U0001f1eb\U0001f1f7",
        "label": "FR",
        "country": "France",
        "language": "Fran\u00e7ais",
    },
}

TRANSLATED_HEADINGS = {
    "be": {},
    "en": {
        "[Belangrijkste kenmerken:]": "[Key Features:]",
        "[Pasvorm]": "[Fit]",
        "[Kenmerken]": "[Features]",
        "[Materiaal]": "[Material]",
    },
    "fr": {
        "[Belangrijkste kenmerken:]": "[Caract\u00e9ristiques principales:]",
        "[Pasvorm]": "[Coupe]",
        "[Kenmerken]": "[Caract\u00e9ristiques]",
        "[Materiaal]": "[Mati\u00e8re]",
    },
}


DF_TEMPLATE_MAP = pd.read_csv(INPUTS_FOLDER / "categories.csv")


def lookup_template_for_category(category: Any) -> str | None:
    if DF_TEMPLATE_MAP is None or category is None or pd.isna(category):
        return None
    template_col = next((c for c in DF_TEMPLATE_MAP.columns if c != "category"), None)
    if not template_col:
        return None
    normalized = str(category).strip().casefold()
    if not normalized:
        return None
    mapped = DF_TEMPLATE_MAP.loc[
        DF_TEMPLATE_MAP["category"].astype(str).str.strip().str.casefold()
        == normalized,
        template_col,
    ]
    if mapped.empty:
        return None
    candidate = str(mapped.iloc[0]).strip()
    return next(
        (
            name
            for name in TEMPLATES
            if name not in (BUNDLE_TEMPLATE, ADAPT_TEMPLATE)
            and name.casefold() == candidate.casefold()
        ),
        None,
    )


def infer_template_from_reference(
    sku: str, product: dict[str, Any] | None = None
) -> str | None:

    # Without the cache, try the actual PIM fields, most specific first.
    for key in ("subtype", "product_type", "main_category"):
        mapped = lookup_template_for_category((product or {}).get(key))
        if mapped:
            return mapped
    return None


def select_product_template(sku: str, product: dict[str, Any]) -> str | None:
    return infer_template_from_reference(sku, product) or infer_template_from_pim(
        product
    )


CATALOGUE = json.loads((INPUTS_FOLDER / "catalogue.json").read_text(encoding="utf8"))


def fetch_terminology():
    return pd.read_csv(INPUTS_FOLDER / "terms.csv").to_dict("records")


def lookup(sku):
    key = sku.strip().upper()
    if key not in CATALOGUE:
        raise LookupError("Unknown demo SKU. Choose " + ", ".join(CATALOGUE))
    return CATALOGUE[key]


def fetch_product_bundle(
    sku, include_description=False, *, terminology=None, allow_attribute_less=False
):
    sku = sku.strip().upper()
    row = lookup(sku)
    product_id = row["id"]
    product = dict(
        row["attributes"], sku=sku, product_id=product_id, name=row["titles"]["nl"]
    )
    titles = row["titles"].copy()
    title_sources = {lang: "market.title" for lang in titles}
    title_sources["nl"] = "catalogue.name"
    localized_title_count = len(titles)
    missing_titles = [key.upper() for key in LANGUAGES if key not in titles]
    shop_card = {"sale_price": row["price"], "rrp": row.get("rrp", row["price"]), "image_id": sku}
    shop_card_error = description_error = ""
    if terminology is None:
        terminology = fetch_terminology()
    description = row["source"] if include_description else ""
    return {
        "sku": sku,
        "product_id": product_id,
        "product": product,
        "shop_card": shop_card,
        "shop_card_error": shop_card_error,
        "titles": titles,
        "title_sources": title_sources,
        "localized_title_count": localized_title_count,
        "missing_titles": missing_titles,
        "terminology": terminology,
        "existing_description": description,
        "description_error": description_error,
    }


CONTENT_ATTRIBUTE_FIELDS = (
    "brand",
    "main_category",
    "product_type",
    "subtype",
    "league",
    "team",
    "is_teamwear",
    "color",
    "collection",
    "model",
    "fit",
    "campaign",
    "audience",
    "ground",
    "features",
    "gender",
    "purpose",
    "players",
)


def format_product_attributes(product: dict[str, Any]) -> str:
    lines = []
    for key in CONTENT_ATTRIBUTE_FIELDS:
        value = product.get(key)
        if value is None or not str(value).strip():
            continue
        lines.append(f"{key}: {value}")
    return (
        "\n".join(lines) if lines else "Geen aanvullende productinformatie beschikbaar."
    )


def normalized_bundle_input(mode, sku, parts, nl, be, en, fr):
    if mode != "manual":
        return ["existing", str(sku or "").strip().casefold()]
    return [
        "manual",
        [str(part or "").strip().casefold() for part in (parts or [])],
        *[str(title or "").strip() for title in (nl, be, en, fr)],
    ]


def bundle_input_matches(bundle, mode, sku, parts, nl, be, en, fr):
    return bool(
        bundle
        and bundle.get("is_bundle")
        and bundle.get("bundle_input")
        == normalized_bundle_input(mode, sku, parts, nl, be, en, fr)
    )


def fetch_bundle_creation(sku="", *, manual_parts=None, manual_titles=None):
    """Build one bundle source from ordered configurable records, never drop missing descriptions."""
    manual = manual_parts is not None
    if manual:
        titles = {
            code: str(value or "").strip()
            for code, value in (manual_titles or {}).items()
        }
        titles = {
            code: value for code, value in titles.items() if code in LANGUAGES and value
        }
        if not titles.get("nl"):
            raise ValueError("Enter the exact Dutch bundle title.")
        part_skus = [str(part or "").strip() for part in manual_parts]
        if len(part_skus) < 2 or not all(part_skus):
            raise ValueError(
                "Enter at least two configurable SKUs; remove unused empty fields."
            )
        if len({part.casefold() for part in part_skus}) != len(part_skus):
            raise ValueError(
                "Duplicate configurable SKUs are not supported in a manual combination."
            )
        links = [
            {"conf_sku": part, "part_order": i} for i, part in enumerate(part_skus, 1)
        ]
        terminology = fetch_terminology()
        parent = {
            "sku": "MANUAL: " + " + ".join(part_skus),
            "product_id": None,
            "product": {},
            "titles": titles,
            "title_sources": {code: "Manual title" for code in titles},
            "localized_title_count": 0,
            "missing_titles": [
                code.upper() for code in LANGUAGES if code not in titles
            ],
            "terminology": terminology,
        }
    else:
        sku = str(sku or "").strip()
        if not sku:
            raise ValueError("Enter a bundle SKU.")
        parent_row = lookup(sku)
        links = [
            dict(
                conf_sku=k,
                conf_id=lookup(k)["id"],
                bundle_id=parent_row["id"],
                part_order=i,
                conf_kind="B" if lookup(k).get("parts") else "C",
            )
            for i, k in enumerate(parent_row.get("parts", []), 1)
        ]
        if not links:
            raise LookupError(f"No configurable links found for bundle SKU {sku}.")
        if len({row.get("bundle_id") for row in links}) != 1:
            raise RuntimeError(f"Multiple PIM bundle IDs found for SKU {sku}.")
        # Do not let duplicate relationship rows create duplicate products.
        distinct = {}
        for row in links:
            key = row.get("conf_id")
            if key in distinct and distinct[key].get("part_order") != row.get(
                "part_order"
            ):
                raise RuntimeError(
                    f"Configurable {key} has conflicting bundle part orders."
                )
            distinct.setdefault(key, row)
        links = list(distinct.values())
        if len(links) < 2:
            raise ValueError(
                f"Bundle {sku} must contain at least two distinct configurable products."
            )
        parent = fetch_product_bundle(sku, allow_attribute_less=True)
        if parent["product_id"] != int(links[0]["bundle_id"]):
            raise RuntimeError(
                "The loaded bundle product ID does not match its relationship records."
            )
        terminology = parent["terminology"]
    if not parent["titles"].get("nl"):
        raise RuntimeError(
            "No Dutch bundle title is available in the base PIM name or NL market title."
        )
    components, warnings = [], []
    for link in links:
        part_sku = str(link.get("conf_sku") or "").strip()
        if not part_sku:
            raise LookupError(
                f"Bundle component {link.get('conf_id')} has no matching configurable SKU."
            )
        if manual:
            identities = [
                dict(
                    product_id=lookup(part_sku)["id"],
                    kind="B" if lookup(part_sku).get("parts") else "C",
                )
            ]
            if len(identities) != 1 or identities[0].get("kind") != "C":
                raise ValueError(
                    f"SKU {part_sku} is not a unique configurable product (PIM type C)."
                )
            expected_id = int(identities[0]["product_id"])
        else:
            if link.get("conf_kind") != "C":
                raise ValueError(
                    f"Linked SKU {part_sku} is not a configurable product (PIM type C)."
                )
            expected_id = int(link["conf_id"])
        part = fetch_product_bundle(
            part_sku,
            include_description=True,
            terminology=terminology,
            allow_attribute_less=True,
        )
        if part["product_id"] != expected_id:
            raise RuntimeError(f"Configurable product ID mismatch for SKU {part_sku}.")
        part["part_order"] = link.get("part_order")
        # Glossary is stored once on the parent, not repeated in the browser payload.
        part.pop("terminology", None)
        if not part.get("existing_description"):
            warnings.append(
                f"{part_sku}: {part.get('description_error') or 'No Dutch description.'} Using available attributes only; review content."
            )
        if not part.get("titles", {}).get("nl"):
            warnings.append(
                f"{part_sku}: no Dutch component title; using available attributes and description."
            )
        if not any(
            str(part.get("product", {}).get(key) or "").strip()
            for key in CONTENT_ATTRIBUTE_FIELDS
        ) and not part.get("existing_description"):
            raise RuntimeError(
                f"No usable product attributes or description for component {part_sku}."
            )
        components.append(part)
    parent.update(
        is_bundle=True, manual_bundle=manual, components=components, warnings=warnings
    )
    return parent


def infer_template_from_pim(product: dict[str, Any]) -> str | None:
    """Fallback for new SKUs absent from the existing reference mapping."""
    kind = str(product.get("product_type") or "").strip().casefold()
    category = str(product.get("main_category") or "").strip().casefold()
    subtype = str(product.get("subtype") or "").strip().casefold()
    if kind in {"football boots", "football boot"}:
        return "Football Boots"
    if kind in {"goalkeeper gloves", "goalkeeper glove"} or subtype in {
        "goalkeeper gloves",
        "goalkeeper glove",
    }:
        return "Goalkeeper gloves"
    if kind in {"shin guards", "shin guard", "shinguards"} or subtype in {
        "shin guards",
        "shin guard",
        "shinguards",
    }:
        return "Shin guards"
    if category in {"clothing", "apparel"}:
        return "Clothing"
    if category in {"accessories", "accessory", "equipment"}:
        return "Other Accessories"
    return None
