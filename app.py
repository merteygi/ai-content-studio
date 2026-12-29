from __future__ import annotations

import csv
import hashlib
import io
import json
import threading
import time
import uuid
from datetime import datetime
from typing import Any

import dash
import pandas as pd
import plotly.graph_objects as go
from dash import ALL, Input, Output, State, dcc, html, no_update
from dash.exceptions import PreventUpdate
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from src.catalogue import (
    ADAPT_SUGGESTIONS,
    ADAPT_TEMPLATE,
    ADAPT_WORKFLOW,
    BUNDLE_TEMPLATE,
    BUNDLE_WORKFLOW,
    CATALOGUE,
    GENERAL_RULES,
    LANGUAGES,
    TEMPLATES,
    append_adaptation_suggestion,
    bundle_input_matches,
    fetch_bundle_creation,
    fetch_product_bundle,
    normalized_bundle_input,
    resolve_dutch_source,
    select_product_template,
    validate_adaptation_reference,
)
from src.history import initialize_history, read_history
from src.prompts import (
    make_adaptation_prompt,
    make_bundle_prompt,
    make_description_prompt,
    make_translation_prompt,
    matching_terminology_terms,
)
from src.settings import (
    DEFAULT_MODEL,
    LIVE,
    MODEL_INFO,
)
from src.workflows import (
    BATCH_JOBS,
    BATCH_LOCK,
    DEFAULT_TRANSLATION_LANGUAGES,
    TRANSLATION_LANGUAGES,
    adaptation_attribute_rows,
    adaptation_pair_context,
    adaptation_preview_key,
    adaptation_review_messages,
    adaptation_suggestion_indices,
    adaptation_target,
    build_bulk_template,
    bulk_rows_to_tsv,
    parse_bulk_input,
    process_adaptation,
    process_product,
    read_bulk_excel,
    refresh_adaptation_notes,
    run_batch_job,
    selected_translation_languages,
    translate_product_language,
)

HOST, PORT = "127.0.0.1", 8050
APP_TITLE = "AI Content Studio"
REFERENCE_WARNINGS = []
COLORS = {
    "page": "#F3F6FA",
    "surface": "#FFFFFF",
    "surface_soft": "#F8FAFC",
    "border": "#E2E8F0",
    "text": "#0F172A",
    "muted": "#64748B",
    "primary": "#2563EB",
    "primary_dark": "#1D4ED8",
    "success": "#047857",
    "warning": "#B45309",
    "danger": "#B91C1C",
}

PAGE_STYLE = {
    "minHeight": "100vh",
    "backgroundColor": COLORS["page"],
    "fontFamily": "Inter, ui-sans-serif, system-ui, -apple-system, BlinkMacSystemFont, 'Segoe UI', sans-serif",
    "color": COLORS["text"],
    "paddingBottom": "48px",
}
CONTAINER_STYLE = {"width": "min(1600px, calc(100% - 40px))", "margin": "0 auto"}
CARD_STYLE = {
    "backgroundColor": COLORS["surface"],
    "border": f"1px solid {COLORS['border']}",
    "borderRadius": "16px",
    "padding": "22px",
    "boxShadow": "0 6px 24px rgba(15, 23, 42, 0.05)",
    "marginBottom": "18px",
}
INSTRUCTIONS_PANEL_STYLE = {
    **CARD_STYLE,
    "minWidth": "0",
    "marginBottom": "0",
    "padding": "18px",
}
PROMPT_PANEL_STYLE = {
    **INSTRUCTIONS_PANEL_STYLE,
    "display": "flex",
    "flexDirection": "column",
}
EDITOR_ROW_STYLE = {
    "display": "grid",
    "gridTemplateColumns": "repeat(auto-fit, minmax(min(100%, 500px), 1fr))",
    "gap": "18px",
    "alignItems": "stretch",
    "marginBottom": "18px",
}
LABEL_STYLE = {
    "display": "block",
    "fontSize": "13px",
    "fontWeight": "700",
    "marginBottom": "7px",
    "color": "#334155",
}
HELP_STYLE = {
    "fontSize": "12px",
    "color": COLORS["muted"],
    "marginTop": "6px",
    "lineHeight": "1.45",
}
INPUT_STYLE = {
    "width": "100%",
    "height": "42px",
    "border": f"1px solid {COLORS['border']}",
    "borderRadius": "9px",
    "padding": "0 12px",
    "fontSize": "14px",
    "backgroundColor": "#FFFFFF",
    "boxSizing": "border-box",
}
TEXTAREA_STYLE = {
    "width": "100%",
    "minHeight": "190px",
    "border": f"1px solid {COLORS['border']}",
    "borderRadius": "10px",
    "padding": "12px",
    "fontSize": "13px",
    "lineHeight": "1.55",
    "backgroundColor": "#FFFFFF",
    "boxSizing": "border-box",
    "resize": "vertical",
}
BUTTON_STYLE = {
    "height": "42px",
    "border": "none",
    "borderRadius": "9px",
    "backgroundColor": COLORS["primary"],
    "color": "#FFFFFF",
    "fontSize": "13px",
    "fontWeight": "800",
    "padding": "0 16px",
    "cursor": "pointer",
}
SECONDARY_BUTTON_STYLE = {
    "height": "36px",
    "border": f"1px solid {COLORS['border']}",
    "borderRadius": "9px",
    "backgroundColor": "#FFFFFF",
    "color": "#334155",
    "fontSize": "12px",
    "fontWeight": "700",
    "padding": "0 11px",
    "cursor": "pointer",
}


def section_heading(title: str, subtitle: str):
    return html.Div(
        [
            html.H2(
                title,
                style={"fontSize": "18px", "fontWeight": "800", "margin": "0 0 4px"},
            ),
            html.Div(subtitle, style={"fontSize": "12px", "color": COLORS["muted"]}),
        ],
        style={"marginBottom": "17px"},
    )


def _product_image_url(image_id):
    if image_id in ("BOOT-01", "015110"): return f"/assets/{image_id}.png"
    return f"/assets/{image_id}.svg" if image_id in CATALOGUE else None



def _format_product_price(value: Any) -> str | None:
    if value in (None, ""):
        return None
    try:
        amount = float(value)
    except (TypeError, ValueError):
        return None
    # Dutch-style price formatting, e.g. EUR 69,95.
    formatted = f"{amount:,.2f}".replace(",", "_").replace(".", ",").replace("_", ".")
    return f"\u20ac{formatted}"


_PRODUCT_CARD_ATTR_ORDER = (
    "brand",
    "main_category",
    "product_type",
    "league",
    "team",
    "is_teamwear",
    "color",
    "collection",
    "campaign",
    "model",
    "first_day_on_sale",
    "last_day_on_sale",
    "fit",
    "subtype",
    "gender",
    "ground",
    "features",
    "purpose",
    "players",
    "audience",
)
_PRODUCT_CARD_ATTR_LABELS = {
    "main_category": "Main category",
    "product_type": "Product type",
    "is_teamwear": "Teamwear",
    "first_day_on_sale": "First day on sale",
    "last_day_on_sale": "Last day on sale",
    "ground": "Ground / surface",
    "players": "Players / icons",
}


def _split_rows_in_thirds(rows: list[tuple[str, str]]):
    """Same balanced three-column split used by Future Buying."""
    count = len(rows)
    if not count:
        return [], [], []
    base, remainder = divmod(count, 3)
    first_end = base + (1 if remainder > 0 else 0)
    second_end = first_end + base + (1 if remainder > 1 else 0)
    return rows[:first_end], rows[first_end:second_end], rows[second_end:]


def _render_attribute_column(rows: list[tuple[str, str]]):
    if not rows:
        return html.Div()
    return html.Div(
        [
            html.Div(
                [
                    html.Div(
                        label,
                        style={
                            "fontSize": "10px",
                            "color": COLORS["muted"],
                            "padding": "4px 8px 4px 0",
                            "borderBottom": "1px solid #F1F5F9",
                            "alignSelf": "stretch",
                        },
                    ),
                    html.Div(
                        value,
                        style={
                            "fontSize": "11px",
                            "color": "#1F2937",
                            "padding": "4px 0",
                            "borderBottom": "1px solid #F1F5F9",
                            "overflowWrap": "anywhere",
                        },
                    ),
                ],
                style={
                    "display": "grid",
                    "gridTemplateColumns": "minmax(90px, 42%) minmax(0, 1fr)",
                    "columnGap": "7px",
                    "alignItems": "start",
                },
            )
            for label, value in rows
        ],
        style={"minWidth": "0", "flex": "1 1 155px"},
    )


def render_product_data_card(bundle: dict[str, Any]):
    """
    Future Buying-style product card for Content Studio.
    All PIM attributes and localized titles remain inside the card;
    no separate DataTables or expandable tables are rendered.
    """
    product = bundle.get("product") or {}
    titles = bundle.get("titles") or {}
    shop = bundle.get("shop_card") or {}
    product_name = (
        titles.get("nl") or product.get("name") or "Product title unavailable"
    )
    sku = str(bundle.get("sku") or product.get("sku") or "")
    product_id = bundle.get("product_id") or product.get("product_id")

    image_url = _product_image_url(shop.get("image_id"))
    shop_url = "https://www.adidas.nl/copa-mundial-voetbalschoenen/015110.html" if sku == "015110" else image_url

    image_style = {
        "width": "132px",
        "height": "132px",
        "objectFit": "contain",
        "border": "1px solid #E5E7EB",
        "borderRadius": "9px",
        "backgroundColor": "#FFFFFF",
        "display": "block",
        "margin": "0 auto",
    }
    image = (
        html.Img(src=image_url, alt=str(product_name), style=image_style)
        if image_url
        else html.Div(
            [
                html.Div("⚽", style={"fontSize": "36px", "opacity": "0.55"}),
                html.Div(
                    "No product image",
                    style={"fontSize": "10px", "color": COLORS["muted"]},
                ),
            ],
            style={
                **image_style,
                "display": "flex",
                "flexDirection": "column",
                "alignItems": "center",
                "justifyContent": "center",
                "border": "1px dashed #CBD5E1",
            },
        )
    )

    sale_price = _format_product_price(shop.get("sale_price"))
    rrp_price = _format_product_price(shop.get("rrp"))
    if sale_price and rrp_price and sale_price != rrp_price:
        price_children = [
            html.Span(
                sale_price,
                style={"fontSize": "15px", "fontWeight": "850", "color": "#BF2200"},
            ),
            html.Span(
                rrp_price,
                style={
                    "fontSize": "11px",
                    "color": "#94A3B8",
                    "textDecoration": "line-through",
                    "marginLeft": "7px",
                },
            ),
        ]
    elif sale_price or rrp_price:
        price_children = [
            html.Span(
                sale_price or rrp_price,
                style={
                    "fontSize": "14px",
                    "fontWeight": "800",
                    "color": COLORS["text"],
                },
            )
        ]
    else:
        price_children = [
            html.Span(
                "Price unavailable",
                style={
                    "fontSize": "10px",
                    "color": COLORS["muted"],
                },
            )
        ]

    linked_image = (
        html.A(
            image,
            href=shop_url,
            target="_blank",
            rel="noopener noreferrer",
            style={"display": "block", "textDecoration": "none"},
        )
        if shop_url
        else image
    )

    shop_column = html.Div(
        [
            linked_image,
            html.Div(
                price_children,
                style={
                    "display": "flex",
                    "justifyContent": "center",
                    "alignItems": "baseline",
                    "flexWrap": "wrap",
                    "marginTop": "6px",
                    "minHeight": "20px",
                },
            ),
            html.A(
                "View on adidas.nl ↗" if sku == "015110" else "View product image ↗",
                href=shop_url,
                target="_blank",
                rel="noopener noreferrer",
                style={
                    "display": "block",
                    "fontSize": "10px",
                    "color": COLORS["primary"],
                    "textDecoration": "none",
                    "marginTop": "4px",
                },
            )
            if shop_url
            else html.Div(
                "Shop link unavailable",
                style={
                    "fontSize": "10px",
                    "color": COLORS["muted"],
                    "marginTop": "4px",
                },
            ),
        ],
        style={
            "flex": "0 0 154px",
            "maxWidth": "154px",
            "padding": "1px 13px 0 0",
            "textAlign": "center",
            "borderRight": "1px solid #E5E7EB",
            "boxSizing": "border-box",
        },
    )

    detail_rows = []
    for key in _PRODUCT_CARD_ATTR_ORDER:
        value = product.get(key)
        if value not in (None, ""):
            label = _PRODUCT_CARD_ATTR_LABELS.get(
                key, " ".join(part.capitalize() for part in key.split("_"))
            )
            detail_rows.append((label, str(value)))

    known_keys = set(_PRODUCT_CARD_ATTR_ORDER) | {"name", "sku", "product_id"}
    for key in sorted(k for k in product if k not in known_keys):
        value = product.get(key)
        if value not in (None, ""):
            detail_rows.append(
                (
                    " ".join(part.capitalize() for part in key.split("_")),
                    str(value),
                )
            )

    col_a, col_b, col_c = _split_rows_in_thirds(detail_rows)

    def attribute_grid(rows):
        if not rows:
            return html.Div("—", style={"fontSize": "10px", "color": "#94A3B8"})
        return _render_attribute_column(rows)

    title_cards = []
    title_sources = bundle.get("title_sources") or {}
    for language_code, info in LANGUAGES.items():
        localized_title = titles.get(language_code) or "Title missing in PIM"
        nl_source = title_sources.get("nl") if language_code == "nl" else None
        is_fallback = nl_source == "market.title"
        title_cards.append(
            html.Div(
                [
                    html.Div(
                        f"{info['flag']} {info['country']}",
                        style={
                            "fontSize": "9px",
                            "fontWeight": "850",
                            "color": COLORS["muted"],
                            "marginBottom": "3px",
                        },
                    ),
                    html.Div(
                        localized_title,
                        title=localized_title,
                        style={
                            "fontSize": "10px",
                            "lineHeight": "1.3",
                            "color": "#1F2937",
                            "overflowWrap": "anywhere",
                        },
                    ),
                    html.Div(
                        "Fallback: NL market title"
                        if is_fallback
                        else "Primary: base PIM product name",
                        style={
                            "fontSize": "9px",
                            "color": COLORS["warning"]
                            if is_fallback
                            else COLORS["muted"],
                            "marginTop": "3px",
                        },
                    )
                    if nl_source
                    else None,
                ],
                style={
                    "minWidth": "0",
                    "padding": "6px 8px",
                    "border": "1px solid #E8EDF3",
                    "borderRadius": "7px",
                    "backgroundColor": "#FFFFFF",
                },
            )
        )

    title_count = bundle.get(
        "localized_title_count", sum(bool(titles.get(code)) for code in LANGUAGES)
    )
    title_count_label = f"{sum(bool(titles.get(code)) for code in LANGUAGES)}/4 usable titles; {title_count}/4 localized records with titles"

    detail_column = html.Div(
        [
            html.Div(
                str(product_name),
                style={
                    "fontSize": "16px",
                    "fontWeight": "850",
                    "lineHeight": "1.25",
                    "color": "#111827",
                    "overflowWrap": "anywhere",
                },
            ),
            html.Div(
                f"SKU {sku}  ·  Product ID {product_id}",
                style={
                    "fontSize": "10px",
                    "color": COLORS["muted"],
                    "marginTop": "4px",
                },
            ),
            html.Div(
                "PRODUCT DETAILS",
                style={
                    "fontSize": "9px",
                    "fontWeight": "850",
                    "letterSpacing": "0.09em",
                    "color": "#94A3B8",
                    "marginTop": "8px",
                    "marginBottom": "2px",
                },
            ),
            html.Div(
                [
                    attribute_grid(col_a),
                    attribute_grid(col_b),
                    attribute_grid(col_c),
                ],
                style={
                    "display": "grid",
                    "gridTemplateColumns": "repeat(auto-fit, minmax(240px, 1fr))",
                    "gap": "4px 12px",
                    "alignItems": "start",
                    "maxHeight": "132px",
                    "overflowY": "auto",
                    "paddingRight": "5px",
                },
            ),
            html.Div(
                [
                    html.Div(
                        "PIM TITLES BY MARKET",
                        style={
                            "fontSize": "9px",
                            "fontWeight": "850",
                            "letterSpacing": "0.08em",
                            "color": "#94A3B8",
                            "marginBottom": "5px",
                        },
                    ),
                    html.Div(
                        title_cards,
                        style={
                            "display": "grid",
                            "gridTemplateColumns": "repeat(auto-fit, minmax(190px, 1fr))",
                            "gap": "6px",
                        },
                    ),
                    html.Div(
                        title_count_label,
                        style={
                            "fontSize": "9px",
                            "color": COLORS["muted"],
                            "textAlign": "right",
                            "marginTop": "4px",
                        },
                    ),
                ],
                style={
                    "marginTop": "8px",
                    "paddingTop": "7px",
                    "borderTop": "1px solid #E5E7EB",
                },
            ),
        ],
        style={"flex": "1", "minWidth": "280px", "paddingLeft": "13px"},
    )

    return html.Div(
        [
            html.Div(
                [shop_column, detail_column],
                style={
                    "display": "flex",
                    "flexWrap": "wrap",
                    "alignItems": "flex-start",
                    "gap": "11px",
                    "padding": "12px 14px",
                },
            ),
            html.Div(
                (
                    f"Shop image/price lookup warning: {bundle.get('shop_card_error')}"
                    if bundle.get("shop_card_error")
                    else "Demo catalogue · Illustrative prices, product attributes and market titles"
                ),
                style={"fontSize": "9px", "color": "#94A3B8", "padding": "0 14px 8px"},
            ),
        ],
        style={
            "border": "1px solid #E5E7EB",
            "borderRadius": "13px",
            "background": "linear-gradient(180deg, #FCFCFD 0%, #F8FAFC 100%)",
            "boxShadow": "0 4px 15px rgba(15,23,42,0.045)",
            "maxWidth": "100%",
            "boxSizing": "border-box",
        },
    )


def manual_part_inputs(values):
    return [
        html.Div(
            [
                html.Label(f"Configurable product {i + 1} SKU", style=LABEL_STYLE),
                dcc.Input(
                    id={"type": "bundle-part-sku", "index": i},
                    type="text",
                    value=value or "",
                    placeholder="Enter configurable SKU",
                    debounce=False,
                    style=INPUT_STYLE,
                ),
            ],
            style={"marginBottom": "10px"},
        )
        for i, value in enumerate(values)
    ]


def render_bundle_creation_card(bundle):
    if bundle.get("manual_bundle"):
        title_card = html.Div(
            [
                html.H3(bundle["titles"]["nl"], style={"margin": "0 0 6px"}),
                html.Div(
                    "Manual combination — not an existing PIM bundle; no product ID assigned.",
                    style=HELP_STYLE,
                ),
                *[
                    html.Div(
                        f"{code.upper()}: {bundle['titles'].get(code, 'Not supplied')}",
                        style=HELP_STYLE,
                    )
                    for code in TRANSLATION_LANGUAGES
                ],
            ],
            style={**CARD_STYLE, "padding": "14px", "marginBottom": "12px"},
        )
    else:
        title_card = render_product_data_card(bundle)
    component_cards = []
    for i, part in enumerate(bundle["components"], 1):
        description = part.get("existing_description")
        component_cards.append(
            html.Div(
                [
                    html.H4(
                        f"Part {i} — {part['sku']} (order: {part.get('part_order')})",
                        style={"margin": "0 0 8px", "fontSize": "13px"},
                    ),
                    render_product_data_card(part),
                    html.Details(
                        [
                            html.Summary(
                                "Existing Dutch PIM description"
                                if description
                                else "No usable Dutch PIM description — review"
                            ),
                            html.Pre(
                                description
                                or part.get("description_error")
                                or "No description returned.",
                                style={
                                    "whiteSpace": "pre-wrap",
                                    "overflowWrap": "anywhere",
                                    "fontFamily": "inherit",
                                    "fontSize": "12px",
                                },
                            ),
                        ],
                        style={
                            "marginTop": "8px",
                            "color": COLORS["muted"]
                            if description
                            else COLORS["warning"],
                        },
                    ),
                ],
                style={
                    **CARD_STYLE,
                    "padding": "13px",
                    "marginBottom": "0",
                    "minWidth": "0",
                },
            )
        )
    children = [
        title_card,
        html.H3(
            f"Bundle components ({len(bundle['components'])})",
            style={"fontSize": "16px", "margin": "16px 0 9px"},
        ),
        html.Div(component_cards, className="bundle-components-grid"),
    ]
    if bundle.get("warnings"):
        children.append(
            html.Div(
                [
                    html.Strong("Review source warnings"),
                    html.Ul([html.Li(w) for w in bundle["warnings"]]),
                ],
                style={"color": COLORS["warning"], "fontSize": "12px"},
            )
        )
    return html.Div(children)


def language_panel(code: str):
    info = LANGUAGES[code]
    return html.Div(
        [
            html.Div(
                [
                    html.Div(
                        info["flag"], style={"fontSize": "19px", "lineHeight": "1"}
                    ),
                    html.Div(
                        [
                            html.Div(
                                info["language"],
                                style={"fontWeight": "800", "fontSize": "13px"},
                            ),
                            html.Div(
                                info["country"],
                                style={"fontSize": "11px", "color": COLORS["muted"]},
                            ),
                        ],
                        style={"minWidth": "0"},
                    ),
                    html.Div(
                        id=f"status-{code}",
                        children="Waiting",
                        style={
                            "marginLeft": "auto",
                            "fontSize": "10px",
                            "fontWeight": "800",
                            "color": COLORS["muted"],
                            "backgroundColor": "#F1F5F9",
                            "borderRadius": "999px",
                            "padding": "5px 7px",
                            "whiteSpace": "normal",
                            "textAlign": "center",
                        },
                    ),
                ],
                style={
                    "display": "flex",
                    "alignItems": "center",
                    "gap": "9px",
                    "marginBottom": "12px",
                },
            ),
            html.Div(
                [
                    html.Div(
                        "Product title",
                        style={
                            "fontSize": "10px",
                            "fontWeight": "800",
                            "color": COLORS["muted"],
                            "textTransform": "uppercase",
                        },
                    ),
                    html.Button(
                        "Copy title",
                        id=f"copy-title-{code}",
                        n_clicks=0,
                        style={
                            **SECONDARY_BUTTON_STYLE,
                            "height": "27px",
                            "padding": "0 8px",
                            "fontSize": "10px",
                        },
                    ),
                    html.Span(
                        id=f"copy-title-status-{code}",
                        style={"fontSize": "10px", "color": COLORS["success"]},
                    ),
                ],
                style={
                    "display": "flex",
                    "alignItems": "center",
                    "gap": "7px",
                    "marginBottom": "5px",
                },
            ),
            html.Div(
                id=f"title-{code}",
                children="-",
                style={
                    "fontSize": "12px",
                    "fontWeight": "600",
                    "lineHeight": "1.4",
                    "minHeight": "50px",
                    "padding": "9px",
                    "borderRadius": "8px",
                    "backgroundColor": "#F8FAFC",
                    "border": f"1px solid {COLORS['border']}",
                    "overflowWrap": "anywhere",
                    "marginBottom": "9px",
                },
            ),
            dcc.Textarea(
                id=f"text-{code}",
                value="",
                placeholder=f"{info['language']} output will appear here...",
                style={**TEXTAREA_STYLE, "minHeight": "340px"},
            ),
            html.Div(
                [
                    html.Button(
                        "Copy",
                        id=f"copy-{code}",
                        n_clicks=0,
                        style=SECONDARY_BUTTON_STYLE,
                    ),
                    html.Span(
                        id=f"copy-status-{code}",
                        style={"fontSize": "11px", "color": COLORS["success"]},
                    ),
                ],
                style={
                    "display": "flex",
                    "alignItems": "center",
                    "gap": "9px",
                    "marginTop": "9px",
                },
            ),
            html.Div(
                [
                    html.Button(
                        "Refresh translations from NL",
                        id="refresh-translations-button",
                        n_clicks=0,
                        style={**SECONDARY_BUTTON_STYLE, "marginTop": "10px"},
                    ),
                    html.Span(
                        id="refresh-translations-status",
                        style={"fontSize": "11px", "color": COLORS["success"]},
                    ),
                    dcc.ConfirmDialog(
                        id="refresh-translation-confirm",
                        message="Refresh translations using the current Dutch description? This will overwrite the existing generated descriptions for the languages originally requested.",
                        displayed=False,
                    ),
                ],
                style={
                    "display": "flex",
                    "alignItems": "center",
                    "gap": "9px",
                    "flexWrap": "wrap",
                },
            )
            if code == "nl"
            else None,
        ],
        style={
            "minWidth": "270px",
            "backgroundColor": "#FFFFFF",
            "border": f"1px solid {COLORS['border']}",
            "borderRadius": "13px",
            "padding": "13px",
            "boxShadow": "0 2px 9px rgba(15,23,42,0.035)",
        },
    )


# -----------------------------------------------------------------------------
# Dash layout
# -----------------------------------------------------------------------------

app = dash.Dash(__name__)
app.title = APP_TITLE

# Dash html components do not include an html.Style component. Put the spinner
# animation in the document head using Dash's supported index_string template.
app.index_string = """<!DOCTYPE html>
<html>
    <head>
        {%metas%}
        <title>{%title%}</title>
        {%favicon%}
        {%css%}
        <style>
            @keyframes contentStudioSpin {
                from { transform: rotate(0deg); }
                to { transform: rotate(360deg); }
            }
            .content-studio-spinner-ring {
                width: 34px;
                height: 34px;
                border: 4px solid #DBEAFE;
                border-top-color: #2563EB;
                border-radius: 50%;
                animation: contentStudioSpin 0.8s linear infinite;
                margin: 0 auto 10px auto;
            }
            /* Adaptation: reference (2A) and target (2B) share one responsive row. */
            .adapt-product-layout {
                grid-template-columns: repeat(2, minmax(0, 1fr));
                gap: 18px;
                align-items: start;
                min-width: 0;
            }
            .adapt-product-layout > * {
                min-width: 0;
                box-sizing: border-box;
            }
            /* Bundle components form a responsive card grid; bundle overview stays full width. */
            .bundle-components-grid {
                display: grid;
                grid-template-columns: repeat(auto-fit, minmax(min(100%, 540px), 1fr));
                gap: 14px;
                align-items: start;
                min-width: 0;
            }
            @media (max-width: 1050px) {
                .adapt-product-layout { grid-template-columns: minmax(0, 1fr); }
            }
            @media (max-width: 900px) {
                .bundle-components-grid { grid-template-columns: minmax(0, 1fr); }
            }
            #process-button:disabled, #load-product-button:disabled {
                opacity: 0.65;
                cursor: wait !important;
            }
            @media (prefers-reduced-motion: reduce) {
                .content-studio-spinner-ring { animation: none; }
            }
            /* Give virtualized result options enough row height for wrapped titles. */
            #result-product-selector .Select-menu-outer {
                z-index: 20;
                box-shadow: 0 8px 24px rgba(15, 23, 42, 0.14);
            }
            #result-product-selector .VirtualizedSelectOption {
                box-sizing: border-box;
                display: flex;
                align-items: center;
                white-space: normal;
                overflow-wrap: anywhere;
                line-height: 1.35;
                padding: 8px 12px;
                border-bottom: 1px solid #E2E8F0;
                overflow: hidden;
            }
            #result-product-selector .Select-value-label {
                white-space: nowrap;
                overflow: hidden;
                text-overflow: ellipsis;
            }
        </style>
    </head>
    <body>
        {%app_entry%}
        <footer>
            {%config%}
            {%scripts%}
            {%renderer%}
        </footer>
    </body>
</html>"""

reference_warning_text = "Live mode sends prompts to OpenAI and may incur charges." if LIVE else ""

# Explicit overlay: unlike a Loading component around hidden children, this
# is shown by the browser as soon as the callback is running and does not
# depend on a hidden output's loading state or on a database/API response.
BUSY_OVERLAY_STYLE = {
    "position": "fixed",
    "inset": "0",
    "zIndex": 10010,
    "backgroundColor": "rgba(15,23,42,0.55)",
    "backdropFilter": "blur(2px)",
    "alignItems": "center",
    "justifyContent": "center",
    "padding": "20px",
    "boxSizing": "border-box",
}
BUSY_VISIBLE = {**BUSY_OVERLAY_STYLE, "display": "flex"}
BUSY_HIDDEN = {**BUSY_OVERLAY_STYLE, "display": "none"}


def busy_overlay(component_id: str, heading: str, message: str):
    return html.Div(
        id=component_id,
        style=BUSY_HIDDEN,
        role="status",
        **{"aria-live": "polite"},
        children=html.Div(
            [
                html.Div(className="content-studio-spinner-ring"),
                html.Div(
                    heading,
                    style={"fontSize": "18px", "fontWeight": "800", "color": "#0F172A"},
                ),
                html.Div(
                    message,
                    style={
                        "fontSize": "13px",
                        "color": "#64748B",
                        "marginTop": "8px",
                        "lineHeight": "1.5",
                    },
                ),
            ],
            style={
                "width": "min(430px, 100%)",
                "boxSizing": "border-box",
                "backgroundColor": "#FFFFFF",
                "border": "1px solid #E2E8F0",
                "borderRadius": "16px",
                "padding": "30px 26px",
                "textAlign": "center",
                "boxShadow": "0 20px 70px rgba(15,23,42,0.25)",
            },
        ),
    )


app.layout = html.Div(
    [
        html.Div(
            [
                html.Div(
                    [
                        html.Div(
                            [
                                html.Div(
                                    "CONTENT OPERATIONS",
                                    style={
                                        "fontSize": "10px",
                                        "fontWeight": "800",
                                        "letterSpacing": "0.15em",
                                        "color": "#BFDBFE",
                                        "marginBottom": "7px",
                                    },
                                ),
                                html.H1(
                                    APP_TITLE,
                                    style={
                                        "fontSize": "29px",
                                        "lineHeight": "1.1",
                                        "fontWeight": "850",
                                        "color": "#FFFFFF",
                                        "margin": "0 0 8px",
                                    },
                                ),
                                html.P(
                                    "Generate, localize and prepare product content for the NL, BE, EN and FR storefronts.",
                                    style={
                                        "fontSize": "13px",
                                        "color": "#DBEAFE",
                                        "margin": "0",
                                        "maxWidth": "780px",
                                    },
                                ),
                            ]
                        ),
                        html.Div(
                            "CONTENT STUDIO V5.5   ·   DEMO" if not LIVE else "LIVE  /  OPENAI",
                            style={
                                "backgroundColor": "rgba(255,255,255,0.13)",
                                "border": "1px solid rgba(255,255,255,0.22)",
                                "borderRadius": "999px",
                                "padding": "8px 12px",
                                "fontSize": "11px",
                                "fontWeight": "800",
                                "color": "#FFFFFF",
                                "whiteSpace": "nowrap",
                            },
                        ),
                    ],
                    style={
                        **CONTAINER_STYLE,
                        "display": "flex",
                        "alignItems": "center",
                        "justifyContent": "space-between",
                        "gap": "20px",
                        "paddingTop": "25px",
                        "paddingBottom": "25px",
                    },
                ),
            ],
            style={
                "background": "linear-gradient(135deg, #0F172A 0%, #1E3A8A 58%, #2563EB 100%)",
                "marginBottom": "24px",
                "boxShadow": "0 10px 30px rgba(15, 23, 42, 0.14)",
            },
        ),
        html.Div(
            [
                html.Div(
                    reference_warning_text,
                    style={
                        **CARD_STYLE,
                        "padding": "10px 14px",
                        "fontSize": "12px",
                        "color": COLORS["warning"],
                        "display": "block" if reference_warning_text else "none",
                    },
                ),
                html.Div(
                    [
                        section_heading(
                            "1. Choose your workflow",
                            "Select how many products you want to process and what content you need.",
                        ),
                        html.Label("Production scope", style=LABEL_STYLE),
                        dcc.RadioItems(
                            id="production-scope",
                            value="single",
                            inline=True,
                            options=[
                                {"label": "  Single Product", "value": "single"},
                                {"label": "  Bulk Production", "value": "bulk"},
                            ],
                            labelStyle={
                                "display": "inline-flex",
                                "alignItems": "center",
                                "padding": "12px 16px",
                                "border": f"1px solid {COLORS['border']}",
                                "borderRadius": "10px",
                                "marginRight": "9px",
                                "fontWeight": "700",
                                "fontSize": "13px",
                                "cursor": "pointer",
                            },
                            inputStyle={"marginRight": "7px"},
                        ),
                        html.Div(style={"height": "15px"}),
                        html.Label("Content workflow", style=LABEL_STYLE),
                        dcc.Dropdown(
                            id="content-workflow",
                            options=[
                                {
                                    "label": "Only Description",
                                    "value": "Only Description",
                                },
                                {
                                    "label": "Only Translation",
                                    "value": "Only Translation",
                                },
                                {
                                    "label": "Description + Translation",
                                    "value": "Description + Translation",
                                },
                                {"label": BUNDLE_WORKFLOW, "value": BUNDLE_WORKFLOW},
                                {"label": ADAPT_WORKFLOW, "value": ADAPT_WORKFLOW},
                            ],
                            value="Description + Translation",
                            clearable=False,
                        ),
                        html.Div(
                            "Dutch is the source language. Translations/localizations are generated after the Dutch source is ready.",
                            style=HELP_STYLE,
                        ),
                        html.Div(
                            [
                                html.Label("Translation languages", style=LABEL_STYLE),
                                dcc.Checklist(
                                    id="translation-languages",
                                    options=[
                                        {
                                            "label": f"{LANGUAGES[c]['flag']} {LANGUAGES[c]['country']}",
                                            "value": c,
                                        }
                                        for c in TRANSLATION_LANGUAGES
                                    ],
                                    value=[],
                                    inline=True,
                                    labelStyle={
                                        "display": "inline-flex",
                                        "alignItems": "center",
                                        "padding": "10px 14px",
                                        "border": f"1px solid {COLORS['border']}",
                                        "borderRadius": "9px",
                                        "marginRight": "8px",
                                        "marginBottom": "5px",
                                        "cursor": "pointer",
                                        "fontSize": "13px",
                                    },
                                    inputStyle={"marginRight": "7px"},
                                ),
                                html.Div(
                                    id="translation-language-help", style=HELP_STYLE
                                ),
                            ],
                            id="translation-languages-wrap",
                            style={"marginTop": "15px"},
                        ),
                    ],
                    style=CARD_STYLE,
                ),
                html.Div(
                    [
                        html.Div(
                            id="adapt-source-card",
                            style={**CARD_STYLE, "display": "none", "minWidth": "0"},
                            children=[
                                section_heading(
                                    "2A. Select your reference product",
                                    "Choose the existing Dutch product description you want to reuse.",
                                ),
                                dcc.RadioItems(
                                    id="adapt-reference-method",
                                    value="pim",
                                    inline=True,
                                    options=[
                                        {
                                            "label": " Load reference product from PIM",
                                            "value": "pim",
                                        },
                                        {
                                            "label": " Paste reference description manually",
                                            "value": "manual",
                                        },
                                    ],
                                    labelStyle={
                                        "marginRight": "18px",
                                        "fontSize": "13px",
                                    },
                                ),
                                html.Div(
                                    [
                                        html.Label("Reference SKU", style=LABEL_STYLE),
                                        html.Div(
                                            [
                                                dcc.Input(
                                                    id="adapt-source-sku",
                                                    type="text",
                                                    placeholder="Enter reference SKU",
                                                    style={
                                                        **INPUT_STYLE,
                                                        "maxWidth": "360px",
                                                    },
                                                ),
                                                html.Button(
                                                    "Load reference",
                                                    id="adapt-load-source",
                                                    n_clicks=0,
                                                    style=SECONDARY_BUTTON_STYLE,
                                                ),
                                            ],
                                            style={
                                                "display": "flex",
                                                "gap": "10px",
                                                "alignItems": "center",
                                                "flexWrap": "wrap",
                                            },
                                        ),
                                        html.Div(
                                            id="adapt-source-status",
                                            style={
                                                **HELP_STYLE,
                                                "marginBottom": "10px",
                                            },
                                        ),
                                        html.Div(
                                            id="adapt-reference-loaded",
                                            style={"marginBottom": "10px"},
                                        ),
                                    ],
                                    id="adapt-reference-pim-wrap",
                                    style={"marginTop": "12px"},
                                ),
                                html.Label(
                                    "Reference description (NL)",
                                    style={**LABEL_STYLE, "marginTop": "14px"},
                                ),
                                dcc.Textarea(
                                    id="adapt-source-text",
                                    value="",
                                    placeholder="Load a reference SKU or paste the full Dutch description here...",
                                    style={**TEXTAREA_STYLE, "minHeight": "310px"},
                                ),
                                html.Div(
                                    "You can edit this description. The reference stays loaded when you switch targets or generate another description in this tab. Changing the reference SKU requires loading it again.",
                                    style=HELP_STYLE,
                                ),
                                dcc.Store(id="adapt-source-store"),
                            ],
                        ),
                        html.Div(
                            [
                                html.Div(
                                    section_heading(
                                        "2. Select your products",
                                        "Product data, localized titles and terminology come from the sample catalogue.",
                                    ),
                                    id="product-section-heading",
                                ),
                                html.Div(
                                    id="single-input-section",
                                    children=[
                                        html.Div(
                                            [
                                                html.Label(
                                                    "Target product input method",
                                                    style=LABEL_STYLE,
                                                ),
                                                dcc.RadioItems(
                                                    id="adapt-target-method",
                                                    value="pim",
                                                    inline=True,
                                                    options=[
                                                        {
                                                            "label": " Load target product from PIM",
                                                            "value": "pim",
                                                        },
                                                        {
                                                            "label": " Enter target product title manually",
                                                            "value": "manual",
                                                        },
                                                    ],
                                                    labelStyle={
                                                        "marginRight": "18px",
                                                        "fontSize": "13px",
                                                    },
                                                ),
                                                html.Div(
                                                    "Reuse an approved description for a technically comparable product, club or colourway.",
                                                    style=HELP_STYLE,
                                                ),
                                            ],
                                            id="adapt-method-wrap",
                                            style={"display": "none"},
                                        ),
                                        html.Div(
                                            [
                                                html.Label(
                                                    "Target product title (NL, required)",
                                                    style=LABEL_STYLE,
                                                ),
                                                dcc.Input(
                                                    id="adapt-title-nl",
                                                    type="text",
                                                    placeholder="Enter the exact new product title",
                                                    style=INPUT_STYLE,
                                                ),
                                                html.Details(
                                                    [
                                                        html.Summary(
                                                            "Optional market titles (AI generates missing titles)",
                                                            style={
                                                                "fontWeight": "700",
                                                                "fontSize": "13px",
                                                                "marginBottom": "8px",
                                                            },
                                                        ),
                                                        *[
                                                            html.Div(
                                                                [
                                                                    html.Label(
                                                                        f"{c.upper()} product title",
                                                                        style=LABEL_STYLE,
                                                                    ),
                                                                    dcc.Input(
                                                                        id=f"adapt-title-{c}",
                                                                        type="text",
                                                                        placeholder=f"Optional {c.upper()} title; leave blank for AI",
                                                                        style=INPUT_STYLE,
                                                                    ),
                                                                ],
                                                                style={
                                                                    "marginBottom": "9px"
                                                                },
                                                            )
                                                            for c in TRANSLATION_LANGUAGES
                                                        ],
                                                    ],
                                                    open=True,
                                                    style={"marginTop": "12px"},
                                                ),
                                            ],
                                            id="adapt-manual-wrap",
                                            style={"display": "none"},
                                        ),
                                        html.Div(
                                            [
                                                html.Label(
                                                    "Bundle input method",
                                                    style=LABEL_STYLE,
                                                ),
                                                dcc.RadioItems(
                                                    id="bundle-input-method",
                                                    value="existing",
                                                    inline=True,
                                                    options=[
                                                        {
                                                            "label": " Existing bundle SKU",
                                                            "value": "existing",
                                                        },
                                                        {
                                                            "label": " Combine configurable products manually",
                                                            "value": "manual",
                                                        },
                                                    ],
                                                    labelStyle={
                                                        "marginRight": "18px",
                                                        "fontSize": "13px",
                                                    },
                                                ),
                                            ],
                                            id="bundle-input-method-wrap",
                                            style={"display": "none"},
                                        ),
                                        html.Div(
                                            [
                                                html.Label(
                                                    "Product SKU",
                                                    id="sku-input-label",
                                                    style=LABEL_STYLE,
                                                ),
                                                dcc.Input(
                                                    id="sku-input",
                                                    type="text",
                                                    value="",
                                                    placeholder="BOOT-01 or KIT-01",
                                                    debounce=True,
                                                    style=INPUT_STYLE,
                                                ),
                                            ],
                                            id="existing-sku-wrap",
                                        ),
                                        html.Div(
                                            [
                                                html.Label(
                                                    "Exact Dutch bundle title (required)",
                                                    style=LABEL_STYLE,
                                                ),
                                                dcc.Input(
                                                    id="manual-bundle-title-nl",
                                                    type="text",
                                                    placeholder="Enter the complete bundle title",
                                                    debounce=False,
                                                    style=INPUT_STYLE,
                                                ),
                                                html.Div(
                                                    id="manual-bundle-parts",
                                                    children=manual_part_inputs(
                                                        ["", ""]
                                                    ),
                                                    style={"marginTop": "12px"},
                                                ),
                                                html.Div(
                                                    [
                                                        html.Button(
                                                            "+ Add configurable product",
                                                            id="add-bundle-part",
                                                            n_clicks=0,
                                                            style=SECONDARY_BUTTON_STYLE,
                                                        ),
                                                        html.Button(
                                                            "Remove last configurable",
                                                            id="remove-bundle-part",
                                                            n_clicks=0,
                                                            style=SECONDARY_BUTTON_STYLE,
                                                        ),
                                                    ],
                                                    style={
                                                        "display": "flex",
                                                        "gap": "8px",
                                                        "flexWrap": "wrap",
                                                    },
                                                ),
                                                html.Div(
                                                    "At least two different configurable SKUs are required. Add as many parts as needed.",
                                                    style=HELP_STYLE,
                                                ),
                                                html.Details(
                                                    [
                                                        html.Summary(
                                                            "Optional market titles (AI generates missing titles)",
                                                            style={
                                                                "fontWeight": "700",
                                                                "fontSize": "13px",
                                                                "marginBottom": "8px",
                                                            },
                                                        ),
                                                        *[
                                                            html.Div(
                                                                [
                                                                    html.Label(
                                                                        f"{code.upper()} bundle title",
                                                                        style=LABEL_STYLE,
                                                                    ),
                                                                    dcc.Input(
                                                                        id=f"manual-bundle-title-{code}",
                                                                        type="text",
                                                                        debounce=False,
                                                                        placeholder=f"Optional {code.upper()} title; leave blank for AI",
                                                                        style=INPUT_STYLE,
                                                                    ),
                                                                ],
                                                                style={
                                                                    "marginBottom": "9px"
                                                                },
                                                            )
                                                            for code in TRANSLATION_LANGUAGES
                                                        ],
                                                    ],
                                                    open=True,
                                                    style={"marginTop": "12px"},
                                                ),
                                            ],
                                            id="manual-bundle-wrap",
                                            style={"display": "none"},
                                        ),
                                        html.Div(
                                            [
                                                html.Button(
                                                    "Load product data",
                                                    id="load-product-button",
                                                    n_clicks=0,
                                                    style=SECONDARY_BUTTON_STYLE,
                                                ),
                                                html.Span(
                                                    id="product-load-status",
                                                    style={
                                                        "fontSize": "12px",
                                                        "color": COLORS["muted"],
                                                        "alignSelf": "center",
                                                    },
                                                ),
                                            ],
                                            style={
                                                "display": "flex",
                                                "gap": "10px",
                                                "alignItems": "center",
                                                "marginTop": "10px",
                                                "flexWrap": "wrap",
                                            },
                                            id="target-load-wrap",
                                        ),
                                    ],
                                ),
                                html.Div(
                                    id="bulk-input-section",
                                    style={"display": "none"},
                                    children=[
                                        html.Div(
                                            [
                                                html.Div(
                                                    [
                                                        html.Label(
                                                            "Upload Excel",
                                                            style=LABEL_STYLE,
                                                        ),
                                                        dcc.Upload(
                                                            id="bulk-excel-upload",
                                                            multiple=False,
                                                            accept=".xlsx",
                                                            children=html.Div(
                                                                [
                                                                    "Drop an .xlsx file here or ",
                                                                    html.Strong(
                                                                        "browse"
                                                                    ),
                                                                ]
                                                            ),
                                                            style={
                                                                "padding": "18px",
                                                                "textAlign": "center",
                                                                "border": "1px dashed #94A3B8",
                                                                "borderRadius": "9px",
                                                                "backgroundColor": "#F8FAFC",
                                                                "cursor": "pointer",
                                                                "fontSize": "13px",
                                                            },
                                                        ),
                                                    ],
                                                    style={"flex": "1 1 270px"},
                                                ),
                                                html.Div(
                                                    [
                                                        html.Button(
                                                            "Download Excel template",
                                                            id="download-bulk-template",
                                                            n_clicks=0,
                                                            style=SECONDARY_BUTTON_STYLE,
                                                        ),
                                                        dcc.Download(
                                                            id="bulk-template-download"
                                                        ),
                                                        html.Div(
                                                            "Required: sku. Optional: extra notes. Keep SKUs formatted as text.",
                                                            style=HELP_STYLE,
                                                        ),
                                                    ],
                                                    style={
                                                        "flex": "0 1 330px",
                                                        "alignSelf": "center",
                                                    },
                                                ),
                                            ],
                                            style={
                                                "display": "flex",
                                                "gap": "16px",
                                                "flexWrap": "wrap",
                                                "marginBottom": "10px",
                                            },
                                        ),
                                        html.Div(
                                            id="bulk-upload-status",
                                            style={
                                                **HELP_STYLE,
                                                "whiteSpace": "pre-wrap",
                                            },
                                        ),
                                        html.Label(
                                            "Paste or review product SKUs",
                                            style={**LABEL_STYLE, "marginTop": "12px"},
                                        ),
                                        dcc.Textarea(
                                            id="bulk-skus",
                                            placeholder="Paste one SKU per line, or copy both Excel columns (SKU and extra notes). Uploaded rows appear here and can be edited.",
                                            style={
                                                **TEXTAREA_STYLE,
                                                "minHeight": "130px",
                                                "fontFamily": "monospace",
                                            },
                                        ),
                                        html.Div(
                                            id="bulk-input-count", style=HELP_STYLE
                                        ),
                                        html.Div(
                                            "Bulk production uses the predefined General rules and the relevant product template for each SKU. In bundle mode enter existing bundle SKUs; manual combinations are single-product only. Extra notes apply only to their own product.",
                                            style={**HELP_STYLE, "marginTop": "12px"},
                                        ),
                                    ],
                                ),
                                html.Div(
                                    id="product-data-preview",
                                    style={"marginTop": "15px"},
                                ),
                                html.Div(
                                    id="adapt-comparison", style={"marginTop": "10px"}
                                ),
                                dcc.Store(id="product-data-store"),
                                dcc.Store(id="bundle-prompt-load-id"),
                            ],
                            style={**CARD_STYLE, "minWidth": "0"},
                        ),
                    ],
                    id="adapt-product-layout",
                    className="adapt-product-layout",
                    style={"display": "block"},
                ),
                html.Div(
                    id="translation-source-card",
                    style={**CARD_STYLE, "display": "none"},
                    children=[
                        section_heading(
                            "Dutch source description",
                            "Only Translation uses the stored NL description, without generating a new Dutch description. Edit it here only if you want to override the source.",
                        ),
                        dcc.Textarea(
                            id="manual-source-description",
                            value="",
                            placeholder="The existing Dutch PIM description will be loaded after you load the product. You can replace it here.",
                            style={**TEXTAREA_STYLE, "minHeight": "220px"},
                        ),
                        html.Div(id="source-description-status", style=HELP_STYLE),
                    ],
                ),
                html.Div(
                    [
                        html.Div(
                            [
                                html.Div(
                                    section_heading(
                                        "3. Set the content instructions",
                                        "Pick a product template and adjust the rules only when needed.",
                                    ),
                                    id="instructions-section-heading",
                                ),
                                html.Div(
                                    [
                                        html.Div(
                                            [
                                                html.Label(
                                                    "Product template",
                                                    style=LABEL_STYLE,
                                                ),
                                                html.Div(
                                                    [
                                                        dcc.Dropdown(
                                                            id="template-dropdown",
                                                            options=[
                                                                {"label": k, "value": k}
                                                                for k in TEMPLATES
                                                                if k
                                                                not in (
                                                                    BUNDLE_TEMPLATE,
                                                                    ADAPT_TEMPLATE,
                                                                )
                                                            ],
                                                            value=None,
                                                            placeholder="Select a product template",
                                                            clearable=True,
                                                        ),
                                                        html.Div(
                                                            "Category mapping: inputs/categories.csv. You can change the template manually.",
                                                            style=HELP_STYLE,
                                                        ),
                                                    ],
                                                    id="category-template-wrap",
                                                ),
                                                html.Div(
                                                    [
                                                        html.Div(
                                                            ADAPT_TEMPLATE,
                                                            style={
                                                                **INPUT_STYLE,
                                                                "display": "flex",
                                                                "alignItems": "center",
                                                                "fontWeight": "700",
                                                            },
                                                        ),
                                                        html.Div(
                                                            "Edit the dedicated adaptation rules under Advanced instructions.",
                                                            style=HELP_STYLE,
                                                        ),
                                                    ],
                                                    id="adapt-template-wrap",
                                                    style={"display": "none"},
                                                ),
                                            ],
                                            style={
                                                "flex": "1 1 220px",
                                                "minWidth": "0",
                                            },
                                        ),
                                        html.Div(
                                            [
                                                html.Label(
                                                    "ChatGPT model",
                                                    style=LABEL_STYLE,
                                                ),
                                                dcc.Dropdown(
                                                    id="model-dropdown",
                                                    options=[
                                                        {
                                                            "label": f"{v['name']} - {v['note']}",
                                                            "value": k,
                                                        }
                                                        for k, v in MODEL_INFO.items()
                                                    ],
                                                    value=DEFAULT_MODEL,
                                                    clearable=False,
                                                ),
                                                html.Div(
                                                    "Offline examples use fixed responses. Live mode sends prompts to OpenAI.",
                                                    style=HELP_STYLE,
                                                ),
                                            ],
                                            style={
                                                "flex": "1 1 220px",
                                                "minWidth": "0",
                                            },
                                        ),
                                    ],
                                    style={
                                        "display": "flex",
                                        "gap": "15px",
                                        "flexWrap": "wrap",
                                        "marginBottom": "15px",
                                    },
                                ),
                                html.Label(
                                    "Extra instructions (optional)",
                                    id="extra-instructions-label",
                                    style=LABEL_STYLE,
                                ),
                                html.Div(
                                    [
                                        html.Div(
                                            id="adapt-difference-status",
                                            style={**HELP_STYLE, "marginBottom": "8px"},
                                        ),
                                        html.Div(
                                            id="adapt-suggestion-help",
                                            children="Relevant suggestions — click to insert, combine or edit.",
                                            style={**HELP_STYLE, "marginBottom": "8px"},
                                        ),
                                        html.Div(
                                            [
                                                html.Button(
                                                    "+ " + label,
                                                    id={
                                                        "type": "adapt-suggestion",
                                                        "index": i,
                                                    },
                                                    n_clicks=0,
                                                    title=text,
                                                    style={
                                                        **SECONDARY_BUTTON_STYLE,
                                                        "height": "auto",
                                                        "minHeight": "32px",
                                                        "padding": "6px 9px",
                                                        "display": "none",
                                                    },
                                                )
                                                for i, (label, text) in enumerate(
                                                    ADAPT_SUGGESTIONS
                                                )
                                            ],
                                            style={
                                                "display": "flex",
                                                "flexWrap": "wrap",
                                                "gap": "6px",
                                            },
                                        ),
                                        html.Div(
                                            "Detected differences are editable. New targets replace the previous detected rows (including edits that keep their '- Label:' prefix). Other notes are retained; review them for each target. Only specify verified technical differences.",
                                            style={**HELP_STYLE, "marginBottom": "8px"},
                                        ),
                                        dcc.Textarea(
                                            id="adapt-extra-instructions",
                                            value="",
                                            placeholder="Detected PIM differences appear here. Add, edit or remove instructions...",
                                            style={
                                                **TEXTAREA_STYLE,
                                                "height": "190px",
                                                "minHeight": "150px",
                                            },
                                        ),
                                        dcc.Store(
                                            id="adapt-differences-store", data={}
                                        ),
                                    ],
                                    id="adapt-suggestions-wrap",
                                    style={"display": "none"},
                                ),
                                dcc.Textarea(
                                    id="extra-instructions",
                                    placeholder="For example: focus on the new collection, explain the fit, or highlight a specific product technology.",
                                    style={
                                        **TEXTAREA_STYLE,
                                        "height": "70px",
                                        "minHeight": "65px",
                                    },
                                ),
                                html.Div(
                                    [
                                        html.Div(
                                            [
                                                html.Button(
                                                    "Reset detected differences",
                                                    id="adapt-reset-differences",
                                                    n_clicks=0,
                                                    style=SECONDARY_BUTTON_STYLE,
                                                ),
                                                html.Button(
                                                    "Clear instructions",
                                                    id="adapt-clear-instructions",
                                                    n_clicks=0,
                                                    style=SECONDARY_BUTTON_STYLE,
                                                ),
                                            ],
                                            style={
                                                "display": "flex",
                                                "gap": "8px",
                                                "flexWrap": "wrap",
                                            },
                                        ),
                                    ],
                                    id="adapt-confirm-wrap",
                                    style={"display": "none"},
                                ),
                                html.Details(
                                    [
                                        html.Summary(
                                            "Advanced instructions",
                                            style={
                                                "fontSize": "13px",
                                                "fontWeight": "800",
                                                "cursor": "pointer",
                                                "padding": "13px 0",
                                            },
                                        ),
                                        html.Div(
                                            [
                                                html.Div(
                                                    [
                                                        html.Label(
                                                            "General rules",
                                                            style=LABEL_STYLE,
                                                        ),
                                                        dcc.Textarea(
                                                            id="general-rules",
                                                            value=GENERAL_RULES,
                                                            style={
                                                                **TEXTAREA_STYLE,
                                                                "height": "190px",
                                                                "minHeight": "150px",
                                                                "fontSize": "12px",
                                                            },
                                                        ),
                                                        html.Div(
                                                            "Global writing rules for regular description creation (not used for adaptation).",
                                                            style=HELP_STYLE,
                                                        ),
                                                    ],
                                                    id="general-rules-wrap",
                                                    style={
                                                        "flex": "1 1 215px",
                                                        "minWidth": "0",
                                                    },
                                                ),
                                                html.Div(
                                                    [
                                                        html.Label(
                                                            "Template tips",
                                                            id="template-tips-label",
                                                            style=LABEL_STYLE,
                                                        ),
                                                        dcc.Textarea(
                                                            id="template-tips",
                                                            value="",
                                                            placeholder="Choose a product template to load its category-specific instructions.",
                                                            style={
                                                                **TEXTAREA_STYLE,
                                                                "height": "190px",
                                                                "minHeight": "150px",
                                                                "fontSize": "12px",
                                                            },
                                                        ),
                                                        html.Div(
                                                            "These instructions update automatically when you select another product template. You can edit them before generating.",
                                                            style=HELP_STYLE,
                                                        ),
                                                    ],
                                                    style={
                                                        "flex": "1 1 215px",
                                                        "minWidth": "0",
                                                    },
                                                ),
                                            ],
                                            style={
                                                "display": "flex",
                                                "gap": "18px",
                                                "flexWrap": "wrap",
                                                "paddingTop": "8px",
                                            },
                                        ),
                                    ],
                                    open=True,
                                ),
                            ],
                            id="single-instructions-card",
                            style=INSTRUCTIONS_PANEL_STYLE,
                        ),
                        html.Div(
                            [
                                section_heading(
                                    "4. Review the prepared prompt",
                                    "This is the exact editable user prompt that will be sent to the selected model.",
                                ),
                                html.Div(
                                    [
                                        html.Div(
                                            [
                                                html.Label(
                                                    "Translation target",
                                                    style=LABEL_STYLE,
                                                ),
                                                dcc.Dropdown(
                                                    id="prompt-target-language",
                                                    options=[
                                                        {
                                                            "label": f"{LANGUAGES[c]['flag']} {LANGUAGES[c]['label']} · {LANGUAGES[c]['country']}",
                                                            "value": c,
                                                        }
                                                        for c in DEFAULT_TRANSLATION_LANGUAGES
                                                    ],
                                                    value="fr",
                                                    clearable=False,
                                                ),
                                            ],
                                            id="prompt-target-language-wrap",
                                            style={
                                                "display": "none",
                                                "width": "min(360px, 100%)",
                                                "marginBottom": "10px",
                                            },
                                        ),
                                    ]
                                ),
                                dcc.Textarea(
                                    id="prepared-prompt",
                                    value="",
                                    disabled=True,
                                    placeholder="Load a product to prepare the prompt.",
                                    style={
                                        **TEXTAREA_STYLE,
                                        "minHeight": "300px",
                                        "flex": "1 1 auto",
                                        "fontFamily": "Consolas, 'Courier New', monospace",
                                        "fontSize": "11px",
                                        "backgroundColor": "#F8FAFC",
                                    },
                                ),
                                html.Div(
                                    id="prompt-preview-status",
                                    children="Load a product to prepare the exact prompt.",
                                    style=HELP_STYLE,
                                ),
                            ],
                            id="prompt-review-card",
                            style=PROMPT_PANEL_STYLE,
                        ),
                    ],
                    id="single-editor-row",
                    style=EDITOR_ROW_STYLE,
                ),
                html.Div(
                    [
                        html.Div(
                            [
                                html.Div(
                                    [
                                        html.H2(
                                            "5. Generate content",
                                            id="generate-heading",
                                            style={
                                                "fontSize": "18px",
                                                "fontWeight": "800",
                                                "margin": "0 0 4px",
                                            },
                                        ),
                                        html.Div(
                                            "Single products are processed immediately. Bulk products are processed sequentially with live progress and ETA.",
                                            style={
                                                "fontSize": "12px",
                                                "color": COLORS["muted"],
                                            },
                                        ),
                                    ]
                                ),
                                html.Div(
                                    [
                                        html.Label(
                                            "ChatGPT model",
                                            style={
                                                **LABEL_STYLE,
                                                "marginBottom": "4px",
                                            },
                                        ),
                                        dcc.Dropdown(
                                            id="bulk-model-dropdown",
                                            options=[
                                                {
                                                    "label": f"{v['name']} - {v['note']}",
                                                    "value": k,
                                                }
                                                for k, v in MODEL_INFO.items()
                                            ],
                                            value=DEFAULT_MODEL,
                                            clearable=False,
                                        ),
                                    ],
                                    id="bulk-model-wrap",
                                    style={
                                        "display": "none",
                                        "minWidth": "270px",
                                        "flex": "0 1 330px",
                                    },
                                ),
                            ],
                            style={
                                "display": "flex",
                                "alignItems": "center",
                                "justifyContent": "space-between",
                                "gap": "15px",
                                "flexWrap": "wrap",
                            },
                        ),
                        html.Div(
                            [
                                html.Div(
                                    "TECHNICAL COMPATIBILITY CHECK — REQUIRED",
                                    style={
                                        "fontSize": "12px",
                                        "letterSpacing": "0.06em",
                                        "fontWeight": "850",
                                        "marginBottom": "8px",
                                    },
                                ),
                                html.Div(
                                    id="adapt-review-messages",
                                    style={"fontSize": "13px", "lineHeight": "1.5"},
                                ),
                                dcc.Checklist(
                                    id="adapt-confirm",
                                    options=[
                                        {
                                            "label": " I have reviewed the products and confirm that the reference is technically comparable, except for the known differences in Additional instructions.",
                                            "value": "confirmed",
                                        }
                                    ],
                                    value=[],
                                    labelStyle={
                                        "display": "flex",
                                        "alignItems": "flex-start",
                                        "gap": "10px",
                                        "fontWeight": "750",
                                        "fontSize": "14px",
                                        "lineHeight": "1.5",
                                        "cursor": "pointer",
                                    },
                                    inputStyle={
                                        "width": "20px",
                                        "height": "20px",
                                        "margin": "2px 0 0",
                                        "flexShrink": 0,
                                    },
                                    style={
                                        "padding": "12px",
                                        "marginTop": "12px",
                                        "backgroundColor": "#FFFFFF",
                                        "borderRadius": "8px",
                                        "border": "1px solid #D1D5DB",
                                    },
                                ),
                                html.Div(
                                    id="adapt-review-status",
                                    role="status",
                                    **{"aria-live": "polite"},
                                    style={
                                        "fontSize": "12px",
                                        "fontWeight": "700",
                                        "marginTop": "8px",
                                    },
                                ),
                            ],
                            id="adapt-review-panel",
                            style={"display": "none"},
                        ),
                        html.Button(
                            "Generate content",
                            id="process-button",
                            n_clicks=0,
                            style={
                                **BUTTON_STYLE,
                                "width": "100%",
                                "height": "58px",
                                "fontSize": "17px",
                                "marginTop": "16px",
                                "display": "block",
                                "boxSizing": "border-box",
                            },
                        ),
                        html.Div(
                            id="generation-message",
                            style={
                                "fontSize": "12px",
                                "fontWeight": "700",
                                "color": COLORS["warning"],
                                "marginTop": "12px",
                                "whiteSpace": "pre-wrap",
                            },
                        ),
                    ],
                    style=CARD_STYLE,
                ),
                html.Div(
                    [
                        html.Div(
                            [
                                html.Div(
                                    [
                                        html.H2(
                                            "6. Review and copy",
                                            id="review-heading",
                                            style={
                                                "fontSize": "19px",
                                                "fontWeight": "800",
                                                "margin": "0 0 4px",
                                            },
                                        ),
                                        html.Div(
                                            "All four market versions are visible side by side. Edit each output before copying it into the PIM.",
                                            style={
                                                "fontSize": "12px",
                                                "color": COLORS["muted"],
                                            },
                                        ),
                                    ]
                                ),
                                html.Button(
                                    "Copy all titles & descriptions",
                                    id="copy-all",
                                    n_clicks=0,
                                    style=SECONDARY_BUTTON_STYLE,
                                ),
                                html.Span(
                                    id="copy-all-status",
                                    style={
                                        "fontSize": "11px",
                                        "color": COLORS["success"],
                                    },
                                ),
                                html.Button(
                                    "Download Excel",
                                    id="download-results-button",
                                    n_clicks=0,
                                    style=SECONDARY_BUTTON_STYLE,
                                ),
                                dcc.Download(id="download-results"),
                            ],
                            style={
                                "display": "flex",
                                "alignItems": "end",
                                "gap": "12px",
                                "flexWrap": "wrap",
                                "marginBottom": "15px",
                            },
                        ),
                        html.Div(
                            [
                                html.Label(
                                    "Product result",
                                    style={**LABEL_STYLE, "marginBottom": "4px"},
                                ),
                                dcc.Dropdown(
                                    id="result-product-selector",
                                    options=[],
                                    value=None,
                                    placeholder="Generated product results",
                                    clearable=False,
                                    searchable=True,
                                    optionHeight=64,
                                    maxHeight=384,
                                    style={"width": "100%", "fontSize": "13px"},
                                ),
                            ],
                            style={
                                "width": "100%",
                                "minWidth": "0",
                                "marginBottom": "15px",
                                "position": "relative",
                                "zIndex": 5,
                            },
                        ),
                        html.Div(
                            [
                                language_panel("nl"),
                                language_panel("be"),
                                language_panel("en"),
                                language_panel("fr"),
                            ],
                            style={
                                "display": "grid",
                                "gridTemplateColumns": "repeat(4, minmax(270px, 1fr))",
                                "gap": "12px",
                                "overflowX": "auto",
                                "paddingBottom": "5px",
                            },
                        ),
                        dcc.Store(id="results-store", data=[]),
                        dcc.Store(id="active-result-key", data=None),
                    ],
                    style=CARD_STYLE,
                ),
                html.Div(
                    [
                        html.Div(
                            [
                                html.Div(
                                    [
                                        html.H2(
                                            "Usage analytics & request history",
                                            style={
                                                "fontSize": "19px",
                                                "margin": "0 0 5px",
                                                "fontWeight": "800",
                                            },
                                        ),
                                        html.Div(
                                            "Local activity on this device. Prompts and generated text are excluded from the history log.",
                                            style=HELP_STYLE,
                                        ),
                                    ]
                                ),
                                dcc.RadioItems(
                                    id="history-granularity",
                                    value="daily",
                                    inline=True,
                                    options=[
                                        {"label": "Daily (14 days)", "value": "daily"},
                                        {
                                            "label": "Weekly (12 weeks)",
                                            "value": "weekly",
                                        },
                                        {
                                            "label": "Monthly (12 months)",
                                            "value": "monthly",
                                        },
                                    ],
                                    inputStyle={"marginRight": "5px"},
                                    labelStyle={
                                        "marginRight": "16px",
                                        "fontSize": "12px",
                                    },
                                ),
                            ],
                            style={
                                "display": "flex",
                                "alignItems": "center",
                                "justifyContent": "space-between",
                                "gap": "16px",
                                "flexWrap": "wrap",
                                "marginBottom": "16px",
                            },
                        ),
                        dcc.Interval(
                            id="history-refresh-interval",
                            interval=30 * 1000,
                            n_intervals=0,
                        ),
                        dcc.Store(id="history-update-signal", data=0),
                        html.Div(
                            id="history-kpi-cards",
                            style={
                                "display": "grid",
                                "gridTemplateColumns": "repeat(auto-fit, minmax(165px, 1fr))",
                                "gap": "10px",
                                "marginBottom": "14px",
                            },
                        ),
                        dcc.Graph(
                            id="history-usage-chart",
                            config={"displayModeBar": False},
                            style={"height": "310px"},
                        ),
                        html.H3(
                            "Last 20 requests",
                            style={"fontSize": "15px", "margin": "14px 0 8px"},
                        ),
                        html.Div(id="history-last-twenty"),
                    ],
                    style=CARD_STYLE,
                ),
                html.Div(
                    "AI Content Studio · Retail content workflows",
                    style={
                        "textAlign": "center",
                        "fontSize": "11px",
                        "color": "#94A3B8",
                        "padding": "5px 0",
                    },
                ),
            ],
            style=CONTAINER_STYLE,
        ),
        # Bulk progress modal.
        html.Div(
            id="batch-modal",
            style={
                "display": "none",
                "position": "fixed",
                "inset": "0",
                "zIndex": "9999",
                "backgroundColor": "rgba(15,23,42,0.55)",
                "alignItems": "center",
                "justifyContent": "center",
                "padding": "20px",
            },
            children=html.Div(
                [
                    html.Div(
                        [
                            html.H2(
                                "Bulk production",
                                style={
                                    "fontSize": "19px",
                                    "fontWeight": "800",
                                    "margin": "0",
                                },
                            ),
                            html.Button(
                                "Close",
                                id="close-batch",
                                n_clicks=0,
                                style=SECONDARY_BUTTON_STYLE,
                            ),
                        ],
                        style={
                            "display": "flex",
                            "justifyContent": "space-between",
                            "alignItems": "center",
                            "marginBottom": "18px",
                        },
                    ),
                    html.Div(
                        id="batch-progress-label",
                        children="Preparing batch...",
                        style={
                            "fontSize": "13px",
                            "fontWeight": "800",
                            "marginBottom": "8px",
                        },
                    ),
                    html.Div(
                        html.Div(
                            id="batch-progress-bar",
                            style={
                                "width": "0%",
                                "height": "10px",
                                "backgroundColor": COLORS["primary"],
                                "borderRadius": "999px",
                            },
                        ),
                        style={
                            "height": "10px",
                            "backgroundColor": "#E2E8F0",
                            "borderRadius": "999px",
                            "overflow": "hidden",
                        },
                    ),
                    html.Div(
                        id="batch-current",
                        style={
                            "fontSize": "12px",
                            "color": COLORS["muted"],
                            "marginTop": "13px",
                        },
                    ),
                    html.Div(
                        id="batch-eta",
                        style={
                            "fontSize": "23px",
                            "fontWeight": "850",
                            "marginTop": "6px",
                        },
                    ),
                    html.Div(
                        id="batch-status",
                        style={
                            "fontSize": "12px",
                            "color": COLORS["muted"],
                            "marginTop": "5px",
                        },
                    ),
                    html.Div(
                        [
                            html.Button(
                                "Cancel remaining products",
                                id="cancel-batch",
                                n_clicks=0,
                                style={
                                    **SECONDARY_BUTTON_STYLE,
                                    "color": COLORS["danger"],
                                },
                            ),
                            html.Span(
                                id="batch-cancel-feedback",
                                style={"fontSize": "11px", "color": COLORS["muted"]},
                            ),
                        ],
                        style={
                            "display": "flex",
                            "alignItems": "center",
                            "gap": "10px",
                            "marginTop": "18px",
                        },
                    ),
                ],
                style={
                    "width": "min(560px, 100%)",
                    "backgroundColor": "#FFFFFF",
                    "borderRadius": "18px",
                    "padding": "24px",
                    "boxShadow": "0 20px 70px rgba(15,23,42,0.25)",
                },
            ),
        ),
        dcc.Store(id="active-job-store"),
        dcc.Interval(id="batch-poll", interval=1000, n_intervals=0, disabled=True),
        # Single operations use explicit callback-controlled overlays. Bulk uses
        # the generation overlay during setup, then the live batch progress modal.
        busy_overlay(
            "product-loading-overlay",
            "Loading product data",
            "Retrieving product information and localized titles from the PIM.",
        ),
        busy_overlay(
            "generation-loading-overlay",
            "Generating content",
            "Processing the selected workflow. This window closes automatically when the request finishes or a bulk job starts.",
        ),
        busy_overlay(
            "refresh-translation-loading-overlay",
            "Refreshing translations",
            "Regenerating the requested market descriptions from your latest Dutch text. Please wait.",
        ),
    ],
    style=PAGE_STYLE,
)

initialize_history()


# -----------------------------------------------------------------------------
# UI callbacks
# -----------------------------------------------------------------------------


@app.callback(
    Output("single-input-section", "style"),
    Output("bulk-input-section", "style"),
    Output("translation-source-card", "style"),
    Output("prompt-target-language-wrap", "style"),
    Output("single-editor-row", "style"),
    Output("single-instructions-card", "style"),
    Output("prompt-review-card", "style"),
    Output("product-data-preview", "style"),
    Output("bulk-model-wrap", "style"),
    Output("generate-heading", "children"),
    Output("review-heading", "children"),
    Input("production-scope", "value"),
    Input("content-workflow", "value"),
    Input("product-data-store", "data"),
    Input("sku-input", "value"),
    Input("bundle-input-method", "value"),
    Input({"type": "bundle-part-sku", "index": ALL}, "value"),
    Input("manual-bundle-title-nl", "value"),
    Input("manual-bundle-title-be", "value"),
    Input("manual-bundle-title-en", "value"),
    Input("manual-bundle-title-fr", "value"),
    Input("adapt-target-method", "value"),
)
def toggle_workflow_sections(
    scope,
    workflow,
    loaded_bundle,
    sku,
    bundle_method,
    bundle_parts,
    bundle_nl,
    bundle_be,
    bundle_en,
    bundle_fr,
    adapt_method,
):
    single_style = {"display": "block"} if scope == "single" else {"display": "none"}
    bulk_style = {"display": "block"} if scope == "bulk" else {"display": "none"}
    is_single_translation = scope == "single" and workflow == "Only Translation"
    source_style = (
        {**CARD_STYLE, "display": "block"}
        if is_single_translation
        else {**CARD_STYLE, "display": "none"}
    )
    prompt_language_style = (
        {"display": "block", "width": "min(360px, 100%)", "marginBottom": "10px"}
        if is_single_translation
        else {"display": "none"}
    )
    editor_row = EDITOR_ROW_STYLE if scope == "single" else {"display": "none"}
    single_card = {
        **INSTRUCTIONS_PANEL_STYLE,
        "display": "block" if scope == "single" else "none",
    }
    prompt_card = PROMPT_PANEL_STYLE if scope == "single" else {"display": "none"}
    show_preview = scope == "single"
    if loaded_bundle:
        if workflow == BUNDLE_WORKFLOW:
            show_preview = show_preview and bundle_input_matches(
                loaded_bundle,
                bundle_method,
                sku,
                bundle_parts,
                bundle_nl,
                bundle_be,
                bundle_en,
                bundle_fr,
            )
        elif loaded_bundle.get("is_bundle"):
            show_preview = False
    if workflow == ADAPT_WORKFLOW:
        show_preview = (
            show_preview
            and adapt_method == "pim"
            and bool(str(sku or "").strip())
            and (
                not loaded_bundle
                or (
                    not loaded_bundle.get("is_bundle")
                    and str(loaded_bundle.get("sku") or "").strip().casefold()
                    == str(sku or "").strip().casefold()
                )
            )
        )
    preview_style = {
        "marginTop": "15px",
        "display": "block" if show_preview else "none",
    }
    bulk_model_style = {
        "display": "block" if scope == "bulk" else "none",
        "minWidth": "270px",
        "flex": "0 1 330px",
    }
    return (
        single_style,
        bulk_style,
        source_style,
        prompt_language_style,
        editor_row,
        single_card,
        prompt_card,
        preview_style,
        bulk_model_style,
        "3. Generate content" if scope == "bulk" else "5. Generate content",
        "4. Review and copy" if scope == "bulk" else "6. Review and copy",
    )


@app.callback(
    Output("bundle-input-method-wrap", "style"),
    Output("existing-sku-wrap", "style"),
    Output("manual-bundle-wrap", "style"),
    Output("sku-input-label", "children"),
    Output("template-dropdown", "disabled"),
    Output("template-dropdown", "options"),
    Output("adapt-method-wrap", "style"),
    Output("adapt-manual-wrap", "style"),
    Output("adapt-source-card", "style"),
    Output("target-load-wrap", "style"),
    Output("category-template-wrap", "style"),
    Output("adapt-template-wrap", "style"),
    Output("adapt-product-layout", "style"),
    Input("production-scope", "value"),
    Input("content-workflow", "value"),
    Input("bundle-input-method", "value"),
    Input("adapt-target-method", "value"),
)
def toggle_bundle_inputs(scope, workflow, method, adapt_method):
    is_bundle = workflow == BUNDLE_WORKFLOW
    single_bundle = scope == "single" and is_bundle
    manual = single_bundle and method == "manual"
    is_adapt = workflow == ADAPT_WORKFLOW
    single_adapt = scope == "single" and is_adapt
    manual_adapt = single_adapt and adapt_method == "manual"
    options = [
        {"label": name, "value": name}
        for name in TEMPLATES
        if (
            name == ADAPT_TEMPLATE
            if is_adapt
            else name == BUNDLE_TEMPLATE
            if is_bundle
            else name not in (BUNDLE_TEMPLATE, ADAPT_TEMPLATE)
        )
    ]
    return (
        {"display": "block", "marginBottom": "12px"}
        if single_bundle
        else {"display": "none"},
        {"display": "none" if manual or manual_adapt else "block"},
        {"display": "block" if manual else "none"},
        "Bundle SKU"
        if single_bundle
        else "Target SKU"
        if single_adapt
        else "Product SKU",
        is_bundle or is_adapt,
        options,
        {"display": "block", "marginBottom": "12px"}
        if single_adapt
        else {"display": "none"},
        {"display": "block" if manual_adapt else "none"},
        {**CARD_STYLE, "display": "block" if single_adapt else "none", "minWidth": "0"},
        {
            "display": "none" if manual_adapt else "flex",
            "gap": "10px",
            "alignItems": "center",
            "marginTop": "10px",
            "flexWrap": "wrap",
        },
        {"display": "none" if is_adapt else "block"},
        {"display": "block" if is_adapt else "none"},
        {"display": "grid" if single_adapt else "block"},
    )


@app.callback(
    Output("manual-bundle-parts", "children"),
    Input("add-bundle-part", "n_clicks"),
    Input("remove-bundle-part", "n_clicks"),
    State({"type": "bundle-part-sku", "index": ALL}, "value"),
    prevent_initial_call=True,
)
def resize_bundle_parts(_add, _remove, values):
    values = list(values or ["", ""])
    if dash.ctx.triggered_id == "add-bundle-part":
        values.append("")
    elif dash.ctx.triggered_id == "remove-bundle-part" and len(values) > 2:
        values.pop()
    else:
        raise PreventUpdate
    return manual_part_inputs(values)


@app.callback(
    Output("production-scope", "options"),
    Output("production-scope", "value"),
    Input("content-workflow", "value"),
    State("production-scope", "value"),
)
def adaptation_scope(workflow, scope):
    adapt = workflow == ADAPT_WORKFLOW
    return (
        [
            {"label": "  Single Product", "value": "single"},
            {
                "label": "  Bulk Production"
                + (" (not available for adaptation)" if adapt else ""),
                "value": "bulk",
                "disabled": adapt,
            },
        ],
        "single" if adapt else no_update,
    )


@app.callback(
    Output("product-section-heading", "children"),
    Output("instructions-section-heading", "children"),
    Output("adapt-reference-pim-wrap", "style"),
    Output("adapt-suggestions-wrap", "style"),
    Output("adapt-confirm-wrap", "style"),
    Output("extra-instructions", "placeholder"),
    Output("extra-instructions", "style"),
    Output("load-product-button", "children"),
    Output("sku-input", "placeholder"),
    Output("extra-instructions-label", "style"),
    Output("general-rules-wrap", "style"),
    Output("template-tips-label", "children"),
    Input("content-workflow", "value"),
    Input("adapt-reference-method", "value"),
)
def adaptation_guidance(workflow, method):
    adapt = workflow == ADAPT_WORKFLOW
    visible = (
        {"display": "block", "marginTop": "10px"} if adapt else {"display": "none"}
    )
    return (
        section_heading(
            "2B. Select your target product",
            "Choose the product that needs a new description.",
        )
        if adapt
        else section_heading(
            "2. Select your products",
            "Product data, localized titles and terminology come from the sample catalogue.",
        ),
        section_heading(
            "3. Additional instructions",
            "Review, edit or remove automatically detected PIM differences, or add your own instructions.",
        )
        if adapt
        else section_heading(
            "3. Set the content instructions",
            "Pick a product template and adjust the rules only when needed.",
        ),
        {"display": "block", "marginTop": "12px"}
        if method == "pim"
        else {"display": "none"},
        visible,
        visible,
        "Describe any specific changes or differences between the products..."
        if adapt
        else "For example: focus on the new collection, explain the fit, or highlight a specific product technology.",
        {**TEXTAREA_STYLE, "display": "none"}
        if adapt
        else {**TEXTAREA_STYLE, "height": "70px", "minHeight": "65px"},
        "Load target" if adapt else "Load product data",
        "Enter target SKU" if adapt else "Enter a product or bundle SKU, e.g. 015110 or KIT-01",
        {**LABEL_STYLE, "display": "none"} if adapt else LABEL_STYLE,
        {"display": "none"} if adapt else {"flex": "1 1 215px", "minWidth": "0"},
        "Adaptation rules" if adapt else "Template tips",
    )


@app.callback(
    Output("adapt-extra-instructions", "value"),
    Output("adapt-differences-store", "data"),
    Input({"type": "adapt-suggestion", "index": ALL}, "n_clicks"),
    Input("adapt-clear-instructions", "n_clicks"),
    Input("adapt-reset-differences", "n_clicks"),
    Input("adapt-reference-method", "value"),
    Input("adapt-source-sku", "value"),
    Input("adapt-source-store", "data"),
    Input("adapt-target-method", "value"),
    Input("sku-input", "value"),
    Input("product-data-store", "data"),
    Input("content-workflow", "value"),
    State("adapt-extra-instructions", "value"),
    State("adapt-differences-store", "data"),
    prevent_initial_call=True,
)
def apply_adaptation_suggestion(
    clicks,
    clear_clicks,
    reset_clicks,
    reference_method,
    reference_sku,
    reference,
    target_method,
    target_sku,
    target,
    workflow,
    current,
    previous,
):
    if workflow != ADAPT_WORKFLOW:
        raise PreventUpdate
    context = adaptation_pair_context(
        reference_method, reference_sku, reference, target_method, target_sku, target
    )
    triggered = dash.ctx.triggered_id
    if triggered == "adapt-clear-instructions" and clear_clicks:
        # Remember the current context so clearing is not undone by a later unrelated event.
        return "", (
            {"key": context["key"], "lines": context["lines"]} if context else no_update
        )
    if triggered == "adapt-reset-differences" and reset_clicks:
        return refresh_adaptation_notes(current, previous, context, reset=True)
    if isinstance(triggered, dict) and triggered.get("type") == "adapt-suggestion":
        index = triggered["index"]
        if (
            clicks
            and 0 <= index < len(clicks)
            and clicks[index]
            and index in adaptation_suggestion_indices(context)
        ):
            refreshed, state = refresh_adaptation_notes(current, previous, context)
            return append_adaptation_suggestion(
                current if refreshed is no_update else refreshed, index
            ), state
    return refresh_adaptation_notes(current, previous, context)


@app.callback(
    Output({"type": "adapt-suggestion", "index": ALL}, "style"),
    Output("adapt-suggestion-help", "children"),
    Input("adapt-reference-method", "value"),
    Input("adapt-source-sku", "value"),
    Input("adapt-source-store", "data"),
    Input("adapt-target-method", "value"),
    Input("sku-input", "value"),
    Input("product-data-store", "data"),
    Input("content-workflow", "value"),
)
def show_relevant_adaptation_suggestions(
    reference_method,
    reference_sku,
    reference,
    target_method,
    target_sku,
    target,
    workflow,
):
    context = (
        adaptation_pair_context(
            reference_method,
            reference_sku,
            reference,
            target_method,
            target_sku,
            target,
        )
        if workflow == ADAPT_WORKFLOW
        else None
    )
    visible = adaptation_suggestion_indices(context)
    styles = [
        {
            **SECONDARY_BUTTON_STYLE,
            "height": "auto",
            "minHeight": "32px",
            "padding": "6px 9px",
            "display": "inline-block" if i in visible else "none",
        }
        for i in range(len(ADAPT_SUGGESTIONS))
    ]
    help_text = (
        "Load the current product(s) to see relevant suggestions."
        if context is None
        else "Relevant suggestions — factual changes already covered by PIM are not repeated. Click to insert and edit."
        if context["both_pim"]
        else "Quick suggestions — choose applicable changes when using manual input."
    )
    return styles, help_text


@app.callback(
    Output("adapt-review-panel", "style"),
    Output("adapt-review-messages", "children"),
    Output("adapt-review-status", "children"),
    Input("adapt-reference-method", "value"),
    Input("adapt-source-sku", "value"),
    Input("adapt-source-store", "data"),
    Input("adapt-target-method", "value"),
    Input("sku-input", "value"),
    Input("product-data-store", "data"),
    Input("content-workflow", "value"),
    Input("adapt-confirm", "value"),
)
def render_adaptation_review(
    reference_method,
    reference_sku,
    reference,
    target_method,
    target_sku,
    target,
    workflow,
    confirmed,
):
    if workflow != ADAPT_WORKFLOW:
        return {"display": "none"}, None, None
    context = adaptation_pair_context(
        reference_method, reference_sku, reference, target_method, target_sku, target
    )
    high_risk, messages = adaptation_review_messages(context)
    style = {
        "display": "block",
        "marginTop": "18px",
        "padding": "16px",
        "borderRadius": "10px",
        "backgroundColor": "#FFFBEB" if high_risk else "#EFF6FF",
        "color": "#78350F" if high_risk else "#1E3A8A",
        "border": "1px solid " + ("#F59E0B" if high_risk else "#93C5FD"),
        "borderLeft": "5px solid " + ("#D97706" if high_risk else "#2563EB"),
    }
    children = [
        html.Div(
            message,
            style={
                "fontWeight": "700" if high_risk and i < len(messages) - 1 else "400",
                "marginBottom": "5px",
            },
        )
        for i, message in enumerate(messages)
    ]
    status = (
        "Review confirmed. You can generate once all other inputs are ready."
        if context is not None and "confirmed" in (confirmed or [])
        else "Required before generation. Confirmation resets when you change the reference, target or instructions."
    )
    return style, children, status


@app.callback(
    Output("adapt-difference-status", "children"),
    Input("adapt-reference-method", "value"),
    Input("adapt-source-sku", "value"),
    Input("adapt-source-store", "data"),
    Input("adapt-target-method", "value"),
    Input("sku-input", "value"),
    Input("product-data-store", "data"),
    Input("content-workflow", "value"),
)
def adaptation_difference_status(
    reference_method,
    reference_sku,
    reference,
    target_method,
    target_sku,
    target,
    workflow,
):
    if workflow != ADAPT_WORKFLOW:
        return None
    context = adaptation_pair_context(
        reference_method, reference_sku, reference, target_method, target_sku, target
    )
    if context is None:
        return "Load the current PIM SKU(s) to detect differences."
    if not context["both_pim"]:
        return "Manual input: automatic comparison is unavailable. Add any known differences yourself."
    count = len(context["lines"])
    children = [
        html.Div(
            f"{count} product difference(s) detected in PIM."
            if count
            else "No differences detected in comparable PIM attributes. This does not confirm technical equivalence.",
            style={"color": COLORS["success"]},
        )
    ]
    if context.get("other_lines"):
        children.append(
            html.Div(
                "Other PIM differences (informational only; not changed automatically):",
                style={
                    "color": COLORS["warning"],
                    "fontWeight": "700",
                    "marginTop": "6px",
                },
            )
        )
        children.extend(
            html.Div(line, style={"color": COLORS["warning"], "fontSize": "11px"})
            for line in context["other_lines"]
        )
    if context["brand_changed"]:
        children.append(
            html.Div(
                "Different brands detected. Verify materials, technologies, construction and brand-specific features for the target before carrying them over.",
                style={"color": COLORS["warning"], "fontWeight": "700"},
            )
        )
    if context["type_changed"]:
        children.append(
            html.Div(
                "Product category, type, subtype or model differs. Check that the reference remains suitable.",
                style={"color": COLORS["warning"], "fontWeight": "700"},
            )
        )
    if context["missing_brand"]:
        children.append(
            html.Div(
                "Brand could not be compared. Check brand-specific claims manually.",
                style={"color": COLORS["warning"]},
            )
        )
    return html.Div(children)


@app.callback(
    Output("adapt-source-text", "value"),
    Output("adapt-source-status", "children"),
    Output("adapt-source-store", "data"),
    Input("adapt-load-source", "n_clicks"),
    State("adapt-source-sku", "value"),
    running=[(Output("adapt-load-source", "disabled"), True, False)],
    prevent_initial_call=True,
)
def load_adaptation_source(_clicks, sku):
    try:
        if not str(sku or "").strip():
            raise ValueError("Enter a Reference SKU.")
        bundle = fetch_product_bundle(
            str(sku).strip(),
            include_description=True,
            terminology=[],
            allow_attribute_less=True,
        )
        source = bundle.get("existing_description")
        if not source or not source.strip():
            raise ValueError(
                bundle.get("description_error") or "No Dutch description found."
            )
        snapshot = json.loads(json.dumps(bundle, default=str))
        snapshot["source_hash"] = hashlib.sha256(source.encode("utf-8")).hexdigest()
        return (
            source,
            f"Loaded Dutch reference description for {bundle['sku']}. You can edit it below.",
            snapshot,
        )
    except Exception as exc:
        return (
            no_update,
            f"Reference lookup failed: {exc}. Existing editor text was retained.",
            None,
        )


@app.callback(
    Output("adapt-reference-loaded", "children"),
    Input("adapt-reference-method", "value"),
    Input("adapt-source-sku", "value"),
    Input("adapt-source-store", "data"),
    Input("adapt-source-text", "value"),
)
def reference_loaded_summary(method, sku, loaded, text):
    if method != "pim" or not loaded:
        return None
    if (
        str(loaded.get("sku") or "").strip().casefold()
        != str(sku or "").strip().casefold()
    ):
        return html.Div(
            "Reference SKU changed. Load the new reference before generating.",
            style={**HELP_STYLE, "color": COLORS["warning"]},
        )
    edited = (
        loaded.get("source_hash")
        != hashlib.sha256(str(text or "").encode("utf-8")).hexdigest()
    )
    card = render_product_data_card(loaded)
    return html.Div(
        [
            html.Div(
                "REFERENCE PRODUCT — REMAINS LOADED",
                style={
                    "fontSize": "10px",
                    "fontWeight": "800",
                    "color": COLORS["success"],
                    "marginBottom": "7px",
                },
            ),
            card,
            html.Div(
                "Reference description edited"
                if edited
                else "Original Dutch PIM description loaded",
                style={**HELP_STYLE, "marginTop": "6px"},
            ),
        ],
        style={"minWidth": "0"},
    )


@app.callback(
    Output("adapt-comparison", "children"),
    Input("adapt-source-store", "data"),
    Input("adapt-source-text", "value"),
    Input("adapt-source-sku", "value"),
    Input("product-data-store", "data"),
    Input("sku-input", "value"),
    Input("adapt-target-method", "value"),
    Input("adapt-reference-method", "value"),
    Input("content-workflow", "value"),
)
def compare_adaptation_products(
    source,
    source_text,
    source_sku,
    target,
    target_sku,
    method,
    reference_method,
    workflow,
):
    if workflow != ADAPT_WORKFLOW:
        return None
    if (
        method != "pim"
        or reference_method != "pim"
        or not source
        or not target
        or target.get("is_bundle")
    ):
        return html.Div(
            "Load both SKUs to compare available PIM attributes (optional).",
            style=HELP_STYLE,
        )
    if (
        str(source.get("sku") or "").casefold()
        != str(source_sku or "").strip().casefold()
        or str(target.get("sku") or "").casefold()
        != str(target_sku or "").strip().casefold()
    ):
        return html.Div(
            "Comparison unavailable: a SKU has changed. Load the current product for a comparison.",
            style=HELP_STYLE,
        )
    edited = (
        source.get("source_hash")
        != hashlib.sha256(str(source_text or "").encode("utf-8")).hexdigest()
    )
    rows = [
        html.Tr(
            [
                html.Td(field),
                html.Td(a or "—"),
                html.Td(b or "—"),
                html.Td(
                    status,
                    style={
                        "color": COLORS["success"]
                        if status == "Same"
                        else COLORS["warning"]
                    },
                ),
            ]
        )
        for field, a, b, status in adaptation_attribute_rows(source, target)
    ]
    return html.Details(
        [
            html.Summary("Compare reference and target PIM attributes"),
            html.Table(
                [
                    html.Thead(
                        html.Tr(
                            [
                                html.Th(v)
                                for v in ("Attribute", "Reference", "Target", "Status")
                            ]
                        )
                    ),
                    html.Tbody(rows),
                ],
                style={"width": "100%", "fontSize": "12px", "textAlign": "left"},
            ),
            html.Div(
                "Material percentages and other missing attributes are not verified. Review differences before generating."
                + (
                    " The reference text has been edited; this comparison only reflects stored PIM attributes."
                    if edited
                    else ""
                ),
                style=HELP_STYLE,
            ),
        ],
        open=True,
    )


@app.callback(
    Output("adapt-confirm", "value"),
    Input("adapt-source-text", "value"),
    Input("adapt-target-method", "value"),
    Input("sku-input", "value"),
    Input("adapt-title-nl", "value"),
    Input("product-data-store", "data"),
    Input("content-workflow", "value"),
    Input("adapt-reference-method", "value"),
    Input("adapt-source-sku", "value"),
    Input("adapt-source-store", "data"),
    Input("adapt-extra-instructions", "value"),
    Input("adapt-differences-store", "data"),
    prevent_initial_call=True,
)
def reset_adaptation_confirmation(*_):
    return []


@app.callback(
    Output("translation-languages-wrap", "style"),
    Output("translation-language-help", "children"),
    Output("prompt-target-language", "options"),
    Output("prompt-target-language", "value"),
    Input("content-workflow", "value"),
    Input("translation-languages", "value"),
    State("prompt-target-language", "value"),
)
def update_translation_selection(workflow, requested, current_preview):
    targets = selected_translation_languages(workflow, requested)
    options = [
        {
            "label": f"{LANGUAGES[c]['flag']} {c.upper()} - {LANGUAGES[c]['country']}",
            "value": c,
        }
        for c in targets
    ]
    current = (
        current_preview
        if current_preview in targets
        else (targets[0] if targets else None)
    )
    style = (
        {"display": "none"} if workflow == "Only Description" else {"marginTop": "15px"}
    )
    if workflow == BUNDLE_WORKFLOW:
        help_text = f"{1 + len(targets)} planned model request(s) per bundle. NL generation is required; BE, EN and FR are optional. Deselect all for NL only."
    elif workflow == ADAPT_WORKFLOW:
        help_text = f"{1 + len(targets)} planned model request(s). Dutch adaptation is required; BE, EN and FR are optional. Deselect all for NL only."
    elif not targets:
        help_text = (
            "Select at least one language before generating."
            if workflow != "Only Description"
            else ""
        )
    else:
        calls = len(targets) + int(workflow == "Description + Translation")
        help_text = f"{calls} planned model request(s) per product. NL remains the source; only selected target languages are processed."
    return style, help_text, options, current


@app.callback(
    Output("template-tips", "value"),
    Input("template-dropdown", "value"),
    Input("content-workflow", "value"),
)
def update_template_tips(selected_template, workflow):
    if workflow == BUNDLE_WORKFLOW:
        return TEMPLATES[BUNDLE_TEMPLATE]
    if workflow == ADAPT_WORKFLOW:
        return TEMPLATES[ADAPT_TEMPLATE]
    return (
        TEMPLATES.get(selected_template, "")
        if selected_template
        and selected_template not in (BUNDLE_TEMPLATE, ADAPT_TEMPLATE)
        else ""
    )


@app.callback(
    Output("prepared-prompt", "value"),
    Output("prepared-prompt", "disabled"),
    Output("prompt-preview-status", "children"),
    Output("bundle-prompt-load-id", "data"),
    Input("product-data-store", "data"),
    Input("production-scope", "value"),
    Input("content-workflow", "value"),
    Input("template-dropdown", "value"),
    Input("template-tips", "value"),
    Input("extra-instructions", "value"),
    Input("general-rules", "value"),
    Input("adapt-extra-instructions", "value"),
    Input("adapt-differences-store", "data"),
    Input("manual-source-description", "value"),
    Input("prompt-target-language", "value"),
    Input("translation-languages", "value"),
    Input("sku-input", "value"),
    Input("bundle-input-method", "value"),
    Input({"type": "bundle-part-sku", "index": ALL}, "value"),
    Input("manual-bundle-title-nl", "value"),
    Input("manual-bundle-title-be", "value"),
    Input("manual-bundle-title-en", "value"),
    Input("manual-bundle-title-fr", "value"),
    Input("adapt-target-method", "value"),
    Input("adapt-source-text", "value"),
    Input("adapt-title-nl", "value"),
    Input("adapt-title-be", "value"),
    Input("adapt-title-en", "value"),
    Input("adapt-title-fr", "value"),
    Input("adapt-reference-method", "value"),
    Input("adapt-source-sku", "value"),
    Input("adapt-source-store", "data"),
)
def update_prepared_prompt(
    bundle,
    scope,
    workflow,
    template,
    template_tips,
    extra_instructions,
    general_rules,
    adapt_notes,
    adapt_differences,
    manual_source,
    target_language,
    requested_languages,
    sku,
    bundle_method,
    bundle_parts,
    bundle_nl,
    bundle_be,
    bundle_en,
    bundle_fr,
    adapt_method,
    adapt_source,
    adapt_nl,
    adapt_be,
    adapt_en,
    adapt_fr,
    reference_method,
    reference_sku,
    reference_loaded,
):
    targets = selected_translation_languages(workflow, requested_languages)
    if (
        workflow not in ("Only Description", BUNDLE_WORKFLOW, ADAPT_WORKFLOW)
        and not targets
    ):
        return "", True, "Select at least one translation language.", None
    if scope == "bulk":
        return (
            "",
            True,
            "Bulk mode prepares a separate prompt for every SKU using its catalogue attributes and category template. "
            "Use Single Product mode to inspect and edit one exact prompt.",
            None,
        )

    if workflow == ADAPT_WORKFLOW:
        try:
            validate_adaptation_reference(
                reference_method, reference_sku, reference_loaded
            )
            target = adaptation_target(
                adapt_method, sku, bundle, adapt_nl, adapt_be, adapt_en, adapt_fr
            )
            context = adaptation_pair_context(
                reference_method,
                reference_sku,
                reference_loaded,
                adapt_method,
                sku,
                bundle,
            )
            if (
                context is None
                or (adapt_differences or {}).get("key") != context["key"]
            ):
                return (
                    "",
                    True,
                    "Preparing current product differences. Review Additional instructions.",
                    None,
                )
            reference_brand = (
                str(
                    ((reference_loaded or {}).get("product") or {}).get("brand") or ""
                ).strip()
                if reference_method == "pim"
                else ""
            )
            prompt = make_adaptation_prompt(
                target, adapt_source, template_tips, adapt_notes, None, reference_brand
            )
            missing = [c.upper() for c in targets if not target["titles"].get(c)]
            status = "Exact editable Dutch adaptation prompt. Translations use the finished adapted NL text."
            if missing:
                status += (
                    " AI will generate missing target titles for: "
                    + ", ".join(missing)
                    + "."
                )
            return prompt, False, status, adaptation_preview_key(target, prompt)
        except Exception as exc:
            return "", True, str(exc), None

    if workflow == BUNDLE_WORKFLOW:
        if not bundle_input_matches(
            bundle,
            bundle_method,
            sku,
            bundle_parts,
            bundle_nl,
            bundle_be,
            bundle_en,
            bundle_fr,
        ):
            return (
                "",
                True,
                "Load the current bundle or configurable combination to prepare the exact prompt.",
                None,
            )
        try:
            prompt = make_bundle_prompt(
                bundle,
                template_tips if template == BUNDLE_TEMPLATE else "",
                extra_instructions or "",
                general_rules or GENERAL_RULES,
            )
            status = f"Exact editable Dutch bundle prompt: {len(bundle['components'])} configurable products. Translations use the finished NL bundle description."
            if bundle.get("warnings"):
                status += f" Review {len(bundle['warnings'])} source warning(s) above."
            return prompt, False, status, bundle.get("load_id")
        except Exception as exc:
            return "", True, f"Could not prepare bundle prompt: {exc}", None
    if (
        not bundle
        or bundle.get("is_bundle")
        or str(bundle.get("sku") or "").strip().casefold()
        != str(sku or "").strip().casefold()
    ):
        return "", True, "Load the current SKU to prepare the exact prompt.", None

    try:
        if workflow == "Only Translation":
            source_text = resolve_dutch_source(bundle, manual_source)
            if not source_text:
                return (
                    "",
                    True,
                    "No Dutch source description is available yet. Paste a Dutch description above to prepare the translation prompt.",
                    None,
                )
            if target_language not in targets:
                return (
                    "",
                    True,
                    "Select a translation target to review its prompt.",
                    None,
                )
            language = target_language
            prompt = make_translation_prompt(
                bundle, source_text, language, extra_instructions or ""
            )
            fallback = not bundle.get("titles", {}).get(language)
            glossary_source = (
                "\n".join((bundle.get("titles", {}).get("nl", ""), source_text))
                if fallback
                else source_text
            )
            matched_count = len(
                matching_terminology_terms(
                    bundle.get("terminology") or [], glossary_source
                )
            )
            status = (
                f"Exact {language.upper()} translation prompt. "
                f"{matched_count} relevant terminology entr{'y' if matched_count == 1 else 'ies'} "
                "matched in the Dutch source/title; unrelated glossary records are excluded. "
                f"This editable prompt is used for {language.upper()}; the other target languages "
                "get their own market title and matching terminology. The fixed system instruction is sent separately."
            )
            if fallback:
                status += " No market title supplied: AI will generate the title and description together."
        else:
            prompt = make_description_prompt(
                bundle,
                template or "",
                template_tips or "",
                extra_instructions or "",
                general_rules or GENERAL_RULES,
            )
            status = (
                "Exact Dutch description prompt. In Description + Translation mode, "
                "the selected localization prompts are prepared after the Dutch source is generated. "
                "The fixed system instruction is also sent separately."
            )
        if workflow != "Only Translation":
            if (bundle.get("title_sources") or {}).get("nl") == "market.title":
                status += " Base PIM product name unavailable; using the NL market title as fallback."
            elif (bundle.get("title_sources") or {}).get("nl") == "catalogue.name":
                status += " NL title: using the primary base PIM product name."
        return prompt, False, status, None
    except Exception as exc:
        return "", True, f"Could not prepare prompt: {exc}", None


@app.callback(
    Output("bulk-input-count", "children"),
    Input("bulk-skus", "value"),
)
def update_bulk_count(raw):
    try:
        products = parse_bulk_input(raw or "")
    except (ValueError, csv.Error) as exc:
        return html.Span(str(exc), style={"color": COLORS["danger"]})
    with_notes = sum(bool(p["extra_notes"]) for p in products)
    return f"{len(products):,} unique SKU(s) detected; {with_notes:,} with extra notes. Products will be processed one by one."


@app.callback(
    Output("bulk-template-download", "data"),
    Input("download-bulk-template", "n_clicks"),
    prevent_initial_call=True,
)
def download_bulk_template(_clicks):
    return dcc.send_bytes(build_bulk_template(), "content_studio_bulk_template.xlsx")


@app.callback(
    Output("bulk-skus", "value"),
    Output("bulk-upload-status", "children"),
    Input("bulk-excel-upload", "contents"),
    State("bulk-excel-upload", "filename"),
    prevent_initial_call=True,
)
def upload_bulk_excel(contents, filename):
    if not contents:
        raise PreventUpdate
    try:
        rows, numeric = read_bulk_excel(contents, filename)
        if not rows:
            raise ValueError("No SKUs found in the Excel file.")
        status = f"Loaded {len(rows):,} unique SKU(s) from {filename}. The input below replaces any previous bulk input."
        if numeric:
            status += f" Warning: {numeric} numeric SKU cell(s). Excel may have removed leading zeros or precision; verify the imported SKUs."
        return bulk_rows_to_tsv(rows), html.Span(
            status, style={"color": COLORS["warning"] if numeric else COLORS["success"]}
        )
    except Exception as exc:
        return "", html.Span(
            f"Upload failed: {exc} Previous input cleared; correct the file or paste SKUs below.",
            style={"color": COLORS["danger"]},
        )


@app.callback(
    Output("product-data-store", "data"),
    Output("product-data-preview", "children"),
    Output("product-load-status", "children"),
    Output("manual-source-description", "value"),
    Output("source-description-status", "children"),
    Output("template-dropdown", "value"),
    Input("load-product-button", "n_clicks"),
    State("sku-input", "value"),
    State("content-workflow", "value"),
    State("bundle-input-method", "value"),
    State({"type": "bundle-part-sku", "index": ALL}, "value"),
    State("manual-bundle-title-nl", "value"),
    State("manual-bundle-title-be", "value"),
    State("manual-bundle-title-en", "value"),
    State("manual-bundle-title-fr", "value"),
    running=[
        (Output("product-loading-overlay", "style"), BUSY_VISIBLE, BUSY_HIDDEN),
        (Output("load-product-button", "disabled"), True, False),
    ],
    prevent_initial_call=True,
)
def load_product_data(
    _clicks,
    sku,
    workflow,
    bundle_method,
    bundle_parts,
    bundle_nl,
    bundle_be,
    bundle_en,
    bundle_fr,
):
    try:
        if workflow == BUNDLE_WORKFLOW:
            if bundle_method == "manual":
                bundle = fetch_bundle_creation(
                    manual_parts=bundle_parts or [],
                    manual_titles={
                        "nl": bundle_nl,
                        "be": bundle_be,
                        "en": bundle_en,
                        "fr": bundle_fr,
                    },
                )
            else:
                bundle = fetch_bundle_creation(sku)
            bundle["load_id"] = str(uuid.uuid4())
            bundle["bundle_input"] = normalized_bundle_input(
                bundle_method,
                sku,
                bundle_parts,
                bundle_nl,
                bundle_be,
                bundle_en,
                bundle_fr,
            )
            status = f"Loaded {len(bundle['components'])} configurable products. {len(bundle['titles'])}/4 usable bundle titles."
            if bundle.get("missing_titles"):
                status += (
                    " Missing bundle titles: "
                    + ", ".join(bundle["missing_titles"])
                    + ". AI will generate missing titles for selected translation languages."
                )
            if bundle.get("warnings"):
                status += f" {len(bundle['warnings'])} source warning(s); review below."
            return (
                json.loads(json.dumps(bundle, default=str)),
                render_bundle_creation_card(bundle),
                status,
                "",
                "",
                BUNDLE_TEMPLATE,
            )
        if not sku or not str(sku).strip():
            return None, "", "Enter a product SKU.", "", "", None
        # Fetch the NL description regardless of the initial workflow so switching
        # to Only Translation does not require loading the product again.
        bundle = fetch_product_bundle(
            str(sku).strip(),
            include_description=True,
            allow_attribute_less=(workflow == ADAPT_WORKFLOW),
        )
        preview = render_product_data_card(bundle)
        source = bundle.get("existing_description") or ""
        source_status = (
            "Original NL description loaded from catalogue.description. No NL generation is needed. You can edit the source manually."
            if source
            else f"No usable NL source: {bundle.get('description_error') or 'No description returned.'} Paste a Dutch source above to translate."
        )
        inferred_template = (
            ADAPT_TEMPLATE
            if workflow == ADAPT_WORKFLOW
            else select_product_template(str(sku).strip(), bundle.get("product") or {})
        )
        status = f"Loaded product {bundle['product_id']} and {len(bundle['titles'])}/4 usable titles."
        if bundle.get("title_sources", {}).get("nl") == "catalogue.name":
            status += " NL title: using the primary base PIM product name."
        elif bundle.get("title_sources", {}).get("nl") == "market.title":
            status += " NL title: using the NL market title as fallback."
        if bundle["missing_titles"]:
            status += (
                " Missing: "
                + ", ".join(bundle["missing_titles"])
                + ". AI will generate missing titles for selected translation languages."
            )
        if inferred_template:
            status += f" Template: {inferred_template}."
        else:
            status += " No matching template found. Select one manually if needed."
        safe_bundle = json.loads(json.dumps(bundle, default=str))
        return safe_bundle, preview, status, source, source_status, inferred_template
    except Exception as exc:
        return (
            None,
            html.Div(str(exc), style={"color": COLORS["danger"], "fontSize": "12px"}),
            f"Could not load product: {exc}",
            "",
            "",
            None,
        )


@app.callback(
    Output("results-store", "data"),
    Output("active-job-store", "data"),
    Output("generation-message", "children"),
    Output("batch-modal", "style"),
    Output("batch-poll", "disabled"),
    Output("history-update-signal", "data"),
    Input("process-button", "n_clicks"),
    State("production-scope", "value"),
    State("content-workflow", "value"),
    State("sku-input", "value"),
    State("bulk-skus", "value"),
    State("model-dropdown", "value"),
    State("bulk-model-dropdown", "value"),
    State("template-dropdown", "value"),
    State("template-tips", "value"),
    State("extra-instructions", "value"),
    State("general-rules", "value"),
    State("adapt-extra-instructions", "value"),
    State("adapt-differences-store", "data"),
    State("manual-source-description", "value"),
    State("prepared-prompt", "value"),
    State("bundle-prompt-load-id", "data"),
    State("prompt-target-language", "value"),
    State("translation-languages", "value"),
    State("product-data-store", "data"),
    State("history-update-signal", "data"),
    State("bundle-input-method", "value"),
    State({"type": "bundle-part-sku", "index": ALL}, "value"),
    State("manual-bundle-title-nl", "value"),
    State("manual-bundle-title-be", "value"),
    State("manual-bundle-title-en", "value"),
    State("manual-bundle-title-fr", "value"),
    State("adapt-target-method", "value"),
    State("adapt-source-text", "value"),
    State("adapt-title-nl", "value"),
    State("adapt-title-be", "value"),
    State("adapt-title-en", "value"),
    State("adapt-title-fr", "value"),
    State("adapt-confirm", "value"),
    State("adapt-reference-method", "value"),
    State("adapt-source-sku", "value"),
    State("adapt-source-store", "data"),
    running=[
        (Output("generation-loading-overlay", "style"), BUSY_VISIBLE, BUSY_HIDDEN),
        (Output("process-button", "disabled"), True, False),
    ],
    prevent_initial_call=True,
)
def start_processing(
    _clicks,
    scope,
    workflow,
    sku,
    bulk_skus,
    model,
    bulk_model,
    template,
    template_tips,
    extra_instructions,
    general_rules,
    adapt_notes,
    adapt_differences,
    manual_source,
    prepared_prompt,
    bundle_prompt_load_id,
    prompt_target_language,
    requested_languages,
    loaded_bundle,
    history_signal,
    bundle_method,
    bundle_parts,
    bundle_nl,
    bundle_be,
    bundle_en,
    bundle_fr,
    adapt_method,
    adapt_source,
    adapt_nl,
    adapt_be,
    adapt_en,
    adapt_fr,
    adapt_confirm,
    reference_method,
    reference_sku,
    reference_loaded,
):
    hidden_modal = {"display": "none"}
    targets = selected_translation_languages(workflow, requested_languages)
    if (
        workflow not in ("Only Description", BUNDLE_WORKFLOW, ADAPT_WORKFLOW)
        and not targets
    ):
        return (
            no_update,
            no_update,
            "Select at least one translation language.",
            hidden_modal,
            True,
            no_update,
        )
    if workflow == ADAPT_WORKFLOW:
        try:
            if scope != "single":
                raise ValueError(
                    "Adapt Existing Description is available in Single Product mode only."
                )
            validate_adaptation_reference(
                reference_method, reference_sku, reference_loaded
            )
            target = adaptation_target(
                adapt_method, sku, loaded_bundle, adapt_nl, adapt_be, adapt_en, adapt_fr
            )
            context = adaptation_pair_context(
                reference_method,
                reference_sku,
                reference_loaded,
                adapt_method,
                sku,
                loaded_bundle,
            )
            if (
                context is None
                or (adapt_differences or {}).get("key") != context["key"]
            ):
                raise ValueError(
                    "Wait for the current detected differences and review Additional instructions."
                )
            reference_brand = (
                str(
                    ((reference_loaded or {}).get("product") or {}).get("brand") or ""
                ).strip()
                if reference_method == "pim"
                else ""
            )
            prompt = make_adaptation_prompt(
                target, adapt_source, template_tips, adapt_notes, None, reference_brand
            )
            if "confirmed" not in (adapt_confirm or []):
                raise ValueError(
                    "Confirm the Technical compatibility check directly above Generate content before generating."
                )
            if bundle_prompt_load_id != adaptation_preview_key(target, prompt):
                raise ValueError(
                    "The prepared prompt is not up to date. Review the current prompt before generating again."
                )
            result = process_adaptation(
                target,
                adapt_source,
                model or DEFAULT_MODEL,
                template_tips,
                adapt_notes,
                None,
                targets,
                prepared_prompt,
                reference_brand,
            )
            message = "Existing description adapted successfully. Review the result and technical details before copying."
            if result.get("warnings"):
                message += " Review adaptation warnings: " + " | ".join(
                    result["warnings"]
                )
            if result.get("error"):
                message += (
                    " Some translations need attention: " + result["error"].strip()
                )
            return (
                [result],
                None,
                message,
                hidden_modal,
                True,
                (history_signal or 0) + 1,
            )
        except Exception as exc:
            return (
                no_update,
                no_update,
                f"Adaptation failed: {exc}",
                hidden_modal,
                True,
                no_update,
            )
    if scope == "single":
        if workflow == BUNDLE_WORKFLOW:
            if not bundle_input_matches(
                loaded_bundle,
                bundle_method,
                sku,
                bundle_parts,
                bundle_nl,
                bundle_be,
                bundle_en,
                bundle_fr,
            ):
                return (
                    no_update,
                    no_update,
                    "Load the current bundle or configurable combination first.",
                    hidden_modal,
                    True,
                    no_update,
                )
            try:
                result = process_product(
                    loaded_bundle["sku"],
                    workflow,
                    model,
                    BUNDLE_TEMPLATE,
                    template_tips if template == BUNDLE_TEMPLATE else "",
                    extra_instructions or "",
                    general_rules or GENERAL_RULES,
                    prepared_prompt=(prepared_prompt or None)
                    if bundle_prompt_load_id == loaded_bundle.get("load_id")
                    else None,
                    target_languages=targets,
                    loaded_creation_bundle=loaded_bundle,
                )
                message = f"Bundle description generated from {len(loaded_bundle['components'])} configurable products."
                if result.get("warnings"):
                    message += " Review source warnings: " + " | ".join(
                        result["warnings"]
                    )
                if result.get("error"):
                    message += (
                        " Some translations need attention: " + result["error"].strip()
                    )
                return (
                    [result],
                    None,
                    message,
                    hidden_modal,
                    True,
                    (history_signal or 0) + 1,
                )
            except Exception as exc:
                return (
                    no_update,
                    no_update,
                    f"Bundle generation failed: {exc}",
                    hidden_modal,
                    True,
                    no_update,
                )
        if loaded_bundle and loaded_bundle.get("is_bundle"):
            return (
                no_update,
                no_update,
                "Load the current individual product before using a non-bundle workflow.",
                hidden_modal,
                True,
                no_update,
            )
        if not sku or not str(sku).strip():
            return (
                no_update,
                no_update,
                "Enter a SKU first.",
                hidden_modal,
                True,
                no_update,
            )
        if workflow == "Only Translation" and (
            not loaded_bundle
            or str(loaded_bundle.get("sku") or "").strip().casefold()
            != str(sku).strip().casefold()
        ):
            return (
                no_update,
                no_update,
                "Load the current SKU first to retrieve its original NL description.",
                hidden_modal,
                True,
                no_update,
            )
        try:
            result = process_product(
                str(sku).strip(),
                workflow,
                model,
                template or "",
                template_tips or "",
                extra_instructions or "",
                general_rules or GENERAL_RULES,
                manual_source or "",
                prepared_prompt=(prepared_prompt or None)
                if workflow != "Only Translation" or prompt_target_language in targets
                else None,
                target_languages=targets,
                prepared_prompt_language=(
                    prompt_target_language if workflow == "Only Translation" else "nl"
                ),
            )
            message = (
                "Translations prepared from the Dutch source (no NL generation)."
                if workflow == "Only Translation"
                else "Content generated successfully."
            )
            if result.get("title_sources", {}).get("nl") == "market.title":
                message += " NL title: using the NL market title as fallback."
            if result.get("error"):
                message += (
                    " Some translations need attention: " + result["error"].strip()
                )
            return (
                [result],
                None,
                message,
                hidden_modal,
                True,
                (history_signal or 0) + 1,
            )
        except Exception as exc:
            return (
                no_update,
                no_update,
                f"Generation failed: {exc}",
                hidden_modal,
                True,
                no_update,
            )

    try:
        products = parse_bulk_input(bulk_skus or "")
    except (ValueError, csv.Error) as exc:
        return (
            no_update,
            no_update,
            f"Invalid bulk input: {exc}",
            hidden_modal,
            True,
            no_update,
        )
    if not products:
        return (
            no_update,
            no_update,
            "Upload Excel or paste at least one SKU before starting bulk production.",
            hidden_modal,
            True,
            no_update,
        )
    job_id = str(uuid.uuid4())
    with BATCH_LOCK:
        BATCH_JOBS[job_id] = {
            "job_id": job_id,
            "status": "Running",
            "total": len(products),
            "completed": 0,
            "success_count": 0,
            "failed_count": 0,
            "current_sku": "Starting...",
            "results": [],
            "durations": [],
            "started_at": time.time(),
            "finished_at": None,
            "cancel_requested": False,
        }
    thread = threading.Thread(
        target=run_batch_job,
        args=(job_id, products, workflow, bulk_model or DEFAULT_MODEL, targets),
        daemon=True,
    )
    thread.start()
    modal_style = {
        "display": "flex",
        "position": "fixed",
        "inset": "0",
        "zIndex": "9999",
        "backgroundColor": "rgba(15,23,42,0.55)",
        "alignItems": "center",
        "justifyContent": "center",
        "padding": "20px",
    }
    return (
        [],
        {"job_id": job_id},
        f"Bulk production started for {len(products)} SKU(s).",
        modal_style,
        False,
        (history_signal or 0) + 1,
    )


@app.callback(
    Output("batch-progress-bar", "style"),
    Output("batch-progress-label", "children"),
    Output("batch-current", "children"),
    Output("batch-eta", "children"),
    Output("batch-status", "children"),
    Output("results-store", "data", allow_duplicate=True),
    Output("batch-poll", "disabled", allow_duplicate=True),
    Output("history-update-signal", "data", allow_duplicate=True),
    Input("batch-poll", "n_intervals"),
    State("active-job-store", "data"),
    State("history-update-signal", "data"),
    prevent_initial_call=True,
)
def poll_batch(_n, active_job, history_signal):
    if not active_job or not active_job.get("job_id"):
        raise PreventUpdate
    job_id = active_job["job_id"]
    with BATCH_LOCK:
        job = BATCH_JOBS.get(job_id)
        if not job:
            raise PreventUpdate
        snapshot = dict(job)
        snapshot["results"] = list(job["results"])
        snapshot["durations"] = list(job["durations"])

    total = max(1, int(snapshot["total"]))
    completed = int(snapshot["completed"])
    percent = min(100, round(completed / total * 100, 1))
    bar_style = {
        "width": f"{percent}%",
        "height": "10px",
        "backgroundColor": COLORS["primary"],
        "borderRadius": "999px",
        "transition": "width 0.3s ease",
    }
    label = f"{completed} / {total} products processed ({percent:.0f}%) | {snapshot['success_count']} successful | {snapshot['failed_count']} failed"
    current = (
        f"Currently processing: {snapshot['current_sku']}"
        if snapshot["status"] == "Running"
        else "No product is currently processing."
    )
    durations = snapshot["durations"]
    if completed < total and durations:
        average = sum(durations) / len(durations)
        remaining_seconds = int(max(0, (total - completed) * average))
        eta = f"Estimated remaining: {remaining_seconds // 60:02d}:{remaining_seconds % 60:02d} min"
    elif completed < total:
        eta = "Calculating estimated completion time..."
    else:
        eta = "Batch finished"

    status = snapshot["status"]
    if status == "Running":
        status_text = "Processing products sequentially. Completed products are available immediately in the results section."
        disabled = False
    elif status == "Cancelled":
        status_text = "Batch cancelled. Completed products have been retained."
        disabled = True
    else:
        status_text = "All products have been processed. Review failed or warning results in the output list."
        disabled = True
    history_signal_out = (
        (history_signal or 0) + 1 if status in ("Completed", "Cancelled") else no_update
    )
    return (
        bar_style,
        label,
        current,
        eta,
        status_text,
        snapshot["results"],
        disabled,
        history_signal_out,
    )


@app.callback(
    Output("batch-modal", "style", allow_duplicate=True),
    Input("close-batch", "n_clicks"),
    prevent_initial_call=True,
)
def close_batch(_clicks):
    return {"display": "none"}


@app.callback(
    Output("batch-cancel-feedback", "children"),
    Input("cancel-batch", "n_clicks"),
    State("active-job-store", "data"),
    prevent_initial_call=True,
)
def cancel_batch(_clicks, active_job):
    if not active_job or not active_job.get("job_id"):
        return "No active batch."
    with BATCH_LOCK:
        job = BATCH_JOBS.get(active_job["job_id"])
        if not job or job.get("status") != "Running":
            return "No running batch to cancel."
        job["cancel_requested"] = True
    return "Cancellation requested. The current product will finish first."


@app.callback(
    Output("result-product-selector", "options"),
    Output("result-product-selector", "value"),
    Input("results-store", "data"),
    State("result-product-selector", "value"),
)
def update_result_selector(results, current_value):
    results = results or []
    options = [
        {
            "label": f"{r.get('sku') or 'Manual title'} - {r.get('titles', {}).get('nl', 'No NL title')}",
            "value": r.get("result_key", r.get("sku")),
        }
        for r in results
    ]
    available = {option["value"] for option in options}
    value = (
        current_value
        if current_value in available
        else (options[0]["value"] if options else None)
    )
    return options, value


@app.callback(
    Output("title-nl", "children"),
    Output("title-be", "children"),
    Output("title-en", "children"),
    Output("title-fr", "children"),
    Output("text-nl", "value"),
    Output("text-be", "value"),
    Output("text-en", "value"),
    Output("text-fr", "value"),
    Output("status-nl", "children"),
    Output("status-be", "children"),
    Output("status-en", "children"),
    Output("status-fr", "children"),
    Output("results-store", "data", allow_duplicate=True),
    Output("active-result-key", "data"),
    Input("result-product-selector", "value"),
    Input("results-store", "data"),
    Input("text-nl", "value"),
    Input("text-be", "value"),
    Input("text-en", "value"),
    Input("text-fr", "value"),
    State("active-result-key", "data"),
    prevent_initial_call=True,
)
def render_selected_result(
    selected_sku, results, nl_edit, be_edit, en_edit, fr_edit, active_key
):
    results = list(results or [])
    triggered = set(dash.ctx.triggered_prop_ids)
    editor_props = {"text-nl.value", "text-be.value", "text-en.value", "text-fr.value"}
    selector_changed = "result-product-selector.value" in triggered
    editor_changed = bool(triggered.intersection(editor_props))

    def save_editor_values(key):
        if key is None:
            return False
        result = next(
            (r for r in results if r.get("result_key", r.get("sku")) == key), None
        )
        if result is None:
            return False
        texts = result.setdefault("texts", {})
        changed = False
        for code, value in (
            ("nl", nl_edit),
            ("be", be_edit),
            ("en", en_edit),
            ("fr", fr_edit),
        ):
            value = value or ""
            if texts.get(code, "") != value:
                texts[code] = value
                changed = True
        if changed:
            nl_hash = hashlib.sha256(
                (texts.get("nl") or "").encode("utf-8")
            ).hexdigest()
            result["source_hash_nl"] = nl_hash
        return changed

    if editor_changed:
        changed = save_editor_values(active_key)
        return (no_update,) * 12 + (results if changed else no_update, no_update)

    if selector_changed:
        save_editor_values(active_key)
        active_key = selected_sku

    result = next(
        (r for r in results if r.get("result_key", r.get("sku")) == selected_sku), None
    )
    if not result:
        return (
            "-",
            "-",
            "-",
            "-",
            "",
            "",
            "",
            "",
            "Waiting",
            "Waiting",
            "Waiting",
            "Waiting",
            results if selector_changed else no_update,
            active_key,
        )

    titles = result.get("titles", {})
    texts = result.get("texts", {})
    statuses = result.get("statuses", {})

    def display_title(code):
        return titles.get(code) or (
            "Not requested"
            if statuses.get(code) == "Not requested"
            else "Title not available"
        )

    def display_status(code):
        return review_status(result, code)

    return (
        display_title("nl"),
        display_title("be"),
        display_title("en"),
        display_title("fr"),
        texts.get("nl", ""),
        texts.get("be", ""),
        texts.get("en", ""),
        texts.get("fr", ""),
        display_status("nl"),
        display_status("be"),
        display_status("en"),
        display_status("fr"),
        results if selector_changed else no_update,
        active_key,
    )


@app.callback(
    Output("refresh-translation-confirm", "displayed"),
    Output("refresh-translation-confirm", "message"),
    Input("refresh-translations-button", "n_clicks"),
    State("result-product-selector", "value"),
    State("results-store", "data"),
    prevent_initial_call=True,
)
def confirm_translation_refresh(_clicks, selected_key, results):
    result = next(
        (
            r
            for r in (results or [])
            if r.get("result_key", r.get("sku")) == selected_key
        ),
        None,
    )
    if not result:
        raise PreventUpdate
    requested = result.get("requested_languages")
    if requested is None:
        requested = [
            code
            for code in TRANSLATION_LANGUAGES
            if (result.get("statuses") or {}).get(code, "Not requested")
            != "Not requested"
        ]
    requested = [code for code in TRANSLATION_LANGUAGES if code in requested]
    if not requested:
        return (
            False,
            "This product has no originally requested translations to refresh.",
        )
    labels = ", ".join(LANGUAGES[code]["country"] for code in requested)
    return (
        True,
        f"Refresh {labels} using the current Dutch description? Existing descriptions for these originally requested languages will be overwritten. Product titles and the Dutch description will remain unchanged.",
    )


@app.callback(
    Output("results-store", "data", allow_duplicate=True),
    Output("refresh-translations-status", "children"),
    Output("history-update-signal", "data", allow_duplicate=True),
    # Push refreshed content directly into the visible editors as well as the
    # backing store. This avoids relying on a second callback to repaint the UI.
    Output("text-be", "value", allow_duplicate=True),
    Output("text-en", "value", allow_duplicate=True),
    Output("text-fr", "value", allow_duplicate=True),
    Output("status-be", "children", allow_duplicate=True),
    Output("status-en", "children", allow_duplicate=True),
    Output("status-fr", "children", allow_duplicate=True),
    Input("refresh-translation-confirm", "submit_n_clicks"),
    State("result-product-selector", "value"),
    State("results-store", "data"),
    State("text-nl", "value"),
    State("model-dropdown", "value"),
    State("history-update-signal", "data"),
    prevent_initial_call=True,
    running=[
        (Output("refresh-translations-button", "disabled"), True, False),
        (
            Output("refresh-translation-loading-overlay", "style"),
            BUSY_VISIBLE,
            BUSY_HIDDEN,
        ),
    ],
)
def refresh_selected_translations(
    _confirmed, selected_key, results, current_nl, selected_model, history_signal
):
    if not _confirmed:
        raise PreventUpdate

    # Work on a fresh object so Dash always receives a new store value.
    updated = json.loads(json.dumps(results or [], ensure_ascii=False))
    result = next(
        (r for r in updated if r.get("result_key", r.get("sku")) == selected_key), None
    )
    no_editor_update = (no_update,) * 6
    if not result:
        return (
            no_update,
            "No selected product result was found.",
            no_update,
        ) + no_editor_update

    requested = result.get("requested_languages")
    if requested is None:
        requested = [
            code
            for code in TRANSLATION_LANGUAGES
            if (result.get("statuses") or {}).get(code, "Not requested")
            != "Not requested"
        ]
    requested = [code for code in TRANSLATION_LANGUAGES if code in requested]
    if not requested:
        return (
            no_update,
            "No originally requested translations are available to refresh.",
            no_update,
        ) + no_editor_update

    source = current_nl or ""
    if not source.strip():
        return (
            no_update,
            "The Dutch description is empty. Nothing was refreshed.",
            no_update,
        ) + no_editor_update

    context = result.get("translation_context") or {}
    if "product" not in context or "terminology" not in context:
        return (
            no_update,
            "Translation context is missing from this result. Generate the product again before refreshing.",
            no_update,
        ) + no_editor_update

    bundle = {
        "sku": result.get("sku") or "",
        "product_id": result.get("product_id"),
        "titles": dict(result.get("titles") or {}),
        "product": dict(context.get("product") or {}),
        "terminology": list(context.get("terminology") or []),
    }
    model = result.get("model") or selected_model or DEFAULT_MODEL
    original_titles = dict(result.get("titles") or {})
    errors = []
    hashes = result.setdefault("translation_source_hashes", {})

    for language in requested:
        try:
            translate_product_language(
                bundle,
                result,
                source,
                language,
                model,
                result.get("workflow") or "Description + Translation",
            )
            hashes[language] = hashlib.sha256(source.encode("utf-8")).hexdigest()
            result.setdefault("statuses", {})[language] = "Ready (refreshed)"
        except Exception as exc:
            result.setdefault("statuses", {})[language] = "Error"
            errors.append(f"{language.upper()}: {exc}")

    # NL is the source and titles are deliberately not regenerated.
    result.setdefault("texts", {})["nl"] = source
    result["titles"] = original_titles
    result["source_hash_nl"] = hashlib.sha256(source.encode("utf-8")).hexdigest()

    if errors:
        result["error"] = (result.get("error") or "") + "\n".join(errors) + "\n"
        message = "Refresh completed with errors: " + " | ".join(errors)
    else:
        message = (
            "Successfully refreshed: "
            + ", ".join(code.upper() for code in requested)
            + "."
        )

    # Explicitly update each requested textarea and status indicator in the same
    # response as results-store. The selector/render callback is no longer the
    # only mechanism responsible for making refreshed text visible.
    visible_values = []
    for code in TRANSLATION_LANGUAGES:
        if code in requested:
            visible_values.extend(
                [
                    (result.get("texts") or {}).get(code, ""),
                    (result.get("statuses") or {}).get(code, "Waiting"),
                ]
            )
        else:
            visible_values.extend([no_update, no_update])

    # Callback outputs are ordered BE text/status, EN text/status, FR text/status.
    be_text, be_status, en_text, en_status, fr_text, fr_status = visible_values
    return (
        updated,
        message,
        (history_signal or 0) + 1,
        be_text,
        en_text,
        fr_text,
        be_status,
        en_status,
        fr_status,
    )


def review_status(result, code):
    """Keep the editor and export in sync after a Dutch edit."""
    status = result.get("statuses", {}).get(code, "Waiting")
    original = result.get("translation_source_hashes", {}).get(code)
    source = result.get("texts", {}).get("nl") or ""
    if (
        code != "nl"
        and original
        and original != hashlib.sha256(source.encode()).hexdigest()
    ):
        return f"{status} · NL modified — refresh needed"
    return status


def build_results_excel(results: list[dict[str, Any]]) -> bytes:
    """Export generated results as a native, text-safe Excel workbook."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Content results"
    headers = ["sku", "product_id", "workflow", "status", "error", "extra_notes"]
    for code in LANGUAGES:
        headers.extend([f"title_{code}", f"description_{code}", f"status_{code}"])
    if any(r.get("workflow") == BUNDLE_WORKFLOW for r in results):
        headers.extend(["component_skus", "source_warnings"])
    ws.append(headers)
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1E3A8A")
        cell.alignment = Alignment(vertical="center")
    ws.row_dimensions[1].height = 25
    widths = {
        "sku": 22,
        "product_id": 15,
        "workflow": 27,
        "status": 26,
        "error": 45,
        "extra_notes": 40,
    }
    for col, header in enumerate(headers, 1):
        width = widths.get(
            header,
            65
            if header.startswith("description_")
            else 46
            if header.startswith("title_")
            else 22,
        )
        ws.column_dimensions[get_column_letter(col)].width = width
    for row_index, result in enumerate(results, 2):
        row = {
            "sku": result.get("sku"),
            "product_id": result.get("product_id"),
            "workflow": result.get("workflow"),
            "status": result.get(
                "batch_status",
                "Completed with warnings"
                if result.get("warnings") or result.get("error")
                else "Completed",
            ),
            "error": result.get("error", ""),
            "extra_notes": result.get("extra_notes", ""),
            "component_skus": " | ".join(result.get("component_skus", [])),
            "source_warnings": " | ".join(result.get("warnings", [])),
        }
        for code in LANGUAGES:
            row[f"title_{code}"] = (result.get("titles") or {}).get(code, "")
            row[f"description_{code}"] = (result.get("texts") or {}).get(code, "")
            row[f"status_{code}"] = review_status(result, code)
        for col, header in enumerate(headers, 1):
            value = row.get(header)
            cell = ws.cell(row=row_index, column=col)
            if value is not None:
                if (
                    header == "product_id"
                    and isinstance(value, int)
                    and not isinstance(value, bool)
                ):
                    cell.value = value
                else:
                    # Force literal text, including leading zeroes, multiline content,
                    # and values that Excel might otherwise interpret as formulas.
                    cell.value = str(value)
                    cell.data_type = "s"
                    cell.number_format = "@"
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            if row_index % 2 == 0:
                cell.fill = PatternFill("solid", fgColor="F1F5F9")
        ws.row_dimensions[row_index].height = 105
    ws.freeze_panes = "B2"
    ws.auto_filter.ref = ws.dimensions
    ws.sheet_view.showGridLines = False
    buffer = io.BytesIO()
    wb.save(buffer)
    wb.close()
    return buffer.getvalue()


@app.callback(
    Output("download-results", "data"),
    Input("download-results-button", "n_clicks"),
    State("results-store", "data"),
    prevent_initial_call=True,
)
def download_results(_clicks, results):
    if not results:
        raise PreventUpdate
    return dcc.send_bytes(
        build_results_excel(results),
        "content_studio_results.xlsx",
        type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


def history_kpi(label: str, value: str, description: str = ""):
    return html.Div(
        [
            html.Div(label, style={"fontSize": "11px", "color": COLORS["muted"]}),
            html.Div(
                value,
                style={
                    "fontSize": "22px",
                    "fontWeight": "850",
                    "margin": "5px 0",
                    "color": COLORS["text"],
                },
            ),
            html.Div(description, style={"fontSize": "10px", "color": COLORS["muted"]}),
        ],
        style={
            "border": f"1px solid {COLORS['border']}",
            "borderRadius": "11px",
            "backgroundColor": COLORS["surface_soft"],
            "padding": "12px 14px",
        },
    )


@app.callback(
    Output("history-kpi-cards", "children"),
    Output("history-usage-chart", "figure"),
    Output("history-last-twenty", "children"),
    Input("history-granularity", "value"),
    Input("history-refresh-interval", "n_intervals"),
    Input("history-update-signal", "data"),
)
def update_history_dashboard(granularity, _interval, _signal):
    df = read_history()
    today = pd.Timestamp.now().normalize()

    if granularity == "weekly":
        start = today - pd.Timedelta(weeks=11)
        start -= pd.Timedelta(days=start.weekday())
        index = pd.date_range(start, periods=12, freq="W-MON")
        group_key = "week"
        chart_title = "Model responses per week"
    elif granularity == "monthly":
        start = today.replace(day=1) - pd.DateOffset(months=11)
        index = pd.date_range(start, periods=12, freq="MS")
        group_key = "month"
        chart_title = "Model responses per month"
    else:
        granularity = "daily"
        start = today - pd.Timedelta(days=13)
        index = pd.date_range(start, periods=14, freq="D")
        group_key = "day"
        chart_title = "Model responses per day"

    if df.empty:
        selected = df.copy()
        counts = pd.Series(0, index=index)
    else:
        df["date"] = pd.to_datetime(df["created_at"], errors="coerce")
        selected = df[df["date"] >= start].copy()
        if group_key == "week":
            keys = selected["date"].dt.normalize() - pd.to_timedelta(
                selected["date"].dt.weekday, unit="D"
            )
        elif group_key == "month":
            keys = selected["date"].dt.to_period("M").dt.to_timestamp()
        else:
            keys = selected["date"].dt.normalize()
        counts = selected.groupby(keys).size().reindex(index, fill_value=0)

    period_count = len(selected)
    lifetime_count = len(df)
    period_cost = (
        float(selected["estimated_cost_usd"].fillna(0).sum()) if period_count else 0.0
    )
    avg_time = (
        float(selected["duration_seconds"].fillna(0).mean()) if period_count else 0.0
    )
    token_count = int(selected["total_tokens"].fillna(0).sum()) if period_count else 0
    cards = [
        history_kpi(
            "Model responses (selected period)",
            f"{period_count:,}",
            granularity.capitalize(),
        ),
        history_kpi(
            "All responses", f"{lifetime_count:,}", "Includes offline previews"
        ),
        history_kpi(
            "Estimated API cost",
            f"${period_cost:.4f}"
            if not LIVE
            or all(
                MODEL_INFO[DEFAULT_MODEL][k]
                for k in ("input_per_million", "output_per_million")
            )
            else "Rates unset",
            "Selected period · USD",
        ),
        history_kpi("Total tokens", f"{token_count:,}", "Selected period"),
        history_kpi("Average response time", f"{avg_time:.1f}s", "Selected period"),
    ]

    fig = go.Figure(
        go.Bar(
            x=index,
            y=counts.to_list(),
            name="Model responses",
            marker_color="#2563EB",
            hovertemplate="%{x|%d %b %Y}: %{y} Model responses<extra></extra>",
        )
    )
    fig.update_layout(
        title=chart_title,
        margin=dict(l=25, r=15, t=45, b=35),
        plot_bgcolor="white",
        paper_bgcolor="white",
        showlegend=False,
        xaxis_title=None,
        yaxis_title="Model responses",
        yaxis=dict(
            rangemode="tozero",
            tickmode="auto",
            nticks=8,
            tickformat="d",
            tickfont=dict(size=11),
            showgrid=True,
            gridcolor="#E2E8F0",
            automargin=True,
        ),
        font=dict(color="#334155"),
    )
    fig.update_xaxes(tickformat="%d %b" if granularity != "monthly" else "%b %Y")

    last_twenty = []
    for _, rec in df.head(20).iterrows():
        product_title = rec.get("product_title")
        sku = rec.get("sku")
        title = str(
            product_title
            if pd.notna(product_title) and product_title
            else (sku if pd.notna(sku) and sku else "Untitled product")
        )
        language = rec.get("language")
        workflow = rec.get("workflow")
        details = "  |  ".join(
            str(v)
            for v in [
                rec.get("created_at"),
                rec.get("model"),
                (str(language).upper() if pd.notna(language) and language else None),
                workflow if pd.notna(workflow) and workflow else None,
            ]
            if v is not None and str(v).strip()
        )

        last_twenty.append(
            html.Details(
                [
                    html.Summary(
                        [
                            html.Strong(title),
                            html.Span(
                                f"  |  {details}",
                                style={"fontSize": "11px", "color": COLORS["muted"]},
                            ),
                        ],
                        style={"cursor": "pointer", "padding": "11px 0"},
                    ),
                    html.Div(
                        [
                            html.Div(
                                f"Input: {int(rec.get('input_tokens') or 0):,} tokens  ·  "
                                f"Output: {int(rec.get('output_tokens') or 0):,} tokens  ·  "
                                f"Cost: ${float(rec.get('estimated_cost_usd') or 0):.5f}  ·  "
                                f"Time: {float(rec.get('duration_seconds') or 0):.1f}s",
                                style=HELP_STYLE,
                            ),
                        ],
                        style={"padding": "0 12px 13px"},
                    ),
                ],
                style={"borderBottom": f"1px solid {COLORS['border']}"},
            )
        )

    if not last_twenty:
        last_twenty = [
            html.Div(
                "No generated content stored yet. Run a workflow to see usage.",
                style=HELP_STYLE,
            )
        ]
    return cards, fig, last_twenty


# Clipboard callbacks. The user can also edit each language before copying.
for language_code in LANGUAGES:
    app.clientside_callback(
        """
        function(n, value) {
            if (!n) return '';
            if (!value) return 'Nothing to copy.';
            if (navigator.clipboard && window.isSecureContext) {
                navigator.clipboard.writeText(value);
                return 'Copied';
            }
            const el = document.createElement('textarea');
            el.value = value;
            el.style.position = 'fixed';
            el.style.opacity = '0';
            document.body.appendChild(el);
            el.focus();
            el.select();
            document.execCommand('copy');
            document.body.removeChild(el);
            return 'Copied';
        }
        """,
        Output(f"copy-status-{language_code}", "children"),
        Input(f"copy-{language_code}", "n_clicks"),
        State(f"text-{language_code}", "value"),
        prevent_initial_call=True,
    )

# Product-title clipboard callbacks.
for language_code in LANGUAGES:
    app.clientside_callback(
        """
        function(n, value) {
            if (!n) return '';
            if (!value || value === '-' || value === 'Title not available') return 'Nothing to copy.';
            if (navigator.clipboard && window.isSecureContext) {
                navigator.clipboard.writeText(value);
                return 'Copied';
            }
            const el = document.createElement('textarea');
            el.value = value;
            el.style.position = 'fixed';
            el.style.opacity = '0';
            document.body.appendChild(el);
            el.focus();
            el.select();
            document.execCommand('copy');
            document.body.removeChild(el);
            return 'Copied';
        }
        """,
        Output(f"copy-title-status-{language_code}", "children"),
        Input(f"copy-title-{language_code}", "n_clicks"),
        State(f"title-{language_code}", "children"),
        prevent_initial_call=True,
    )

app.clientside_callback(
    """
    function(n, nlTitle, nlDesc, beTitle, beDesc, enTitle, enDesc, frTitle, frDesc) {
        if (!n) return '';
        const markets = [
            ['NL', nlTitle, nlDesc],
            ['BE', beTitle, beDesc],
            ['EN', enTitle, enDesc],
            ['FR', frTitle, frDesc]
        ];
        const content = markets.map(([code, title, description]) =>
            code + '\\n[TITLE]\\n' + (title || '') +
            '\\n\\n[DESCRIPTION]\\n' + (description || '')
        ).join('\\n\\n--------------------\\n\\n');
        if (!content.replace(/\\s/g, '')) return 'Nothing to copy.';
        if (navigator.clipboard && window.isSecureContext) {
            navigator.clipboard.writeText(content);
            return 'All titles and descriptions copied';
        }
        const el = document.createElement('textarea');
        el.value = content;
        el.style.position = 'fixed';
        el.style.opacity = '0';
        document.body.appendChild(el);
        el.focus();
        el.select();
        document.execCommand('copy');
        document.body.removeChild(el);
        return 'All titles and descriptions copied';
    }
    """,
    Output("copy-all-status", "children"),
    Input("copy-all", "n_clicks"),
    State("title-nl", "children"),
    State("text-nl", "value"),
    State("title-be", "children"),
    State("text-be", "value"),
    State("title-en", "children"),
    State("text-en", "value"),
    State("title-fr", "children"),
    State("text-fr", "value"),
    prevent_initial_call=True,
)


if __name__ == "__main__":
    print(
        f"Starting {APP_TITLE} local edition at {datetime.now().isoformat(timespec='seconds')}"
    )
    app.run(debug=False, use_reloader=False, host=HOST, port=PORT)
