# AI Content Studio

**I built AI Content Studio to help retail editors write, adapt and review product descriptions for four storefronts from a single product record.**

A small correction can create a lot of work. If an editor changes a football boot’s description from “artificial grass” to “firm natural grass” in Dutch, the Belgian Dutch, English and French versions may still recommend the wrong playing surface. All three can read perfectly well.

I wanted editors to see exactly which versions needed another look. The dashboard tracks the Dutch source behind each translation. **When the source changes, it flags affected drafts in the editor and in the Excel export.** Editors can review the change before regenerating any copy.

The same workflow handles new products and bulk uploads. It selects a writing template by product type, supplies the model with relevant catalogue facts and terminology, and checks for missing sections or bullet points. Editors make the final call on accuracy.

[See all four drafts](docs/review.png) · [Walk through the Copa Mundial example](#walk-through-a-product) · [Run offline without an API key](#run-locally) · [Explore the tests](tests/test_studio.py)

**Built with** Python · Dash · OpenAI · SQLite

## Walk through a product

### 1–2 · Choose a workflow and load the SKU

Choose **Description + Translation** and tick **België**, **United Kingdom** and **France**. Dutch is the source. Type **015110** (including its leading zero) and click **Load product data**. The card loads the product attributes and four market titles. The price example shows **€130** against **€140**.

The [adidas Copa Mundial](https://www.adidas.nl/copa-mundial-voetbalschoenen/015110.html) is a real product. This independent demo uses its public article code and an AI-generated illustration. The local ID, editorial prompts, product copy and usage data are examples. Dates, campaign, fit and pricing are sample catalogue fields, not verified sales history, an official fit recommendation or a current offer. No endorsement is implied.

![Product lookup, current and original prices, attributes and four market titles](docs/studio.png)

### 3–4 · Check the template and prompt

The product type selects **Football Boots** from the [category mapping](inputs/categories.csv). The editor can override the template, open **Advanced instructions** and inspect the prepared prompt alongside the product details. The prompt uses editorial attributes such as fit and ground type. Price and sales dates stay on the card.

![Product card, instructions and editable Dutch prompt](docs/prompt.png)

### 5–6 · Generate, review and export

Click **Generate content**. Dutch stays the source. The editor shows Dutch, Belgian Dutch, UK English and French side by side. Deselect a language to retain its catalogue title without generating a description. The editor can revise the copy, refresh translations and download the workbook.

![Generation controls and the four market panels](docs/review.png)

### Usage and history

One Dutch draft and three translations produce four local entries. Offline responses use no paid tokens. The activity panel can group usage by day, week or month.

![Usage metrics, chart and recent requests from the offline run](docs/usage.png)

## One missing bullet

For a separate retry example, enter **BOOT-01** and select France.

The Dutch copy for **BOOT-01** lists natural grass, colour and fastening. The first French example omits the fastening. The app counts two bullets against three, sends the full source again with the discrepancy, and checks the second response. Look for **structure repaired on retry** in the French panel.

| Source | First French draft | After one retry |
| --- | --- | --- |
| Voor natuurgras | Pour gazon naturel | Pour gazon naturel |
| Kleur : blauw | Couleur : bleu | Couleur : bleu |
| Vetersluiting | **Missing** | Fermeture à lacets |

If the retry also fails, that market gets an error. The editor keeps the other drafts. A missing heading or a different bullet count triggers this check. A mistranslated playing surface can still pass it, so editors review the actual claims before export.

## How the editor chooses a workflow

```mermaid
flowchart TD
    A["Select product and task"] --> B{"Existing copy?"}
    B -->|No| C["Load attributes and category rules"]
    C --> D["Draft Dutch copy"]
    B -->|Adapt| E["Compare products and confirm compatibility"]
    E --> F["Validate exact replacements"]
    B -->|Translate| G["Preserve Dutch source"]
    D --> H{"Other markets requested?"}
    F --> H
    G --> H
    H -->|Yes| I["Match glossary and market titles"]
    I --> J["Translate and check structure"]
    J --> K{"Valid structure?"}
    K -->|No| L["Retry once or flag for review"]
    K -->|Yes| M["Review in editor"]
    L --> M
    H -->|No| M
    M --> N["Export Excel with market statuses"]
```

| Try this | What the application does |
| --- | --- |
| **Adapt Existing Description** · BOOT-01 → BOOT-02 | Compare attributes, confirm technical compatibility and change only *blauw* to *oranje*. Python applies the proposed edits. Conflicting or overlapping edits stop the operation. Missing phrases produce warnings. |
| **Only Translation** · BAG-01 | Keep the Dutch source. For France, the sample catalogue lacks a title. Require a title and description in structured JSON and identify the generated title in the editor. |
| **Bundle Description Creation** · KIT-01 | Resolve TOP-01 and BAG-01, check component identities and keep each item's attributes together in the prompt. |
| **Bulk Production** · TOP-01 and BOOT-01 | Paste one SKU per line or use the Excel template. Select templates by category, reject conflicting duplicate notes and isolate individual product failures. |

**After an edit** the app compares the current Dutch text with the source used for each translation. The editor and Excel file flag translations that need refreshing. A refresh asks for confirmation before overwriting translated drafts.

## Run locally

Use Python 3.12 in a virtual environment. From the project folder run the following commands.

```bash
python -m venv .venv
# Windows PowerShell
.venv\Scripts\Activate.ps1
# On macOS or Linux use source .venv/bin/activate instead
python -m pip install -r requirements.txt
python app.py
```

Open [the local dashboard](http://127.0.0.1:8050). Follow the [product walkthrough](#walk-through-a-product). The SKU field starts blank. Select one or more markets to translate.

### Offline and live modes

The offline provider returns [fixed responses](inputs/responses.json) for the sample catalogue. It deliberately omits one bullet on the first French boot translation. The prompt construction, checks, retry, editor, batch handling and export run locally. Free-form changes, arbitrary combinations and translations of edited text require live mode. Offline examples have zero billable usage.

For live generation set `STUDIO_MODE=live`, `STUDIO_MODEL` to an available Chat Completions model and `OPENAI_API_KEY` in the launching environment. Restart the app. [.env.example](.env.example) lists settings and is not loaded automatically. Optional input and output rates are in USD per million tokens. Set both for useful estimates. Token counts and estimates exclude failed requests with no response.

**Data boundary.** Live prompts send supplied content, selected product attributes, relevant terms and instructions to OpenAI and can incur charges, including for retries and batches. Use only material you have permission to send. The local SQLite file records request metadata including SKU, time, language, workflow, model and usage. It omits prompts, titles and generated copy. Drafts remain in the browser or in-memory batch state during use. Run locally for one trusted user. This edition has no authentication or publishing connection.

## Reproduce the checks

```bash
python -m unittest discover -s tests -v
python evaluate.py
```

The offline run exercises six products across three target markets. The expected 25 responses cover six Dutch drafts, 18 translations and one corrective retry. One French title uses the fallback path. The [tests](tests/test_studio.py) also cover a second failed translation, conflicting edits, stale translations, spreadsheet handling and a deliberately wrong translation that passes the formatting check.

These are deterministic workflow checks. Measuring model quality would require independent human review of factual accuracy, terminology, completeness and editing effort on held-out products.

## Implementation

- [Catalogue](src/catalogue.py) loads fictional products, category mappings and bundle relationships in place of a private product information system.
- [Prompts](src/prompts.py) select matching glossary terms and preserve market-specific titles. [Instructions](inputs/templates) are editable examples.
- [Workflows](src/workflows.py) coordinate translation, exact edits, validation and batch processing.
- [Provider](src/provider.py) switches between offline and live responses. [History](src/history.py) tracks local usage.
- [Dash application](app.py) handles previews, compatibility confirmation, editing and spreadsheet export.

This portfolio edition adapts an editorial tool I developed for retail. It uses synthetic data, rewritten prompts and a 25-product batch limit. Production databases, deployment details and historic logs are excluded.
