"""Offline responses exercise the normal validation, review and export paths."""

import json

from .settings import INPUTS_FOLDER

SAMPLES = json.loads((INPUTS_FOLDER / "responses.json").read_text(encoding="utf8"))


def fixture_response(sku, workflow, language, prompt):
    if sku not in SAMPLES:
        raise ValueError("Offline mode supports the six example products only.")
    sample = SAMPLES[sku]
    if workflow == "Adapt Existing Description" and language == "nl":
        if sku != "BOOT-02" or SAMPLES["BOOT-01"]["nl"] not in prompt:
            raise ValueError(
                "Offline adaptation uses BOOT-01 as reference and BOOT-02 as target."
            )
        return json.dumps({"replacements": [{"find": "blauw", "replace": "oranje"}]})
    if language != "nl" and sample["nl"] not in prompt:
        raise ValueError(
            "Offline mode only translates the supplied sample texts. Restore the example or use live mode."
        )
    text = sample[language]
    if (
        sku == "BOOT-01"
        and language == "fr"
        and "MANDATORY STRUCTURE CORRECTION" not in prompt
    ):
        return text.replace("\n- Fermeture à lacets", "")
    if language == "fr" and "fallback" in sample:
        return json.dumps(dict(title=sample["fallback"], description=text))
    return text
