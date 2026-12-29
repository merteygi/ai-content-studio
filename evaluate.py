"""Reproduce the sample quality audit without remote calls or persistent logs."""

import os

os.environ["STUDIO_MODE"] = "demo"
from pathlib import Path
from tempfile import TemporaryDirectory
from src import catalogue, history, workflows


def evaluate():
    with TemporaryDirectory() as tmp:
        history.HISTORY_DB = Path(tmp) / "eval.sqlite"
        history.initialize_history()
        print("SKU       BE   EN   FR   retries  fallback titles")
        errors = 0
        for sku in catalogue.CATALOGUE:
            workflow = (
                catalogue.BUNDLE_WORKFLOW
                if sku == "KIT-01"
                else "Description + Translation"
            )
            r = workflows.process_product(
                sku,
                workflow,
                "demo",
                "",
                "",
                "",
                catalogue.GENERAL_RULES,
                batch_id="evaluation",
                target_languages=["be", "en", "fr"],
            )
            states = [r["statuses"][code] for code in ("be", "en", "fr")]
            marks = [
                "OK" if status.startswith("Ready") else "FAIL" for status in states
            ]
            errors += marks.count("FAIL")
            retries = sum("retry" in x for x in states)
            titles = sum("AI-generated title" in x for x in states)
            print(f"{sku:9} {'   '.join(marks)}   {retries:7}  {titles:15}")
        print(
            f"{len(history.read_history())} offline responses, {errors} unresolved translations"
        )
        return int(errors > 0)


if __name__ == "__main__":
    raise SystemExit(evaluate())
