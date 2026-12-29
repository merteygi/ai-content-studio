"""Offline regression checks. Never send test data to a provider."""

import os
import io
import json
import unittest
from unittest.mock import patch
from pathlib import Path
import tempfile

os.environ["STUDIO_MODE"] = "demo"
from src import workflows as w, catalogue as c, history, prompts, provider
from openpyxl import load_workbook


def generate(
    sku="BOOT-01", workflow="Description + Translation", targets=("be", "en", "fr")
):
    return w.process_product(
        sku,
        workflow,
        "demo",
        "Football Boots",
        "",
        "",
        c.GENERAL_RULES,
        target_languages=targets,
    )


class Studio(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        loc = patch.object(history, "HISTORY_DB", Path(tmp.name) / "test.sqlite")
        loc.start()
        self.addCleanup(loc.stop)
        history.initialize_history()

    def test_retry_restores_missing_bullet(self):
        with patch.object(provider, "OpenAI", side_effect=AssertionError):
            result = generate()
        self.assertIn("retry", result["statuses"]["fr"])
        self.assertEqual(len(history.read_history()), 5)
        self.assertEqual(
            w.translation_structure_issues(
                result["texts"]["nl"], result["texts"]["fr"]
            ),
            [],
        )
        self.assertEqual(result["titles"]["en"], c.CATALOGUE["BOOT-01"]["titles"]["en"])

    def test_retry_limit(self):
        with patch.object(w, "call_model", return_value="Incomplete") as model:
            r = generate(workflow="Only Translation", targets=["fr"])
        self.assertEqual(model.call_count, 2)
        self.assertEqual(r["statuses"]["fr"], "Error")
        self.assertFalse(r["texts"].get("fr"))

    def test_title_fallback(self):
        self.assertIn("AI-generated title", generate("BAG-01")["statuses"]["fr"])

    def test_invalid_fallback(self):
        for x in [
            "{}",
            '{"title":"X","description":""}',
            '{"title":"X","description":"Y","extra":0}',
        ]:
            with self.assertRaises(RuntimeError):
                w.parse_generated_translation(x)

    def test_missing_heading(self):
        self.assertTrue(w.translation_structure_issues("[Fit]\n- Item", "- Item"))

    def test_glossary(self):
        text = prompts.terminology_for_language(
            c.fetch_terminology(), "en", "Voor natuurgras"
        )
        self.assertIn("natural grass", text)
        self.assertNotIn("shirt", text)

    def test_description_only(self):
        r = generate(workflow="Only Description")
        self.assertEqual(r["statuses"]["fr"], "Not requested")
        self.assertEqual(len(history.read_history()), 1)

    def test_colour_edit(self):
        source = c.CATALOGUE["BOOT-01"]["source"]
        r = w.process_adaptation(
            c.fetch_product_bundle("BOOT-02"),
            source,
            "demo",
            "",
            "",
            c.GENERAL_RULES,
            ["en"],
        )
        self.assertEqual(r["texts"]["nl"], source.replace("blauw", "oranje"))
        self.assertEqual(r["statuses"]["en"], "Ready")

    def test_conflicts(self):
        for phrase in ["blue", "blue boot"]:
            plan = json.dumps(
                {
                    "replacements": [
                        {"find": "blue", "replace": "red"},
                        {"find": phrase, "replace": "green"},
                    ]
                }
            )
            with self.assertRaises(RuntimeError):
                w.apply_adaptation_replacements("blue boot", plan)

    def test_missing_edit(self):
        warnings = []
        out = w.apply_adaptation_replacements(
            "blueberry", '{"replacements":[{"find":"blue","replace":"red"}]}', warnings
        )
        self.assertEqual(out, "blueberry")
        self.assertTrue(warnings)

    def test_bundle(self):
        self.assertEqual(
            [x["sku"] for x in c.fetch_bundle_creation("KIT-01")["components"]],
            ["TOP-01", "BAG-01"],
        )
        self.assertEqual(
            generate("KIT-01", c.BUNDLE_WORKFLOW)["statuses"]["en"], "Ready"
        )

    def test_template(self):
        self.assertEqual(c.lookup_template_for_category(" boots "), "Football Boots")
        self.assertEqual(c.lookup_template_for_category("Jersey"), "Clothing")

    def test_duplicate_notes(self):
        with self.assertRaises(ValueError):
            w.normalize_bulk_rows([(1, "A", "x"), (2, "a", "y")])

    def test_batch_isolation(self):
        job = w.BATCH_JOBS["test"] = {"results": [], "durations": []}
        w.run_batch_job(
            "test", w.parse_bulk_input("BAD\nTOP-01"), "Only Description", "demo"
        )
        self.assertEqual([job["failed_count"], job["success_count"]], [1, 1])

    def test_no_copy_logged(self):
        generate()
        self.assertTrue(
            (
                history.read_history()[["prompt", "generated_text", "product_title"]]
                == ""
            )
            .all()
            .all()
        )

    def test_excel_literal_text(self):
        from app import build_results_excel

        row = generate()
        row["texts"]["nl"] = "=2+2"
        ws = load_workbook(io.BytesIO(build_results_excel([row]))).active
        col = [cell.value for cell in ws[1]].index("description_nl") + 1
        self.assertEqual(ws.cell(2, col).data_type, "s")
        self.assertEqual(ws.cell(2, col).value, "=2+2")

    def test_edit_warning_survives_export(self):
        from app import build_results_excel

        r = generate()
        r["texts"]["nl"] += " revised"
        ws = load_workbook(io.BytesIO(build_results_excel([r]))).active
        col = [cell.value for cell in ws[1]].index("status_fr") + 1
        self.assertIn("refresh needed", ws.cell(2, col).value)

    def test_template_round_trip(self):
        import base64

        book = load_workbook(io.BytesIO(w.build_bulk_template()))
        book.active["A2"] = "BOOT-01"
        buffer = io.BytesIO()
        book.save(buffer)
        content = (
            "data:application/octet-stream;base64,"
            + base64.b64encode(buffer.getvalue()).decode()
        )
        rows, numeric = w.read_bulk_excel(content, "batch.xlsx")
        self.assertEqual(rows, [dict(sku="BOOT-01", extra_notes="")])
        self.assertEqual(numeric, 0)

    def test_provider_error_is_redacted(self):
        with (
            patch.object(provider, "LIVE", True),
            patch.object(
                provider, "OpenAI", side_effect=RuntimeError("private diagnostic")
            ),
        ):
            with self.assertRaises(RuntimeError) as error:
                provider.call_model(
                    "draft", "demo", "BOOT-01", 1, "sample", "Only Description", "nl"
                )
            self.assertNotIn("private diagnostic", str(error.exception))
            self.assertIn("Generation failed", str(error.exception))

    def test_shape_does_not_prove_accuracy(self):
        self.assertEqual(
            w.translation_structure_issues(
                "[Kenmerken]\n- Voor natuurgras", "[Features]\n- For indoor courts"
            ),
            [],
        )

    def test_copa_four_markets(self):
        item=c.fetch_product_bundle("015110")
        self.assertEqual(item["sku"],"015110")
        self.assertEqual(item["shop_card"]["sale_price"],130)
        self.assertEqual(item["shop_card"]["rrp"],140)
        self.assertEqual(c.select_product_template("015110",item["product"]),"Football Boots")
        r=generate("015110")
        self.assertEqual(set(r["titles"].values()),{"adidas Copa Mundial"})
        self.assertEqual(len(set(r["texts"].values())),4)
        self.assertEqual(set(r["statuses"].values()),{"Ready"})
