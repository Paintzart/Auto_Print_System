"""Regression checks for variable print batches. No running Adobe apps required."""
import contextlib
import io
from pathlib import Path
import tempfile
import unittest
from unittest.mock import MagicMock, patch

import fitz

import illustrator_ops as ai
import prepare_print as prep
import variable_print as variable


def snapshot(n, missing=(), empty=()):
    return "OK" + "".join(
        f"|Print_Back_{i}:{0 if i in empty else i + 1}"
        for i in range(1, n + 1) if i not in missing
    )


class VariableBatchTests(unittest.TestCase):
    def test_table_and_images_on_different_sides(self):
        product = {
            "back": {"variable_print": True, "template_mode": True,
                     "variants": [{"text_overrides": {"TEXT1": str(i)}} for i in range(20)]},
            "front": {"variable_print": True, "variants": [{"file": "a.png"}]},
        }
        jobs = prep.variable_jobs(snapshot(20) + "|Print_Front_1:22", ai.expected_variable_counts(product))
        self.assertEqual([job["suffix"] for job in jobs], [f"PB_{i}" for i in range(1, 21)] + ["PF_1"])

    def test_variable_order_lengths(self):
        for n in (1, 2, 5, 16, 20, 41, 50, 73, 120):
            with self.subTest(size=n):
                expected = {"Print_Back": n}
                jobs = prep.variable_jobs(snapshot(n), expected)
                self.assertEqual([j["suffix"] for j in jobs], [f"PB_{i}" for i in range(1, n + 1)])
                with self.assertRaisesRegex(ai.IncompletePrintError, f"Print_Back_{n}"):
                    prep.variable_jobs(snapshot(n - 1), expected)

    def test_holes_and_empty_layers_without_order_metadata(self):
        with self.assertRaises(ai.IncompletePrintError) as error:
            prep.variable_jobs(snapshot(20, missing=[3, 14], empty=[12, 19]))
        for i in (3, 12, 14, 19):
            self.assertIn(f"Print_Back_{i}", str(error.exception))

    def test_truncated_batch(self):
        with self.assertRaisesRegex(ai.IncompletePrintError, "Print_Back_20"):
            prep.variable_jobs(snapshot(15), {"Print_Back": 20})

    def test_empty_snapshot_fails_when_order_is_variable(self):
        self.assertEqual(prep.variable_jobs("OK"), [])
        with self.assertRaises(ai.IncompletePrintError):
            prep.variable_jobs("OK", {"Print_Front": 1})
        with self.assertRaises(ai.IncompletePrintError):
            prep.variable_jobs(None)

    def test_multiple_products(self):
        jobs = prep.variable_jobs("OK|P2_Print_Left_Sleeve_1:3|Print_Front_1:2")
        self.assertEqual([(j["prod_idx"], j["suffix"]) for j in jobs], [("1", "PF_1"), ("2", "PL_1")])

    def test_invalid_or_duplicate_rows_are_not_dropped(self):
        for rows in ([{}, None], [{"index": 1}, {"index": "1"}]):
            with self.assertRaises(ai.IncompletePrintError):
                variable.normalize_variants({"variants": rows})

    def test_empty_pdf_page_rejected_before_publish(self):
        with tempfile.TemporaryDirectory() as folder:
            destination = Path(folder) / "destination.pdf"
            destination.write_bytes(b"previous version")
            with self.assertRaisesRegex(ai.IncompletePrintError, "Print_Back_2"):
                with ai.stage_pdf(destination, validate=lambda pdf: ai.validate_print_pages(
                        pdf, {"Print_Back_1": 1, "Print_Back_2": 2})) as path:
                    with fitz.open() as document:
                        document.new_page().insert_text((30, 40), "Item 1")
                        document.new_page()
                        document.save(path)
            self.assertEqual(destination.read_bytes(), b"previous version")

    @patch("variable_print.time.sleep")
    @patch("variable_print.illustrator_purge")
    @patch("variable_print.ensure_variable_print_slot")
    def test_slot_recovery_and_failure(self, ensure, purge, sleep):
        ensure.side_effect = [False, True, False, False, False]
        with contextlib.redirect_stdout(io.StringIO()):
            variable._require_slot(None, "back", 3, 20, "test")
            with self.assertRaisesRegex(ai.IncompletePrintError, "Print_Back_4"):
                variable._require_slot(None, "back", 4, 20, "test")
        self.assertEqual(ensure.call_count, 5)

    @patch("variable_print.time.sleep")
    def test_end_of_batch_repairs_both_missing_and_failed_rows(self, sleep):
        app, doc = MagicMock(), MagicMock()
        # Illustrator reported success for rows 7 and 38 but left them blank.
        app.DoJavaScript.side_effect = [snapshot(50, missing=[7], empty=[38]), "purge", snapshot(50)]
        visited = []
        def place(slot, row, attempt):
            self.assertEqual(slot, row["index"])
            visited.append(slot)
            if slot == 12 and attempt == 0:
                raise RuntimeError("transient failure")
        rows = [{"index": i} for i in range(1, 51)]
        with self.assertLogs("auto_print", level="INFO") as logs, contextlib.redirect_stdout(io.StringIO()):
            variable._complete_side(app, doc, "back", rows, place)
        self.assertEqual(visited, list(range(1, 51)) + [7, 12, 38])
        self.assertIn("transient failure", str(logs.output))
        self.assertIn("הושלם בניסיון 2", str(logs.output))

    @patch("prepare_print.open_illustrator_document")
    @patch("prepare_print.save_pdf")
    def test_only_failed_illustrator_job_retried(self, save, open_doc):
        doc, app = MagicMock(), MagicMock()
        open_doc.return_value = doc, app
        doc.Layers.Count = 0
        doc.Artboards.Count = 2
        doc.Artboards.side_effect = lambda index: MagicMock(Name=f"Print_Back_{index}")
        save.side_effect = [RuntimeError("temporary error"), None, None]
        with tempfile.TemporaryDirectory() as folder, contextlib.redirect_stdout(io.StringIO()):
            files = prep._export_print_jobs(__file__, "QA0000", folder, app,
                                            prep.variable_jobs(snapshot(2)), {})
        self.assertCountEqual([f["suffix"] for f in files], ["PB_1", "PB_2"])
        self.assertEqual([Path(call.args[1]).name for call in save.call_args_list],
                         ["0000_PB_1.pdf", "0000_PB_2.pdf", "0000_PB_1.pdf"])

    @patch("prepare_print.open_illustrator_document")
    @patch("prepare_print.save_pdf")
    def test_regular_side_in_mixed_order_also_retried(self, save, open_doc):
        doc, app = MagicMock(), MagicMock()
        open_doc.return_value = doc, app
        doc.Layers.Count = 0
        doc.Artboards.Count = 2
        names = ["Print_Front", "Print_Back_1"]
        doc.Artboards.side_effect = lambda i: MagicMock(Name=names[i - 1])
        jobs = [dict(prod_idx="1", layer_name="Print_Front", artboard_target="Print_Front", suffix="PF")]
        jobs.extend(prep.variable_jobs(snapshot(1)))
        save.side_effect = [RuntimeError("temporary error"), None, None]
        with tempfile.TemporaryDirectory() as folder, contextlib.redirect_stdout(io.StringIO()):
            files = prep._export_print_jobs(__file__, "QA0000", folder, app, jobs, {})
        self.assertEqual([f["suffix"] for f in files], ["PB_1", "PF"])
        self.assertEqual([Path(call.args[1]).name for call in save.call_args_list],
                         ["0000_PF.pdf", "0000_PB_1.pdf", "0000_PF.pdf"])

    @patch("prepare_print.run_photoshop_processing")
    @patch("prepare_print._export_print_jobs")
    def test_folder_check_rebuilds_only_missing_outputs(self, split, photoshop):
        with tempfile.TemporaryDirectory() as folder:
            generated = []
            for i in range(1, 4):
                source = Path(folder) / f"source_{i}.pdf"
                output = Path(folder) / f"print_{i}.pdf"
                if i != 2:
                    source.write_bytes(b"source")
                if i != 3:
                    output.write_bytes(b"output")
                generated.append(dict(path=source, output_path=output, job={}, prod_idx="1", suffix=f"PB_{i}"))
            def rebuild(*args, only):
                self.assertEqual(only, {("1", "PB_2")})
                generated[1]["path"].write_bytes(b"source")
            split.side_effect = rebuild
            photoshop.side_effect = lambda entries, *_: entries[0]["output_path"].write_bytes(b"output")
            with contextlib.redirect_stdout(io.StringIO()):
                prep.complete_print_outputs(generated, "sample.pdf", "0000", folder, {}, 2, None)
            photoshop.assert_called_once_with([generated[2]], 2, None)

    def test_missing_outputs_after_photoshop(self):
        with tempfile.TemporaryDirectory() as folder:
            output = Path(folder) / "PB_20.pdf"
            output.touch()
            with self.assertRaisesRegex(ai.IncompletePrintError, "PB_20.pdf"):
                prep.verify_print_outputs([{"path": __file__, "output_path": output}])

    @patch("prepare_print.time.sleep")
    @patch("prepare_print.win32com.client.Dispatch")
    @patch("prepare_print.export_dtf_pdf")
    def test_photoshop_retry_and_permanent_failure(self, export, dispatch, sleep):
        export.side_effect = [RuntimeError(), RuntimeError(), None, RuntimeError(), RuntimeError()]
        with contextlib.redirect_stdout(io.StringIO()):
            with self.assertRaisesRegex(ai.IncompletePrintError, "PB_2.pdf"):
                prep.run_photoshop_processing(["PB_1.pdf", "PB_2.pdf"], 2)
        self.assertEqual([c.args[2] for c in export.call_args_list], ["PB_1.pdf", "PB_2.pdf", "PB_1.pdf", "PB_2.pdf", "PB_2.pdf"])


if __name__ == "__main__":
    unittest.main()
