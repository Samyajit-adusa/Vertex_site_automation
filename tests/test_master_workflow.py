import csv
import gc
import json
import threading
import unittest
from datetime import date
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch

from openpyxl import Workbook

from automation import workflow as master


class MasterWorkflowTests(unittest.TestCase):
    def test_application_root_supports_source_and_executable(self):
        from automation.paths import application_root
        self.assertEqual(application_root(), Path(master.__file__).resolve().parent.parent)
        with patch("automation.paths.sys.frozen", True, create=True), \
                patch("automation.paths.sys.executable", str(self.root / "VertexBCI.exe")):
            self.assertEqual(application_root(), self.root.resolve())

    def test_three_date_modes(self):
        today = date(2026, 10, 5)
        self.assertEqual(master.resolve_date_choice("Today", today=today), "2026-10-05")
        self.assertEqual(master.resolve_date_choice("Month start", today=today), "2026-10-01")
        self.assertEqual(master.resolve_date_choice("Month start", today=date(2027, 1, 31)), "2027-01-01")
        self.assertEqual(master.resolve_date_choice("Custom", "2026-09-30", today), "2026-09-30")
        for invalid in ("", "2026-02-30", "2026-10-06", "20261001"):
            with self.assertRaises(ValueError):
                master.resolve_date_choice("Custom", invalid, today)

    def test_comma_and_space_separated_codes(self):
        self.assertEqual(master.parse_product_codes("100005, 100010,100020"), ["100005", "100010", "100020"])
        self.assertEqual(master.parse_product_codes(["100005,100010", "100020"]), ["100005", "100010", "100020"])
        self.assertEqual(master.parse_product_codes(" , "), [])

    def test_unavailable_native_chrome_uses_isolated_browser(self):
        from playwright.sync_api import sync_playwright
        with sync_playwright() as playwright:
            browser, context, attached = master.vertex.connect_or_launch_browser(
                playwright, headless=True, cdp_url="http://127.0.0.1:1")
            try:
                self.assertFalse(attached)
                self.assertIs(context.browser, browser)
                self.assertEqual(context.pages, [])
            finally:
                context.close()
                browser.close()

    def setUp(self):
        self.temporary = TemporaryDirectory()
        self.root = Path(self.temporary.name)
        self.config = json.loads(master.GENERATOR_CONFIG.read_text())
        self.config["master_dir"] = str(self.root / "master")
        self.config["output_dir"] = str(self.root / "output")
        (self.root / "master").mkdir()
        for legacy, location in (("Ahold", "PDZ"), ("Delhaize", "LRM")):
            workbook = Workbook()
            sheet = workbook.active
            sheet.title = "BCI Template"
            sheet.append(self.config["template"]["columns"])
            sheet.append(["Quotation", "Sale", "PRISM", 2000, date(2026, 9, 1),
                          f"{location}-100005", 1, location, 100005, 1, "EA", 100])
            workbook.save(self.root / "master" / f"ATC_BCI_{legacy}.xlsx")
            workbook.close()
        self.config_path = self.root / "config.json"
        self.write_config()

    def tearDown(self):
        gc.collect()
        self.temporary.cleanup()

    def write_config(self):
        self.config_path.write_text(json.dumps(self.config))

    def generate(self, codes, name="run"):
        return master.generate_upload_files(codes, "2026-09-30", self.config_path, self.root / name)

    def test_separate_files_preserve_columns_dates_and_codes(self):
        files = self.generate(["100005", "100010"])
        self.assertEqual(len(files), 4)
        for path in files:
            with path.open(newline="") as handle:
                rows = list(csv.reader(handle))
            self.assertEqual(rows[0], self.config["template"]["columns"])
            self.assertEqual(len(rows), 2)
            self.assertEqual(rows[1][4], "2026-09-30")
            self.assertIn(rows[1][8], ("100005", "100010"))
            self.assertEqual(rows[1][5], f"{rows[1][7]}-{rows[1][8]}")

    def test_combined_legacy_output(self):
        self.config["output"]["combine_legacies"] = True
        self.write_config()
        files = self.generate(["100005"])
        self.assertEqual(len(files), 1)
        with files[0].open(newline="") as handle:
            self.assertEqual(len(list(csv.reader(handle))), 3)

    def test_sharepoint_disabled_keeps_workflow_local(self):
        def runner(input_path, **options):
            for category in ("txt", "excel"):
                folder = options["output_dir"] / category
                folder.mkdir(parents=True)
                (folder / f"result.{category}").write_text(input_path.name)

        def compare(results_dir, manifest):
            manifest["comparison"] = {"status": "PASSED"}
            (results_dir / "manifest.json").write_text(json.dumps(manifest))

        with patch.object(master.vertex, "ARTIFACT_DIR", self.root / "artifacts"), \
                patch.object(master.vertex, "DOWNLOAD_DIR", self.root / "downloads"), \
                patch.object(master.vertex, "setup_logging"), \
                patch.object(master.vertex, "run_workflow", side_effect=runner) as vertex_runner, \
                patch.object(master, "resolve_credentials", return_value=("demo", "test-password")), \
                patch.object(master, "compare_results", side_effect=compare) as comparison, \
                patch.object(master, "upload_run_files", side_effect=AssertionError("SharePoint must not be called")) as upload:
            result = master.run_master(["100005"], "2026-09-30", self.config_path,
                                       portal_options=master.vertex.DEFAULT_PORTAL_OPTIONS,
                                       sharepoint=False, vertex_url="https://example.com", partition="sandbox")

        upload.assert_not_called()
        comparison.assert_called_once()
        self.assertEqual(vertex_runner.call_count, 2)
        self.assertTrue(all(call.kwargs["partition"] == "sandbox" for call in vertex_runner.call_args_list))
        manifest = json.loads((result / "manifest.json").read_text())
        self.assertEqual(manifest["partition"], "sandbox")
        self.assertEqual(manifest["sharepoint"]["status"], "SKIPPED")
        self.assertEqual(manifest["comparison"]["status"], "PASSED")
        self.assertTrue(all(entry["status"] == "SUCCESS" for entry in manifest["files"]))
        self.assertTrue(all(Path(output).is_file() for entry in manifest["files"] for output in entry["outputs"]))

    def test_partial_generation_prevents_upload_inputs(self):
        with self.assertRaisesRegex(RuntimeError, "no uploads started"):
            self.generate(["100005", "invalid"])
        self.assertFalse((self.root / "run" / "csv").exists())
        response = json.loads((self.root / "run" / "generation.json").read_text())
        self.assertEqual(response["status"], "PARTIAL_SUCCESS")

    def test_sharepoint_upload_groups_match_generated_workbooks(self):
        inputs = self.generate(["100005"])
        generation_manifest = self.root / "run" / "generation.json"
        entries = []
        for input_path in inputs:
            output = self.root / "vertex" / f"{input_path.stem}.xlsx"
            result = self.root / "comparison" / f"{input_path.stem}_Validated.xlsx"
            output.parent.mkdir(parents=True, exist_ok=True)
            result.parent.mkdir(parents=True, exist_ok=True)
            output.write_bytes(b"vertex output")
            result.write_bytes(b"comparison result")
            entries.append({"input": str(input_path), "outputs": [str(output)],
                            "comparison": {"reports": [str(result)]}})
        groups = master.sharepoint_upload_groups({"generation_manifest": str(generation_manifest), "files": entries},
                                                 self.config_path)
        self.assertEqual(len(groups["input"]), 2)
        self.assertEqual(len(groups["output"]), 2)
        self.assertEqual(len(groups["results"]), 2)
        self.assertEqual({item["product_class_code"] for item in groups["input"]}, {"100005"})
        self.assertEqual({item["legacy"] for item in groups["input"]}, {"Ahold", "Delhaize"})

    def test_csv_quoting_and_leading_zero_text(self):
        settings = master.load_settings(self.config_path)
        source = self.root / "quoted.xlsx"
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "BCI Template"
        sheet.append(self.config["template"]["columns"])
        record = ["Quotation", "Sale", 'Company, "quoted"', "001", date(2026, 9, 30),
                  "PDZ-100005", 1, "PDZ", "100005", 1, "EA", 100]
        sheet.append(record)
        workbook.save(source)
        workbook.close()
        destination = master.workbook_to_csv(source, self.root / "csv" / "quoted.csv", settings)
        with destination.open(newline="") as handle:
            rows = list(csv.reader(handle))
        self.assertEqual(rows[1][2:5], ['Company, "quoted"', "001", "2026-09-30"])

    def test_downloaded_formula_text_is_not_executable_excel_formula(self):
        from openpyxl import load_workbook
        source = self.root / "download.txt"
        source.write_text('documentNumber,description\nPDZ-100005,=1+1\n')
        output = master.vertex.convert_to_excel(source, self.root / "converted")
        workbook = load_workbook(output, data_only=False)
        try:
            self.assertEqual(workbook.active["B2"].value, "=1+1")
            self.assertEqual(workbook.active["B2"].data_type, "s")
        finally:
            workbook.close()

    def test_parallel_workers_overlap_with_isolated_conversion(self):
        barrier = threading.Barrier(2)
        files = [self.root / 'Ahold.csv', self.root / 'Delhaize.csv']
        results = self.root / 'parallel'
        results.mkdir()
        def runner(path, **options):
            output = options['output_dir']
            output.mkdir()
            txt = output / 'txt'
            txt.mkdir()
            source = txt / 'same-results.txt'
            source.write_text(f'legacy,value\n{path.stem},1\n')
            barrier.wait(timeout=10)
            master.vertex.convert_to_excel(source, output)
            return None
        manifest = {}
        master.process_uploads(files, results, manifest, True, master.vertex.DEFAULT_PORTAL_OPTIONS,
                               parallel=True, runner=runner)
        self.assertEqual([entry['status'] for entry in manifest['files']], ['SUCCESS', 'SUCCESS'])
        from openpyxl import load_workbook
        for path in files:
            workbook = load_workbook(results / path.stem / 'excel' / 'same-results.xlsx')
            self.assertEqual(workbook.active['A2'].value, path.stem)
            workbook.close()

    def test_parallel_failure_drains_active_work_and_skips_queued(self):
        barrier = threading.Barrier(2)
        files = [self.root / f'file{number}.csv' for number in range(4)]
        results = self.root / 'failure'
        results.mkdir()
        calls = []
        def runner(path, **options):
            calls.append(path.name)
            barrier.wait(timeout=10)
            raise RuntimeError('Controlled worker failure')
        manifest = {}
        with self.assertRaisesRegex(RuntimeError, 'no retries'):
            master.process_uploads(files, results, manifest, True, master.vertex.DEFAULT_PORTAL_OPTIONS,
                                   parallel=True, runner=runner)
        self.assertEqual(set(calls), {'file0.csv', 'file1.csv'})
        self.assertEqual([entry['status'] for entry in manifest['files']],
                         ['FAILED', 'FAILED', 'SKIPPED', 'SKIPPED'])

    def comparison_fixture(self):
        reference = self.root / "Reference_Ahold.xlsx"
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "ATC Matrix"
        sheet.append(["ATC #", "CT"])
        sheet.append([100005, 1])
        prism = workbook.create_sheet("Prism Store List")
        prism.append(["Location Code", "Location Name", "Taxpayer Code", "Main Division"])
        prism.append(["PDZ", "Store #1", 2000, "CONNECTICUT"])
        rates = workbook.create_sheet("Ahold Tax Rates")
        rates.append(["Location", "State", "1"])
        rates.append([1, "CT", 0.06])
        workbook.save(reference)
        workbook.close()
        config = self.root / "comparison.json"
        config.write_text(json.dumps({"references": {"Ahold": str(reference)}}))
        generation = self.root / "generation.json"
        generation.write_text(json.dumps({"results": [{"templates": [
            {"file_name": "input_Ahold.xlsx", "legacy": "Ahold", "status": "SUCCESS"}]}]}))
        results = self.root / "comparison-results"
        destination = results / "input_Ahold"
        destination.mkdir(parents=True)
        source = destination / "results.xlsx"
        workbook = Workbook()
        sheet = workbook.active
        sheet.append(["documentNumber", "combinedRate"])
        sheet.append(["PDZ-100005", "0.06"])
        sheet.append(["PDZ-100005", "0.07"])
        sheet.append(["PDZ-100010", "0.06"])
        workbook.save(source)
        workbook.close()
        manifest = {"generation_manifest": str(generation), "files": [
            {"input": "input_Ahold.csv", "status": "SUCCESS", "directory": str(destination), "outputs": [str(source)]}]}
        return results, manifest, config

    def test_comparison_reports_match_mismatch_and_missing_atc(self):
        results, manifest, config = self.comparison_fixture()
        summary = master.compare_results(results, manifest, config)
        self.assertEqual(summary, {"status": "REVIEW_REQUIRED", "matched": 1,
                                   "mismatched": 1, "not_validated": 1})
        report = Path(manifest["files"][0]["comparison"]["reports"][0])
        self.assertTrue(report.is_relative_to(results / "input_Ahold" / "comparison"))
        self.assertEqual(manifest["files"][0]["status"], "SUCCESS")

    def test_comparison_error_preserves_vertex_output(self):
        results, manifest, config = self.comparison_fixture()
        config.write_text(json.dumps({"references": {}}))
        with self.assertRaisesRegex(RuntimeError, "Vertex outputs preserved"):
            master.compare_results(results, manifest, config)
        self.assertTrue(Path(manifest["files"][0]["outputs"][0]).exists())
        self.assertEqual(manifest["comparison"]["status"], "ERROR")

    def test_sequential_mode_processes_each_file_once(self):
        files = [self.root / f'file{number}.csv' for number in range(3)]
        results = self.root / 'sequential'
        results.mkdir()
        calls = []
        def runner(path, **options):
            calls.append(path.name)
            for name in ('txt', 'excel'):
                folder = options['output_dir'] / name
                folder.mkdir(parents=True)
                (folder / 'result').write_text(path.name)
            return None
        master.process_uploads(files, results, {}, True, master.vertex.DEFAULT_PORTAL_OPTIONS, runner=runner)
        self.assertEqual(calls, [path.name for path in files])


if __name__ == "__main__":
    unittest.main()