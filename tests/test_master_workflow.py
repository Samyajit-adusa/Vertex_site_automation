import csv
import gc
import json
import threading
import unittest
from datetime import date, datetime
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch

from openpyxl import Workbook, load_workbook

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
            outputs = []
            for category, suffix in (("txt", ".txt"), ("excel", ".xlsx")):
                folder = options["output_dir"] / category
                folder.mkdir(parents=True, exist_ok=True)
                path = folder / f"{options['output_label']}_result{suffix}"
                path.write_text(input_path.name)
                outputs.append(path)
            return {"screenshot": None, "outputs": outputs}

        def compare(results_dir, manifest, mode):
            manifest["comparison"] = {"status": "PASSED"}
            (results_dir / "manifest.json").write_text(json.dumps(manifest))

        mode = self.make_mode({}, key="brick_and_mortar", label="Brick & Mortar")
        earlier = mode.downloads_dir / "20260101_000000" / "100005" / "excel" / "Ahold_result.xlsx"
        earlier.parent.mkdir(parents=True)
        earlier.write_text("earlier run")
        with patch.object(master.vertex, "ARTIFACT_DIR", self.root / "artifacts"), \
                patch.object(master.vertex, "DOWNLOAD_DIR", self.root / "downloads"), \
                patch.object(master.vertex, "setup_logging"), \
                patch.object(master.vertex, "run_workflow", side_effect=runner) as vertex_runner, \
                patch.object(master, "resolve_credentials", return_value=("demo", "test-password")), \
                patch.object(master, "compare_results", side_effect=compare) as comparison, \
                patch.object(master, "upload_run_files", side_effect=AssertionError("SharePoint must not be called")) as upload:
            result = master.run_master(["100005"], "2026-09-30", self.config_path,
                                       portal_options=master.vertex.DEFAULT_PORTAL_OPTIONS,
                                       sharepoint=False, vertex_url="https://example.com", partition="sandbox",
                                       mode=mode)

        upload.assert_not_called()
        comparison.assert_called_once()
        self.assertIs(comparison.call_args.args[2], mode)
        self.assertEqual(result.parent, mode.downloads_dir)
        self.assertRegex(result.name, r"^\d{8}_\d{6}(_\d+)?$")
        self.assertEqual(earlier.read_text(), "earlier run")
        self.assertTrue(result.is_relative_to(self.root / "artifacts" / "brick_and_mortar"))
        self.assertEqual(vertex_runner.call_count, 2)
        self.assertTrue(all(call.kwargs["partition"] == "sandbox" for call in vertex_runner.call_args_list))
        self.assertEqual({call.kwargs["output_dir"] for call in vertex_runner.call_args_list}, {result / "100005"})
        self.assertEqual({call.kwargs["output_label"] for call in vertex_runner.call_args_list}, {"Ahold", "Delhaize"})
        manifest = json.loads((result / "manifest.json").read_text())
        self.assertEqual(manifest["mode"], "brick_and_mortar")
        self.assertTrue(Path(manifest["generation_manifest"]).is_relative_to(mode.generated_dir))
        self.assertTrue(any(mode.generator_output_dir.rglob("*.xlsx")))
        self.assertEqual(manifest["partition"], "sandbox")
        self.assertEqual(manifest["sharepoint"]["status"], "SKIPPED")
        self.assertEqual(manifest["comparison"]["status"], "PASSED")
        self.assertTrue(all(entry["status"] == "SUCCESS" for entry in manifest["files"]))
        self.assertEqual({entry["legacy"] for entry in manifest["files"]}, {"Ahold", "Delhaize"})
        self.assertTrue(all(Path(output).is_file() for entry in manifest["files"] for output in entry["outputs"]))
        self.assertEqual(sorted(path.name for path in (result / "100005" / "excel").iterdir()),
                         ["Ahold_result.xlsx", "Delhaize_result.xlsx"])

    def test_results_dir_never_reuses_a_timestamp(self):
        mode = self.make_mode({})
        moment = datetime(2026, 11, 25, 13, 8, 42)
        first = master.create_results_dir(mode, moment)
        second = master.create_results_dir(mode, moment)
        self.assertEqual((first.name, second.name), ("20261125_130842", "20261125_130842_2"))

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
            excel = master.vertex.convert_to_excel(source, output)
            return {"screenshot": None, "outputs": [source, excel]}
        manifest = {}
        master.process_uploads(files, results, manifest, True, master.vertex.DEFAULT_PORTAL_OPTIONS,
                               parallel=True, runner=runner)
        self.assertEqual([entry['status'] for entry in manifest['files']], ['SUCCESS', 'SUCCESS'])
        from openpyxl import load_workbook
        for path in files:
            workbook = load_workbook(results / path.stem / 'excel' / 'same-results.xlsx')
            self.assertEqual(workbook.active['A2'].value, path.stem)
            workbook.close()

    def test_parallel_legacies_share_code_folder_without_deleting_each_other(self):
        barrier = threading.Barrier(2)
        files = [self.root / "ATC_100005_Products_BCI_Ahold.csv", self.root / "ATC_100005_Products_BCI_Delhaize.csv"]
        results = self.root / "shared"
        results.mkdir()

        def runner(path, **options):
            output, label = options["output_dir"], options["output_label"]
            txt = master.vertex.run_output_dir(output, "txt") / master.vertex.labelled_name("results.txt", label)
            txt.write_text(f"legacy,value\n{label},1\n")
            barrier.wait(timeout=10)
            excel = master.vertex.convert_to_excel(txt, output)
            return {"screenshot": None, "outputs": [txt, excel]}

        manifest = {}
        master.process_uploads(files, results, manifest, True, master.vertex.DEFAULT_PORTAL_OPTIONS,
                               parallel=True, runner=runner)
        folder = results / "100005"
        self.assertEqual({entry["directory"] for entry in manifest["files"]}, {str(folder)})
        self.assertEqual(sorted(path.name for path in (folder / "excel").iterdir()),
                         ["Ahold_results.xlsx", "Delhaize_results.xlsx"])
        for entry in manifest["files"]:
            self.assertEqual(len(entry["outputs"]), 2)
            self.assertTrue(all(entry["legacy"] in Path(output).name for output in entry["outputs"]))

    def test_result_locations_group_legacies_by_code(self):
        files = [Path("ATC_100005_Other_Household_Products_BCI_Ahold.csv"),
                 Path("ATC_100005_Other_Household_Products_BCI_Delhaize.csv"), Path("custom.csv")]
        self.assertEqual(master.result_locations(files),
                         [("100005", "Ahold"), ("100005", "Delhaize"), ("custom", None)])
        clashing = [Path("ATC_100005_A_Ahold.csv"), Path("ATC_100005_B_Ahold.csv")]
        self.assertEqual(master.result_locations(clashing),
                         [("ATC_100005_A_Ahold", None), ("ATC_100005_B_Ahold", None)])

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

    def make_mode(self, references, store_list_sheet="Prism Store List", key="ecommerce", label="eCommerce"):
        return master.modes.Mode(key=key, label=label, vertex_url="https://example.com",
                                 store_list_sheet=store_list_sheet, master_dir=self.root / "master",
                                 artifact_dir=self.root / "artifacts" / key, references=references,
                                 config_path=self.root / "modes.json")

    def comparison_fixture(self, workbook_sheet="Prism Store List", mode_sheet="Prism Store List"):
        reference = self.root / "Reference_Ahold.xlsx"
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "ATC Matrix"
        sheet.append(["ATC #", "CT"])
        sheet.append([100005, 1])
        prism = workbook.create_sheet(workbook_sheet)
        prism.append(["Location Code", "Location Name", "Taxpayer Code", "Main Division"])
        prism.append(["PDZ", "Store #1", 2000, "CONNECTICUT"])
        rates = workbook.create_sheet("Ahold Tax Rates")
        rates.append(["Location", "State", "1"])
        rates.append([1, "CT", 0.06])
        workbook.save(reference)
        workbook.close()
        mode = self.make_mode({"Ahold": reference}, mode_sheet)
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
        return results, manifest, mode

    def test_comparison_reports_match_mismatch_and_missing_atc(self):
        results, manifest, mode = self.comparison_fixture()
        summary = master.compare_results(results, manifest, mode)
        self.assertEqual(summary, {"status": "REVIEW_REQUIRED", "matched": 1,
                                   "mismatched": 1, "not_validated": 1})
        report = Path(manifest["files"][0]["comparison"]["reports"][0])
        self.assertTrue(report.is_relative_to(results / "input_Ahold" / "comparison"))
        self.assertEqual(manifest["files"][0]["status"], "SUCCESS")

    def test_brick_and_mortar_mode_reads_bm_store_list(self):
        results, manifest, mode = self.comparison_fixture("B&M Store List", "B&M Store List")
        summary = master.compare_results(results, manifest, mode)
        self.assertEqual(summary["matched"], 1)
        self.assertEqual(summary["mismatched"], 1)

    def test_comparison_supports_store_codes_and_first_duplicate_column(self):
        results, manifest, mode = self.comparison_fixture("B&M Store List", "B&M Store List")
        reference = mode.references["Ahold"]
        workbook = load_workbook(reference)
        store_list = workbook["B&M Store List"]
        store_list["E1"] = "Location Code"
        store_list["E2"] = "99999"
        store_list.append(["01294", "Store #1294", 2000, "CONNECTICUT", "99999"])
        store_list.append(["aB12", "Store #1", 2000, "CONNECTICUT", "wrong"])
        workbook["Ahold Tax Rates"].append([1294, "CT", 0.06])
        workbook.save(reference)
        workbook.close()

        source = Path(manifest["files"][0]["outputs"][0])
        workbook = load_workbook(source)
        sheet = workbook.active
        sheet.append(["01294-100005", "0.06"])
        sheet.append(["aB12-100005", "0.06"])
        sheet.append(["99999-100005", "0.06"])
        sheet.append(["1294-100005", "0.06"])
        workbook.save(source)
        workbook.close()

        summary = master.compare_results(results, manifest, mode)
        self.assertEqual(summary, {"status": "REVIEW_REQUIRED", "matched": 3,
                                   "mismatched": 1, "not_validated": 3})

        report = Path(manifest["files"][0]["comparison"]["reports"][0])
        workbook = load_workbook(report, read_only=True, data_only=True)
        try:
            rows = iter(workbook["Sheet"].iter_rows(values_only=True))
            headers = next(rows)
            by_doc = {row[0]: dict(zip(headers, row)) for row in rows}
            self.assertEqual(by_doc["01294-100005"]["Prism Store Number"], "01294")
            self.assertEqual(by_doc["01294-100005"]["Store #"], 1294)
            self.assertIs(by_doc["01294-100005"]["Tax Rate Validation"], True)
            self.assertIs(by_doc["aB12-100005"]["Tax Rate Validation"], True)
            self.assertEqual(by_doc["99999-100005"]["Match Status"], master.validation.S_NO_PRISM)
            self.assertEqual(by_doc["1294-100005"]["Match Status"], master.validation.S_NO_PRISM)
        finally:
            workbook.close()

    def test_brick_and_mortar_mode_rejects_prism_workbook(self):
        results, manifest, mode = self.comparison_fixture("Prism Store List", "B&M Store List")
        with self.assertRaises(RuntimeError) as raised:
            master.compare_results(results, manifest, mode)
        self.assertIn("Looked for: 'B&M Store List'. Workbook tabs: 'ATC Matrix', 'Prism Store List'",
                      str(raised.exception))

    def test_comparison_error_preserves_vertex_output(self):
        results, manifest, _ = self.comparison_fixture()
        with self.assertRaisesRegex(RuntimeError, "Vertex outputs preserved"):
            master.compare_results(results, manifest, self.make_mode({}))
        self.assertTrue(Path(manifest["files"][0]["outputs"][0]).exists())
        self.assertEqual(manifest["comparison"]["status"], "ERROR")

    def test_comparison_error_names_missing_store_list_tab(self):
        results, manifest, mode = self.comparison_fixture("B&M Store List", "Prism Store List")
        with self.assertRaises(RuntimeError) as raised:
            master.compare_results(results, manifest, mode)
        message = str(raised.exception)
        self.assertIn("input_Ahold.csv: comparison reference 'Reference_Ahold.xlsx' (store list)", message)
        self.assertIn("Looked for: 'Prism Store List'", message)
        self.assertIn("'B&M Store List'", message)
        self.assertIn("Looked for: 'Prism Store List'", manifest["files"][0]["comparison"]["error"])

    def test_comparison_error_names_missing_column(self):
        results, manifest, mode = self.comparison_fixture()
        workbook = load_workbook(mode.references["Ahold"])
        workbook["Prism Store List"]["C1"] = "Taxpayer"
        workbook.save(mode.references["Ahold"])
        workbook.close()
        with self.assertRaisesRegex(RuntimeError, r"\(store list\): column 'Taxpayer Code' not found\. "
                                                  r"Columns present: Location Code, Location Name, Taxpayer"):
            master.compare_results(results, manifest, mode)

    def test_comparison_error_names_missing_reference_file(self):
        results, manifest, _ = self.comparison_fixture()
        mode = self.make_mode({"Ahold": self.root / "missing" / "Reference_Ahold.xlsx"})
        with self.assertRaisesRegex(RuntimeError, r"eCommerce Ahold comparison reference workbook not found: "
                                                  r".*Reference_Ahold\.xlsx.*modes\.ecommerce\.references\.Ahold"):
            master.compare_results(results, manifest, mode)

    def test_sequential_mode_processes_each_file_once(self):
        files = [self.root / f'file{number}.csv' for number in range(3)]
        results = self.root / 'sequential'
        results.mkdir()
        calls = []
        def runner(path, **options):
            calls.append(path.name)
            outputs = []
            for name, suffix in (('txt', '.txt'), ('excel', '.xlsx')):
                folder = options['output_dir'] / name
                folder.mkdir(parents=True)
                output = folder / f'result{suffix}'
                output.write_text(path.name)
                outputs.append(output)
            return {'screenshot': None, 'outputs': outputs}
        master.process_uploads(files, results, {}, True, master.vertex.DEFAULT_PORTAL_OPTIONS, runner=runner)
        self.assertEqual(calls, [path.name for path in files])


if __name__ == "__main__":
    unittest.main()