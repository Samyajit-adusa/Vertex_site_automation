import argparse
import csv
import json
import re
import sys
import threading
from concurrent.futures import FIRST_COMPLETED, ThreadPoolExecutor, wait
from datetime import date, datetime
from pathlib import Path
from uuid import uuid4

from openpyxl import load_workbook

from . import vertex
from . import comparison as validation
from . import modes
from .credentials import clear_credentials, resolve_credentials, save_credentials, saved_password, saved_username
from .sharepoint import FOLDER_URL, upload_run_files
from .bci.config import DEFAULT_CONFIG, load_settings
from .bci.service import BCIService, GenerationRequest

GENERATOR_CONFIG = DEFAULT_CONFIG


def parse_product_codes(values):
    if isinstance(values, str):
        values = [values]
    return [code for value in values for code in value.replace(",", " ").split()]


def resolve_date_choice(mode, custom_date=None, today=None):
    today = today or date.today()
    if mode == "Today":
        return today.isoformat()
    if mode == "Month start":
        return today.replace(day=1).isoformat()
    if mode != "Custom":
        raise ValueError(f"Unknown date mode: {mode}")
    if not custom_date or len(custom_date) != 10:
        raise ValueError("Enter a custom date in YYYY-MM-DD format.")
    chosen = date.fromisoformat(custom_date)
    if chosen.isoformat() != custom_date or chosen > today:
        raise ValueError("Custom date must use YYYY-MM-DD and cannot be in the future.")
    return chosen.isoformat()


def compare_results(results_dir, manifest, mode=None):
    mode = vertex.resolve_mode(mode)
    references = mode.references
    generation = json.loads(Path(manifest["generation_manifest"]).read_text(encoding="utf-8"))
    legacies = {Path(template["file_name"]).stem: template["legacy"]
                for result in generation["results"] for template in result["templates"] if template["status"] == "SUCCESS"}
    loaded = {}
    errors = []
    totals = {"matched": 0, "mismatched": 0, "not_validated": 0}
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    for entry in manifest["files"]:
        if entry["status"] != "SUCCESS":
            continue
        reports = []
        counts = {"matched": 0, "mismatched": 0, "not_validated": 0}
        try:
            legacy = legacies.get(Path(entry["input"]).stem)
            if legacy is None:
                raise RuntimeError(f"Could not tell whether '{Path(entry['input']).name}' is Ahold or Delhaize: "
                                   "it has no successful template in the generation manifest.")
            if legacy not in references:
                raise RuntimeError(f"No {mode.label} comparison reference configured for '{legacy}'. Add "
                                   f"'modes.{mode.key}.references.{legacy}' in {mode.config_path}. "
                                   "Separate legacy outputs are required.")
            reference_path = Path(references[legacy])
            if not reference_path.is_file():
                raise RuntimeError(f"{mode.label} {legacy} comparison reference workbook not found: {reference_path}. "
                                   f"Place the approved workbook there or update "
                                   f"'modes.{mode.key}.references.{legacy}' in {mode.config_path}.")
            if legacy not in loaded:
                loaded[legacy] = validation.Reference(reference_path, mode.store_list_sheet)
            reference = loaded[legacy]
            inputs = [Path(path) for path in entry["outputs"] if Path(path).suffix.lower() == ".xlsx"]
            if not inputs:
                raise RuntimeError("No Excel result found to compare.")
            for source in inputs:
                report = validation.process_result_file(source, reference, timestamp,
                                                        Path(entry["directory"]) / "comparison")
                workbook = load_workbook(report, read_only=True, data_only=True)
                try:
                    sheet_name, header_index = validation.find_result_sheet(report)
                    rows = workbook[sheet_name].iter_rows(min_row=header_index + 1, values_only=True)
                    header = next(rows)
                    validation_index = header.index(validation.OUT_VALID)
                    doc_index = header.index(validation.DOC_COL)
                    for row in rows:
                        if validation.is_blank(row[doc_index]):
                            continue
                        value = row[validation_index]
                        key = "matched" if value is True else "mismatched" if value is False else "not_validated"
                        counts[key] += 1
                finally:
                    workbook.close()
                reports.append(str(report))
            if not sum(counts.values()):
                raise RuntimeError("Comparison produced no evaluated rows.")
            status = "PASSED" if not counts["mismatched"] and not counts["not_validated"] else "REVIEW_REQUIRED"
            entry["comparison"] = {"status": status, "reference": str(reference_path), "reports": reports, **counts}
            for key in totals:
                totals[key] += counts[key]
            vertex.logger.info("Comparison %s: %s; matched=%s mismatched=%s not validated=%s",
                               Path(entry["input"]).name, status, counts["matched"], counts["mismatched"], counts["not_validated"])
        except Exception as error:
            entry["comparison"] = {"status": "ERROR", "error": str(error), "reports": reports}
            errors.append(f"{Path(entry['input']).name}: {error}")
            vertex.logger.error("Comparison failed for %s: %s", entry["input"], error)
    overall = "ERROR" if errors else "REVIEW_REQUIRED" if totals["mismatched"] or totals["not_validated"] else "PASSED"
    manifest["comparison"] = {"status": overall, **totals}
    (results_dir / "manifest.json").write_text(json.dumps(manifest, indent=2), encoding="utf-8")
    if errors:
        details = "\n".join(f"- {error}" for error in errors)
        raise RuntimeError(f"Vertex outputs preserved, but comparison failed:\n{details}\n"
                           f"See {results_dir / 'manifest.json'}")
    return manifest["comparison"]


def workbook_to_csv(source, destination, settings):
    workbook = load_workbook(source, read_only=True, data_only=True)
    try:
        sheet = workbook[settings.section("template")["sheet_name"]]
        rows = sheet.iter_rows(values_only=True)
        header = next(rows, None)
        if list(header or []) != settings.section("template")["columns"]:
            raise RuntimeError(f"Unexpected BCI columns in {source}")
        destination.parent.mkdir(parents=True, exist_ok=True)
        with destination.open("w", newline="", encoding="utf-8") as handle:
            writer = csv.writer(handle)
            writer.writerow(header)
            row_count = 0
            for row in rows:
                values = []
                for value in row:
                    if isinstance(value, (datetime, date)):
                        value = value.strftime("%Y-%m-%d")
                    elif isinstance(value, float) and value.is_integer():
                        value = int(value)
                    values.append("" if value is None else value)
                writer.writerow(values)
                row_count += 1
        if not row_count:
            raise RuntimeError(f"Empty BCI workbook: {source}")
    finally:
        workbook.close()
    return destination


def generator_settings(config_path=GENERATOR_CONFIG, mode=None):
    """Generator settings with the mode's master and output folders, when a mode is given."""
    settings = load_settings(config_path or GENERATOR_CONFIG)
    if mode is None:
        return settings
    return settings.override(master_dir=str(mode.master_dir), output_dir=str(mode.generator_output_dir),
                             log_dir=str(mode.generator_log_dir))


def generate_upload_files(codes, document_date, config_path, run_dir, mode=None):
    settings = generator_settings(config_path, mode)
    response = BCIService(settings).generate(GenerationRequest(
        product_class_codes=codes,
        document_date=document_date,
        use_current_date=document_date is None,
    ))
    run_dir.mkdir(parents=True, exist_ok=True)
    (run_dir / "generation.json").write_text(json.dumps(response, indent=2), encoding="utf-8")
    for warning in response["warnings"]:
        vertex.logger.warning("Generator: %s", warning)
    if response["status"] != "SUCCESS":
        raise RuntimeError(f"Generation {response['status']}; no uploads started. See {run_dir / 'generation.json'}")
    files = []
    for result in response["results"]:
        for warning in result["warnings"]:
            vertex.logger.warning("Generator %s: %s", result["product_class_code"], warning)
        for template in result["templates"]:
            source = (settings.output_dir / template["file_path"]).resolve()
            if not source.is_relative_to(settings.output_dir.resolve()) or not source.is_file():
                raise RuntimeError(f"Invalid generated file path: {source}")
            csv_path = run_dir / "csv" / source.with_suffix(".csv").name
            if csv_path in files:
                raise RuntimeError(f"Duplicate generated CSV filename: {csv_path.name}")
            workbook_to_csv(source, csv_path, settings)
            vertex.logger.info("Prepared %s (%s rows).", csv_path, template["row_count"])
            files.append(csv_path)
    if not files:
        raise RuntimeError("Generator returned no upload files.")
    return files


def result_locations(files):
    """Product-code folder and legacy label for each file, e.g. ('100005', 'Delhaize').
    Ahold and Delhaize share the code folder; their files keep the legacy in the name.
    Falls back to one folder per file when names have another shape or would collide."""
    locations = []
    for path in files:
        match = re.match(r"^ATC_(\d+)_.*_([A-Za-z]+)$", path.stem)
        locations.append((match.group(1), match.group(2)) if match else (path.stem, None))
    return locations if len(set(locations)) == len(locations) else [(path.stem, None) for path in files]


def create_results_dir(mode, now=None):
    """New timestamped run folder under the mode's downloads folder; earlier runs are never replaced."""
    stamp = (now or datetime.now()).strftime("%Y%m%d_%H%M%S")
    for attempt in range(1, 100):
        path = mode.downloads_dir / (stamp if attempt == 1 else f"{stamp}_{attempt}")
        try:
            path.mkdir(parents=True)
            return path
        except FileExistsError:
            continue
    raise RuntimeError(f"Could not create a unique results folder for {stamp} in {mode.downloads_dir}")


def process_uploads(files, results_dir, manifest, headless, portal_options, parallel=False, runner=None,
                    credentials=None, vertex_url=None, partition=None):
    runner = runner or vertex.run_workflow
    manifest_path = results_dir / "manifest.json"
    locations = result_locations(files)
    folders = [results_dir / folder for folder, _ in locations]
    entries = [{"input": str(path), "status": "PENDING", "directory": str(folder),
                **({"legacy": label} if label else {})}
               for path, folder, (_, label) in zip(files, folders, locations)]
    manifest["files"] = entries
    failures = []

    def save_manifest():
        temporary = manifest_path.with_suffix(".tmp")
        temporary.write_text(json.dumps(manifest, indent=2), encoding="utf-8")
        temporary.replace(manifest_path)

    def worker(index):
        csv_path = files[index]
        threading.current_thread().name = f"BCI-{csv_path.stem}"
        destination = folders[index]
        vertex.logger.info("Processing file %s/%s: %s", index + 1, len(files), csv_path.name)
        proof = runner(csv_path, headless=headless, pause_before_close=False,
                       portal_options=dict(portal_options), output_dir=destination, credentials=credentials,
                       vertex_url=vertex_url, partition=partition, output_label=locations[index][1])
        if not isinstance(proof, dict):
            raise RuntimeError(f"Vertex runner returned no output list for {csv_path.name}")
        outputs = [Path(path) for path in proof.get("outputs", [])]
        for suffix, name in ((".txt", "text"), (".xlsx", "Excel")):
            matches = [path for path in outputs if path.suffix.lower() == suffix]
            if not matches or not all(path.is_file() and path.is_relative_to(destination) for path in matches):
                raise RuntimeError(f"Missing {name} results for {csv_path.name}")
        screenshot = proof.get("screenshot")
        return [str(path) for path in outputs], str(screenshot) if screenshot else None

    pending = iter(range(len(files)))
    active = {}
    save_manifest()
    with ThreadPoolExecutor(max_workers=2 if parallel else 1) as executor:
        def schedule():
            index = next(pending, None)
            if index is not None:
                entries[index]["status"] = "RUNNING"
                active[executor.submit(worker, index)] = index
        for _ in range(2 if parallel else 1):
            schedule()
        save_manifest()
        while active:
            completed, _ = wait(active, return_when=FIRST_COMPLETED)
            for future in completed:
                index = active.pop(future)
                try:
                    outputs, proof = future.result()
                    entries[index].update(status="SUCCESS", outputs=outputs, screenshot=proof)
                except Exception as error:
                    entries[index].update(status="FAILED", error=str(error))
                    failures.append(files[index].name)
            if not failures:
                for _ in completed:
                    schedule()
            save_manifest()
    for entry in entries:
        if entry["status"] == "PENDING":
            entry["status"] = "SKIPPED"
    save_manifest()
    if failures:
        raise RuntimeError(f"Failed files: {', '.join(failures)}. Active workers finished; no retries. See {manifest_path}")


def sharepoint_input_files(generation_manifest, config_path=GENERATOR_CONFIG, mode=None):
    settings = generator_settings(config_path, mode)
    generation = json.loads(Path(generation_manifest).read_text(encoding="utf-8"))
    inputs = []
    for result in generation["results"]:
        for template in result["templates"]:
            if template["status"] != "SUCCESS":
                continue
            source = (settings.output_dir / template["file_path"]).resolve()
            inputs.append({
                "path": source,
                "product_class_code": result["product_class_code"],
                "legacy": template["legacy"],
            })
    return inputs


def sharepoint_upload_groups(manifest, config_path=GENERATOR_CONFIG, mode=None):
    inputs = sharepoint_input_files(manifest["generation_manifest"], config_path, mode)
    workbooks = {Path(item["path"]).stem: item for item in inputs}

    groups = {"input": [], "output": [], "results": []}
    for entry in manifest["files"]:
        identity = workbooks.get(Path(entry["input"]).stem)
        if not identity:
            raise RuntimeError(f"No generated workbook matches input {Path(entry['input']).name}")
        groups["input"].append(identity)
        for output in entry.get("outputs", []):
            path = Path(output)
            if path.suffix.lower() == ".xlsx":
                groups["output"].append({**identity, "path": path})
        for report in entry.get("comparison", {}).get("reports", []):
            groups["results"].append({**identity, "path": Path(report)})
    return groups


def run_master(codes, document_date=None, config_path=None, generate_only=False, headless=vertex.HEADLESS, portal_options=None, parallel=False, compare=True, sharepoint=True, credentials=None, vertex_url=None, partition=None, mode=None):
    vertex.setup_logging()
    mode = vertex.resolve_mode(mode)
    config_path = config_path or GENERATOR_CONFIG
    vertex.logger.info("Mode: %s (masters: %s; results: %s)", mode.label, mode.master_dir, mode.downloads_dir)
    portal_options = vertex.validate_portal_options(portal_options) if portal_options is not None else vertex.load_portal_options()
    started = datetime.now()
    sharepoint_timestamp = started.strftime("%Y_%m_%d_%H_%M_%S")
    run_dir = mode.generated_dir / f"run_{started:%Y%m%d_%H%M%S}_{uuid4().hex[:8]}"
    files = generate_upload_files(codes, document_date, config_path, run_dir, mode)
    vertex.logger.info("Prepared %s CSV files. Generation manifest: %s", len(files), run_dir / "generation.json")
    vertex.logger.info("Upload plan (each file processed once): %s", ", ".join(path.name for path in files))
    if generate_only:
        return run_dir
    credentials = resolve_credentials(credentials)
    if not credentials[0] or not credentials[1]:
        raise RuntimeError(vertex.LOGIN_REQUIRED)
    vertex_url = vertex.validate_vertex_url(vertex_url) if vertex_url else vertex.load_vertex_url(mode)
    partition = vertex.validate_partition(partition) if partition else vertex.load_partition(mode)
    results_dir = create_results_dir(mode, started)
    vertex.logger.info("Results folder for this run: %s", results_dir)
    manifest = {"generation_manifest": str(run_dir / "generation.json"), "mode": mode.key, "mode_label": mode.label,
                "vertex_url": vertex_url, "partition": partition, "portal_options": portal_options, "parallel": parallel}
    if not sharepoint:
        manifest["sharepoint"] = {"status": "SKIPPED", "files": []}
        vertex.logger.info("SharePoint disabled; inputs, outputs, and comparison results will remain local.")
    if sharepoint:
        manifest["sharepoint"] = {"status": "RUNNING", "files": [], "timestamp": sharepoint_timestamp}
        try:
            upload_run_files({"input": sharepoint_input_files(manifest["generation_manifest"], config_path, mode)},
                             sharepoint_timestamp, manifest)
            (results_dir / "manifest.json").write_text(json.dumps(manifest, indent=2), encoding="utf-8")
        except Exception as error:
            manifest["sharepoint"]["status"] = "FAILED"
            detail = str(error) if isinstance(error, RuntimeError) else "Network or authentication service error."
            manifest["sharepoint"]["error"] = detail
            (results_dir / "manifest.json").write_text(json.dumps(manifest, indent=2), encoding="utf-8")
            raise RuntimeError(f"SharePoint input upload failed: {detail} Local files preserved. See {results_dir / 'manifest.json'}") from None
    process_uploads(files, results_dir, manifest, headless, portal_options, parallel, credentials=credentials,
                    vertex_url=vertex_url, partition=partition)
    if compare:
        compare_results(results_dir, manifest, mode)
    else:
        manifest["comparison"] = {"status": "SKIPPED"}
        (results_dir / "manifest.json").write_text(json.dumps(manifest, indent=2), encoding="utf-8")
    if sharepoint:
        manifest["sharepoint"]["status"] = "RUNNING"
        manifest["sharepoint"].pop("error", None)
        try:
            groups = sharepoint_upload_groups(manifest, config_path, mode)
            groups["input"] = []
            upload_run_files(groups, sharepoint_timestamp, manifest)
            vertex.logger.info("Uploaded %s input, output, and result files to SharePoint.",
                               len(manifest["sharepoint"]["files"]))
        except Exception as error:
            manifest["sharepoint"]["status"] = "FAILED"
            detail = str(error) if isinstance(error, RuntimeError) else "Network or authentication service error."
            manifest["sharepoint"]["error"] = detail
            raise RuntimeError(f"SharePoint upload failed: {detail} Local files preserved. See {results_dir / 'manifest.json'}") from None
        finally:
            (results_dir / "manifest.json").write_text(json.dumps(manifest, indent=2), encoding="utf-8")
    vertex.logger.info("Master workflow complete. Results: %s", results_dir)
    return results_dir


def launch_gui(args):
    import logging
    import os
    import queue
    import threading
    import time
    import webbrowser
    from tkinter import messagebox

    import customtkinter as ctk
    from PIL import Image

    class QueueLogHandler(logging.Handler):
        def emit(self, record):
            events.put(("log", self.format(record)))

    class MasterApp(ctk.CTk):
        def __init__(self):
            super().__init__()
            self.title("BCI Master Workflow")
            self.geometry("1000x720")
            self.minsize(760, 560)
            if os.name == "nt":
                self.state("zoomed")
            self.running = False
            self.result_path = None
            self.codes = ctk.StringVar(value=", ".join(parse_product_codes(args.codes)))
            self.date_mode = ctk.StringVar(value="Custom" if args.date else "Month start" if getattr(args, "month_start", False) else "Today")
            self.document_date = ctk.StringVar(value=args.date or date.today().isoformat())
            self.config = ctk.StringVar(value=str(args.config))
            self.headless = ctk.BooleanVar(value=args.headless)
            self.generate_only = ctk.BooleanVar(value=args.generate_only)
            self.parallel = ctk.BooleanVar(value=getattr(args, "parallel", False))
            self.compare = ctk.BooleanVar(value=not getattr(args, "skip_comparison", False))
            self.sharepoint = ctk.BooleanVar(value=False)
            self.popups = ctk.BooleanVar(value=True)
            self.status = ctk.StringVar(value="Idle")
            saved_options = vertex.load_portal_options()
            self.portal_variables = {key: ctk.StringVar(value=value) for key, value in saved_options.items()}
            _, self.modes = modes.load_modes()
            initial_mode = vertex.resolve_mode(getattr(args, "mode", None))
            self.mode_key = initial_mode.key
            self.mode_choice = ctk.StringVar(value=initial_mode.label)
            self.mode_details = ctk.StringVar()
            self.grid_columnconfigure(1, weight=1)
            self.grid_rowconfigure(7, weight=1)
            ctk.CTkLabel(self, text="Mode").grid(row=0, column=0, padx=12, pady=8, sticky="w")
            mode_controls = ctk.CTkFrame(self, fg_color="transparent")
            mode_controls.grid(row=0, column=1, padx=12, pady=8, sticky="ew")
            self.mode_button = ctk.CTkSegmentedButton(mode_controls, values=[mode.label for mode in self.modes.values()],
                                                      variable=self.mode_choice, command=self.change_mode)
            self.mode_button.pack(side="left")
            ctk.CTkLabel(mode_controls, textvariable=self.mode_details, anchor="w", justify="left").pack(
                side="left", padx=12, fill="x", expand=True)
            for row, (label, variable) in enumerate((("Product codes (comma-separated)", self.codes),
                                                     ("Document date (YYYY-MM-DD)", self.document_date),
                                                     ("Generator config", self.config)), start=1):
                ctk.CTkLabel(self, text=label).grid(row=row, column=0, padx=12, pady=8, sticky="w")
                if row == 2:
                    date_controls = ctk.CTkFrame(self, fg_color="transparent")
                    date_controls.grid(row=row, column=1, padx=12, pady=8, sticky="ew")
                    date_controls.grid_columnconfigure(1, weight=1)
                    ctk.CTkSegmentedButton(date_controls, values=["Today", "Month start", "Custom"],
                                           variable=self.date_mode, command=self.update_date_mode).grid(row=0, column=0, padx=(0, 8))
                    self.date_entry = ctk.CTkEntry(date_controls, textvariable=variable)
                    self.date_entry.grid(row=0, column=1, sticky="ew")
                    self.update_date_mode()
                else:
                    ctk.CTkEntry(self, textvariable=variable).grid(row=row, column=1, padx=12, pady=8, sticky="ew")
            switches = ctk.CTkFrame(self, fg_color="transparent")
            switches.grid(row=4, column=0, columnspan=2, padx=12, pady=8, sticky="ew")
            for label, variable in (("Generate only", self.generate_only),
                                    ("Headless", self.headless), ("Pop-ups", self.popups), ("Parallel (2)", self.parallel)):
                ctk.CTkSwitch(switches, text=label, variable=variable).pack(side="left", padx=8)
            ctk.CTkSwitch(switches, text="Use SharePoint", variable=self.sharepoint).pack(side="left", padx=8)
            actions = ctk.CTkFrame(self, fg_color="transparent")
            actions.grid(row=5, column=0, columnspan=2, padx=12, pady=8, sticky="ew")
            self.run_button = ctk.CTkButton(actions, text="Run workflow", command=self.start)
            self.run_button.pack(side="left", padx=4)
            ctk.CTkButton(actions, text="Clear logs", command=self.clear_logs).pack(side="left", padx=4)
            self.results_button = ctk.CTkButton(actions, text="Open results", state="disabled",
                                               command=lambda: os.startfile(self.result_path))
            self.results_button.pack(side="left", padx=4)
            self.sharepoint_button = ctk.CTkButton(actions, text="Open SharePoint folder",
                                                  command=lambda: webbrowser.open(FOLDER_URL))
            self.sharepoint_button.pack(side="left", padx=4)
            ctk.CTkLabel(actions, textvariable=self.status).pack(side="right", padx=8)
            self.progress = ctk.CTkProgressBar(self, mode="indeterminate")
            self.progress.grid(row=6, column=0, columnspan=2, padx=16, pady=4, sticky="ew")
            self.progress.set(0)
            self.tabs = ctk.CTkTabview(self)
            self.tabs.grid(row=7, column=0, columnspan=2, padx=12, pady=8, sticky="nsew")
            logs = self.tabs.add("Logs")
            portal = self.tabs.add("Portal Options")
            portal.grid_columnconfigure(1, weight=1)
            group_names = {"posting": "Posting calculation results", "processing": "Processing level",
                           "existing_documents": "Existing document treatment"}
            self.portal_controls = []
            for row, (key, choices) in enumerate(vertex.PORTAL_OPTIONS.items()):
                ctk.CTkLabel(portal, text=group_names[key]).grid(row=row, column=0, padx=12, pady=18, sticky="w")
                control = ctk.CTkOptionMenu(portal, variable=self.portal_variables[key], values=list(choices))
                control.grid(row=row, column=1, padx=12, pady=18, sticky="ew")
                self.portal_controls.append(control)
            self.save_options_button = ctk.CTkButton(portal, text="Save portal options", command=self.save_options)
            self.save_options_button.grid(row=3, column=0, columnspan=2, padx=12, pady=12, sticky="w")
            ctk.CTkSwitch(portal, text="Compare downloaded tax rates", variable=self.compare).grid(
                row=4, column=0, columnspan=2, padx=12, pady=12, sticky="w")
            login_tab = self.tabs.add("Vertex Login")
            login_tab.grid_columnconfigure(1, weight=1)
            self.vertex_username = ctk.StringVar(value=saved_username())
            self.remember_login = ctk.BooleanVar(value=bool(saved_username()))
            self.login_status = ctk.StringVar()
            try:
                site = vertex.load_vertex_settings(initial_mode)
            except RuntimeError:
                site = {"url": initial_mode.vertex_url, "partition": vertex.DEFAULT_PARTITION}
            self.vertex_url = ctk.StringVar(value=site["url"])
            self.partition = ctk.StringVar(value=getattr(args, "partition", None) or site["partition"])
            ctk.CTkLabel(login_tab, text="Vertex site URL").grid(row=0, column=0, padx=12, pady=12, sticky="w")
            url_controls = ctk.CTkFrame(login_tab, fg_color="transparent")
            url_controls.grid(row=0, column=1, padx=12, pady=12, sticky="ew")
            url_controls.grid_columnconfigure(0, weight=1)
            url_entry = ctk.CTkEntry(url_controls, textvariable=self.vertex_url)
            url_entry.grid(row=0, column=0, sticky="ew")
            save_url = ctk.CTkButton(url_controls, text="Save site", width=90, command=self.save_url)
            save_url.grid(row=0, column=1, padx=(8, 0))
            ctk.CTkLabel(login_tab, text="Vertex partition").grid(row=1, column=0, padx=12, pady=12, sticky="w")
            partition_menu = ctk.CTkComboBox(login_tab, variable=self.partition,
                                             values=list(vertex.PARTITION_CHOICES))
            partition_menu.grid(row=1, column=1, padx=12, pady=12, sticky="w")
            ctk.CTkLabel(login_tab, text="Vertex username").grid(row=2, column=0, padx=12, pady=12, sticky="w")
            username_entry = ctk.CTkEntry(login_tab, textvariable=self.vertex_username)
            username_entry.grid(row=2, column=1, padx=12, pady=12, sticky="ew")
            ctk.CTkLabel(login_tab, text="Vertex password").grid(row=3, column=0, padx=12, pady=12, sticky="w")
            self.password_entry = ctk.CTkEntry(login_tab, show="\u2022",
                                               placeholder_text="Leave blank to use the saved password")
            self.password_entry.grid(row=3, column=1, padx=12, pady=12, sticky="ew")
            remember_switch = ctk.CTkSwitch(login_tab, text="Remember in Windows Credential Manager",
                                            variable=self.remember_login)
            remember_switch.grid(row=4, column=0, columnspan=2, padx=12, pady=12, sticky="w")
            login_actions = ctk.CTkFrame(login_tab, fg_color="transparent")
            login_actions.grid(row=5, column=0, columnspan=2, padx=12, pady=12, sticky="w")
            save_login = ctk.CTkButton(login_actions, text="Save credentials", command=self.save_login)
            save_login.pack(side="left", padx=(0, 8))
            forget_login = ctk.CTkButton(login_actions, text="Forget saved credentials", fg_color="gray40",
                                         command=self.forget_login)
            forget_login.pack(side="left")
            ctk.CTkLabel(login_tab, textvariable=self.login_status).grid(
                row=6, column=0, columnspan=2, padx=12, pady=12, sticky="w")
            self.credential_controls = [self.mode_button, url_entry, save_url, partition_menu, username_entry,
                                        self.password_entry, remember_switch, save_login, forget_login]
            self.refresh_login_status()
            self.update_mode_details()
            screenshot = self.tabs.add("Screenshot")
            self.logs = ctk.CTkTextbox(logs, state="disabled", wrap="word", font=("Consolas", 12))
            self.logs.pack(fill="both", expand=True)
            self.preview = ctk.CTkLabel(screenshot, text="")
            self.preview.pack(fill="both", expand=True)
            self.shot_path = None
            self.image = None
            self.image_button = ctk.CTkButton(screenshot, text="Open image", state="disabled",
                                            command=lambda: os.startfile(self.shot_path))
            self.image_button.pack(pady=8)
            self.protocol("WM_DELETE_WINDOW", self.close)
            self.after(100, self.poll)

        def log(self, text):
            self.logs.configure(state="normal")
            self.logs.insert("end", text + "\n")
            self.logs.see("end")
            self.logs.configure(state="disabled")

        def clear_logs(self):
            self.logs.configure(state="normal")
            self.logs.delete("1.0", "end")
            self.logs.configure(state="disabled")

        def update_date_mode(self, selected=None):
            mode = self.date_mode.get()
            self.date_entry.configure(state="normal" if mode == "Custom" else "disabled")
            if mode != "Custom":
                self.document_date.set(resolve_date_choice(mode))

        def current_mode(self):
            return self.modes[self.mode_key]

        def update_mode_details(self):
            mode = self.current_mode()
            references = sorted({str(path.parent) for path in mode.references.values()})
            self.mode_details.set(f"Store list tab: {mode.store_list_sheet}  |  Masters: {mode.master_dir}  |  "
                                  f"References: {', '.join(references)}  |  Outputs: {mode.artifact_dir}")

        def change_mode(self, label=None):
            if self.running:
                return
            mode = next(mode for mode in self.modes.values() if mode.label == self.mode_choice.get())
            self.mode_key = mode.key
            try:
                site = vertex.load_vertex_settings(mode)
            except RuntimeError as error:
                self.log(f"WARNING: {error}")
                site = {"url": mode.vertex_url, "partition": vertex.DEFAULT_PARTITION}
            self.vertex_url.set(site["url"])
            self.partition.set(site["partition"])
            self.update_mode_details()
            try:
                vertex.save_selected_mode(mode)
            except (OSError, RuntimeError) as error:
                self.log(f"WARNING: Could not remember the selected mode: {error}")
            self.log(f"Mode: {mode.label} (Vertex site {site['url']}, partition {site['partition']}, "
                     f"store list tab '{mode.store_list_sheet}')")

        def start(self):
            if self.running:
                self.log("A workflow is already running; additional start ignored.")
                return
            codes = parse_product_codes(self.codes.get())
            if not codes:
                self.log("ERROR: Enter at least one product class code.")
                if self.popups.get():
                    messagebox.showerror("Invalid input", "Enter product class codes.", parent=self)
                return
            try:
                selected_date = resolve_date_choice(self.date_mode.get(), self.document_date.get())
            except ValueError as error:
                self.log(f"ERROR: {error}")
                if self.popups.get():
                    messagebox.showerror("Invalid date", str(error), parent=self)
                return
            options = (codes, selected_date,
                       Path(self.config.get()), self.generate_only.get(), self.headless.get(),
                       {key: variable.get() for key, variable in self.portal_variables.items()}, self.parallel.get(), self.compare.get(), self.sharepoint.get())
            run_mode = self.current_mode()
            if not options[3]:
                try:
                    vertex_url = vertex.validate_vertex_url(self.vertex_url.get())
                    partition = vertex.validate_partition(self.partition.get())
                except ValueError as error:
                    self.log(f"ERROR: {error}")
                    self.tabs.set("Vertex Login")
                    if self.popups.get():
                        messagebox.showerror("Invalid Vertex site", str(error), parent=self)
                    return
                credentials = self.collect_credentials()
                if credentials is None:
                    return
                options += (credentials, vertex_url, partition)
                try:
                    settings = load_settings(options[2])
                    legacies = settings.raw["legacies"]
                    combined = settings.section("output").get("combine_legacies", True)
                    count = len(set(codes)) * (1 if combined else len(legacies))
                    layout = "combined legacy file" if combined else "separate files for " + ", ".join(legacies)
                    execution = "with up to two concurrent workers" if options[6] else "in sequence"
                    plan = f"Mode: {run_mode.label}\n\n{count} files will be processed once, {execution} ({layout})."
                    plan += f"\n\nVertex site: {vertex_url}\nVertex partition: {partition}\nVertex account: {credentials[0]}"
                    plan += (f"\n\nMasters: {run_mode.master_dir}\nResults: new timestamped folder in "
                             f"{run_mode.downloads_dir} (earlier runs are kept)")
                    plan += "\n\nPortal options:\n" + "\n".join(options[5].values())
                    plan += "\n\nSharePoint: " + ("Enabled" if options[8] else "Skipped (local files only)")
                    self.log(plan)
                    if not messagebox.askokcancel("Confirm workflow", plan + "\n\nStart generation and Vertex processing?", parent=self):
                        return
                except Exception as error:
                    self.log(f"ERROR: Could not load generator configuration: {error}")
                    return
                self.persist_login(*credentials)
                try:
                    vertex.save_vertex_settings(vertex_url, partition, run_mode)
                except (OSError, RuntimeError) as error:
                    self.log(f"WARNING: Could not save the Vertex site settings: {error}")
            try:
                vertex.save_portal_options(options[5])
            except (OSError, RuntimeError) as error:
                self.log(f"ERROR: Cannot save portal options: {error}")
                return
            self.running = True
            for control in self.portal_controls + [self.save_options_button] + self.credential_controls:
                control.configure(state="disabled")
            self.run_button.configure(state="disabled")
            self.results_button.configure(state="disabled")
            self.status.set("Running")
            self.progress.start()
            threading.Thread(target=self.worker, args=(options, run_mode), daemon=True).start()

        def worker(self, options, run_mode):
            started = time.time()
            try:
                result = run_master(*options, mode=run_mode)
                shots = list(result.rglob("*.png")) if not options[3] else []
                shot = max(shots, key=lambda path: path.stat().st_mtime) if shots else None
                message = "Generation complete" if options[3] else "All batches completed and outputs converted"
                if not options[3]:
                    comparison = json.loads((result / "manifest.json").read_text(encoding="utf-8")).get("comparison", {})
                    message += f"; comparison: {comparison.get('status', 'SKIPPED')}"
                    if comparison.get("status") == "REVIEW_REQUIRED":
                        message += f" ({comparison['mismatched']} mismatches, {comparison['not_validated']} unvalidated)"
                    if options[8]:
                        message += "; files uploaded to SharePoint"
                    else:
                        message += "; SharePoint skipped (local files only)"
                events.put(("done", True, f"{message}: {result}", result, shot))
            except Exception as error:
                vertex.logger.exception("Master workflow failed")
                downloads = run_mode.downloads_dir
                folders = [path for path in downloads.iterdir()
                           if path.is_dir() and path.stat().st_mtime >= started] if downloads.is_dir() else []
                candidates = [path for folder in folders for path in folder.rglob("*error.png")
                              if path.stat().st_mtime >= started]
                shot = max(candidates, key=lambda path: path.stat().st_mtime) if candidates else None
                events.put(("done", False, str(error), None, shot))

        def poll(self):
            while True:
                try:
                    event = events.get_nowait()
                except queue.Empty:
                    break
                if event[0] == "log":
                    self.log(event[1])
                    continue
                _, success, message, result, shot = event
                self.running = False
                for control in self.portal_controls + [self.save_options_button] + self.credential_controls:
                    control.configure(state="normal")
                self.run_button.configure(state="normal")
                self.progress.stop()
                self.progress.set(1 if success else 0)
                self.status.set("Success" if success else "Failed")
                self.result_path = result
                self.results_button.configure(state="normal" if result else "disabled")
                self.log(("SUCCESS: " if success else "FAILED: ") + message)
                if shot:
                    with Image.open(shot) as image:
                        size = (min(850, image.width), min(400, image.height))
                        image.thumbnail(size)
                        self.image = ctk.CTkImage(light_image=image.copy(), dark_image=image.copy(), size=image.size)
                    self.preview.configure(image=self.image, text="")
                    self.shot_path = shot
                    self.image_button.configure(state="normal")
                    self.tabs.set("Screenshot")
                if self.popups.get():
                    notify = messagebox.showinfo if success else messagebox.showerror
                    notify("Workflow complete" if success else "Workflow failed", message, parent=self)
            self.after(100, self.poll)

        def refresh_login_status(self):
            username = saved_username()
            self.login_status.set(f"Saved login: {username}" if username and saved_password(username)
                                  else "No saved login; enter a username and password.")

        def save_url(self):
            try:
                settings = vertex.save_vertex_settings(self.vertex_url.get(), self.partition.get(), self.current_mode())
                self.vertex_url.set(settings["url"])
                self.partition.set(settings["partition"])
                self.log(f"{self.current_mode().label} Vertex site saved: {settings['url']} "
                         f"(partition: {settings['partition']})")
            except (ValueError, OSError, RuntimeError) as error:
                self.log(f"ERROR: {error}")

        def collect_credentials(self):
            username = self.vertex_username.get().strip()
            password = self.password_entry.get() or (saved_password(username) if username else "")
            if not username or not password:
                self.log("ERROR: Enter a Vertex username and password on the Vertex Login tab.")
                self.tabs.set("Vertex Login")
                if self.popups.get():
                    messagebox.showerror("Vertex login required", "Enter a Vertex username and password.", parent=self)
                return None
            return username, password

        def persist_login(self, username, password):
            if self.remember_login.get() and self.password_entry.get():
                try:
                    save_credentials(username, password)
                    self.refresh_login_status()
                except Exception as error:
                    self.log(f"WARNING: Could not save credentials to Windows Credential Manager: {type(error).__name__}")
            self.password_entry.delete(0, "end")

        def save_login(self):
            username = self.vertex_username.get().strip()
            password = self.password_entry.get()
            try:
                save_credentials(username, password)
            except ValueError as error:
                self.log(f"ERROR: {error}")
                return
            except Exception as error:
                self.log(f"ERROR: Could not save credentials: {type(error).__name__}")
                return
            self.password_entry.delete(0, "end")
            self.remember_login.set(True)
            self.refresh_login_status()
            self.log(f"Saved Vertex login for {username} in Windows Credential Manager.")

        def forget_login(self):
            clear_credentials()
            self.password_entry.delete(0, "end")
            self.remember_login.set(False)
            self.refresh_login_status()
            self.log("Removed saved Vertex login from Windows Credential Manager.")

        def save_options(self):
            try:
                vertex.save_portal_options({key: variable.get() for key, variable in self.portal_variables.items()})
                self.log(f"Portal options saved to {vertex.PORTAL_CONFIG_FILE}")
            except (OSError, RuntimeError) as error:
                self.log(f"ERROR: Cannot save portal options: {error}")

        def close(self):
            if self.running:
                messagebox.showwarning("Workflow running", "Wait for the workflow to finish before closing.", parent=self)
                return
            vertex.logger.removeHandler(handler)
            handler.close()
            self.destroy()

    vertex.setup_logging()
    events = queue.Queue()
    handler = QueueLogHandler()
    handler.setFormatter(logging.Formatter("%(asctime)s [%(levelname)s] [%(threadName)s] %(message)s", "%H:%M:%S"))
    vertex.logger.addHandler(handler)
    ctk.set_appearance_mode("system")
    MasterApp().mainloop()


def main():
    parser = argparse.ArgumentParser(description="Generate BCI templates, convert to CSV, and process each through Vertex.")
    parser.add_argument("codes", nargs="*", help="Six-digit product class codes, comma- or space-separated")
    parser.add_argument("--gui", action="store_true", help="Open the master workflow GUI")
    parser.add_argument("--parallel", action="store_true", help="Process up to two generated files concurrently")
    parser.add_argument("--skip-comparison", action="store_true", help="Skip tax-rate comparison after downloads")
    parser.add_argument("--skip-sharepoint", action="store_true", help="Keep inputs, outputs, and results local without SharePoint upload")
    dates = parser.add_mutually_exclusive_group()
    dates.add_argument("--date", help="Document date in YYYY-MM-DD format")
    dates.add_argument("--current", action="store_true", help="Use today's date (default)")
    dates.add_argument("--month-start", action="store_true", help="Use the first day of the current month")
    parser.add_argument("--config", type=Path, default=GENERATOR_CONFIG)
    parser.add_argument("--generate-only", action="store_true", help="Generate CSVs without contacting Vertex")
    parser.add_argument("--partition", help="Vertex partition to select after login (default: saved setting for the mode, else test)")
    parser.add_argument("--mode", help="brick_and_mortar or ecommerce (labels also accepted; default: last selected, "
                                       "else the default in config/modes.json)")
    browser = parser.add_mutually_exclusive_group()
    browser.add_argument("--headless", dest="headless", action="store_true")
    browser.add_argument("--show-browser", dest="headless", action="store_false")
    parser.set_defaults(headless=vertex.HEADLESS)
    args = parser.parse_args()
    args.codes = parse_product_codes(args.codes)
    if args.mode:
        try:
            args.mode = vertex.resolve_mode(args.mode).key
        except (ValueError, RuntimeError) as error:
            parser.error(str(error))
    if args.gui:
        launch_gui(args)
        return
    if not args.codes:
        parser.error("product class codes are required unless --gui is used")
    try:
        document_date = resolve_date_choice("Custom" if args.date else "Month start" if args.month_start else "Today", args.date)
        run_master(args.codes, document_date, args.config, args.generate_only, args.headless,
                   parallel=args.parallel, compare=not args.skip_comparison, sharepoint=not args.skip_sharepoint,
                   partition=args.partition, mode=args.mode)
    except Exception as error:
        vertex.logger.error("Master workflow failed: %s", error)
        sys.exit(1)


if __name__ == "__main__":
    main()