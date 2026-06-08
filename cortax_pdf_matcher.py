"""
CoreTax PDF Matcher

Dependencies:
    pip install nicegui openpyxl

Run:
    python cortax_pdf_matcher.py
"""

from __future__ import annotations

import asyncio
import shutil
import tkinter as tk
from pathlib import Path
from tkinter import filedialog
from typing import Any

from nicegui import ui
from openpyxl import load_workbook
from openpyxl.formatting.rule import Rule
from openpyxl.styles import PatternFill
from openpyxl.styles.differential import DifferentialStyle


SCRIPT_ROOT = Path(__file__).resolve().parent
STATUS_HEADER = "PDF Status"
NOT_FOUND_STATUS = "Not Found"
YELLOW_FILL = PatternFill(fill_type="solid", fgColor="FFF2CC")

xlsx_path: Path | None = None
source_dir: Path | None = None
is_running = False


def choose_xlsx_file() -> Path | None:
    root = tk.Tk()
    root.withdraw()
    root.attributes("-topmost", True)
    selected = filedialog.askopenfilename(
        title="Select XLSX file",
        filetypes=[("Excel Workbook", "*.xlsx")],
    )
    root.destroy()
    return Path(selected) if selected else None


def choose_pdf_source_dir() -> Path | None:
    root = tk.Tk()
    root.withdraw()
    root.attributes("-topmost", True)
    selected = filedialog.askdirectory(title="Select PDF source directory")
    root.destroy()
    return Path(selected) if selected else None


def read_search_tokens(path: Path) -> list[tuple[int, str]]:
    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        sheet = workbook.active
        tokens: list[tuple[int, str]] = []
        for row_index, row in enumerate(
            sheet.iter_rows(min_row=2, min_col=4, max_col=4, values_only=True),
            start=2,
        ):
            value = row[0]
            if value is not None and str(value).strip():
                tokens.append((row_index, str(value).strip()))
        return tokens
    finally:
        workbook.close()


def copy_pdf_file(source: Path, destination: Path, copied: list[str], skipped: list[str], errors: list[str]) -> None:
    if destination.exists():
        skipped.append(source.name)
        return

    try:
        shutil.copy2(source, destination)
        copied.append(source.name)
    except Exception as exc:
        errors.append(f"{source.name}: {exc}")


def annotate_xlsx(path: Path, token_rows: list[tuple[int, str, bool]]) -> None:
    workbook = load_workbook(path)
    try:
        sheet = workbook.active

        if sheet.cell(row=1, column=5).value != STATUS_HEADER:
            sheet.insert_cols(5)
        sheet.cell(row=1, column=5).value = STATUS_HEADER

        for row_index, _token, found in token_rows:
            sheet.cell(row=row_index, column=5).value = "" if found else NOT_FOUND_STATUS

        max_row = max(sheet.max_row, 2)
        max_column = max(sheet.max_column, 5)
        yellow_style = DifferentialStyle(fill=YELLOW_FILL)
        rule = Rule(
            type="expression",
            dxf=yellow_style,
            formula=[f'$E2="{NOT_FOUND_STATUS}"'],
        )
        sheet.conditional_formatting.add(f"A2:{sheet.cell(row=max_row, column=max_column).coordinate}", rule)

        workbook.save(path)
    finally:
        workbook.close()


def process_files(selected_xlsx: Path, selected_source_dir: Path) -> dict[str, Any]:
    result: dict[str, Any] = {
        "tokens": [],
        "copied": [],
        "skipped": [],
        "extra_copied": [],
        "extra_skipped": [],
        "not_found": [],
        "errors": [],
        "output_dir": SCRIPT_ROOT / "output" / selected_xlsx.stem,
        "extra_dir": SCRIPT_ROOT / "output" / f"{selected_xlsx.stem}_extra",
        "xlsx_updated": False,
    }

    try:
        token_rows = read_search_tokens(selected_xlsx)
        result["tokens"] = [token for _row_index, token in token_rows]
    except Exception as exc:
        result["errors"].append(f"Could not read XLSX file: {exc}")
        return result

    try:
        pdf_files = [
            path
            for path in selected_source_dir.iterdir()
            if path.is_file() and path.suffix.lower() == ".pdf"
        ]
    except Exception as exc:
        result["errors"].append(f"Could not list PDF source directory: {exc}")
        return result

    try:
        result["output_dir"].mkdir(parents=True, exist_ok=True)
        result["extra_dir"].mkdir(parents=True, exist_ok=True)
    except Exception as exc:
        result["errors"].append(f"Could not create output directory: {exc}")
        return result

    matched_pdf_paths: set[Path] = set()
    token_status_rows: list[tuple[int, str, bool]] = []

    for row_index, token in token_rows:
        matches = [pdf for pdf in pdf_files if token in pdf.name]
        if not matches:
            result["not_found"].append(token)
            token_status_rows.append((row_index, token, False))
            continue

        token_status_rows.append((row_index, token, True))
        for pdf in matches:
            matched_pdf_paths.add(pdf)
            destination = result["output_dir"] / pdf.name
            copy_pdf_file(pdf, destination, result["copied"], result["skipped"], result["errors"])

    extra_pdf_files = [pdf for pdf in pdf_files if pdf not in matched_pdf_paths]
    for pdf in extra_pdf_files:
        destination = result["extra_dir"] / pdf.name
        copy_pdf_file(pdf, destination, result["extra_copied"], result["extra_skipped"], result["errors"])

    try:
        annotate_xlsx(selected_xlsx, token_status_rows)
        result["xlsx_updated"] = True
    except Exception as exc:
        result["errors"].append(f"Could not update XLSX file: {exc}")

    return result


def set_run_button_state() -> None:
    if bool(xlsx_path and source_dir) and not is_running:
        run_button.enable()
    else:
        run_button.disable()


def add_items(items: list[str], empty_text: str) -> None:
    if not items:
        ui.label(empty_text).classes("text-sm text-gray-500")
        return

    with ui.scroll_area().classes("w-full max-h-48 border rounded bg-white"):
        for item in items:
            ui.label(item).classes("text-sm px-3 py-1 font-mono")


def metric_card(title: str, count: int, items: list[str], color_classes: str, empty_text: str) -> None:
    with ui.card().classes(f"w-full border-l-4 {color_classes}"):
        with ui.row().classes("items-center justify-between w-full"):
            ui.label(title).classes("text-base font-semibold")
            ui.badge(str(count)).classes("text-base")
        add_items(items, empty_text)


def render_results(result: dict[str, Any]) -> None:
    results_container.clear()
    with results_container:
        ui.label("Results Summary").classes("text-2xl font-bold mt-2")
        ui.label(f"Output folder: {result['output_dir']}").classes("text-sm text-gray-600 font-mono")
        ui.label(f"Extra PDF folder: {result['extra_dir']}").classes("text-sm text-gray-600 font-mono")

        with ui.card().classes("w-full bg-slate-50"):
            with ui.row().classes("items-center justify-between w-full"):
                ui.label("Total search tokens (from col D)").classes("text-base font-semibold")
                ui.badge(str(len(result["tokens"]))).classes("text-base")

        with ui.card().classes("w-full bg-blue-50 border-l-4 border-blue-500"):
            with ui.row().classes("items-center justify-between w-full"):
                ui.label("XLSX status update").classes("text-base font-semibold")
                ui.badge("Saved" if result["xlsx_updated"] else "Not saved").classes("text-base")

        metric_card(
            "✅ Matched & copied successfully",
            len(result["copied"]),
            result["copied"],
            "border-green-500 bg-green-50",
            "No files copied.",
        )
        metric_card(
            "⚠️ Skipped (duplicate in output)",
            len(result["skipped"]),
            result["skipped"],
            "border-amber-500 bg-amber-50",
            "No duplicate files skipped.",
        )
        metric_card(
            "❌ Not found (no PDF matched token)",
            len(result["not_found"]),
            result["not_found"],
            "border-red-500 bg-red-50",
            "Every token had at least one matching PDF.",
        )
        metric_card(
            "📎 Extra PDFs copied",
            len(result["extra_copied"]),
            result["extra_copied"],
            "border-blue-500 bg-blue-50",
            "No extra PDFs found.",
        )
        metric_card(
            "⚠️ Extra PDFs skipped (duplicate in extra output)",
            len(result["extra_skipped"]),
            result["extra_skipped"],
            "border-orange-500 bg-orange-50",
            "No extra duplicate files skipped.",
        )

        if result["errors"]:
            metric_card(
                "Errors",
                len(result["errors"]),
                result["errors"],
                "border-rose-700 bg-rose-50",
                "No errors.",
            )


async def select_xlsx() -> None:
    global xlsx_path
    selected = choose_xlsx_file()
    if selected:
        xlsx_path = selected
        xlsx_input.set_value(str(selected))
    set_run_button_state()


async def select_source_dir() -> None:
    global source_dir
    selected = choose_pdf_source_dir()
    if selected:
        source_dir = selected
        source_input.set_value(str(selected))
    set_run_button_state()


async def run_processing() -> None:
    global is_running
    if not xlsx_path or not source_dir:
        ui.notify("Select both the XLSX file and PDF source directory first.", type="warning")
        return

    is_running = True
    set_run_button_state()
    progress.visible = True
    results_container.clear()

    try:
        result = await asyncio.to_thread(process_files, xlsx_path, source_dir)
        render_results(result)
        if result["errors"]:
            ui.notify("Finished with errors. See the Errors section.", type="warning")
        else:
            ui.notify("Processing complete.", type="positive")
    finally:
        progress.visible = False
        is_running = False
        set_run_button_state()


ui.page_title("CoreTax PDF Matcher")

with ui.column().classes("w-full max-w-5xl mx-auto p-6 gap-5"):
    ui.label("CoreTax PDF Matcher").classes("text-3xl font-bold")

    with ui.card().classes("w-full"):
        ui.label("Inputs").classes("text-xl font-semibold")

        with ui.row().classes("w-full items-end gap-3"):
            xlsx_input = (
                ui.input("XLSX File", placeholder="Select a .xlsx file")
                .props("readonly")
                .classes("grow")
            )
            ui.button("Browse", on_click=select_xlsx).props("color=primary")

        with ui.row().classes("w-full items-end gap-3"):
            source_input = (
                ui.input("PDF Source Directory", placeholder="Select a folder containing PDFs")
                .props("readonly")
                .classes("grow")
            )
            ui.button("Browse", on_click=select_source_dir).props("color=primary")

        with ui.row().classes("items-center gap-4"):
            run_button = ui.button("Run", on_click=run_processing).props("color=positive")
            progress = ui.spinner(size="lg").props("color=primary")
            progress.visible = False

    results_container = ui.column().classes("w-full gap-4")

set_run_button_state()

if __name__ in {"__main__", "__mp_main__"}:
    ui.run(title="CoreTax PDF Matcher", reload=False)
