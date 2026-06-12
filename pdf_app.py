# -*- coding: utf-8 -*-
"""
All-in-one document commenter desktop app.
Author: Nicolas Thollot
"""

import importlib
import json
import os
import re
import subprocess
import sys

try:
    import tkinter as tk
    from tkinter import filedialog, messagebox
except ImportError:
    tk = None
    filedialog = None
    messagebox = None


SUPPORTED_DOCUMENT_EXTENSIONS = {".pdf", ".xlsx", ".xlsm"}
PDF_COMMENT_KEYS = ("pdf", "pdf_comments", "highlights", "annotations")
EXCEL_COMMENT_KEYS = ("excel", "excel_comments", "workbook", "worksheet_comments", "annotations")
GENERAL_COMMENT_KEYS = ("comments", "items")
FILE_REFERENCE_KEYS = ("file", "filename", "document", "document_name", "source_file", "target_file", "path")
INSTRUCTION_STEM_SUFFIXES = (
    "_comments",
    "_comment",
    "_highlights",
    "_highlight",
    "_annotations",
    "_annotation",
    "_feedback",
    "_review",
    "_analysis",
    "_llm",
    "_output",
)


def ensure_python_package(import_name, package_name, logger=None):
    try:
        return importlib.import_module(import_name)
    except ImportError:
        pass

    if logger:
        logger(f"Installing missing Python package: {package_name}...")

    command = [
        sys.executable,
        "-m",
        "pip",
        "install",
        "--disable-pip-version-check",
        package_name,
    ]

    try:
        subprocess.check_call(command)
    except (subprocess.CalledProcessError, OSError) as exc:
        install_command = f"{sys.executable} -m pip install {package_name}"
        raise RuntimeError(
            f"Could not install {package_name}. Run this manually, then try again:\n{install_command}"
        ) from exc

    try:
        return importlib.import_module(import_name)
    except ImportError as exc:
        raise RuntimeError(
            f"{package_name} was installed, but Python still could not import {import_name}."
        ) from exc


def ensure_dependencies_for_documents(document_paths, logger=None):
    kinds = {document_kind(path) for path in document_paths}

    if "pdf" in kinds:
        ensure_python_package("fitz", "PyMuPDF", logger=logger)

    if "excel" in kinds:
        ensure_python_package("openpyxl", "openpyxl", logger=logger)


def extract_json_from_file(filepath):
    with open(filepath, "r", encoding="utf-8-sig") as f:
        content = f.read().strip()

    match = re.search(r"```(?:json)?\s*([\s\S]*?)\s*```", content, re.DOTALL | re.IGNORECASE)
    if match:
        json_str = match.group(1).strip()
    else:
        json_str = content

    try:
        return json.loads(json_str)
    except json.JSONDecodeError:
        bracket_match = re.search(r"(\[\s*\{[\s\S]*\}\s*\])", content, re.DOTALL)
        if bracket_match:
            return json.loads(bracket_match.group(1).strip())

        object_match = re.search(r"(\{\s*\"[\s\S]*\}\s*)", content, re.DOTALL)
        if object_match:
            return json.loads(object_match.group(1).strip())

        raise


def document_kind(filepath):
    ext = os.path.splitext(filepath)[1].lower()
    if ext == ".pdf":
        return "pdf"
    if ext in {".xlsx", ".xlsm"}:
        return "excel"
    return "unsupported"


def normalized_stem(filepath_or_name):
    name = os.path.basename(str(filepath_or_name)).strip().lower()
    stem, _ = os.path.splitext(name)

    changed = True
    while changed:
        changed = False
        for suffix in INSTRUCTION_STEM_SUFFIXES:
            if stem.endswith(suffix):
                stem = stem[: -len(suffix)]
                changed = True

    return re.sub(r"[^a-z0-9]+", "", stem)


def file_ref_matches(file_ref, target_path):
    if not file_ref:
        return False

    ref_name = os.path.basename(str(file_ref)).strip().lower()
    target_name = os.path.basename(target_path).strip().lower()
    if ref_name == target_name:
        return True

    ref_stem, _ = os.path.splitext(ref_name)
    target_stem, _ = os.path.splitext(target_name)
    ref_ext = os.path.splitext(ref_name)[1]
    target_ext = os.path.splitext(target_name)[1]
    if ref_ext and target_ext and ref_ext != target_ext:
        return False

    return normalized_stem(ref_stem) == normalized_stem(target_stem)


def get_file_reference(item):
    if not isinstance(item, dict):
        return None

    for key in FILE_REFERENCE_KEYS:
        value = item.get(key)
        if isinstance(value, str) and value.strip():
            return value
    return None


def item_matches_document_type(item, target_kind):
    if not isinstance(item, dict):
        return False

    raw_type = item.get("type") or item.get("file_type") or item.get("document_type")
    if not raw_type:
        return True

    normalized_type = str(raw_type).strip().lower()
    if target_kind == "pdf":
        return normalized_type in {"pdf", "highlight", "pdf_comment", "pdf_highlight"}
    if target_kind == "excel":
        return normalized_type in {"excel", "xlsx", "xlsm", "spreadsheet", "worksheet", "workbook"}
    return False


def looks_like_comment_item(item):
    if not isinstance(item, dict):
        return False

    has_comment = any(item.get(key) for key in ("comment", "note", "feedback", "text"))
    has_pdf_target = any(item.get(key) for key in ("term", "quote", "search_text"))
    has_excel_target = any(item.get(key) for key in ("cell", "cells", "range", "ranges", "sheet", "row", "column", "col"))
    return has_comment and (has_pdf_target or has_excel_target)


def comment_keys_for_kind(target_kind):
    if target_kind == "pdf":
        return GENERAL_COMMENT_KEYS + PDF_COMMENT_KEYS
    if target_kind == "excel":
        return GENERAL_COMMENT_KEYS + EXCEL_COMMENT_KEYS
    return GENERAL_COMMENT_KEYS


def extract_comment_list(container, target_kind):
    if isinstance(container, list):
        return [item for item in container if isinstance(item, dict)]

    if not isinstance(container, dict):
        return []

    comments = []
    for key in comment_keys_for_kind(target_kind):
        value = container.get(key)
        if isinstance(value, list):
            comments.extend(item for item in value if isinstance(item, dict))

    if comments:
        return comments

    if looks_like_comment_item(container):
        return [container]

    return []


def payload_has_matching_file_reference(data, target_path):
    if isinstance(data, dict):
        file_ref = get_file_reference(data)
        if file_ref and file_ref_matches(file_ref, target_path):
            return True

        for value in data.values():
            if isinstance(value, (dict, list)) and payload_has_matching_file_reference(value, target_path):
                return True

    if isinstance(data, list):
        return any(payload_has_matching_file_reference(item, target_path) for item in data)

    return False


def extract_comments_for_document(data, target_path):
    target_kind = document_kind(target_path)

    if isinstance(data, list):
        raw_comments = data
    elif isinstance(data, dict):
        top_level_ref = get_file_reference(data)
        if top_level_ref and not file_ref_matches(top_level_ref, target_path):
            return []

        raw_comments = []
        file_entries = data.get("files")
        if isinstance(file_entries, list):
            for file_entry in file_entries:
                if not isinstance(file_entry, dict):
                    continue

                entry_ref = get_file_reference(file_entry)
                if entry_ref and not file_ref_matches(entry_ref, target_path):
                    continue

                raw_comments.extend(extract_comment_list(file_entry, target_kind))
        else:
            raw_comments = extract_comment_list(data, target_kind)
    else:
        return []

    comments = []
    for item in raw_comments:
        if not isinstance(item, dict):
            continue

        item_ref = get_file_reference(item)
        if item_ref and not file_ref_matches(item_ref, target_path):
            continue

        if not item_matches_document_type(item, target_kind):
            continue

        comments.append(item)

    return comments


def matching_instruction_sources(document_path, document_index, document_paths, instruction_sources):
    if len(instruction_sources) == 1:
        return instruction_sources, "single instruction file"

    explicit_matches = [
        source
        for source in instruction_sources
        if payload_has_matching_file_reference(source["data"], document_path)
    ]
    if explicit_matches:
        return explicit_matches, "file reference"

    doc_stem = normalized_stem(document_path)
    stem_matches = [
        source
        for source in instruction_sources
        if normalized_stem(source["path"]) == doc_stem
    ]
    if stem_matches:
        return stem_matches, "matching filename"

    if len(document_paths) == len(instruction_sources):
        return [instruction_sources[document_index]], "selection order"

    return [], "no match"


def build_jobs(document_paths, instruction_paths):
    instruction_sources = []
    for instruction_path in instruction_paths:
        instruction_sources.append(
            {
                "path": instruction_path,
                "data": extract_json_from_file(instruction_path),
            }
        )

    jobs = []
    problems = []

    for document_index, document_path in enumerate(document_paths):
        if document_kind(document_path) == "unsupported":
            problems.append(f"{os.path.basename(document_path)}: unsupported file type.")
            continue

        sources, reason = matching_instruction_sources(
            document_path,
            document_index,
            document_paths,
            instruction_sources,
        )
        if not sources:
            problems.append(
                f"{os.path.basename(document_path)}: could not match an instruction file. "
                "Use one instruction file, matching filenames, file fields, or equal counts."
            )
            continue

        comments = []
        for source in sources:
            comments.extend(extract_comments_for_document(source["data"], document_path))

        if not comments:
            source_names = ", ".join(os.path.basename(source["path"]) for source in sources)
            problems.append(f"{os.path.basename(document_path)}: no usable comments found in {source_names}.")
            continue

        jobs.append(
            {
                "document_path": document_path,
                "comments": comments,
                "instruction_paths": [source["path"] for source in sources],
                "match_reason": reason,
            }
        )

    return jobs, problems


def build_output_path(input_path):
    base, ext = os.path.splitext(input_path)
    candidate = f"{base}_Commented{ext}"
    counter = 2

    while os.path.exists(candidate):
        candidate = f"{base}_Commented_{counter}{ext}"
        counter += 1

    return candidate


def get_comment_text(item):
    for key in ("comment", "note", "feedback", "text"):
        value = item.get(key)
        if value is not None:
            return str(value).strip()
    return ""


def normalize_pages(item, page_count):
    raw_pages = item.get("pages")
    if raw_pages is None and item.get("page") is not None:
        raw_pages = [item.get("page")]

    if not raw_pages:
        return list(range(page_count))

    pages = []
    for raw_page in raw_pages:
        try:
            page_number = int(raw_page)
        except (TypeError, ValueError):
            continue

        if 1 <= page_number <= page_count:
            pages.append(page_number - 1)

    return pages


def apply_pdf_comments(pdf_path, comments_data, output_path, author_name):
    fitz = ensure_python_package("fitz", "PyMuPDF")

    doc = fitz.open(pdf_path)
    total_matches = 0

    try:
        for item in comments_data:
            term = (
                item.get("term")
                or item.get("quote")
                or item.get("search_text")
                or item.get("text_to_highlight")
                or ""
            )
            term = str(term).strip()
            comment = get_comment_text(item)

            if not term or not comment:
                continue

            for page_index in normalize_pages(item, len(doc)):
                page = doc[page_index]
                text_instances = page.search_for(term, quads=True)
                for instance in text_instances:
                    annot = page.add_highlight_annot(instance)
                    info = annot.info
                    info["content"] = comment
                    info["title"] = str(item.get("author") or author_name)
                    annot.set_info(info)
                    annot.update()
                    total_matches += 1

        doc.save(output_path, garbage=4, deflate=True, clean=True)
    finally:
        doc.close()

    return total_matches


def worksheet_names_for_item(workbook, item, search_mode=False):
    raw_sheets = item.get("sheets")
    if raw_sheets is None and item.get("sheet") is not None:
        raw_sheets = [item.get("sheet")]

    if raw_sheets:
        requested = [str(sheet).strip() for sheet in raw_sheets if str(sheet).strip()]
        return [sheet for sheet in requested if sheet in workbook.sheetnames]

    if search_mode:
        return list(workbook.sheetnames)

    return [workbook.active.title]


def normalize_cell_reference(item):
    cell_refs = []

    for key in ("cell", "address"):
        value = item.get(key)
        if isinstance(value, str) and value.strip():
            cell_refs.append(value.strip())

    for key in ("cells", "addresses"):
        values = item.get(key)
        if isinstance(values, list):
            cell_refs.extend(str(value).strip() for value in values if str(value).strip())

    row = item.get("row")
    column = item.get("column", item.get("col"))
    if row is not None and column is not None:
        try:
            row_number = int(row)
        except (TypeError, ValueError):
            row_number = None

        if row_number:
            cell_refs.append(f"{excel_column_label(column)}{row_number}")

    return cell_refs


def excel_column_label(column):
    if isinstance(column, int):
        column_number = column
    else:
        column_text = str(column).strip()
        if not column_text:
            return ""
        if not column_text.isdigit():
            return column_text.upper()
        column_number = int(column_text)

    if column_number <= 0:
        return ""

    letters = ""
    while column_number:
        column_number, remainder = divmod(column_number - 1, 26)
        letters = chr(65 + remainder) + letters

    return letters


def normalize_range_reference(item):
    range_refs = []

    value = item.get("range")
    if isinstance(value, str) and value.strip():
        range_refs.append(value.strip())

    values = item.get("ranges")
    if isinstance(values, list):
        range_refs.extend(str(raw_range).strip() for raw_range in values if str(raw_range).strip())

    return range_refs


def value_matches_term(value, term, exact_match=False, case_sensitive=False):
    if value is None:
        return False

    cell_text = str(value)
    search_term = str(term)

    if not case_sensitive:
        cell_text = cell_text.lower()
        search_term = search_term.lower()

    if exact_match:
        return cell_text == search_term

    return search_term in cell_text


def parse_bool(value, default=False):
    if value is None:
        return default
    if isinstance(value, bool):
        return value
    if isinstance(value, str):
        normalized = value.strip().lower()
        if normalized in {"true", "1", "yes", "y"}:
            return True
        if normalized in {"false", "0", "no", "n"}:
            return False
    return bool(value)


def iter_range_cells(worksheet, range_ref):
    try:
        for row in worksheet[range_ref]:
            if isinstance(row, tuple):
                for cell in row:
                    yield cell
            else:
                yield row
    except Exception:
        return


def add_or_append_excel_comment(cell, comment_text, author_name, append_existing=True):
    from openpyxl.comments import Comment

    if cell.comment and cell.comment.text and append_existing:
        text = f"{cell.comment.text}\n\n---\n{comment_text}"
    else:
        text = comment_text

    cell.comment = Comment(text, author_name)


def apply_excel_comments(excel_path, comments_data, output_path, author_name):
    openpyxl = ensure_python_package("openpyxl", "openpyxl")

    keep_vba = os.path.splitext(excel_path)[1].lower() == ".xlsm"
    workbook = openpyxl.load_workbook(excel_path, keep_vba=keep_vba)
    total_comments = 0

    for item in comments_data:
        comment = get_comment_text(item)
        if not comment:
            continue

        item_author = str(item.get("author") or author_name)
        append_existing = parse_bool(item.get("append"), default=True)
        search_term = item.get("term") or item.get("search_text") or item.get("quote")
        exact_match = str(item.get("match", "")).lower() == "exact" or parse_bool(item.get("exact"))
        case_sensitive = parse_bool(item.get("case_sensitive"))

        target_cells = []

        direct_sheet_names = worksheet_names_for_item(workbook, item, search_mode=False)
        for sheet_name in direct_sheet_names:
            worksheet = workbook[sheet_name]

            for cell_ref in normalize_cell_reference(item):
                try:
                    target_cells.append(worksheet[cell_ref])
                except Exception:
                    continue

            for range_ref in normalize_range_reference(item):
                target_cells.extend(iter_range_cells(worksheet, range_ref))

        if search_term:
            for sheet_name in worksheet_names_for_item(workbook, item, search_mode=True):
                worksheet = workbook[sheet_name]
                for row in worksheet.iter_rows():
                    for cell in row:
                        if value_matches_term(cell.value, search_term, exact_match, case_sensitive):
                            target_cells.append(cell)

        seen = set()
        for cell in target_cells:
            cell_key = (cell.parent.title, cell.coordinate)
            if cell_key in seen:
                continue
            seen.add(cell_key)

            add_or_append_excel_comment(cell, comment, item_author, append_existing)
            total_comments += 1

    workbook.save(output_path)
    return total_comments


def process_document(document_path, comments, author_name):
    output_path = build_output_path(document_path)
    kind = document_kind(document_path)

    if kind == "pdf":
        count = apply_pdf_comments(document_path, comments, output_path, author_name)
        unit = "highlight comments"
    elif kind == "excel":
        count = apply_excel_comments(document_path, comments, output_path, author_name)
        unit = "cell comments"
    else:
        raise ValueError(f"Unsupported file type: {document_path}")

    return output_path, count, unit


def selected_summary(paths):
    if not paths:
        return "No files selected"

    names = [os.path.basename(path) for path in paths[:3]]
    suffix = "" if len(paths) <= 3 else f" and {len(paths) - 3} more"
    return f"{len(paths)} selected: {', '.join(names)}{suffix}"


def update_listbox(listbox, paths):
    listbox.delete(0, tk.END)
    for path in paths:
        listbox.insert(tk.END, os.path.basename(path))


class CommenterApp:
    def __init__(self, root):
        self.root = root
        self.document_paths = []
        self.instruction_paths = []
        self.author_var = tk.StringVar(value="Nicolas Thollot")
        self.document_summary_var = tk.StringVar(value=selected_summary([]))
        self.instruction_summary_var = tk.StringVar(value=selected_summary([]))

        self.build_ui()

    def build_ui(self):
        self.root.title("All-in-One Commenter - Nicolas Thollot")
        self.root.geometry("720x520")
        self.root.minsize(720, 520)

        frame = tk.Frame(self.root, padx=18, pady=16)
        frame.pack(fill=tk.BOTH, expand=True)

        tk.Label(frame, text="Target documents (PDF, XLSX, XLSM):").grid(row=0, column=0, sticky="w")
        tk.Label(frame, textvariable=self.document_summary_var, fg="#555555").grid(row=1, column=0, sticky="w")
        tk.Button(frame, text="Browse", command=self.browse_documents, width=12).grid(row=0, column=1, padx=(12, 0), sticky="e")
        tk.Button(frame, text="Clear", command=self.clear_documents, width=12).grid(row=1, column=1, padx=(12, 0), sticky="e")

        self.document_list = tk.Listbox(frame, height=5)
        self.document_list.grid(row=2, column=0, columnspan=2, sticky="nsew", pady=(6, 14))

        tk.Label(frame, text="LLM output / instruction files (JSON, TXT, MD):").grid(row=3, column=0, sticky="w")
        tk.Label(frame, textvariable=self.instruction_summary_var, fg="#555555").grid(row=4, column=0, sticky="w")
        tk.Button(frame, text="Browse", command=self.browse_instructions, width=12).grid(row=3, column=1, padx=(12, 0), sticky="e")
        tk.Button(frame, text="Clear", command=self.clear_instructions, width=12).grid(row=4, column=1, padx=(12, 0), sticky="e")

        self.instruction_list = tk.Listbox(frame, height=5)
        self.instruction_list.grid(row=5, column=0, columnspan=2, sticky="nsew", pady=(6, 14))

        tk.Label(frame, text="Comment author name:").grid(row=6, column=0, sticky="w")
        tk.Entry(frame, textvariable=self.author_var, width=36).grid(row=7, column=0, sticky="w", pady=(4, 14))

        self.run_button = tk.Button(
            frame,
            text="Generate Commented Files",
            command=self.run,
            bg="#1f7a3a",
            fg="white",
            font=("Arial", 10, "bold"),
            padx=12,
            pady=6,
        )
        self.run_button.grid(row=7, column=1, sticky="e", pady=(4, 14))

        tk.Label(
            frame,
            text="Batch matching: one instruction file applies to all documents; otherwise use file fields, matching filenames, or equal selection counts.",
            fg="#555555",
            wraplength=660,
            justify="left",
        ).grid(row=8, column=0, columnspan=2, sticky="w", pady=(0, 8))

        self.log_box = tk.Text(frame, height=8, state=tk.DISABLED)
        self.log_box.grid(row=9, column=0, columnspan=2, sticky="nsew")

        frame.grid_columnconfigure(0, weight=1)
        frame.grid_columnconfigure(1, weight=0)
        frame.grid_rowconfigure(9, weight=1)

    def browse_documents(self):
        paths = filedialog.askopenfilenames(
            title="Select PDF or Excel files",
            filetypes=(
                ("Supported Documents", ("*.pdf", "*.xlsx", "*.xlsm")),
                ("PDF Files", "*.pdf"),
                ("Excel Files", ("*.xlsx", "*.xlsm")),
                ("All Files", "*.*"),
            ),
        )
        if paths:
            self.document_paths = list(paths)
            self.document_summary_var.set(selected_summary(self.document_paths))
            update_listbox(self.document_list, self.document_paths)

    def browse_instructions(self):
        paths = filedialog.askopenfilenames(
            title="Select LLM Output / Instruction Files",
            filetypes=(
                ("JSON/Text/Markdown", ("*.json", "*.txt", "*.md")),
                ("JSON Files", "*.json"),
                ("Text/Markdown Files", ("*.txt", "*.md")),
                ("All Files", "*.*"),
            ),
        )
        if paths:
            self.instruction_paths = list(paths)
            self.instruction_summary_var.set(selected_summary(self.instruction_paths))
            update_listbox(self.instruction_list, self.instruction_paths)

    def clear_documents(self):
        self.document_paths = []
        self.document_summary_var.set(selected_summary([]))
        update_listbox(self.document_list, [])

    def clear_instructions(self):
        self.instruction_paths = []
        self.instruction_summary_var.set(selected_summary([]))
        update_listbox(self.instruction_list, [])

    def log(self, message):
        self.log_box.config(state=tk.NORMAL)
        self.log_box.insert(tk.END, f"{message}\n")
        self.log_box.see(tk.END)
        self.log_box.config(state=tk.DISABLED)
        self.root.update_idletasks()

    def clear_log(self):
        self.log_box.config(state=tk.NORMAL)
        self.log_box.delete("1.0", tk.END)
        self.log_box.config(state=tk.DISABLED)

    def run(self):
        if not self.document_paths or not self.instruction_paths:
            messagebox.showerror("Missing files", "Select at least one document and one LLM output/instruction file.")
            return

        author = self.author_var.get().strip() or "LLM Reviewer"
        self.clear_log()
        self.run_button.config(state=tk.DISABLED)

        successes = []
        failures = []

        try:
            self.log("Checking required Python packages...")
            ensure_dependencies_for_documents(self.document_paths, logger=self.log)

            self.log("Reading instruction files...")
            jobs, problems = build_jobs(self.document_paths, self.instruction_paths)

            for problem in problems:
                self.log(f"Skipped: {problem}")
                failures.append(problem)

            for job in jobs:
                document_name = os.path.basename(job["document_path"])
                self.log(f"Processing {document_name} ({job['match_reason']})...")
                try:
                    output_path, count, unit = process_document(job["document_path"], job["comments"], author)
                    message = f"{document_name}: added {count} {unit}; saved {os.path.basename(output_path)}"
                    self.log(message)
                    successes.append(message)
                except Exception as exc:
                    message = f"{document_name}: {exc}"
                    self.log(f"Failed: {message}")
                    failures.append(message)

            if successes and not failures:
                messagebox.showinfo("Complete", f"Processed {len(successes)} file(s).")
            elif successes and failures:
                messagebox.showwarning("Complete with issues", f"Processed {len(successes)} file(s); {len(failures)} issue(s).")
            else:
                messagebox.showerror("No files processed", "No files were processed. Check the log for details.")
        finally:
            self.run_button.config(state=tk.NORMAL)


def main():
    if tk is None:
        raise RuntimeError("Tkinter is required to run the desktop app. Install the Python Tk package for your OS.")

    root = tk.Tk()
    CommenterApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
