"""
Tool Name: Duplicate File Cleaner
Function: Delete duplicate files under specified path
Author: Harry Zhang
Date: 2026-03-27
"""


import os
import importlib
import socket
import sys
import tkinter as tk
from tkinter import filedialog
import ctypes
from collections import defaultdict
from pathlib import Path
from typing import Dict, List, Set

try:
    import gradio as gr
    import pandas as pd
except ModuleNotFoundError:
    _exe = sys.executable
    print("Missing dependencies. Please install:")
    print(f'"{_exe}" -m pip install -U gradio pandas')
    raise SystemExit(1) from None

_send2trash_mod = importlib.util.find_spec("send2trash")
if _send2trash_mod is not None:
    send2trash = importlib.import_module("send2trash").send2trash
    SEND2TRASH_AVAILABLE = True
else:
    send2trash = None
    SEND2TRASH_AVAILABLE = False

if sys.platform == "win32":
    try:
        if hasattr(sys.stdout, "reconfigure"):
            sys.stdout.reconfigure(encoding="utf-8", errors="replace")
            sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

DEFAULT_ROOT_DIR = Path(r"C:\Users\E1481840\Desktop")
FILTER_EXTENSIONS = [
    ".pdf", ".doc", ".docx", ".xls", ".xlsx", ".ppt", ".pptx",
    ".txt", ".html", ".xml", ".c", ".h", ".py", ".json", ".js", ".yaml"
]

def _move_to_recycle_bin_win(path_obj: Path) -> None:
    """
    Native Windows recycle-bin implementation without third-party deps.
    Uses SHFileOperationW with FO_DELETE + FOF_ALLOWUNDO.
    """
    # SHFileOperationW requires a double-null terminated string
    from ctypes.wintypes import HWND

    class SHFILEOPSTRUCTW(ctypes.Structure):
        _fields_ = [
            ("hwnd", HWND),
            ("wFunc", ctypes.c_uint),
            ("pFrom", ctypes.c_wchar_p),
            ("pTo", ctypes.c_wchar_p),
            ("fFlags", ctypes.c_uint),
            ("fAnyOperationsAborted", ctypes.c_bool),
            ("hNameMappings", ctypes.c_void_p),
            ("lpszProgressTitle", ctypes.c_wchar_p),
        ]

    # 0x0003 = FO_DELETE
    FO_DELETE = 0x0003
    # 0x0040 = FOF_ALLOWUNDO (move to recycle bin)
    FOF_ALLOWUNDO = 0x0040
    # 0x0010 = FOF_NOCONFIRMATION (no confirmation prompt)
    FOF_NOCONFIRMATION = 0x0010
    # 0x0004 = FOF_SILENT (silent as possible)
    FOF_SILENT = 0x0004

    p_from = str(path_obj) + "\0\0"
    op = SHFILEOPSTRUCTW(
        hwnd=HWND(0),
        wFunc=FO_DELETE,
        pFrom=p_from,
        pTo=None,
        fFlags=FOF_ALLOWUNDO | FOF_NOCONFIRMATION | FOF_SILENT,
        fAnyOperationsAborted=False,
        hNameMappings=None,
        lpszProgressTitle=None,
    )

    rc = ctypes.windll.shell32.SHFileOperationW(ctypes.byref(op))
    if rc != 0:
        raise RuntimeError(f"SHFileOperationW failed, rc={rc}")


def move_to_recycle_bin(path_obj: Path) -> None:
    """Move file to recycle bin: prefer send2trash, fallback to Windows API."""
    if SEND2TRASH_AVAILABLE:
        send2trash(str(path_obj))
        return
    if sys.platform != "win32":
        raise RuntimeError("Recycle-bin fallback is only supported on Windows")
    _move_to_recycle_bin_win(path_obj)


def format_size(size_bytes: int) -> str:
    if size_bytes < 1024:
        return f"{size_bytes} B"
    if size_bytes < 1024 * 1024:
        return f"{size_bytes / 1024:.2f} KB"
    if size_bytes < 1024 * 1024 * 1024:
        return f"{size_bytes / 1024 / 1024:.2f} MB"
    return f"{size_bytes / 1024 / 1024 / 1024:.2f} GB"


def scan_files(root: Path, selected_exts: Set[str]) -> List[Path]:
    files: List[Path] = []
    for path in root.rglob("*"):
        if path.is_file() and path.suffix.lower() in selected_exts:
            files.append(path)
    return files


def build_duplicate_rows(root: Path, selected_exts: Set[str]) -> List[Dict[str, str]]:
    files = scan_files(root, selected_exts)
    name_groups: Dict[str, List[Path]] = defaultdict(list)
    for file_path in files:
        name_groups[file_path.name.lower()].append(file_path)

    duplicate_name_set: Set[str] = set()
    duplicate_name_keys: Set[str] = set()
    for _, group in name_groups.items():
        if len(group) > 1:
            duplicate_name_set.update(str(p) for p in group)
            duplicate_name_keys.add(group[0].name.lower())

    rows = []
    for file_path in files:
        name_key = file_path.name.lower()
        reasons = []
        if str(file_path) in duplicate_name_set:
            reasons.append("Duplicate filename")
        if "copy" in file_path.stem.lower():
            reasons.append("Filename contains 'copy'")
        if not reasons:
            continue

        try:
            size_text = format_size(file_path.stat().st_size)
        except OSError:
            size_text = "Unknown"

        rows.append(
            {
                "Select": False,
                "File Name": file_path.name,
                "Path": str(file_path),
                "Size": size_text,
                "Reason": " + ".join(reasons),
            }
        )

    # Group same filenames together; highlight first row per duplicate-name group
    rows.sort(key=lambda x: (x["File Name"].lower(), x["Path"].lower()))
    last_name = None
    for row in rows:
        row_name = row["File Name"]
        name_key = row_name.lower()
        is_duplicate_name_row = "Duplicate filename" in row["Reason"]
        if is_duplicate_name_row and name_key != last_name:
            row["File Name"] = (
                f"<span style='background-color:#dbeafe;color:#111827;"
                f"padding:2px 6px;border-radius:4px;'>{row_name}</span>"
            )
        last_name = name_key

    return rows


def _parse_root_dir(root_dir_str: str) -> Path:
    # Fallback to default when input is empty
    if not root_dir_str or not str(root_dir_str).strip():
        return DEFAULT_ROOT_DIR
    p = Path(str(root_dir_str).strip())
    return p


def _normalize_selected_exts(selected_exts: List[str]) -> Set[str]:
    if not selected_exts:
        return set()
    return {str(ext).strip().lower() for ext in selected_exts if str(ext).strip()}


def load_table(root_dir_str: str, selected_exts: List[str]):
    root_dir = _parse_root_dir(root_dir_str)
    if not root_dir.exists():
        empty = pd.DataFrame(columns=["Select", "File Name", "Path", "Size", "Reason"])
        return empty, f"Directory does not exist: {root_dir}"

    exts = _normalize_selected_exts(selected_exts)
    if not exts:
        empty = pd.DataFrame(columns=["Select", "File Name", "Path", "Size", "Reason"])
        return empty, "Please select at least one file type"

    rows = build_duplicate_rows(root_dir, exts)
    df = pd.DataFrame(rows, columns=["Select", "File Name", "Path", "Size", "Reason"])
    return df, f"Scan complete: {root_dir}, {len(exts)} types, {len(df)} duplicate candidates"


def delete_selected(df: pd.DataFrame, root_dir_str: str, selected_exts: List[str]):
    if df is None or df.empty:
        return df, "No files available to delete"

    selected_rows = df[df["Select"] == True]
    if selected_rows.empty:
        return df, "Please select files first"

    deleted = 0
    failed = 0
    for _, row in selected_rows.iterrows():
        path_str = str(row["Path"])
        try:
            path_obj = Path(path_str)
            if path_obj.exists() and path_obj.is_file():
                move_to_recycle_bin(path_obj)
                deleted += 1
            else:
                failed += 1
        except Exception:
            failed += 1

    new_df, _ = load_table(root_dir_str, selected_exts)
    return new_df, f"Moved to recycle bin: success {deleted}, failed {failed}"


def pick_port(preferred: int = 7862, span: int = 30) -> int:
    for port in range(preferred, preferred + span):
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
            try:
                s.bind(("127.0.0.1", port))
                return port
            except OSError:
                continue
    raise OSError("No available port")


def create_app():
    with gr.Blocks(title="Duplicate File Cleaner") as demo:
        gr.Markdown("# Duplicate File Cleaner")
        with gr.Row():
            root_input = gr.Textbox(
                label="Scan Directory (folder to search for duplicates)",
                value=str(DEFAULT_ROOT_DIR),
                interactive=True,
                placeholder=r"C:\Users\xxx\Desktop",
                scale=6,
            )
            choose_btn = gr.Button("Browse Folder", variant="secondary", scale=1)

        with gr.Row():
            ext_select_all = gr.Checkbox(label="Select All", value=True, scale=1)
            ext_selector = gr.CheckboxGroup(
                label="File Type Filters",
                choices=FILTER_EXTENSIONS,
                value=FILTER_EXTENSIONS.copy(),
                scale=8,
            )
        gr.Markdown(
            "Rule: scan only selected file types and list items matching "
            "'Duplicate filename' or \"Filename contains 'copy'\"."
            "  \nDelete mode: move to recycle bin (safer and recoverable)."
        )

        with gr.Row():
            refresh_btn = gr.Button("Refresh List", variant="secondary")
            delete_btn = gr.Button("Delete Selected", variant="stop")

        status_box = gr.Textbox(label="Status", interactive=False)
        table = gr.Dataframe(
            headers=["Select", "File Name", "Path", "Size", "Reason"],
            datatype=["bool", "markdown", "str", "str", "str"],
            interactive=True,
            wrap=True,
            row_count=(15, "dynamic"),
            col_count=(5, "fixed"),
            label="Duplicate File List",
        )

        def choose_directory():
            # Open native folder picker and return selected path
            try:
                root = tk.Tk()
                root.withdraw()
                root.attributes("-topmost", True)
                chosen = filedialog.askdirectory(title="Select folder to scan duplicates")
                root.destroy()
                return chosen if chosen else str(DEFAULT_ROOT_DIR)
            except Exception:
                return str(DEFAULT_ROOT_DIR)

        def on_select_all(checked: bool):
            if checked:
                return gr.update(value=FILTER_EXTENSIONS.copy())
            return gr.update(value=[])

        choose_btn.click(choose_directory, outputs=[root_input])
        ext_select_all.change(on_select_all, inputs=[ext_select_all], outputs=[ext_selector])
        demo.load(load_table, inputs=[root_input, ext_selector], outputs=[table, status_box])
        refresh_btn.click(load_table, inputs=[root_input, ext_selector], outputs=[table, status_box])
        delete_btn.click(delete_selected, inputs=[table, root_input, ext_selector], outputs=[table, status_box])

    return demo


if __name__ == "__main__":
    app = create_app()
    port = pick_port()
    url = f"http://127.0.0.1:{port}"
    print(f"Started successfully. Open: {url}")
    app.launch(server_name="127.0.0.1", server_port=port, inbrowser=True, share=False)
