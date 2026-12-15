#!/usr/bin/env python3
"""
Usage:
  - Run without args to pick folders via GUI dialogs (Windows/tkinter).
  - Or use CLI: python GetHash.py --folder "C:\\path\\to\\folder" [--archive "C:\\archived"] [--parallel] [--throttle 4] [--buffer-kb 2048]

This script computes a CRC32 value using ntdll.RtlComputeCrc32 on Windows (falls back to zlib.crc32 on other platforms),
renames PDF files by appending an 8-digit hex CRC, and optionally copies matching archived files into an ExistingFiles folder
and removes the original working files that match.
"""

from __future__ import annotations
import os
import sys
import argparse
import ctypes
import json
import shutil
import re
import uuid
from pathlib import Path
from typing import List, Dict
import concurrent.futures

try:
    import tkinter as tk
    from tkinter import filedialog
except Exception:
    tk = None
    filedialog = None

HEX_RE = re.compile(r"\b[a-fA-F0-9]{8}\b")
EXISTING_FILES_CONFIG = Path(__file__).resolve().parent.parent / "settings.json"

def pick_folder(title: str, initialdir: str | None = None) -> str | None:
    if tk is None or filedialog is None:
        return None
    root = tk.Tk()
    root.withdraw()
    return filedialog.askdirectory(title=title, initialdir=initialdir or os.path.expanduser("~"))


def read_existing_files_path(config_path: Path = EXISTING_FILES_CONFIG) -> Path:
    try:
        settings: object = json.loads(config_path.read_text(encoding="utf-8"))
    except OSError as error:
        raise ValueError(f"Could not read settings '{config_path}': {error}") from error
    except json.JSONDecodeError as error:
        raise ValueError(f"Invalid JSON in settings '{config_path}': {error}") from error

    if not isinstance(settings, dict):
        raise ValueError(f"Settings file must contain a JSON object: {config_path}")
    configured_path = settings.get("archive_folder", settings.get("existing_files_folder"))
    if not isinstance(configured_path, str) or not configured_path.strip():
        raise ValueError(
            f"Settings must contain a non-empty 'archive_folder': {config_path}"
        )

    archive_path = Path(configured_path.strip()).expanduser()
    if not archive_path.is_absolute():
        archive_path = config_path.parent / archive_path
    return archive_path


class CRC32Computer:
    def __init__(self, use_windows_native: bool = True):
        self.use_windows_native = use_windows_native and sys.platform == "win32"
        if self.use_windows_native:
            ntdll = ctypes.windll.ntdll
            self._fn = ntdll.RtlComputeCrc32
            self._fn.argtypes = [ctypes.c_uint32, ctypes.c_void_p, ctypes.c_size_t]
            self._fn.restype = ctypes.c_uint32

    def compute_file(self, path: Path, buffer_kb: int = 2048) -> str:
        if self.use_windows_native:
            return self._compute_file_windows(path, buffer_kb)
        else:
            return self._compute_file_zlib(path, buffer_kb)

    def _compute_file_windows(self, path: Path, buffer_kb: int) -> str:
        crc = 0
        bufsize = buffer_kb * 1024
        with path.open("rb") as f:
            while True:
                chunk = f.read(bufsize)
                if not chunk:
                    break
                # create a buffer and keep it alive for the call
                buf = ctypes.create_string_buffer(chunk, len(chunk))
                addr = ctypes.c_void_p(ctypes.addressof(buf))
                crc = self._fn(ctypes.c_uint32(crc), addr, ctypes.c_size_t(len(chunk)))
        return f"{crc:08X}"

    def _compute_file_zlib(self, path: Path, buffer_kb: int) -> str:
        import zlib
        crc = 0
        bufsize = buffer_kb * 1024
        with path.open("rb") as f:
            while True:
                chunk = f.read(bufsize)
                if not chunk:
                    break
                crc = zlib.crc32(chunk, crc) & 0xFFFFFFFF
        return f"{crc:08X}"

def filename_has_crc32(name: str) -> bool:
    return bool(HEX_RE.search(name))

def process_file(path: Path, crc_computer: CRC32Computer, buffer_kb: int, verbose: bool = False):
    try:
        if not path.exists() or not path.is_file():
            if verbose:
                print(f"Skipping missing file: {path}")
            return None
        if filename_has_crc32(path.name):
            if verbose:
                print(f"Already has CRC, skipping: {path}")
            return None
        hash8 = crc_computer.compute_file(path, buffer_kb)
        new_name = f"{path.stem} {hash8}{path.suffix}"
        new_path = path.with_name(new_name)
        if path.resolve() != new_path.resolve():
            if new_path.exists():
                # avoid overwrite
                new_path = path.with_name(f"{path.stem}_{uuid.uuid4().hex[:8]}{path.suffix}")
            path.rename(new_path)
            if verbose:
                print(f"Renamed: {path} -> {new_path}")
        return {"FullName": str(new_path), "Hash": hash8}
    except Exception as e:
        print(f"Failed to process file '{path}': {e}")
        return None

def copy_matching_archived_files(working_folder: Path, archived_folder: Path, processed_files: List[Dict[str, str]], verbose: bool = False) -> set[Path]:
    try:
        if not archived_folder.is_dir():
            raise NotADirectoryError(
                f"Archived files path is not a folder: '{archived_folder}'"
            )
    except OSError as e:
        raise OSError(
            f"Cannot access archived files folder '{archived_folder}': {e}"
        ) from e

    existing_files_folder = working_folder / "ExistingFiles"

    hash_to_files: Dict[str, List[str]] = {}
    for item in processed_files:
        if item and item.get("Hash"):
            hash_to_files.setdefault(item["Hash"].upper(), []).append(item["FullName"])

    if not hash_to_files:
        if verbose:
            print("No processed files with CRC32 hashes to compare against archived files.")
        return set()

    def raise_walk_error(error: OSError) -> None:
        raise error

    archive_matches: Dict[str, List[Path]] = {}
    for root, _, filenames in os.walk(archived_folder, onerror=raise_walk_error):
        for filename in filenames:
            archive_path = Path(root) / filename
            name = archive_path.name
            for hashv in list(hash_to_files.keys()):
                if re.search(
                    rf"(?<![A-Z0-9]){re.escape(hashv)}(?![A-Z0-9])",
                    name,
                    re.IGNORECASE,
                ):
                    archive_matches.setdefault(hashv, []).append(archive_path)
                    break

    matched_files: set[Path] = set()
    for hashv, matches in archive_matches.items():
        quantity_match = re.search(
            r"(?<![A-Za-z0-9])\d+tk(?![A-Za-z0-9])",
            Path(hash_to_files[hashv][0]).stem,
            re.IGNORECASE,
        )
        quantity_suffix = f" {quantity_match.group(0)}" if quantity_match else ""
        existing_files_folder.mkdir(parents=True, exist_ok=True)
        for archive_path in matches:
            dest = existing_files_folder / (
                f"{archive_path.stem}{quantity_suffix}{archive_path.suffix}"
            )
            if dest.exists() or dest.is_symlink():
                dest = existing_files_folder / (
                    f"{archive_path.stem}{quantity_suffix}_{uuid.uuid4().hex[:8]}"
                    f"{archive_path.suffix}"
                )
            shutil.copy2(archive_path, dest)
            if verbose:
                print(f"Copied existing archived file '{archive_path.name}' to '{dest}'")
        for wf in hash_to_files[hashv]:
            p = Path(wf)
            p.unlink()
            matched_files.add(p)
            if verbose:
                print(f"Deleted working file with matching CRC32: '{wf}'")
    return matched_files


def check_saved_files(
    files: list[Path], output_directory: Path, archived_folder: Path
) -> None:
    if not files:
        return
    output_path = output_directory.resolve()
    archive_path = archived_folder.resolve()
    if output_path.is_relative_to(archive_path) or archive_path.is_relative_to(output_path):
        raise ValueError("The attachment and archive folders must not overlap.")
    if (output_directory / "ExistingFiles").is_symlink():
        raise ValueError("The ExistingFiles folder must not be a symbolic link.")

    crc = CRC32Computer()
    processed: List[Dict[str, str]] = []
    for path in dict.fromkeys(files):
        if not path.resolve().is_relative_to(output_path) or not path.is_file():
            raise ValueError(f"Saved file is not a file inside the output folder: {path}")
        hash_value = crc.compute_file(path)
        processed.append({"FullName": str(path), "Hash": hash_value})
        print(f"CRC32: {path.name} = {hash_value}")
    matched_files = copy_matching_archived_files(
        output_directory, archived_folder, processed, verbose=True
    )
    for item in processed:
        path = Path(item["FullName"])
        hash_value = item["Hash"]
        if path in matched_files:
            continue
        if re.search(
            rf"(?<![A-Z0-9]){re.escape(hash_value)}(?![A-Z0-9])",
            path.name,
            re.IGNORECASE,
        ):
            print(f"CRC32: no archive match; filename already contains {hash_value}")
            continue
        destination = path.with_name(f"{path.stem} {hash_value}{path.suffix}")
        index = 2
        while destination.exists() or destination.is_symlink():
            destination = path.with_name(
                f"{path.stem} {hash_value} ({index}){path.suffix}"
            )
            index += 1
        path.rename(destination)
        print(f"CRC32: no archive match; saved as {destination.name}")

def main():
    parser = argparse.ArgumentParser(description="Append CRC32 hash to PDF filenames in a folder")
    parser.add_argument(
        "paths",
        nargs="*",
        help="PDF files and/or folders to process (folders are searched recursively)",
    )
    parser.add_argument("--folder", "-f", help="Source folder (recursive)")
    parser.add_argument("--archive", "-a", help="Archived files folder to search and copy matches")
    parser.add_argument("--parallel", action="store_true", help="Enable parallel processing (threads)")
    parser.add_argument("--throttle", type=int, default=4, help="Max parallel workers")
    parser.add_argument("--buffer-kb", type=int, default=2048, help="Read buffer size in KB")
    parser.add_argument("--verbose", "-v", action="store_true")
    args = parser.parse_args()

    paths = [Path(path) for path in args.paths]
    if args.folder:
        paths.append(Path(args.folder))
    if not paths:
        # default initial directory to the folder where this script is located
        script_dir = Path(__file__).resolve().parent.parent
        picked = pick_folder('Select the source folder containing files to rename', initialdir=str(script_dir))
        if not picked:
            print('No source folder selected.')
            sys.exit(1)
        paths.append(Path(picked))

    files_to_process: list[Path] = []
    errors = 0
    for path in paths:
        if not path.exists():
            print(f"Path does not exist: {path}")
            errors += 1
        elif path.is_dir():
            files_to_process.extend(path.rglob("*.pdf"))
        elif path.is_file():
            files_to_process.append(path)
        else:
            print(f"Not a file or folder: {path}")
            errors += 1

    unique_files = {path.resolve(): path for path in files_to_process}
    files_to_process = list(unique_files.values())
    if not files_to_process:
        print("No files to process.")
        sys.exit(1 if errors else 0)

    processed: List[Dict[str, str]] = []

    crc = CRC32Computer(use_windows_native=True)

    if args.parallel:
        with concurrent.futures.ThreadPoolExecutor(max_workers=args.throttle) as ex:
            futures = [ex.submit(process_file, p, crc, args.buffer_kb, args.verbose) for p in files_to_process]
            for fut in concurrent.futures.as_completed(futures):
                res = fut.result()
                if res:
                    processed.append(res)
    else:
        for p in files_to_process:
            res = process_file(p, crc, args.buffer_kb, args.verbose)
            if res:
                processed.append(res)

    try:
        archived = Path(args.archive) if args.archive else read_existing_files_path()
    except (OSError, ValueError) as e:
        print(f"Failed to load existing-files settings: {e}", file=sys.stderr)
        sys.exit(1)

    working_folder = next(
        (path for path in paths if path.is_dir()),
        files_to_process[0].parent,
    )
    try:
        copy_matching_archived_files(
            working_folder, archived, processed, verbose=args.verbose
        )
    except OSError as e:
        print(f"Failed to search/copy archived files: {e}", file=sys.stderr)
        sys.exit(1)

    if errors:
        sys.exit(1)

if __name__ == '__main__':
    main()
