#!/usr/bin/env python3
"""Save Outlook message attachments and add order quantities to PDF filenames."""
from __future__ import annotations

import argparse
import base64
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import unicodedata
import zipfile
from collections import defaultdict
from dataclasses import dataclass
from difflib import SequenceMatcher
from email import policy
from email.message import Message as EmailMessage
from email.parser import BytesParser
from io import BytesIO
from pathlib import Path
from typing import Any, Callable, Literal, cast
from urllib.parse import parse_qs, unquote, urlsplit
from urllib.request import Request, urlopen
from zipfile import BadZipFile, ZipFile

import extract_msg
from openpyxl import load_workbook
from openpyxl.utils.exceptions import InvalidFileException

from .files.archive_utils import ARCHIVE_SUFFIXES, extract_archives
from .files.get_pdf_hash import check_saved_files, read_existing_files_path
from .messages.attachments import (
    extract_message_attachments,
    is_inline_msg_attachment,
    iter_eml_attachments,
)
from .quantity import load_quantity_settings, parse_integer_quantity
from .start_project import (
    is_downloadable_file,
    load_settings,
    project_folder_for_message,
    relative_project_path,
)


OVERLAY_PATTERN = re.compile(r"^(.*?)\s+\(OVERLAY\s+(.+?)\)\s*$", re.IGNORECASE)
LETTER_NUMBER_PATTERN = re.compile(r"\blk\d+\b", re.IGNORECASE)
QUANTITY_SETTINGS_FILE = Path(__file__).with_name("settings.json")
NETWORK_PATH_PATTERN = re.compile(
    r"""(?<!\w)(\\\\[^\\/\r\n<>"']+(?:\\[^\\/\r\n<>"']+)+)"""
)
_SHELL_LINK_INTEROP = r"""
using System;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
using System.Text;

public static class UnicodeShellLink {
    [ComImport, Guid("000214F9-0000-0000-C000-000000000046"),
     InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    private interface IShellLinkW {
        void GetPath([Out, MarshalAs(UnmanagedType.LPWStr)] StringBuilder file, int maxPath, IntPtr findData, uint flags);
        void GetIDList(out IntPtr idList);
        void SetIDList(IntPtr idList);
        void GetDescription([Out, MarshalAs(UnmanagedType.LPWStr)] StringBuilder name, int maxName);
        void SetDescription([MarshalAs(UnmanagedType.LPWStr)] string name);
        void GetWorkingDirectory([Out, MarshalAs(UnmanagedType.LPWStr)] StringBuilder directory, int maxPath);
        void SetWorkingDirectory([MarshalAs(UnmanagedType.LPWStr)] string directory);
        void GetArguments([Out, MarshalAs(UnmanagedType.LPWStr)] StringBuilder arguments, int maxPath);
        void SetArguments([MarshalAs(UnmanagedType.LPWStr)] string arguments);
        void GetHotkey(out short hotkey);
        void SetHotkey(short hotkey);
        void GetShowCmd(out int showCommand);
        void SetShowCmd(int showCommand);
        void GetIconLocation([Out, MarshalAs(UnmanagedType.LPWStr)] StringBuilder path, int maxPath, out int iconIndex);
        void SetIconLocation([MarshalAs(UnmanagedType.LPWStr)] string path, int iconIndex);
        void SetRelativePath([MarshalAs(UnmanagedType.LPWStr)] string path, uint reserved);
        void Resolve(IntPtr window, uint flags);
        void SetPath([MarshalAs(UnmanagedType.LPWStr)] string path);
    }

    public static void Create(string targetPath, string linkPath) {
        object instance = Activator.CreateInstance(
            Type.GetTypeFromCLSID(new Guid("00021401-0000-0000-C000-000000000046")));
        try {
            IShellLinkW link = (IShellLinkW)instance;
            link.SetPath(targetPath);
            link.SetWorkingDirectory(targetPath);
            ((IPersistFile)instance).Save(linkPath, true);
        } finally {
            Marshal.ReleaseComObject(instance);
        }
    }
}
"""
URL_PATTERN = re.compile(r"""https?://[^\s<>"']+""", re.IGNORECASE)
WETRANSFER_PATH_PATTERN = re.compile(
    r"^/downloads/([^/]+)/([^/]+)/([^/]+)/?$",
    re.IGNORECASE,
)
GOOGLE_DRIVE_FILE_PATTERN = re.compile(r"/file/d/([^/]+)", re.IGNORECASE)
DROPBOX_PATH_PATTERN = re.compile(
    r"^/(?:s/[^/]+(?:/[^/]+)?|scl/(?:fi|fo)/[^/]+/[^/]+|sh/[^/]+/[^/]+)(?:/.*)?$",
    re.IGNORECASE,
)
SHAREPOINT_SHARING_PATH_PATTERN = re.compile(r"^/:[a-z]:/(?:g|s)/", re.IGNORECASE)
ONEDRIVE_PERSONAL_PATH_PATTERN = re.compile(r"^/personal/[^/]+/", re.IGNORECASE)
ESKARO_SUBJECT_PATTERN = re.compile(
    r"^\s*\d{7}(?!\d)\s*(?:[-–—]\s*)?eskaro\b",
    re.IGNORECASE,
)
FUZZY_MATCH_MIN_SCORE = 0.88
FUZZY_MATCH_MIN_MARGIN = 0.08
FUZZY_SUGGESTION_MIN_SCORE = 0.72


@dataclass(frozen=True)
class OrderLine:
    quantity: int
    names: tuple[str, ...]
    line_number: int
    item_code: str | None = None
    manual_only: bool = False


@dataclass(frozen=True)
class QuantityPatterns:
    prefix: re.Pattern[str]
    suffix: re.Pattern[str]
    filename_suffix: re.Pattern[str]
    destination: str


OrderSelection = int | Literal["skip"] | None


def is_eskaro_message(subject: str) -> bool:
    return ESKARO_SUBJECT_PATTERN.match(subject) is not None


def load_quantity_patterns(settings_path: Path) -> QuantityPatterns:
    destination, source = load_quantity_settings(settings_path)
    quantity_pattern = rf"(?:\d+\s*[x×]\s*)?(?:{source.pattern})"
    return QuantityPatterns(
        prefix=re.compile(
            rf"^\s*{quantity_pattern}\s*(?P<description>.*?)\s*$",
            re.IGNORECASE,
        ),
        suffix=re.compile(
            rf"^\s*(?P<description>.*?)\s*[-:–]?\s*{quantity_pattern}\s*[.!]?\s*$",
            re.IGNORECASE,
        ),
        filename_suffix=re.compile(
            rf"[-_]{quantity_pattern}$",
            re.IGNORECASE,
        ),
        destination=destination,
    )


def normalize_name(value: str) -> str:
    value = unicodedata.normalize("NFKD", value)
    value = "".join(character for character in value if not unicodedata.combining(character))
    return re.sub(r"[^a-z0-9]", "", value.casefold())


def fuzzy_name_similarity(first: str, second: str) -> float:
    normalized_first = normalize_name(first)
    normalized_second = normalize_name(second)
    if min(len(normalized_first), len(normalized_second)) < 8:
        return 0.0
    return SequenceMatcher(
        None,
        normalized_first,
        normalized_second,
        autojunk=False,
    ).ratio()


def product_name_similarity(first: str, second: str) -> float:
    return max(
        fuzzy_name_similarity(first, second),
        fuzzy_name_similarity(
            LETTER_NUMBER_PATTERN.sub("", first),
            LETTER_NUMBER_PATTERN.sub("", second),
        ),
    )


def base_pdf_stem(path: Path, patterns: QuantityPatterns) -> str:
    return patterns.filename_suffix.sub("", path.stem)


def parse_order_lines(
    body: str, patterns: QuantityPatterns, *, include_totals: bool = False
) -> list[OrderLine]:
    orders: list[OrderLine] = []
    for line_number, text in enumerate(body.splitlines(), start=1):
        prefix_match = patterns.prefix.fullmatch(text)
        suffix_match = (
            patterns.suffix.fullmatch(text) if prefix_match is None else None
        )
        if prefix_match is not None:
            quantity = parse_integer_quantity(prefix_match.group("quantity"))
            description = prefix_match.group("description").strip()
        elif suffix_match is not None:
            description = suffix_match.group("description").strip(" \t-:–")
            quantity = parse_integer_quantity(suffix_match.group("quantity"))
        else:
            continue

        is_total = bool(
            re.match(r"^(?:kokku|sum|total)\b", description, re.IGNORECASE)
        )
        if not include_totals and is_total:
            continue
        manual_only = not description or is_total
        if not description:
            description = f"message line {line_number}"
        overlay_match = OVERLAY_PATTERN.fullmatch(description)
        names = (
            (overlay_match.group(1).strip(), f"OVERLAY {overlay_match.group(2).strip()}")
            if overlay_match is not None
            else (description,)
        )
        if quantity > 0 and all(names):
            orders.append(OrderLine(quantity, names, line_number, manual_only=manual_only))
    return orders


def parse_workbook_order_lines(
    source: Path | bytes,
    filename: str | None = None,
) -> list[OrderLine]:
    path = source if isinstance(source, Path) else Path(filename or "Excel attachment")
    workbook_source = source if isinstance(source, Path) else BytesIO(source)
    try:
        workbook = load_workbook(workbook_source, read_only=True, data_only=True)
    except (OSError, ValueError, BadZipFile, InvalidFileException) as error:
        raise ValueError(f"Could not read Excel order file '{path}': {error}") from error

    orders: list[OrderLine] = []
    try:
        for worksheet in workbook.worksheets:
            header_row = 0
            columns: dict[str, int] = {}
            for row_number, values in enumerate(
                worksheet.iter_rows(min_row=1, max_row=min(worksheet.max_row or 1, 30), values_only=True),
                start=1,
            ):
                normalized = {
                    re.sub(r"[^a-z0-9]", "", str(value).casefold()): index
                    for index, value in enumerate(values)
                    if value is not None
                }
                item_column = normalized.get("item")
                description_column = normalized.get("productdescription")
                quantity_column = normalized.get("quantity")
                if (
                    item_column is not None
                    and description_column is not None
                    and quantity_column is not None
                ):
                    header_row = row_number
                    columns = {
                        "item": item_column,
                        "description": description_column,
                        "quantity": quantity_column,
                    }
                    break

            if not header_row:
                continue

            for row_number, values in enumerate(
                worksheet.iter_rows(min_row=header_row + 1, values_only=True),
                start=header_row + 1,
            ):
                if max(columns.values()) >= len(values):
                    continue
                item = values[columns["item"]]
                description = values[columns["description"]]
                quantity_value = values[columns["quantity"]]
                if item is None or description is None or quantity_value is None:
                    continue
                if (
                    isinstance(quantity_value, bool)
                    or not isinstance(quantity_value, (int, float))
                ):
                    raise ValueError(
                        f"Invalid quantity in '{path}', sheet '{worksheet.title}', "
                        f"row {row_number}: {quantity_value!r}."
                    )
                try:
                    quantity = int(quantity_value)
                except (TypeError, ValueError) as error:
                    raise ValueError(
                        f"Invalid quantity in '{path}', sheet '{worksheet.title}', "
                        f"row {row_number}: {quantity_value!r}."
                    ) from error
                if quantity <= 0 or quantity != quantity_value:
                    raise ValueError(
                        f"Invalid quantity in '{path}', sheet '{worksheet.title}', "
                        f"row {row_number}: {quantity_value!r}."
                    )
                orders.append(
                    OrderLine(
                        quantity=quantity,
                        names=(str(description).strip(),),
                        line_number=row_number,
                        item_code=str(item).strip(),
                    )
                )
    finally:
        workbook.close()

    if not orders:
        raise ValueError(
            f"No Excel order rows with Item, Product / Description, and Quantity "
            f"columns were found in '{path}'."
        )
    return orders


def find_pdf(
    name: str,
    pdfs: list[Path],
    patterns: QuantityPatterns,
    item_code: str | None = None,
) -> Path | None:
    if item_code:
        item_number = item_code.casefold()
        code_matches = [
            pdf
            for pdf in pdfs
            if item_number in base_pdf_stem(pdf, patterns).casefold()
        ]
        if len(code_matches) == 1:
            return code_matches[0]
        if code_matches:
            return None

    normalized = normalize_name(name)
    exact = [
        pdf for pdf in pdfs if normalize_name(base_pdf_stem(pdf, patterns)) == normalized
    ]
    if len(exact) == 1:
        return exact[0]
    if len(exact) > 1:
        return None

    without_page = normalize_name(LETTER_NUMBER_PATTERN.sub("", name))
    fallback = [
        pdf
        for pdf in pdfs
        if normalize_name(LETTER_NUMBER_PATTERN.sub("", base_pdf_stem(pdf, patterns)))
        == without_page
    ]
    if len(fallback) == 1:
        return fallback[0]

    fuzzy_matches = sorted(
        [
            (product_name_similarity(name, base_pdf_stem(pdf, patterns)), pdf)
            for pdf in pdfs
        ],
        key=lambda match: match[0],
    )
    if fuzzy_matches:
        best_score, best_pdf = fuzzy_matches[-1]
        runner_up_score = fuzzy_matches[-2][0] if len(fuzzy_matches) > 1 else 0.0
        if (
            best_score >= FUZZY_MATCH_MIN_SCORE
            and best_score - runner_up_score >= FUZZY_MATCH_MIN_MARGIN
        ):
            print(
                f"Fuzzy match ({best_score:.0%}): {name} -> {best_pdf.name}"
            )
            return best_pdf
    return None


def possible_order_matches(
    pdf: Path,
    unmatched: dict[int, tuple[OrderLine, str]],
    patterns: QuantityPatterns,
) -> set[int]:
    raw_filename = base_pdf_stem(pdf, patterns)
    filename = normalize_name(raw_filename)
    if not filename:
        return set()

    suffix_matches = {
        row_id
        for row_id, (_, name) in unmatched.items()
        if (normalized := normalize_name(name)) and filename.endswith(normalized)
    }
    if suffix_matches:
        return suffix_matches
    substring_matches = {
        row_id
        for row_id, (_, name) in unmatched.items()
        if (normalized := normalize_name(name)) and normalized in filename
    }
    if substring_matches:
        return substring_matches

    fuzzy_scores = {
        row_id: product_name_similarity(raw_filename, name)
        for row_id, (_, name) in unmatched.items()
    }
    if not fuzzy_scores:
        return set()
    best_score = max(fuzzy_scores.values())
    if best_score < FUZZY_SUGGESTION_MIN_SCORE:
        return set()
    return {
        row_id
        for row_id, score in fuzzy_scores.items()
        if best_score - score < FUZZY_MATCH_MIN_MARGIN
    }


def choose_order_for_pdf(
    pdf: Path,
    unmatched: dict[int, tuple[OrderLine, str]],
    prompt: Callable[[str], str] = input,
    patterns: QuantityPatterns | None = None,
) -> OrderSelection:
    if patterns is None:
        patterns = load_quantity_patterns(QUANTITY_SETTINGS_FILE)
    possible_matches = possible_order_matches(pdf, unmatched, patterns)
    print(f"\nUnmatched PDF: {pdf.name}")
    print("Unmatched order rows:")
    row_ids = list(unmatched)
    for number, row_id in enumerate(row_ids, start=1):
        order, name = unmatched[row_id]
        marker = " [filename candidate]" if row_id in possible_matches else ""
        print(
            f"  {number}. {order.quantity} {patterns.destination} - {name} "
            f"(message line {order.line_number}){marker}"
        )

    while True:
        try:
            answer = prompt(
                "Enter the matching number, or press Enter or S to skip this file: "
            ).strip()
        except EOFError:
            return None
        if not answer or answer.casefold() in {"s", "skip"}:
            return "skip"
        if answer.isdecimal() and 1 <= int(answer) <= len(row_ids):
            return row_ids[int(answer) - 1]
        if row_ids:
            print(f"Enter a number from 1 to {len(row_ids)}, or press Enter or S to skip.")
        else:
            print("No order rows remain; press Enter or S to skip this file.")


def locate_message(path: Path) -> Path:
    if path.is_file():
        if path.suffix.lower() not in {".msg", ".eml"}:
            raise ValueError(f"Expected a .msg or .eml file or a folder: {path}")
        return path
    if not path.is_dir():
        raise FileNotFoundError(f"Path does not exist: {path}")

    messages = sorted(
        (
            child for child in path.iterdir()
            if child.is_file() and child.suffix.lower() in {".msg", ".eml"}
        ),
        key=lambda child: child.name.casefold(),
    )
    if len(messages) != 1:
        raise ValueError(
            f"Expected exactly one .msg or .eml file in '{path}', found {len(messages)}."
        )
    return messages[0]


def attachment_filename(attachment: object, index: int) -> str:
    get_filename = getattr(attachment, "getFilename", None)
    filename = get_filename() if callable(get_filename) else None
    filename = filename or f"attachment-{index}"
    filename = str(filename).replace("\\", "/").rsplit("/", maxsplit=1)[-1].strip()
    filename = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", filename).rstrip(" .")
    return filename or f"attachment-{index}"


def safe_pdf_filename(value: str) -> str:
    filename = value.replace("\\", "/").rsplit("/", maxsplit=1)[-1].strip()
    filename = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", filename).rstrip(" .")
    if not filename or Path(filename).suffix.casefold() != ".pdf":
        raise ValueError(f"Not a valid PDF filename: {value!r}")
    return filename


def safe_file_filename(value: str) -> str:
    filename = value.replace("\\", "/").rsplit("/", maxsplit=1)[-1].strip()
    filename = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", filename).rstrip(" .")
    if not filename or filename in {".", ".."}:
        raise ValueError(f"Not a valid filename: {value!r}")
    return filename


def available_path(directory: Path, filename: str, reserved: set[Path]) -> Path:
    destination = directory / filename
    index = 2
    while destination.exists() or destination in reserved:
        destination = directory / f"{Path(filename).stem} ({index}){Path(filename).suffix}"
        index += 1
    return destination


def save_attachments(
    message: extract_msg.Message,
    directory: Path,
    dry_run: bool,
) -> tuple[list[Path], dict[Path, bytes]]:
    attachments: list[Path] = []
    workbook_data: dict[Path, bytes] = {}
    reserved: set[Path] = set()
    for index, attachment in enumerate(message.attachments, start=1):
        if is_inline_msg_attachment(message, attachment):
            continue
        filename = attachment_filename(attachment, index)
        suffix = Path(filename).suffix.casefold()
        destination = available_path(
            directory, filename, reserved
        )
        reserved.add(destination)
        if dry_run:
            print(f"Would save attachment: {destination.name}")
            if suffix in {".xlsx", ".xlsm"}:
                workbook_data[destination] = cast(Any, attachment).data
        else:
            _, saved_path = cast(Any, attachment).save(
                customPath=str(directory),
                customFilename=destination.name,
                extractEmbedded=True,
            )
            destination = Path(saved_path)
            print(f"Saved attachment: {destination.name}")
        attachments.append(destination)
    return attachments, workbook_data


def network_paths_from_body(body: str) -> list[Path]:
    paths: list[Path] = []
    seen: set[str] = set()
    body = re.sub(r"[ \t]*<file://[^>]+>[ \t]*", " ", body, flags=re.IGNORECASE)
    for match in NETWORK_PATH_PATTERN.finditer(body):
        value = match.group(1).rstrip(".,;:")
        key = value.casefold()
        if key not in seen:
            paths.append(Path(value))
            seen.add(key)
    return paths


def external_download_links_from_body(
    body: str,
    download_file_types: list[str] | None = None,
) -> list[str]:
    if download_file_types is None:
        settings = load_settings()
        download_file_types = cast(list[str], settings["save_attachment_types"])
    links: list[str] = []
    seen: set[str] = set()
    for match in URL_PATTERN.finditer(body):
        link = match.group(0).rstrip(".,;:)]}")
        parsed = urlsplit(link)
        hostname = (parsed.hostname or "").casefold()
        is_special_download = (
            is_wetransfer_transfer_url(parsed)
            or is_google_drive_file_url(parsed)
            or is_dropbox_file_url(parsed)
            or is_onedrive_file_url(parsed)
        )
        extension = Path(unquote(parsed.path)).suffix.casefold()
        if not is_special_download and not is_downloadable_file(
            extension,
            download_file_types,
        ):
            continue
        key = (
            f"{hostname}{parsed.path.split('/view', maxsplit=1)[0]}"
            if is_special_download
            else link.casefold()
        )
        if key not in seen:
            links.append(link)
            seen.add(key)
    return links


def is_wetransfer_transfer_url(parsed: Any) -> bool:
    hostname = (parsed.hostname or "").casefold()
    return hostname == "we.tl" or (
        (
            hostname == "wetransfer.com"
            or hostname.endswith(".wetransfer.com")
        )
        and WETRANSFER_PATH_PATTERN.fullmatch(parsed.path) is not None
    )


def is_google_drive_file_url(parsed: Any) -> bool:
    hostname = (parsed.hostname or "").casefold().rstrip(".")
    if parsed.scheme.casefold() != "https" or hostname not in {
        "drive.google.com",
        "docs.google.com",
    }:
        return False
    return GOOGLE_DRIVE_FILE_PATTERN.search(parsed.path) is not None or (
        parsed.path.casefold() in {"/open", "/uc", "/download"}
        and "id" in parse_qs(parsed.query)
    )


def is_dropbox_file_url(parsed: Any) -> bool:
    hostname = (parsed.hostname or "").casefold().rstrip(".")
    return (
        parsed.scheme.casefold() == "https"
        and (
            hostname in {"dropbox.com", "db.tt"}
            or hostname.endswith(".dropbox.com")
        )
        and (
            hostname == "db.tt"
            or DROPBOX_PATH_PATTERN.match(parsed.path) is not None
        )
    )


def is_onedrive_file_url(parsed: Any) -> bool:
    hostname = (parsed.hostname or "").casefold().rstrip(".")
    if parsed.scheme.casefold() != "https":
        return False
    if hostname in {"1drv.ms", "onedrive.live.com"}:
        return bool(parsed.path.strip("/")) or bool(parsed.query)
    if not (
        hostname.endswith(".sharepoint.com")
        or hostname.endswith(".sharepointonline.com")
    ):
        return False
    return (
        SHAREPOINT_SHARING_PATH_PATTERN.match(parsed.path) is not None
        or ONEDRIVE_PERSONAL_PATH_PATTERN.match(parsed.path) is not None
    )


def download_external_file(
    link: str,
    directory: Path,
    dry_run: bool,
    download_file_types: list[str] | None = None,
) -> tuple[list[Path], list[Path]]:
    if download_file_types is None:
        settings = load_settings()
        download_file_types = cast(list[str], settings["save_attachment_types"])
    parsed = urlsplit(link)
    hostname = (parsed.hostname or "").casefold()
    if dry_run:
        print(f"Would download external file: {hostname}")
        return [], []

    directory.mkdir(parents=True, exist_ok=True)
    request = Request(link, headers={"User-Agent": "Mozilla/5.0"})
    with urlopen(request, timeout=120) as response:
        disposition = EmailMessage()
        disposition["content-disposition"] = response.headers.get(
            "Content-Disposition", ""
        )
        filename = disposition.get_filename()
        if not filename:
            filename = Path(unquote(urlsplit(response.geturl()).path)).name
        filename = safe_file_filename(filename or "download")
        if not is_downloadable_file(filename, download_file_types):
            url_filename = safe_file_filename(
                Path(unquote(parsed.path)).name or "download"
            )
            if not is_downloadable_file(url_filename, download_file_types):
                raise ValueError(
                    f"Downloaded file type is not enabled: {Path(filename).suffix}"
                )
            filename = url_filename
        descriptor, temporary_name = tempfile.mkstemp(
            prefix=".download-",
            suffix=".tmp",
            dir=directory,
        )
        total_bytes = 0
        try:
            with os.fdopen(descriptor, "wb") as downloaded:
                while True:
                    chunk = response.read(1024 * 1024)
                    if not chunk:
                        break
                    downloaded.write(chunk)
                    total_bytes += len(chunk)

            temporary_path = Path(temporary_name)
            if total_bytes == 0:
                raise ValueError(f"External download was empty: {hostname}")

            reserved: set[Path] = set()
            downloaded_files: list[Path] = []
            downloaded_pdfs: list[Path] = []
            with temporary_path.open("rb") as downloaded:
                signature = downloaded.read(5)

            if zipfile_is_valid(temporary_path):
                archive_destination = available_path(
                    directory,
                    filename
                    if Path(filename).suffix.casefold() in ARCHIVE_SUFFIXES
                    else f"{Path(filename).stem}.zip",
                    reserved,
                )
                reserved.add(archive_destination)
                temporary_path.replace(archive_destination)
                downloaded_files.append(archive_destination)
            else:
                destination = available_path(directory, filename, reserved)
                if Path(filename).suffix.casefold() == ".pdf" and signature != b"%PDF-":
                    raise ValueError(f"Downloaded file is not a PDF: {hostname}")
                temporary_path.replace(destination)
                downloaded_files.append(destination)
                if destination.suffix.casefold() == ".pdf":
                    downloaded_pdfs.append(destination)
                print(f"Downloaded file from external link: {destination.name}")

            return downloaded_pdfs, downloaded_files
        finally:
            Path(temporary_name).unlink(missing_ok=True)


def zipfile_is_valid(path: Path) -> bool:
    try:
        return zipfile.is_zipfile(path)
    except OSError:
        return False


def run_download_helper(
    downloader: Path,
    links: list[str],
    output_dir: Path,
    download_file_types: list[str],
    dry_run: bool,
) -> tuple[int, list[Path]]:
    if not downloader.is_file():
        raise FileNotFoundError(f"Download helper not found: {downloader}")

    with tempfile.TemporaryDirectory(prefix="start-project-download-") as directory:
        temporary_directory = Path(directory)
        command = [
            sys.executable,
            str(downloader),
            "--output-dir",
            str(temporary_directory),
        ]
        if dry_run:
            command.append("--dry-run")
        command.extend(links)
        result = subprocess.run(command, check=False)
        if result.returncode != 0 or dry_run:
            return result.returncode, []

        downloaded: list[Path] = []
        reserved: set[Path] = set()
        for path in sorted(temporary_directory.rglob("*")):
            if (
                not path.is_file()
                or not is_downloadable_file(path.name, download_file_types)
            ):
                continue
            destination = available_path(
                output_dir,
                safe_file_filename(path.name),
                reserved,
            )
            reserved.add(destination)
            output_dir.mkdir(parents=True, exist_ok=True)
            shutil.move(str(path), str(destination))
            downloaded.append(destination)
        return result.returncode, downloaded


def download_links(
    links: list[str],
    output_dir: Path,
    download_file_types: list[str],
    dry_run: bool,
) -> tuple[int, list[Path]]:
    grouped_links = (
        (
            "get_pdf_from_we_transfer.py",
            [link for link in links if is_wetransfer_transfer_url(urlsplit(link))],
            "WeTransfer",
        ),
        (
            "get_pdf_from_google_drive.py",
            [link for link in links if is_google_drive_file_url(urlsplit(link))],
            "Google Drive",
        ),
        (
            "get_pdf_from_dropbox.py",
            [link for link in links if is_dropbox_file_url(urlsplit(link))],
            "Dropbox",
        ),
        (
            "get_pdf_from_one_drive.py",
            [link for link in links if is_onedrive_file_url(urlsplit(link))],
            "OneDrive",
        ),
    )
    downloaded: list[Path] = []
    special_links: set[str] = set()
    for downloader_name, provider_links, provider_name in grouped_links:
        if not provider_links:
            continue
        special_links.update(provider_links)
        downloader = Path(__file__).resolve().parent / "downloads" / downloader_name
        print(
            f"Routing {len(provider_links)} {provider_name} link(s) to "
            f"{downloader.name}.",
            flush=True,
        )
        return_code, provider_files = run_download_helper(
            downloader,
            provider_links,
            output_dir,
            download_file_types,
            dry_run,
        )
        downloaded.extend(provider_files)
        if return_code != 0:
            return return_code, downloaded

    direct_links = [link for link in links if link not in special_links]
    for link in direct_links:
        _, files = download_external_file(
            link,
            output_dir,
            dry_run,
            download_file_types,
        )
        downloaded.extend(files)
    return 0, downloaded


def message_data_output_directory(
    message_path: Path,
    settings: dict[str, object],
    output_dir: Path | None = None,
) -> Path:
    if output_dir is not None:
        return output_dir
    save_message_path = relative_project_path(
        cast(str, settings["save_message_path"])
    )
    save_attachments_path = relative_project_path(
        cast(str, settings["save_attachments_path"]),
        "save_attachments_path",
    )
    project_folder = project_folder_for_message(message_path, save_message_path)
    return project_folder / save_attachments_path


def process_eml_message(
    message_path: Path,
    dry_run: bool,
    output_dir: Path,
    settings: dict[str, object],
    saved_files: list[Path],
) -> int:
    try:
        with message_path.open("rb") as source:
            message = BytesParser(policy=policy.default).parse(source)
    except OSError as error:
        raise ValueError(f"Could not read email message '{message_path}': {error}") from error

    body_parts: list[str] = []
    for part in message.walk():
        if part.is_multipart() or part.get_content_disposition() == "attachment":
            continue
        if part.get_content_type() in {"text/plain", "text/html"}:
            content = part.get_content()
            if isinstance(content, str):
                body_parts.append(content)
    body = "\n".join(body_parts)

    if dry_run:
        for index, attachment in enumerate(iter_eml_attachments(message), start=1):
            filename = attachment.get_filename() or f"attachment-{index}"
            print(f"Would save email attachment: {filename}")
        attachments: list[Path] = []
    else:
        attachments = extract_message_attachments(message_path, output_dir)
        saved_files.extend(attachments)

    download_file_types = cast(list[str], settings["save_attachment_types"])
    external_links = external_download_links_from_body(body, download_file_types)
    return_code, external_files = download_links(
        external_links,
        output_dir,
        download_file_types,
        dry_run,
    )
    if not dry_run:
        saved_files.extend(external_files)
    if return_code != 0:
        return return_code

    network_files: list[Path] = []
    for network_path in network_paths_from_body(body):
        network_files.extend(
            save_network_files(
                network_path,
                output_dir,
                dry_run,
                download_file_types,
            )
        )
    if not dry_run:
        saved_files.extend(network_files)

    if cast(bool, settings["extract_saved_archives"]):
        archive_paths = [
            path
            for path in (*attachments, *external_files, *network_files)
            if path.suffix.casefold() in ARCHIVE_SUFFIXES
        ]
        if dry_run:
            for archive_path in archive_paths:
                print(f"Would extract archive: {archive_path.name}")
        else:
            saved_files.extend(
                extract_archives(archive_paths, output_dir, download_file_types)
            )

    if not attachments and not external_files and not network_files and not external_links:
        print("No attachments or downloadable links found.")
    return 0


def create_network_shortcut(
    target: Path,
    directory: Path,
    message_stem: str,
    index: int,
    dry_run: bool,
) -> Path:
    suffix = "" if index == 1 else f"_{index}"
    shortcut = directory / f"{message_stem}_network_folder{suffix}.lnk"
    if dry_run:
        print(f"Would create network folder shortcut: {shortcut.name} -> {target}")
        return shortcut
    if sys.platform != "win32":
        raise OSError("Creating network folder shortcuts is supported only on Windows.")

    def quote_powershell(value: str) -> str:
        return "'" + value.replace("'", "''") + "'"

    command = (
        "$ErrorActionPreference = 'Stop'\n"
        f"$source = @'\n{_SHELL_LINK_INTEROP}\n'@\n"
        "Add-Type -TypeDefinition $source\n"
        "[UnicodeShellLink]::Create("
        f"{quote_powershell(str(target))}, {quote_powershell(str(shortcut))})"
    )
    encoded_command = base64.b64encode(command.encode("utf-16le")).decode("ascii")
    result = subprocess.run(
        [
            "powershell.exe",
            "-NoProfile",
            "-NonInteractive",
            "-EncodedCommand",
            encoded_command,
        ],
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="backslashreplace",
        check=False,
    )
    if result.returncode != 0:
        details = result.stderr.strip() or result.stdout.strip()
        raise OSError(
            f"Could not create network folder shortcut '{shortcut}': {details}"
        )
    print(f"Created network folder shortcut: {shortcut.name} -> {target}")
    return shortcut


def save_network_files(
    source: Path,
    directory: Path,
    dry_run: bool,
    download_file_types: list[str],
) -> list[Path]:
    if not source.is_dir():
        raise FileNotFoundError(f"Network folder does not exist: {source}")

    entries = sorted(source.iterdir(), key=lambda entry: entry.name.casefold())
    files = [
        entry
        for entry in entries
        if entry.is_file()
        and is_downloadable_file(entry.name, download_file_types)
    ]
    saved: list[Path] = []
    reserved: set[Path] = set()

    for file in files:
        destination = available_path(directory, safe_file_filename(file.name), reserved)
        reserved.add(destination)
        if dry_run:
            print(f"Would save network file: {file.name} -> {destination.name}")
        else:
            directory.mkdir(parents=True, exist_ok=True)
            shutil.copy2(file, destination)
            print(f"Saved network file: {file.name} -> {destination.name}")
        saved.append(destination)

    return saved


def process(
    message_path: Path,
    dry_run: bool,
    output_dir: Path | None = None,
    *,
    order_selector: Callable[
        [Path, dict[int, tuple[OrderLine, str]], QuantityPatterns], OrderSelection
    ] | None = None,
    quantity_text_path: Path | None = None,
) -> int:
    settings = load_settings()
    output_dir = message_data_output_directory(message_path, settings, output_dir)
    quantity_text = None
    if quantity_text_path is not None:
        try:
            quantity_text = quantity_text_path.read_text(encoding="utf-8")
        except (OSError, UnicodeError) as error:
            raise ValueError(f"Could not read edited message '{quantity_text_path}': {error}") from error
    saved_files: list[Path] = []
    result = _process_message(
        message_path, dry_run, output_dir, settings, saved_files, order_selector,
        quantity_text, quantity_text_path,
    )
    if not dry_run:
        if saved_files:
            check_saved_files(saved_files, output_dir, read_existing_files_path())
        else:
            print("CRC32: no saved files to check.")
    return result


def _process_message(
    message_path: Path,
    dry_run: bool,
    output_dir: Path,
    settings: dict[str, object],
    saved_files: list[Path],
    order_selector: Callable[
        [Path, dict[int, tuple[OrderLine, str]], QuantityPatterns], OrderSelection
    ] | None,
    quantity_text: str | None,
    quantity_text_path: Path | None,
) -> int:
    download_file_types = cast(list[str], settings["save_attachment_types"])
    should_extract_archives = cast(bool, settings["extract_saved_archives"])
    if message_path.suffix.casefold() == ".eml":
        if not dry_run:
            output_dir.mkdir(parents=True, exist_ok=True)
        return process_eml_message(message_path, dry_run, output_dir, settings, saved_files)
    if message_path.suffix.casefold() != ".msg":
        raise ValueError(f"Expected an Outlook .msg or .eml file: {message_path}")
    if not dry_run:
        output_dir.mkdir(parents=True, exist_ok=True)

    message = extract_msg.Message(str(message_path))
    try:
        subject = message.subject or ""
        body = message.body or ""
        attachments, workbook_data = save_attachments(
            message, output_dir, dry_run
        )
    finally:
        message.close()

    if not dry_run:
        saved_files.extend(attachments)

    if is_eskaro_message(subject):
        if dry_run:
            print(
                "Eskaro client detected; FTP downloads cannot be previewed in "
                "dry-run mode."
            )
            return 0

        downloader = Path(__file__).resolve().with_name("get_pdf_for_eskaro.py")
        if not downloader.is_file():
            raise FileNotFoundError(f"Eskaro downloader script not found: {downloader}")
        print(f"Eskaro client detected in message subject: {subject}")
        print("Reading product codes and quantities for FTP download.")
        with tempfile.TemporaryDirectory(prefix="start-project-downloads-") as directory:
            manifest_path = Path(directory) / "downloaded.json"
            quantity_arguments = (
                ["--quantity-text", str(quantity_text_path)]
                if quantity_text_path is not None else []
            )
            result = subprocess.run(
                [
                    sys.executable,
                    str(downloader),
                    "--output-dir",
                    str(output_dir),
                    "--output-manifest",
                    str(manifest_path),
                    *quantity_arguments,
                    str(message_path),
                ],
                check=False,
            )
            if manifest_path.exists():
                manifest: object = json.loads(manifest_path.read_text(encoding="utf-8"))
                if not isinstance(manifest, list) or not all(
                    isinstance(path, str) for path in manifest
                ):
                    raise ValueError("Invalid Eskaro downloaded-files manifest.")
                for path in cast(list[str], manifest):
                    downloaded_path = Path(path)
                    if not downloaded_path.resolve().is_relative_to(output_dir.resolve()):
                        raise ValueError(f"Downloaded file is outside the output folder: {path}")
                    saved_files.append(downloaded_path)
            elif result.returncode == 0:
                raise ValueError("Eskaro downloader did not produce a downloaded-files manifest.")
        return result.returncode

    patterns = load_quantity_patterns(QUANTITY_SETTINGS_FILE)
    network_paths = network_paths_from_body(body)
    for index, network_path in enumerate(network_paths, start=1):
        create_network_shortcut(
            network_path,
            output_dir,
            message_path.stem,
            index,
            dry_run,
        )

    external_links = external_download_links_from_body(body, download_file_types)
    return_code, external_files = download_links(
        external_links,
        output_dir,
        download_file_types,
        dry_run,
    )
    if not dry_run:
        saved_files.extend(external_files)
    if return_code != 0:
        return return_code

    network_files: list[Path] = []
    for network_path in network_paths:
        network_files.extend(
            save_network_files(
                network_path,
                output_dir,
                dry_run,
                download_file_types,
            )
        )
    if not dry_run:
        saved_files.extend(network_files)
    extracted_files: list[Path] = []
    if should_extract_archives:
        archive_paths = [
            path for path in (*attachments, *external_files, *network_files)
            if path.suffix.casefold() in ARCHIVE_SUFFIXES
        ]
        if dry_run:
            for archive_path in archive_paths:
                print(f"Would extract archive: {archive_path.name}")
        else:
            extracted_files = extract_archives(
                archive_paths,
                output_dir,
                download_file_types,
            )
            external_files.extend(extracted_files)
            saved_files.extend(extracted_files)

    all_files = list(
        dict.fromkeys(
            [*attachments, *external_files, *network_files]
        )
    )
    pdfs = [path for path in all_files if path.suffix.casefold() == ".pdf"]
    attachment_pdfs = [
        path for path in attachments if path.suffix.casefold() == ".pdf"
    ]
    if not pdfs:
        if attachments or external_files or network_files:
            print(
                f"Saved {len(attachments) + len(external_files) + len(network_files)} "
                "file(s); "
                "no PDFs need quantity processing."
            )
            return 0
        if external_links and dry_run:
            print(f"Planned external download(s): {len(external_links)}.")
            return 0
        if not network_paths:
            if not attachments and not external_links:
                print("No attachments or downloadable links found.")
                return 0
            print(
                f"No PDF attachments, network folder addresses, or external download links "
                f"found in {message_path}.",
                file=sys.stderr,
            )
            return 1
        print(
            f"No PDF files found in the network folder(s) referenced by {message_path}.",
            file=sys.stderr,
        )
        return 1
    if (
        external_files
        and not attachment_pdfs
        and not network_paths
        and any(path.suffix.casefold() == ".pdf" for path in external_files)
    ):
        external_pdfs = [
            path for path in external_files if path.suffix.casefold() == ".pdf"
        ]
        print(
            f"Downloaded {len(external_pdfs)} PDF file(s) from external link(s); "
            "keeping their original filenames because the message has no matching "
            "PDF attachment order."
        )
        return 0

    orders = parse_order_lines(
        body if quantity_text is None else quantity_text, patterns, include_totals=True
    )
    if quantity_text is None and not any(not order.manual_only for order in orders):
        workbooks = [
            attachment
            for attachment in attachments
            if attachment.suffix.casefold() in {".xlsx", ".xlsm"}
        ]
        if workbooks:
            orders = []
        for workbook_path in workbooks:
            orders.extend(
                parse_workbook_order_lines(
                    workbook_data.get(workbook_path, workbook_path),
                    workbook_path.name,
                )
            )
    if not pdfs:
        print(f"No PDF files found for {message_path}.", file=sys.stderr)
        return 1
    pdfs.sort(key=lambda attachment: attachment.name.casefold())
    if not orders:
        print(f"No quantity lines found in {quantity_text_path or message_path}.")
        print(f"Saved {len(attachments)} supported attachment(s) without renaming PDFs.")
        return 0

    quantities: defaultdict[Path, int] = defaultdict(int)
    workbook_quantities: defaultdict[Path, list[int]] = defaultdict(list)
    blocked_pdfs: set[Path] = set()
    skipped_pdfs: set[Path] = set()
    errors: list[str] = []
    unmatched = {
        row_id: (order, name)
        for row_id, (order, name) in enumerate(
            (order, name) for order in orders for name in order.names
        )
    }
    for row_id, (order, name) in list(unmatched.items()):
        if order.manual_only:
            continue
        pdf = find_pdf(name, pdfs, patterns, order.item_code)
        if pdf is not None:
            if order.item_code is None:
                quantities[pdf] += order.quantity
            else:
                workbook_quantities[pdf].append(order.quantity)
            print(
                f"Matched line {order.line_number}: {name} -> {pdf.name} "
                f"({order.quantity} {patterns.destination})"
            )
            del unmatched[row_id]

    for pdf in pdfs:
        if pdf in quantities or pdf in workbook_quantities:
            continue
        row_id = (
            order_selector(pdf, unmatched, patterns)
            if order_selector is not None
            else choose_order_for_pdf(pdf, unmatched, patterns=patterns)
        )
        if row_id == "skip":
            skipped_pdfs.add(pdf)
            print(f"Skipped quantity processing for: {pdf.name}")
            continue
        if row_id is None:
            errors.append(f"No order row was selected for PDF '{pdf.name}'.")
            continue
        order, name = unmatched.pop(row_id)
        if order.item_code is None:
            quantities[pdf] += order.quantity
        else:
            workbook_quantities[pdf].append(order.quantity)
        print(
            f"Matched line {order.line_number}: {name} -> {pdf.name} "
            f"({order.quantity} {patterns.destination})"
        )

    for pdf, row_quantities in workbook_quantities.items():
        if len(set(row_quantities)) == 1:
            quantities[pdf] += row_quantities[0]
            if len(row_quantities) > 1:
                print(
                    f"Multiple Excel rows refer to {pdf.name}; using the shared "
                    f"per-row quantity {row_quantities[0]} {patterns.destination} once."
                )
        else:
            blocked_pdfs.add(pdf)
            errors.append(
                f"Conflicting Excel quantities for '{pdf.name}': "
                f"{', '.join(str(quantity) for quantity in row_quantities)} "
                f"{patterns.destination}."
            )

    renamed = 0
    processed_pdfs: set[Path] = set(skipped_pdfs)
    for pdf, quantity in sorted(quantities.items(), key=lambda item: item[0].name.casefold()):
        if pdf in blocked_pdfs:
            continue
        stem = base_pdf_stem(pdf, patterns)
        destination = pdf.with_name(
            f"{stem}-{quantity}{patterns.destination}{pdf.suffix}"
        )
        if destination == pdf:
            print(f"Already named: {pdf.name}")
            processed_pdfs.add(pdf)
            continue
        if destination.exists():
            errors.append(f"Cannot rename '{pdf.name}': destination already exists: '{destination.name}'.")
            continue
        if dry_run:
            print(f"Would rename: {pdf.name} -> {destination.name}")
        else:
            try:
                pdf.rename(destination)
            except OSError as error:
                errors.append(f"Could not rename '{pdf.name}': {error}")
                continue
            saved_files[:] = [destination if path == pdf else path for path in saved_files]
            print(f"Renamed: {pdf.name} -> {destination.name}")
        renamed += 1
        processed_pdfs.add(pdf)

    unmatched_rows = list(unmatched.values()) if len(processed_pdfs) < len(pdfs) else []
    for order, name in unmatched_rows:
        errors.append(f"Line {order.line_number}: {name!r}: no matching PDF selected.")

    if unmatched_rows:
        report_path = message_path.with_name(f"{message_path.stem}_error.txt")
        report = [
            f"Order rows without a matching PDF in '{message_path.name}':",
            "",
        ]
        report.extend(
            f"Line {order.line_number}: {order.quantity} {patterns.destination} - {name}"
            for order, name in unmatched_rows
        )
        report_text = "\n".join(report) + "\n"
        if dry_run:
            print(f"Would write unmatched-order report: {report_path.name}")
        else:
            report_path.write_text(report_text, encoding="utf-8")
            print(f"Wrote unmatched-order report: {report_path.name}")

    for error in errors:
        print(f"Warning: {error}", file=sys.stderr)
    action = "would be renamed" if dry_run else "renamed"
    print(f"{renamed} PDF file(s) {action}; {len(errors)} warning(s).")
    return 1 if errors else 0


def main() -> int:
    for stream in (sys.stdout, sys.stderr):
        reconfigure = getattr(stream, "reconfigure", None)
        if reconfigure is not None:
            reconfigure(errors="backslashreplace")

    parser = argparse.ArgumentParser(
        description=(
            "Save attachments from one Outlook .msg or .eml file and add quantities from "
            "its message body to matching PDF filenames."
        )
    )
    parser.add_argument(
        "path",
        type=Path,
        help="an Outlook .msg or .eml file, or a folder containing exactly one message",
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="show planned attachment saves and PDF renames without changing files",
    )
    args = parser.parse_args()

    try:
        message_path = locate_message(args.path)
        return process(message_path, args.dry_run)
    except (OSError, ValueError) as error:
        print(f"Error: {error}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
