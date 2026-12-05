#!/usr/bin/env python3
"""Save Outlook message attachments and add order quantities to PDF filenames."""
from __future__ import annotations

import argparse
import base64
import os
from io import BytesIO
from email.message import Message as EmailMessage
import json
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
from pathlib import Path
from typing import Any, Callable, cast
from urllib.parse import parse_qs, unquote, urlsplit
from urllib.request import Request, urlopen
from zipfile import BadZipFile, ZipFile

import extract_msg
from openpyxl import load_workbook
from openpyxl.utils.exceptions import InvalidFileException


OVERLAY_PATTERN = re.compile(r"^(.*?)\s+\(OVERLAY\s+(.+?)\)\s*$", re.IGNORECASE)
LETTER_NUMBER_PATTERN = re.compile(r"\blk\d+\b", re.IGNORECASE)
QUANTITY_SETTINGS_FILE = Path(__file__).with_name("settings.json")
NETWORK_PATH_PATTERN = re.compile(
    r"""(?<!\w)(\\\\[^\\/\r\n<>"']+(?:\\[^\\/\r\n<>"']+)+)"""
)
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


@dataclass(frozen=True)
class QuantityPatterns:
    prefix: re.Pattern[str]
    suffix: re.Pattern[str]
    filename_suffix: re.Pattern[str]
    destination: str


def is_eskaro_message(subject: str) -> bool:
    return ESKARO_SUBJECT_PATTERN.match(subject) is not None


def load_quantity_patterns(settings_path: Path) -> QuantityPatterns:
    try:
        settings = json.loads(settings_path.read_text(encoding="utf-8"))
    except OSError as error:
        raise ValueError(f"Could not read quantity settings '{settings_path}': {error}") from error
    except json.JSONDecodeError as error:
        raise ValueError(f"Invalid JSON in quantity settings '{settings_path}': {error}") from error

    if not isinstance(settings, dict):
        raise ValueError(f"'{settings_path}' must contain a JSON settings object.")

    quantity_settings = cast(dict[str, object], settings)
    destination: object = quantity_settings.get("quantity_destination")
    sources: object = quantity_settings.get("quantity_source")
    if not isinstance(destination, str) or not destination or not destination.isalnum():
        raise ValueError(
            f"'{settings_path}' must contain an alphanumeric 'quantity_destination'."
        )
    if not isinstance(sources, list) or not sources:
        raise ValueError(
            f"'{settings_path}' must contain a non-empty 'quantity_source' list."
        )

    units: list[str] = [destination]
    for unit in cast(list[object], sources):
        if not isinstance(unit, str) or not unit or not unit.isalnum():
            raise ValueError(
                f"Every quantity unit in '{settings_path}' must be a non-empty "
                "alphanumeric string."
            )
        units.append(unit)
    if len({unit.casefold() for unit in units}) != len(units):
        raise ValueError(f"Quantity units in '{settings_path}' must be unique.")

    unit_pattern = "(?:" + "|".join(
        re.escape(unit) for unit in sorted(units, key=len, reverse=True)
    ) + ")"
    quantity_pattern = rf"(?:\d+\s*[x×]\s*)?(\d+)"
    return QuantityPatterns(
        prefix=re.compile(
            rf"^\s*{quantity_pattern}\s*{unit_pattern}\b\s*(.*?)\s*$",
            re.IGNORECASE,
        ),
        suffix=re.compile(
            rf"^\s*(.*?)\s*[-:–]?\s*{quantity_pattern}\s*{unit_pattern}\b\s*[.!]?\s*$",
            re.IGNORECASE,
        ),
        filename_suffix=re.compile(
            rf"[-_](?:\d+\s*[x×]\s*)?\d+(?:[.,]\d+)?\s*{unit_pattern}\b$",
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


def parse_order_lines(body: str, patterns: QuantityPatterns) -> list[OrderLine]:
    orders: list[OrderLine] = []
    for line_number, text in enumerate(body.splitlines(), start=1):
        prefix_match = patterns.prefix.fullmatch(text)
        suffix_match = (
            patterns.suffix.fullmatch(text) if prefix_match is None else None
        )
        if prefix_match is not None:
            quantity = int(prefix_match.group(1))
            description = prefix_match.group(2).strip()
        elif suffix_match is not None:
            description = suffix_match.group(1).strip(" \t-:–")
            quantity = int(suffix_match.group(2))
        else:
            continue

        if re.match(r"^(?:kokku|sum|total)\b", description, re.IGNORECASE):
            continue
        overlay_match = OVERLAY_PATTERN.fullmatch(description)
        names = (
            (overlay_match.group(1).strip(), f"OVERLAY {overlay_match.group(2).strip()}")
            if overlay_match is not None
            else (description,)
        )
        if quantity > 0 and all(names):
            orders.append(OrderLine(quantity, names, line_number))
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
) -> int | None:
    if not unmatched:
        return None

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
                "Enter the number matching this PDF, or press Enter to skip: "
            ).strip()
        except EOFError:
            return None
        if not answer:
            return None
        if answer.isdecimal() and 1 <= int(answer) <= len(row_ids):
            return row_ids[int(answer) - 1]
        print(f"Enter a number from 1 to {len(row_ids)}, or press Enter to skip.")


def locate_message(path: Path) -> Path:
    if path.is_file():
        if path.suffix.lower() != ".msg":
            raise ValueError(f"Expected a .msg file or a folder: {path}")
        return path
    if not path.is_dir():
        raise FileNotFoundError(f"Path does not exist: {path}")

    messages = sorted(
        (child for child in path.iterdir() if child.is_file() and child.suffix.lower() == ".msg"),
        key=lambda child: child.name.casefold(),
    )
    if len(messages) != 1:
        raise ValueError(f"Expected exactly one .msg file in '{path}', found {len(messages)}.")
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
        filename = attachment_filename(attachment, index)
        suffix = Path(filename).suffix.casefold()
        if suffix != ".pdf" and suffix not in {".xlsx", ".xlsm"}:
            continue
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


def external_download_links_from_body(body: str) -> list[str]:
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
        if not is_special_download and extension not in {".pdf", ".zip"}:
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
) -> tuple[list[Path], list[Path]]:
    parsed = urlsplit(link)
    hostname = (parsed.hostname or "").casefold()
    if dry_run:
        print(f"Would download external file: {hostname}")
        return [], []

    request = Request(link, headers={"User-Agent": "Mozilla/5.0"})
    with urlopen(request, timeout=120) as response:
        disposition = EmailMessage()
        disposition["content-disposition"] = response.headers.get(
            "Content-Disposition", ""
        )
        filename = disposition.get_filename()
        if not filename:
            filename = Path(unquote(urlsplit(response.geturl()).path)).name
        filename = safe_pdf_filename(filename or "download")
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
                    filename if Path(filename).suffix.casefold() == ".zip"
                    else f"{Path(filename).stem}.zip",
                    reserved,
                )
                reserved.add(archive_destination)
                temporary_path.replace(archive_destination)
                downloaded_files.append(archive_destination)
                with ZipFile(archive_destination) as archive:
                    for info in archive.infolist():
                        if (
                            info.is_dir()
                            or Path(info.filename.replace("\\", "/")).suffix.casefold()
                            != ".pdf"
                        ):
                            continue
                        pdf_name = safe_pdf_filename(info.filename)
                        destination = available_path(directory, pdf_name, reserved)
                        reserved.add(destination)
                        with archive.open(info) as source, destination.open("wb") as target:
                            shutil.copyfileobj(source, target)
                        with destination.open("rb") as extracted_pdf:
                            if extracted_pdf.read(5) != b"%PDF-":
                                destination.unlink()
                                raise ValueError(
                                    f"Archive entry is not a valid PDF: {info.filename}"
                                )
                        downloaded_files.append(destination)
                        downloaded_pdfs.append(destination)
                        print(f"Downloaded PDF from external archive: {destination.name}")
            else:
                destination = available_path(directory, filename, reserved)
                if Path(filename).suffix.casefold() == ".pdf" and signature != b"%PDF-":
                    raise ValueError(f"Downloaded file is not a PDF: {hostname}")
                temporary_path.replace(destination)
                downloaded_files.append(destination)
                if destination.suffix.casefold() == ".pdf":
                    downloaded_pdfs.append(destination)
                    print(f"Downloaded PDF from external link: {destination.name}")
                else:
                    print(f"Downloaded file from external link: {destination.name}")

            return downloaded_pdfs, downloaded_files
        finally:
            Path(temporary_name).unlink(missing_ok=True)


def zipfile_is_valid(path: Path) -> bool:
    try:
        return zipfile.is_zipfile(path)
    except OSError:
        return False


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
        "$ErrorActionPreference = 'Stop'; "
        "$shell = New-Object -ComObject WScript.Shell; "
        f"$shortcut = $shell.CreateShortcut({quote_powershell(str(shortcut))}); "
        f"$shortcut.TargetPath = {quote_powershell(str(target))}; "
        f"$shortcut.WorkingDirectory = {quote_powershell(str(target))}; "
        "$shortcut.Save()"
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


def save_network_pdfs(
    source: Path,
    directory: Path,
    dry_run: bool,
) -> list[Path]:
    if not source.is_dir():
        raise FileNotFoundError(f"Network PDF folder does not exist: {source}")

    entries = sorted(source.iterdir(), key=lambda entry: entry.name.casefold())
    pdfs = [
        entry
        for entry in entries
        if entry.is_file() and entry.suffix.casefold() == ".pdf"
    ]
    archives = [
        entry
        for entry in entries
        if entry.is_file() and entry.suffix.casefold() == ".zip"
    ]
    saved: list[Path] = []
    reserved: set[Path] = set()

    for pdf in pdfs:
        destination = available_path(directory, safe_pdf_filename(pdf.name), reserved)
        reserved.add(destination)
        if dry_run:
            print(f"Would download PDF: {pdf.name} -> {destination.name}")
        else:
            shutil.copy2(pdf, destination)
            print(f"Downloaded PDF: {pdf.name} -> {destination.name}")
        saved.append(destination)

    for archive in archives:
        try:
            with ZipFile(archive) as zip_file:
                for info in zip_file.infolist():
                    if (
                        info.is_dir()
                        or Path(info.filename.replace("\\", "/")).suffix.casefold()
                        != ".pdf"
                    ):
                        continue
                    filename = safe_pdf_filename(info.filename)
                    destination = available_path(directory, filename, reserved)
                    reserved.add(destination)
                    if dry_run:
                        print(
                            f"Would download PDF: {archive.name}::{info.filename} "
                            f"-> {destination.name}"
                        )
                    else:
                        with (
                            zip_file.open(info) as source_file,
                            destination.open("wb") as target_file,
                        ):
                            shutil.copyfileobj(source_file, target_file)
                        print(f"Downloaded PDF: {archive.name}::{info.filename} -> {destination.name}")
                    saved.append(destination)
        except BadZipFile as error:
            raise ValueError(f"Could not read PDF archive '{archive}': {error}") from error

    return saved


def process(message_path: Path, dry_run: bool) -> int:
    message = extract_msg.Message(str(message_path))
    try:
        subject = message.subject or ""
        body = message.body or ""
        attachments, workbook_data = save_attachments(
            message, message_path.parent, dry_run
        )
    finally:
        message.close()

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
        print("Reading product codes and quantities from the message body for FTP download.")
        result = subprocess.run(
            [sys.executable, str(downloader), str(message_path)],
            check=False,
        )
        return result.returncode

    patterns = load_quantity_patterns(QUANTITY_SETTINGS_FILE)
    network_paths = network_paths_from_body(body)
    for index, network_path in enumerate(network_paths, start=1):
        create_network_shortcut(
            network_path,
            message_path.parent,
            message_path.stem,
            index,
            dry_run,
        )

    external_links = external_download_links_from_body(body)
    external_pdfs: list[Path] = []
    external_files: list[Path] = []
    wetransfer_links = [
        link
        for link in external_links
        if is_wetransfer_transfer_url(urlsplit(link))
    ]
    google_drive_links = [
        link
        for link in external_links
        if is_google_drive_file_url(urlsplit(link))
    ]
    dropbox_links = [
        link
        for link in external_links
        if is_dropbox_file_url(urlsplit(link))
    ]
    onedrive_links = [
        link
        for link in external_links
        if is_onedrive_file_url(urlsplit(link))
    ]
    direct_links = [
        link
        for link in external_links
        if not is_wetransfer_transfer_url(urlsplit(link))
        and not is_google_drive_file_url(urlsplit(link))
        and not is_dropbox_file_url(urlsplit(link))
        and not is_onedrive_file_url(urlsplit(link))
    ]
    files_before_download = {
        path.resolve()
        for path in message_path.parent.iterdir()
        if path.is_file()
    }

    if wetransfer_links:
        downloader = Path(__file__).resolve().with_name("get_pdf_from_we_transfer.py")
        if not downloader.is_file():
            raise FileNotFoundError(f"WeTransfer downloader script not found: {downloader}")
        command = [
            sys.executable,
            str(downloader),
            "--output-dir",
            str(message_path.parent),
        ]
        if dry_run:
            command.append("--dry-run")
        command.extend(wetransfer_links)
        print(
            f"Routing {len(wetransfer_links)} WeTransfer link(s) to {downloader.name}.",
            flush=True,
        )
        result = subprocess.run(command, check=False)
        if result.returncode != 0:
            return result.returncode

    if google_drive_links:
        downloader = Path(__file__).resolve().with_name("get_pdf_from_google_drive.py")
        if not downloader.is_file():
            raise FileNotFoundError(
                f"Google Drive downloader script not found: {downloader}"
            )
        command = [
            sys.executable,
            str(downloader),
            "--output-dir",
            str(message_path.parent),
        ]
        if dry_run:
            command.append("--dry-run")
        command.extend(google_drive_links)
        print(
            f"Routing {len(google_drive_links)} Google Drive link(s) to "
            f"{downloader.name}.",
            flush=True,
        )
        result = subprocess.run(command, check=False)
        if result.returncode != 0:
            return result.returncode

    if dropbox_links:
        downloader = Path(__file__).resolve().with_name("get_pdf_from_dropbox.py")
        if not downloader.is_file():
            raise FileNotFoundError(f"Dropbox downloader script not found: {downloader}")
        command = [
            sys.executable,
            str(downloader),
            "--output-dir",
            str(message_path.parent),
        ]
        if dry_run:
            command.append("--dry-run")
        command.extend(dropbox_links)
        print(
            f"Routing {len(dropbox_links)} Dropbox link(s) to {downloader.name}.",
            flush=True,
        )
        result = subprocess.run(command, check=False)
        if result.returncode != 0:
            return result.returncode

    if onedrive_links:
        downloader = Path(__file__).resolve().with_name("get_pdf_from_one_drive.py")
        if not downloader.is_file():
            raise FileNotFoundError(
                f"OneDrive downloader script not found: {downloader}"
            )
        command = [
            sys.executable,
            str(downloader),
            "--output-dir",
            str(message_path.parent),
        ]
        if dry_run:
            command.append("--dry-run")
        command.extend(onedrive_links)
        print(
            f"Routing {len(onedrive_links)} OneDrive link(s) to {downloader.name}.",
            flush=True,
        )
        result = subprocess.run(command, check=False)
        if result.returncode != 0:
            return result.returncode

    for link in direct_links:
        pdfs_from_link, files_from_link = download_external_file(
            link,
            message_path.parent,
            dry_run,
        )
        external_pdfs.extend(pdfs_from_link)
        external_files.extend(files_from_link)

    if (
        wetransfer_links
        or google_drive_links
        or dropbox_links
        or onedrive_links
    ) and not dry_run:
        external_files.extend(
            path
            for path in message_path.parent.iterdir()
            if path.is_file() and path.resolve() not in files_before_download
        )
        external_pdfs.extend(
            path for path in external_files if path.suffix.casefold() == ".pdf"
        )

    pdfs = [
        attachment
        for attachment in attachments
        if attachment.suffix.casefold() == ".pdf"
    ]
    attachment_pdfs = list(pdfs)
    pdfs.extend(external_pdfs)
    for network_path in network_paths:
        pdfs.extend(
            save_network_pdfs(network_path, message_path.parent, dry_run)
        )
    if not pdfs:
        if external_files:
            print(
                f"Downloaded {len(external_files)} external file(s); "
                "no PDFs need quantity processing."
            )
            return 0
        if external_links and dry_run:
            print(f"Planned external download(s): {len(external_links)}.")
            return 0
        if not network_paths:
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
    if external_pdfs and not attachment_pdfs and not network_paths:
        print(
            f"Downloaded {len(external_pdfs)} PDF file(s) from external link(s); "
            "keeping their original filenames because the message has no matching "
            "PDF attachment order."
        )
        return 0

    orders = parse_order_lines(body, patterns)
    if not orders:
        workbooks = [
            attachment
            for attachment in attachments
            if attachment.suffix.casefold() in {".xlsx", ".xlsm"}
        ]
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
        print(f"No quantity lines found in {message_path}.")
        print(f"Saved {len(attachments)} supported attachment(s) without renaming PDFs.")
        return 0

    quantities: defaultdict[Path, int] = defaultdict(int)
    workbook_quantities: defaultdict[Path, list[int]] = defaultdict(list)
    blocked_pdfs: set[Path] = set()
    errors: list[str] = []
    unmatched = {
        row_id: (order, name)
        for row_id, (order, name) in enumerate(
            (order, name) for order in orders for name in order.names
        )
    }
    for row_id, (order, name) in list(unmatched.items()):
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
        row_id = choose_order_for_pdf(pdf, unmatched, patterns=patterns)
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

    unmatched_rows = list(unmatched.values())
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

    renamed = 0
    for pdf, quantity in sorted(quantities.items(), key=lambda item: item[0].name.casefold()):
        if pdf in blocked_pdfs:
            continue
        stem = base_pdf_stem(pdf, patterns)
        destination = pdf.with_name(
            f"{stem}-{quantity}{patterns.destination}{pdf.suffix}"
        )
        if destination == pdf:
            print(f"Already named: {pdf.name}")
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
            print(f"Renamed: {pdf.name} -> {destination.name}")
        renamed += 1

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
            "Save attachments from one Outlook .msg file and add quantities from "
            "its message body to matching PDF filenames."
        )
    )
    parser.add_argument(
        "path",
        type=Path,
        help="an Outlook .msg file or a folder containing exactly one .msg file",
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
