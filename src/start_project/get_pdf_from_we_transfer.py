#!/usr/bin/env python3
"""Download PDF files from WeTransfer transfer links."""
from __future__ import annotations

import argparse
from email.message import Message
import json
import os
from pathlib import Path
import re
import shutil
import sys
import tempfile
from typing import cast
from urllib.parse import unquote, urlsplit
from urllib.request import Request, urlopen
from zipfile import ZipFile, is_zipfile


WETRANSFER_PATH_PATTERN = re.compile(
    r"^/downloads/([^/]+)/([^/]+)/([^/]+)/?$",
    re.IGNORECASE,
)


def safe_filename(value: str) -> str:
    filename = value.replace("\\", "/").rsplit("/", maxsplit=1)[-1].strip()
    filename = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", filename).rstrip(" .")
    return filename or "download"


def available_path(directory: Path, filename: str) -> Path:
    destination = directory / filename
    stem, suffix = destination.stem, destination.suffix
    index = 2
    while destination.exists():
        destination = directory / f"{stem} ({index}){suffix}"
        index += 1
    return destination


def is_wetransfer_url(url: str) -> bool:
    parsed = urlsplit(url)
    hostname = (parsed.hostname or "").casefold()
    return (
        parsed.scheme.casefold() == "https"
        and (
            hostname == "we.tl"
            or (
                (hostname == "wetransfer.com" or hostname.endswith(".wetransfer.com"))
                and WETRANSFER_PATH_PATTERN.fullmatch(parsed.path) is not None
            )
        )
    )


def direct_download_url(link: str) -> str:
    parsed = urlsplit(link)
    if (parsed.hostname or "").casefold() == "we.tl":
        request = Request(link, headers={"User-Agent": "Mozilla/5.0"})
        with urlopen(request, timeout=60) as response:
            link = response.geturl()
        parsed = urlsplit(link)

    match = WETRANSFER_PATH_PATTERN.fullmatch(parsed.path)
    hostname = (parsed.hostname or "").casefold()
    if (
        parsed.scheme.casefold() != "https"
        or not (hostname == "wetransfer.com" or hostname.endswith(".wetransfer.com"))
        or match is None
    ):
        raise ValueError(f"Unsupported WeTransfer download link: {link}")

    transfer_id, recipient_id, security_hash = match.groups()
    api_url = f"https://wetransfer.com/api/v4/transfers/{transfer_id}/download"
    payload = json.dumps(
        {
            "security_hash": security_hash,
            "recipient_id": recipient_id,
            "intent": "entire_transfer",
        }
    ).encode("utf-8")
    request = Request(
        api_url,
        data=payload,
        headers={
            "User-Agent": "Mozilla/5.0",
            "Accept": "application/json",
            "Content-Type": "application/json",
            "X-App-Origin": "decoupled",
            "Origin": "https://wetransfer.com",
            "Referer": "https://wetransfer.com/",
        },
        method="POST",
    )
    with urlopen(request, timeout=60) as response:
        result: object = json.loads(response.read().decode("utf-8"))
    if not isinstance(result, dict):
        raise ValueError("WeTransfer returned an invalid download response.")
    result = cast(dict[str, object], result)
    download_url = result.get("direct_link")
    if not isinstance(download_url, str):
        raise ValueError("WeTransfer did not return a direct download link.")
    download_parts = urlsplit(download_url)
    download_host = (download_parts.hostname or "").casefold()
    if (
        download_parts.scheme.casefold() != "https"
        or not (
            download_host == "wetransfer.com"
            or download_host.endswith(".wetransfer.com")
        )
    ):
        raise ValueError("WeTransfer returned an unsupported download URL.")
    return download_url


def download_transfer(link: str, output_dir: Path) -> list[Path]:
    if not is_wetransfer_url(link):
        raise ValueError(f"Not a supported WeTransfer link: {link}")

    output_dir.mkdir(parents=True, exist_ok=True)
    download_url = direct_download_url(link)
    request = Request(download_url, headers={"User-Agent": "Mozilla/5.0"})
    with urlopen(request, timeout=120) as response:
        disposition = Message()
        disposition["content-disposition"] = response.headers.get(
            "Content-Disposition", ""
        )
        filename = disposition.get_filename()
        if not filename:
            filename = Path(unquote(urlsplit(cast(str, response.geturl())).path)).name
        filename = safe_filename(filename or "download")
        descriptor, temporary_name = tempfile.mkstemp(
            prefix=".wetransfer-",
            suffix=".tmp",
            dir=output_dir,
        )
        downloaded_paths: list[Path] = []
        try:
            total_bytes = 0
            with os.fdopen(descriptor, "wb") as target:
                while True:
                    chunk = response.read(1024 * 1024)
                    if not chunk:
                        break
                    target.write(chunk)
                    total_bytes += len(chunk)
            if not total_bytes:
                raise ValueError("WeTransfer returned an empty download.")

            temporary_path = Path(temporary_name)
            if is_zipfile(temporary_path):
                archive_path = available_path(
                    output_dir,
                    filename
                    if Path(filename).suffix.casefold() == ".zip"
                    else f"{Path(filename).stem}.zip",
                )
                temporary_path.replace(archive_path)
                downloaded_paths.append(archive_path)
                with ZipFile(archive_path) as archive:
                    for entry in archive.infolist():
                        if (
                            entry.is_dir()
                            or Path(entry.filename.replace("\\", "/")).suffix.casefold()
                            != ".pdf"
                        ):
                            continue
                        pdf_path = available_path(
                            output_dir,
                            safe_filename(entry.filename),
                        )
                        with archive.open(entry) as source, pdf_path.open("wb") as target:
                            shutil.copyfileobj(source, target)
                        with pdf_path.open("rb") as pdf:
                            if pdf.read(5) != b"%PDF-":
                                pdf_path.unlink()
                                raise ValueError(
                                    f"WeTransfer archive entry is not a PDF: {entry.filename}"
                                )
                        downloaded_paths.append(pdf_path)
                        print(f"Downloaded PDF from WeTransfer archive: {pdf_path.name}")
            else:
                with temporary_path.open("rb") as downloaded:
                    is_pdf = downloaded.read(5) == b"%PDF-"
                if Path(filename).suffix.casefold() == ".pdf" and not is_pdf:
                    raise ValueError("WeTransfer download is not a valid PDF.")
                destination = available_path(output_dir, filename)
                temporary_path.replace(destination)
                downloaded_paths.append(destination)
                if is_pdf:
                    print(f"Downloaded PDF from WeTransfer: {destination.name}")
                else:
                    print(f"Downloaded file from WeTransfer: {destination.name}")
            return downloaded_paths
        finally:
            Path(temporary_name).unlink(missing_ok=True)


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Download files from WeTransfer links in an Outlook message."
    )
    parser.add_argument(
        "--output-dir",
        required=True,
        type=Path,
        help="Project folder where downloaded files should be saved",
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="show recognized transfers without downloading files",
    )
    parser.add_argument("links", nargs="+", help="WeTransfer transfer URLs")
    args = parser.parse_args()

    try:
        downloaded: list[Path] = []
        for link in args.links:
            if not is_wetransfer_url(link):
                raise ValueError(f"Not a supported WeTransfer link: {link}")
            if args.dry_run:
                print(f"Would download WeTransfer transfer: {link}")
                continue
            downloaded.extend(download_transfer(link, args.output_dir))
        if not downloaded and not args.dry_run:
            raise ValueError("No files were downloaded from the supplied WeTransfer links.")
        return 0
    except (OSError, ValueError) as error:
        print(f"WeTransfer download failed: {error}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
