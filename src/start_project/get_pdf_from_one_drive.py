#!/usr/bin/env python3
"""Download shared OneDrive and SharePoint files into a project folder."""
from __future__ import annotations

import argparse
from email.message import Message
import os
from pathlib import Path
import re
import shutil
import sys
import tempfile
from urllib.parse import (
    SplitResult,
    parse_qsl,
    unquote,
    urlencode,
    urlsplit,
    urlunsplit,
)
from urllib.request import Request, urlopen
from zipfile import BadZipFile, ZipFile, is_zipfile


ONEDRIVE_HOSTS = {"1drv.ms", "onedrive.live.com"}
SHAREPOINT_SHARING_PATH_PATTERN = re.compile(r"^/:[a-z]:/(?:g|s)/", re.IGNORECASE)
ONEDRIVE_PERSONAL_PATH_PATTERN = re.compile(r"^/personal/[^/]+/", re.IGNORECASE)


def _is_sharepoint_host(hostname: str) -> bool:
    hostname = hostname.casefold().rstrip(".")
    return hostname.endswith(".sharepoint.com") or hostname.endswith(
        ".sharepointonline.com"
    )


def is_onedrive_url(link: str) -> bool:
    parsed = urlsplit(link)
    hostname = (parsed.hostname or "").casefold().rstrip(".")
    if parsed.scheme.casefold() != "https":
        return False
    if hostname in ONEDRIVE_HOSTS:
        return bool(parsed.path.strip("/")) or bool(parsed.query)
    return _is_sharepoint_host(hostname) and (
        SHAREPOINT_SHARING_PATH_PATTERN.match(parsed.path) is not None
        or ONEDRIVE_PERSONAL_PATH_PATTERN.match(parsed.path) is not None
    )


def safe_filename(value: str) -> str:
    filename = value.replace("\\", "/").rsplit("/", maxsplit=1)[-1].strip()
    filename = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", filename).rstrip(" .")
    return filename or "onedrive-download"


def available_path(directory: Path, filename: str) -> Path:
    destination = directory / filename
    stem, suffix = destination.stem, destination.suffix
    index = 2
    while destination.exists():
        destination = directory / f"{stem} ({index}){suffix}"
        index += 1
    return destination


def direct_download_url(link: str) -> str:
    parsed = urlsplit(link)
    if not is_onedrive_url(link):
        raise ValueError(f"Not a supported OneDrive or SharePoint link: {link}")
    query = [(key, value) for key, value in parse_qsl(parsed.query) if key != "download"]
    query.append(("download", "1"))
    return urlunsplit(
        (parsed.scheme, parsed.netloc, parsed.path, urlencode(query), parsed.fragment)
    )


def _is_trusted_download_host(hostname: str) -> bool:
    hostname = hostname.casefold().rstrip(".")
    return (
        hostname in ONEDRIVE_HOSTS
        or hostname.endswith(".sharepoint.com")
        or hostname.endswith(".sharepointonline.com")
        or hostname.endswith(".1drv.com")
        or hostname.endswith(".onedrive.com")
    )


def _response_filename(headers: object, url: str) -> str:
    disposition = Message()
    disposition["content-disposition"] = str(
        getattr(headers, "get")("Content-Disposition", "")
    )
    filename = disposition.get_filename()
    if not filename:
        filename = Path(unquote(urlsplit(url).path)).name
    return safe_filename(filename or "onedrive-download")


def _extract_pdf_files(archive_path: Path, output_dir: Path) -> list[Path]:
    extracted: list[Path] = []
    try:
        with ZipFile(archive_path) as archive:
            for entry in archive.infolist():
                if (
                    entry.is_dir()
                    or Path(entry.filename.replace("\\", "/")).suffix.casefold()
                    != ".pdf"
                ):
                    continue
                destination = available_path(output_dir, safe_filename(entry.filename))
                with archive.open(entry) as source, destination.open("wb") as target:
                    shutil.copyfileobj(source, target)
                with destination.open("rb") as pdf:
                    if pdf.read(5) != b"%PDF-":
                        destination.unlink()
                        raise ValueError(
                            f"OneDrive archive entry is not a PDF: {entry.filename}"
                        )
                extracted.append(destination)
                print(f"Downloaded PDF from OneDrive archive: {destination.name}")
    except BadZipFile as error:
        raise ValueError(
            f"Could not read OneDrive archive '{archive_path}': {error}"
        ) from error
    return extracted


def download_file(link: str, output_dir: Path) -> list[Path]:
    download_url = direct_download_url(link)
    output_dir.mkdir(parents=True, exist_ok=True)
    request = Request(
        download_url,
        headers={"User-Agent": "Mozilla/5.0", "Accept": "*/*"},
    )
    with urlopen(request, timeout=120) as response:
        final_url = str(response.geturl())
        final_parts: SplitResult = urlsplit(final_url)
        if final_parts.scheme.casefold() != "https" or not _is_trusted_download_host(
            final_parts.hostname or ""
        ):
            raise ValueError("OneDrive redirected to an unsupported host.")

        prefix = response.read(64 * 1024)
        if prefix.lstrip().lower().startswith((b"<!doctype html", b"<html")):
            raise ValueError(
                "OneDrive returned a web page instead of file content. "
                "The sharing link may have expired or require sign-in."
            )

        filename = _response_filename(response.headers, final_url)
        descriptor, temporary_name = tempfile.mkstemp(
            prefix=".onedrive-",
            suffix=".tmp",
            dir=output_dir,
        )
        try:
            total_bytes = 0
            with os.fdopen(descriptor, "wb") as target:
                target.write(prefix)
                total_bytes += len(prefix)
                while True:
                    chunk = response.read(1024 * 1024)
                    if not chunk:
                        break
                    target.write(chunk)
                    total_bytes += len(chunk)
            if not total_bytes:
                raise ValueError("OneDrive returned an empty download.")

            temporary_path = Path(temporary_name)
            if is_zipfile(temporary_path):
                if Path(filename).suffix.casefold() != ".zip":
                    filename = f"{Path(filename).stem}.zip"
                archive_path = available_path(output_dir, filename)
                temporary_path.replace(archive_path)
                downloaded = [archive_path]
                print(f"Downloaded OneDrive archive: {archive_path.name}")
                downloaded.extend(_extract_pdf_files(archive_path, output_dir))
                return downloaded

            with temporary_path.open("rb") as source:
                signature = source.read(5)
            if Path(filename).suffix.casefold() == ".pdf" and signature != b"%PDF-":
                raise ValueError("OneDrive download is not a valid PDF.")
            if signature == b"%PDF-" and Path(filename).suffix.casefold() != ".pdf":
                filename = f"{Path(filename).stem}.pdf"
            destination = available_path(output_dir, filename)
            temporary_path.replace(destination)
            print(f"Downloaded OneDrive file: {destination.name}")
            return [destination]
        finally:
            Path(temporary_name).unlink(missing_ok=True)


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Download shared OneDrive and SharePoint files into a project folder."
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
        help="show recognized links without downloading files",
    )
    parser.add_argument("links", nargs="+", help="OneDrive or SharePoint shared URLs")
    args = parser.parse_args()

    try:
        for link in args.links:
            if not is_onedrive_url(link):
                raise ValueError(f"Not a supported OneDrive or SharePoint link: {link}")
            if args.dry_run:
                print(f"Would download OneDrive file or folder: {link}")
            else:
                download_file(link, args.output_dir)
        return 0
    except (OSError, ValueError) as error:
        print(f"OneDrive download failed: {error}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
