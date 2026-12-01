#!/usr/bin/env python3
"""Download shared Dropbox files or folders into a project folder."""
from __future__ import annotations

import argparse
from email.message import Message
import os
from pathlib import Path
import re
import shutil
import sys
import tempfile
from urllib.parse import SplitResult, parse_qsl, urlencode, unquote, urlsplit, urlunsplit
from urllib.request import Request, urlopen
from zipfile import BadZipFile, ZipFile, is_zipfile


DROPBOX_HOSTS = {"dropbox.com", "db.tt"}
DROPBOX_PATH_PATTERN = re.compile(
    r"^/(?:s/[^/]+(?:/[^/]+)?|scl/(?:fi|fo)/[^/]+/[^/]+|sh/[^/]+/[^/]+)(?:/.*)?$",
    re.IGNORECASE,
)


def is_dropbox_url(link: str) -> bool:
    parsed = urlsplit(link)
    hostname = (parsed.hostname or "").casefold().rstrip(".")
    return (
        parsed.scheme.casefold() == "https"
        and (
            hostname in DROPBOX_HOSTS
            or hostname.endswith(".dropbox.com")
        )
        and (
            hostname == "db.tt"
            or DROPBOX_PATH_PATTERN.match(parsed.path) is not None
        )
    )


def safe_filename(value: str) -> str:
    filename = value.replace("\\", "/").rsplit("/", maxsplit=1)[-1].strip()
    filename = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", filename).rstrip(" .")
    return filename or "dropbox-download"


def available_path(directory: Path, filename: str) -> Path:
    destination = directory / filename
    stem, suffix = destination.stem, destination.suffix
    index = 2
    while destination.exists():
        destination = directory / f"{stem} ({index}){suffix}"
        index += 1
    return destination


def set_download_parameter(link: str) -> str:
    parsed = urlsplit(link)
    query = [(key, value) for key, value in parse_qsl(parsed.query) if key != "dl"]
    query.append(("dl", "1"))
    return urlunsplit(
        (parsed.scheme, parsed.netloc, parsed.path, urlencode(query), parsed.fragment)
    )


def _is_trusted_download_host(hostname: str) -> bool:
    hostname = hostname.casefold().rstrip(".")
    return (
        hostname == "dropbox.com"
        or hostname.endswith(".dropbox.com")
        or hostname == "dropboxusercontent.com"
        or hostname.endswith(".dropboxusercontent.com")
    )


def _response_filename(headers: object, url: str) -> str:
    disposition = Message()
    disposition["content-disposition"] = str(
        getattr(headers, "get")("Content-Disposition", "")
    )
    filename = disposition.get_filename()
    if not filename:
        filename = Path(unquote(urlsplit(url).path)).name
    return safe_filename(filename or "dropbox-download")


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
                destination = available_path(
                    output_dir,
                    safe_filename(entry.filename),
                )
                with archive.open(entry) as source, destination.open("wb") as target:
                    shutil.copyfileobj(source, target)
                with destination.open("rb") as pdf:
                    if pdf.read(5) != b"%PDF-":
                        destination.unlink()
                        raise ValueError(
                            f"Dropbox archive entry is not a PDF: {entry.filename}"
                        )
                extracted.append(destination)
                print(f"Downloaded PDF from Dropbox archive: {destination.name}")
    except BadZipFile as error:
        raise ValueError(f"Could not read Dropbox archive '{archive_path}': {error}") from error
    return extracted


def download_file(link: str, output_dir: Path) -> list[Path]:
    if not is_dropbox_url(link):
        raise ValueError(f"Not a supported Dropbox shared link: {link}")

    output_dir.mkdir(parents=True, exist_ok=True)
    request = Request(
        set_download_parameter(link),
        headers={"User-Agent": "Mozilla/5.0", "Accept": "*/*"},
    )
    with urlopen(request, timeout=120) as response:
        final_url = response.geturl()
        final_url_parts: SplitResult = urlsplit(str(final_url))
        final_host = (final_url_parts.hostname or "").casefold()
        if not _is_trusted_download_host(final_host):
            raise ValueError("Dropbox redirected to an unsupported host.")

        filename = _response_filename(response.headers, final_url)
        descriptor, temporary_name = tempfile.mkstemp(
            prefix=".dropbox-",
            suffix=".tmp",
            dir=output_dir,
        )
        downloaded: list[Path] = []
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
                raise ValueError("Dropbox returned an empty download.")

            temporary_path = Path(temporary_name)
            if is_zipfile(temporary_path):
                if Path(filename).suffix.casefold() != ".zip":
                    filename = f"{Path(filename).stem}.zip"
                archive_path = available_path(output_dir, filename)
                temporary_path.replace(archive_path)
                downloaded.append(archive_path)
                print(f"Downloaded Dropbox archive: {archive_path.name}")
                downloaded.extend(_extract_pdf_files(archive_path, output_dir))
            else:
                with temporary_path.open("rb") as source:
                    signature = source.read(5)
                if Path(filename).suffix.casefold() == ".pdf" and signature != b"%PDF-":
                    raise ValueError("Dropbox download is not a valid PDF.")
                destination = available_path(output_dir, filename)
                temporary_path.replace(destination)
                downloaded.append(destination)
                print(f"Downloaded Dropbox file: {destination.name}")
            return downloaded
        finally:
            Path(temporary_name).unlink(missing_ok=True)


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Download shared Dropbox files and folders into a project folder."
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
    parser.add_argument("links", nargs="+", help="Dropbox shared URLs")
    args = parser.parse_args()

    try:
        for link in args.links:
            if not is_dropbox_url(link):
                raise ValueError(f"Not a supported Dropbox shared link: {link}")
            if args.dry_run:
                print(f"Would download Dropbox file or folder: {link}")
            else:
                download_file(link, args.output_dir)
        return 0
    except (OSError, ValueError) as error:
        print(f"Dropbox download failed: {error}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
