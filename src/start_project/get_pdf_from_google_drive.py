#!/usr/bin/env python3
"""Download shared Google Drive files into a project folder."""
from __future__ import annotations

import argparse
from email.message import Message
from http.client import HTTPResponse
from html.parser import HTMLParser
import os
from pathlib import Path
import re
import sys
import tempfile
from urllib.parse import parse_qs, urlencode, urljoin, urlsplit
from urllib.request import HTTPCookieProcessor, OpenerDirector, Request, build_opener
from http.cookiejar import CookieJar


GOOGLE_DRIVE_HOSTS = {"drive.google.com", "docs.google.com"}
FILE_PATH_PATTERN = re.compile(r"/file/d/([^/]+)", re.IGNORECASE)


class DownloadFormParser(HTMLParser):
    def __init__(self) -> None:
        super().__init__()
        self.form_action: str | None = None
        self.form_method = "GET"
        self.inputs: dict[str, str] = {}
        self._inside_form = False

    def handle_starttag(
        self,
        tag: str,
        attrs: list[tuple[str, str | None]],
    ) -> None:
        attributes = dict(attrs)
        if tag.casefold() == "form" and not self._inside_form:
            self._inside_form = True
            self.form_action = attributes.get("action")
            self.form_method = (attributes.get("method") or "GET").upper()
        elif tag.casefold() == "input" and self._inside_form:
            name = attributes.get("name")
            if name:
                self.inputs[name] = attributes.get("value") or ""

    def handle_endtag(self, tag: str) -> None:
        if tag.casefold() == "form" and self._inside_form:
            self._inside_form = False


def safe_filename(value: str) -> str:
    filename = value.replace("\\", "/").rsplit("/", maxsplit=1)[-1].strip()
    filename = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", filename).rstrip(" .")
    return filename or "google-drive-download"


def available_path(directory: Path, filename: str) -> Path:
    destination = directory / filename
    stem, suffix = destination.stem, destination.suffix
    index = 2
    while destination.exists():
        destination = directory / f"{stem} ({index}){suffix}"
        index += 1
    return destination


def is_google_drive_host(hostname: str) -> bool:
    hostname = hostname.casefold().rstrip(".")
    return hostname in GOOGLE_DRIVE_HOSTS


def drive_file_id(link: str) -> str | None:
    parsed = urlsplit(link)
    if parsed.scheme.casefold() != "https" or not is_google_drive_host(
        parsed.hostname or ""
    ):
        return None

    match = FILE_PATH_PATTERN.search(parsed.path)
    if match is not None:
        return match.group(1)

    if parsed.path.casefold() in {"/open", "/uc", "/download"}:
        return parse_qs(parsed.query).get("id", [None])[0]
    return None


def is_google_drive_url(link: str) -> bool:
    return drive_file_id(link) is not None


def _trusted_google_url(url: str) -> bool:
    parsed = urlsplit(url)
    hostname = (parsed.hostname or "").casefold()
    return parsed.scheme.casefold() == "https" and (
        hostname == "google.com"
        or hostname.endswith(".google.com")
        or hostname == "googleusercontent.com"
        or hostname.endswith(".googleusercontent.com")
    )


def _response_filename(headers: object, url: str) -> str:
    disposition = Message()
    disposition["content-disposition"] = str(
        getattr(headers, "get")("Content-Disposition", "")
    )
    filename = disposition.get_filename()
    if not filename:
        filename = Path(urlsplit(url).path).name
    return safe_filename(filename or "google-drive-download")


def _open_download(opener: OpenerDirector, url: str) -> HTTPResponse:
    request = Request(url, headers={"User-Agent": "Mozilla/5.0"})
    return opener.open(request, timeout=120)


def download_file(link: str, output_dir: Path) -> Path:
    file_id = drive_file_id(link)
    if file_id is None:
        raise ValueError(f"Unsupported Google Drive file link: {link}")

    output_dir.mkdir(parents=True, exist_ok=True)
    opener = build_opener(HTTPCookieProcessor(CookieJar()))
    download_url = "https://drive.google.com/uc?" + urlencode(
        {"export": "download", "id": file_id}
    )

    for _ in range(3):
        with _open_download(opener, download_url) as response:
            final_url = response.url
            if not _trusted_google_url(final_url):
                raise ValueError("Google Drive redirected to an unsupported host.")

            content_type = response.headers.get("Content-Type", "").casefold()
            prefix = response.read(64 * 1024) if "text/html" in content_type else b""
            if prefix.lstrip().lower().startswith((b"<!doctype html", b"<html")):
                parser = DownloadFormParser()
                parser.feed(prefix.decode("utf-8", "replace"))
                if not parser.form_action:
                    raise ValueError(
                        "Google Drive returned a web page instead of a downloadable file. "
                        "Check that the file is shared for access."
                    )

                action = urljoin(final_url, parser.form_action)
                if not _trusted_google_url(action):
                    raise ValueError("Google Drive returned an unsupported form URL.")
                if parser.form_method == "POST":
                    download_url = action
                else:
                    separator = "&" if "?" in action else "?"
                    download_url = action + separator + urlencode(parser.inputs)
                continue

            filename = _response_filename(response.headers, final_url)
            destination = available_path(output_dir, filename)
            descriptor, temporary_name = tempfile.mkstemp(
                prefix=".google-drive-",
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
                    raise ValueError("Google Drive returned an empty download.")
                Path(temporary_name).replace(destination)
            finally:
                Path(temporary_name).unlink(missing_ok=True)

            print(f"Downloaded Google Drive file: {destination.name}")
            return destination

    raise ValueError("Google Drive download confirmation did not complete.")


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Download shared Google Drive files into a project folder."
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
    parser.add_argument("links", nargs="+", help="Google Drive file URLs")
    args = parser.parse_args()

    try:
        for link in args.links:
            if not is_google_drive_url(link):
                raise ValueError(f"Not a supported Google Drive file link: {link}")
            if args.dry_run:
                print(f"Would download Google Drive file: {link}")
            else:
                download_file(link, args.output_dir)
        return 0
    except (OSError, ValueError) as error:
        print(f"Google Drive download failed: {error}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
