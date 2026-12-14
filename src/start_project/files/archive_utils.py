"""Safely extract supported files from ZIP and 7-Zip archives."""

from __future__ import annotations

import re
import shutil
import tempfile
import zipfile
from pathlib import Path, PureWindowsPath
from typing import Iterable

import py7zr


ARCHIVE_SUFFIXES = {".7z", ".7zip", ".zip"}
_INVALID_FILENAME_CHARACTERS = re.compile(r'[<>:"/\\|?*\x00-\x1f]')


def _safe_filename(value: str) -> str:
    filename = value.replace("\\", "/").rsplit("/", maxsplit=1)[-1].strip()
    filename = _INVALID_FILENAME_CHARACTERS.sub("_", filename).rstrip(" .")
    if not filename or filename in {".", ".."}:
        raise ValueError(f"Archive entry has an invalid filename: {value!r}")
    return filename


def _safe_member_path(value: str) -> PureWindowsPath | None:
    member = PureWindowsPath(value)
    if (
        member.drive
        or member.root
        or not member.parts
        or any(part in {".", ".."} for part in member.parts)
    ):
        return None
    return member


def _available_path(directory: Path, filename: str) -> Path:
    destination = directory / filename
    index = 2
    while destination.exists():
        destination = directory / (
            f"{Path(filename).stem} ({index}){Path(filename).suffix}"
        )
        index += 1
    return destination


def _extract_zip(
    archive_path: Path,
    output_directory: Path,
    allowed_file_types: set[str],
) -> list[Path]:
    extracted: list[Path] = []
    try:
        with zipfile.ZipFile(archive_path) as archive:
            for entry in archive.infolist():
                member = _safe_member_path(entry.filename)
                if (
                    entry.is_dir()
                    or member is None
                    or member.suffix.casefold() not in allowed_file_types
                ):
                    continue
                destination = _available_path(
                    output_directory,
                    _safe_filename(entry.filename),
                )
                with archive.open(entry) as source, destination.open("wb") as target:
                    shutil.copyfileobj(source, target)
                extracted.append(destination)
    except (OSError, RuntimeError, zipfile.BadZipFile) as error:
        raise ValueError(f"Could not extract archive '{archive_path}': {error}") from error
    return extracted


def _extract_7zip(
    archive_path: Path,
    output_directory: Path,
    allowed_file_types: set[str],
) -> list[Path]:
    extracted: list[Path] = []
    with tempfile.TemporaryDirectory(prefix="start-project-archive-") as directory:
        temporary_directory = Path(directory)
        try:
            with py7zr.SevenZipFile(archive_path, mode="r") as archive:
                targets: list[str] = []
                safe_members: dict[str, PureWindowsPath] = {}
                for name in archive.getnames():
                    member = _safe_member_path(name)
                    if (
                        member is None
                        or name.endswith(("/", "\\"))
                        or member.suffix.casefold() not in allowed_file_types
                    ):
                        continue
                    targets.append(name)
                    safe_members[name] = member
                if targets:
                    archive.extract(path=temporary_directory, targets=targets)
        except (OSError, ValueError, py7zr.exceptions.ArchiveError) as error:
            raise ValueError(
                f"Could not extract 7-Zip archive '{archive_path}': {error}"
            ) from error

        temporary_root = temporary_directory.resolve()
        for name, member in safe_members.items():
            extracted_path = temporary_directory.joinpath(*member.parts)
            if not extracted_path.is_file():
                continue
            current_path = temporary_directory
            contains_symlink = False
            for part in member.parts:
                current_path /= part
                if current_path.is_symlink():
                    contains_symlink = True
                    break
            if contains_symlink:
                continue
            resolved_path = extracted_path.resolve()
            if not resolved_path.is_relative_to(temporary_root):
                continue
            destination = _available_path(
                output_directory,
                _safe_filename(name),
            )
            try:
                shutil.copy2(resolved_path, destination)
            except OSError as error:
                raise ValueError(
                    f"Could not save archived file '{destination.name}': {error}"
                ) from error
            extracted.append(destination)
    return extracted


def extract_archives(
    archive_paths: Iterable[Path],
    output_directory: Path,
    allowed_file_types: list[str],
) -> list[Path]:
    """Extract allowlisted files from each archive, flattening into output_directory."""
    output_directory.mkdir(parents=True, exist_ok=True)
    allowed = {file_type.casefold() for file_type in allowed_file_types}
    extracted: list[Path] = []
    for archive_path in archive_paths:
        suffix = archive_path.suffix.casefold()
        if suffix not in ARCHIVE_SUFFIXES:
            continue
        if zipfile.is_zipfile(archive_path):
            extracted.extend(_extract_zip(archive_path, output_directory, allowed))
        else:
            extracted.extend(_extract_7zip(archive_path, output_directory, allowed))
    return extracted
