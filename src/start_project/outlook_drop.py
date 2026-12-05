"""Extract virtual Outlook message files from Windows drag-and-drop data."""

from __future__ import annotations

import os
import re
import struct
from pathlib import Path

from PySide6.QtCore import QMimeData

WINDOWS_MIME_PREFIX = "application/x-qt-windows-mime"
FILE_DESCRIPTOR_FORMATS = ("FileGroupDescriptorW", "FileGroupDescriptor")
VIRTUAL_FILE_GROUP_FORMATS = {name.casefold() for name in FILE_DESCRIPTOR_FORMATS}
FILE_CONTENTS_FORMAT = "FileContents"
FILE_DESCRIPTOR_NAME_OFFSET = 72
FILE_DESCRIPTOR_W_NAME_SIZE = 260 * 2
FILE_DESCRIPTOR_A_NAME_SIZE = 260
FILE_DESCRIPTOR_W_SIZE = FILE_DESCRIPTOR_NAME_OFFSET + FILE_DESCRIPTOR_W_NAME_SIZE
FILE_DESCRIPTOR_A_SIZE = FILE_DESCRIPTOR_NAME_OFFSET + FILE_DESCRIPTOR_A_NAME_SIZE
MESSAGE_SUFFIXES = {".msg", ".eml"}
_FORMAT_PARAMETER = re.compile(r"^([^=]+)=(.*)$")


def _windows_format(format_name: str) -> tuple[str, int | None] | None:
    parts = format_name.split(";")
    if not parts or parts[0].casefold() != WINDOWS_MIME_PREFIX:
        return None

    parameters: dict[str, str] = {}
    for part in parts[1:]:
        match = _FORMAT_PARAMETER.match(part.strip())
        if match is not None:
            parameters[match.group(1).strip().casefold()] = (
                match.group(2).strip().strip('"')
            )

    native_name = parameters.get("value")
    if native_name is None:
        return None
    index_value = parameters.get("index")
    if index_value is None:
        return native_name, None
    try:
        return native_name, int(index_value)
    except ValueError:
        return None


def has_virtual_message(mime_data: QMimeData) -> bool:
    return any(
        parsed[0].casefold() in VIRTUAL_FILE_GROUP_FORMATS
        for format_name in mime_data.formats()
        if (parsed := _windows_format(format_name)) is not None
    )


def _descriptor_filename(data: bytes, *, unicode_name: bool) -> str:
    if len(data) < 4:
        raise ValueError("Outlook supplied incomplete message metadata.")

    (item_count,) = struct.unpack_from("<I", data)
    if item_count == 0:
        raise ValueError("Outlook did not provide a message descriptor.")
    if item_count > 1:
        raise ValueError("Drop one Outlook message at a time.")

    descriptor_size = (
        FILE_DESCRIPTOR_W_SIZE if unicode_name else FILE_DESCRIPTOR_A_SIZE
    )
    descriptor_end = 4 + descriptor_size
    if len(data) < descriptor_end:
        raise ValueError("Outlook supplied incomplete message metadata.")

    name_start = 4 + FILE_DESCRIPTOR_NAME_OFFSET
    name_data = data[name_start:descriptor_end]
    if unicode_name:
        filename = name_data.decode("utf-16-le", errors="replace")
    else:
        encoding = "mbcs" if os.name == "nt" else "cp1252"
        filename = name_data.decode(encoding, errors="replace")
    filename = filename.split("\0", 1)[0]
    if not filename:
        raise ValueError("Outlook did not provide a message filename.")

    safe_name = Path(filename.replace("\\", "/")).name
    if Path(safe_name).suffix.casefold() not in MESSAGE_SUFFIXES:
        raise ValueError("Drop an Outlook message with a .msg or .eml filename.")
    return safe_name


def virtual_message_from_mime_data(mime_data: QMimeData) -> tuple[str, bytes]:
    formats = mime_data.formats()
    parsed_formats = [
        (format_name, _windows_format(format_name))
        for format_name in formats
    ]

    descriptor = next(
        (
            (format_name, native_name)
            for format_name, parsed in parsed_formats
            if parsed is not None
            for native_name, _ in (parsed,)
            if native_name.casefold() == "filegroupdescriptorw"
        ),
        None,
    )
    unicode_name = descriptor is not None
    if descriptor is None:
        descriptor = next(
            (
                (format_name, native_name)
                for format_name, parsed in parsed_formats
                if parsed is not None
                for native_name, _ in (parsed,)
                if native_name.casefold() == "filegroupdescriptor"
            ),
            None,
        )
    if descriptor is None:
        raise ValueError(
            "Outlook did not provide a message file. Save it as .msg or .eml, "
            "then drop the saved file."
        )

    filename = _descriptor_filename(
        bytes(mime_data.data(descriptor[0]).data()),
        unicode_name=unicode_name,
    )
    content_formats = [
        (format_name, index)
        for format_name, parsed in parsed_formats
        if parsed is not None
        for native_name, index in (parsed,)
        if native_name.casefold() == FILE_CONTENTS_FORMAT.casefold()
    ]
    if not content_formats:
        raise ValueError("Outlook did not provide the message contents.")

    advertised_indexes = {
        index for _, index in content_formats if index is not None
    }
    has_unindexed_contents = any(
        index is None for _, index in content_formats
    )
    if has_unindexed_contents and 0 not in advertised_indexes:
        content_formats.append(
            (
                f'{WINDOWS_MIME_PREFIX};value="{FILE_CONTENTS_FORMAT}";index=0',
                0,
            )
        )

    content_formats.sort(
        key=lambda item: (
            0 if item[1] == 0 else 1 if item[1] is None else item[1] + 2
        )
    )
    for format_name, _ in content_formats:
        content = bytes(mime_data.data(format_name).data())
        if content:
            return filename, content

    available_indexes = ", ".join(
        str(index) for index in sorted(advertised_indexes)
    )
    if not available_indexes:
        available_indexes = "unindexed"
    raise ValueError(
        "Outlook advertised message contents but returned no data "
        f"(FileContents indexes: {available_indexes})."
    )
