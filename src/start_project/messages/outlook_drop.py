"""Decode Outlook virtual-file descriptors."""

from __future__ import annotations

import json
import os
import struct
from pathlib import Path
from typing import cast

SETTINGS_FILE = Path(__file__).resolve().parent.parent / "settings.json"


def _outlook_drop_settings() -> tuple[int, int, int, list[str]]:
    try:
        settings: object = json.loads(SETTINGS_FILE.read_text(encoding="utf-8"))
    except OSError as error:
        raise ValueError(f"Could not read settings file '{SETTINGS_FILE}': {error}") from error
    except json.JSONDecodeError as error:
        raise ValueError(f"Invalid JSON in settings file '{SETTINGS_FILE}': {error}") from error

    if not isinstance(settings, dict):
        raise ValueError(f"Settings file '{SETTINGS_FILE}' must contain a JSON object.")
    outlook_value = cast(dict[str, object], settings).get("outlook_drop")
    if not isinstance(outlook_value, dict):
        raise ValueError("Setting 'outlook_drop' must be a JSON object.")
    outlook = cast(dict[str, object], outlook_value)

    def positive_integer(key: str) -> int:
        value = outlook.get(key)
        if not isinstance(value, int) or isinstance(value, bool) or value <= 0:
            raise ValueError(f"Setting 'outlook_drop.{key}' must be a positive integer.")
        return value

    offset = positive_integer("file_descriptor_name_offset")
    unicode_size = positive_integer("file_descriptor_w_name_size")
    ansi_size = positive_integer("file_descriptor_a_name_size")
    if unicode_size % 2:
        raise ValueError("Setting 'outlook_drop.file_descriptor_w_name_size' must be even.")
    suffixes_value = outlook.get("message_suffixes")
    if not isinstance(suffixes_value, list) or not suffixes_value:
        raise ValueError("Setting 'outlook_drop.message_suffixes' must be a non-empty list of filename extensions.")
    suffixes: list[str] = []
    for suffix in cast(list[object], suffixes_value):
        if (
            not isinstance(suffix, str)
            or not suffix.startswith(".")
            or suffix in {".", ".."}
            or "/" in suffix
            or "\\" in suffix
        ):
            raise ValueError("Setting 'outlook_drop.message_suffixes' must be a non-empty list of filename extensions.")
        suffixes.append(suffix.casefold())
    return offset, unicode_size, ansi_size, suffixes


def descriptor_filename(data: bytes, *, unicode_name: bool) -> str:
    name_offset, unicode_size, ansi_size, message_suffixes = _outlook_drop_settings()
    if len(data) < 4:
        raise ValueError("Outlook supplied incomplete message metadata.")

    (item_count,) = struct.unpack_from("<I", data)
    if item_count == 0:
        raise ValueError("Outlook did not provide a message descriptor.")
    if item_count > 1:
        raise ValueError("Drop one Outlook message at a time.")

    descriptor_size = name_offset + (unicode_size if unicode_name else ansi_size)
    descriptor_end = 4 + descriptor_size
    if len(data) < descriptor_end:
        raise ValueError("Outlook supplied incomplete message metadata.")

    name_start = 4 + name_offset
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
    if Path(safe_name).suffix.casefold() not in message_suffixes:
        raise ValueError(
            f"Drop an Outlook message with a {' or '.join(message_suffixes)} filename."
        )
    return safe_name
