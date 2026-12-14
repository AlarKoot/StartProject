"""Load and normalize quantity expressions shared by message processors."""

import json
import re
from pathlib import Path
from typing import cast


_INTEGER = re.compile(r"(?:\d{1,3}(?:[ ,]\d{3})+|\d+)")


def load_quantity_settings(settings_path: Path) -> tuple[str, re.Pattern[str]]:
    try:
        settings: object = json.loads(settings_path.read_text(encoding="utf-8"))
    except OSError as error:
        raise ValueError(f"Could not read quantity settings '{settings_path}': {error}") from error
    except json.JSONDecodeError as error:
        raise ValueError(f"Invalid JSON in quantity settings '{settings_path}': {error}") from error

    if not isinstance(settings, dict):
        raise ValueError(f"'{settings_path}' must contain a JSON settings object.")
    quantity_settings = cast(dict[str, object], settings)
    destination = quantity_settings.get("quantity_destination")
    source = quantity_settings.get("quantity_source")
    if not isinstance(destination, str) or not destination or not destination.isalnum():
        raise ValueError(
            f"'{settings_path}' must contain an alphanumeric 'quantity_destination'."
        )
    if not isinstance(source, str) or not source:
        raise ValueError(f"'{settings_path}' must contain a non-empty 'quantity_source' regex.")
    try:
        pattern = re.compile(f"(?:{source})", re.IGNORECASE)
    except re.error as error:
        raise ValueError(f"Invalid 'quantity_source' regex in '{settings_path}': {error}") from error
    if set(pattern.groupindex) != {"quantity"}:
        raise ValueError(
            f"'quantity_source' in '{settings_path}' must contain exactly one named "
            "group, '(?P<quantity>...)', for the numeric quantity."
        )
    return destination, pattern


def parse_integer_quantity(value: str | None) -> int:
    if value is None or _INTEGER.fullmatch(value) is None:
        raise ValueError(f"Invalid positive integer quantity: {value!r}")
    quantity = int(value.replace(" ", "").replace(",", ""))
    if quantity <= 0:
        raise ValueError(f"Invalid positive integer quantity: {value!r}")
    return quantity
