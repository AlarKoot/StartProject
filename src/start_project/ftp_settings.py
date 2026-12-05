"""Load grouped FTP site configuration."""

from __future__ import annotations

import json
from pathlib import Path
from typing import cast


FTP_SETTINGS_FILE = Path(__file__).with_name("ftp_list.json")
DEFAULT_FTP_SITE = "Eskaro"


def read_ftp_sites(
    settings_path: Path | str = FTP_SETTINGS_FILE,
) -> dict[str, dict[str, object]]:
    path = Path(settings_path)
    try:
        settings: object = json.loads(path.read_text(encoding="utf-8"))
    except OSError as error:
        raise ValueError(f"Could not read FTP settings file '{path}': {error}") from error
    except json.JSONDecodeError as error:
        raise ValueError(f"Invalid JSON in FTP settings file '{path}': {error}") from error

    if not isinstance(settings, dict):
        raise ValueError(f"FTP settings file '{path}' must contain a JSON object.")

    sites: dict[str, dict[str, object]] = {}
    for site_name, site_settings in cast(dict[object, object], settings).items():
        if (
            not isinstance(site_name, str)
            or not site_name.strip()
            or not isinstance(site_settings, dict)
        ):
            raise ValueError(
                f"Every entry in FTP settings file '{path}' must be a named "
                "site object."
            )
        sites[site_name] = cast(dict[str, object], site_settings)
    return sites


def validate_ftp_site(
    site_settings: object,
    site_name: str = DEFAULT_FTP_SITE,
) -> dict[str, object]:
    if not isinstance(site_settings, dict):
        raise ValueError(f"FTP site '{site_name}' must be a JSON object.")
    settings = cast(dict[str, object], site_settings)
    if "username" in settings or "password" in settings:
        raise ValueError(
            "Remove plaintext FTP credentials from the settings file; "
            f"store them in the keyring service '{site_name.casefold()}'."
        )

    required_keys: dict[str, type[str] | type[int]] = {
        "host": str,
        "dir": str,
        "timeout": int,
        "retries": int,
        "retry_delay": int,
    }
    missing_keys = [key for key in required_keys if key not in settings]
    if missing_keys:
        raise ValueError(
            f"FTP site '{site_name}' is missing required settings: "
            f"{', '.join(missing_keys)}."
        )

    normalized = dict(settings)
    for key, expected_type in required_keys.items():
        value = settings[key]
        if not isinstance(value, expected_type):
            raise TypeError(
                f"FTP setting '{site_name}.{key}' must be of type "
                f"{expected_type.__name__}, got {type(value).__name__}."
            )

    path = settings.get(
        "path",
        f"ftp://{settings['host']}/{settings['dir']}/",
    )
    if not isinstance(path, str):
        raise TypeError(f"FTP setting '{site_name}.path' must be a string.")
    normalized["path"] = path

    logging = settings.get("logging", "Off")
    if not isinstance(logging, str) or logging.casefold() not in {"on", "off"}:
        raise ValueError(f"FTP setting '{site_name}.logging' must be 'On' or 'Off'.")
    normalized["logging"] = logging
    return normalized


def load_ftp_site_settings(
    settings_path: Path | str = FTP_SETTINGS_FILE,
    site_name: str = DEFAULT_FTP_SITE,
) -> dict[str, object]:
    path = Path(settings_path)
    sites = read_ftp_sites(path)
    if site_name not in sites:
        available_sites = ", ".join(sorted(sites)) or "none"
        raise ValueError(
            f"FTP site '{site_name}' was not found in '{path}'. "
            f"Available sites: {available_sites}."
        )
    return validate_ftp_site(sites[site_name], site_name)
