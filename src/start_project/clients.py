import json
import re
from pathlib import Path
from typing import cast


CLIENTS_FILE = Path(__file__).with_name("clients.json")
PROJECT_ID_PATTERN = re.compile(r"^\s*(\d{7})(?!\d)")
DIMENSION_PATTERN = re.compile(
    r"(?<!\w)\d+(?:[.,]\d+)?\s*[x×]\s*\d+(?:[.,]\d+)?",
    re.IGNORECASE,
)
CLIENT_ORDER_ID_PATTERN = re.compile(r"(?<!\w)\d{10}(?!\w)")


def load_client_settings(clients_path: Path = CLIENTS_FILE) -> dict[str, object]:
    try:
        client_settings: object = json.loads(clients_path.read_text(encoding="utf-8"))
    except OSError as error:
        raise ValueError(
            f"Could not read clients file '{clients_path}': {error}"
        ) from error
    except json.JSONDecodeError as error:
        raise ValueError(
            f"Invalid JSON in clients file '{clients_path}': {error}"
        ) from error

    if not isinstance(client_settings, dict):
        raise ValueError(
            f"Clients file '{clients_path}' must contain a JSON object."
        )
    client_settings = cast(dict[str, object], client_settings)

    client_names_value = client_settings.get("client_names", {})
    if not isinstance(client_names_value, dict):
        raise ValueError("Setting 'client_names' in clients.json must be a JSON object.")

    client_names: dict[str, str] = {}
    for source, destination in cast(dict[object, object], client_names_value).items():
        if (
            not isinstance(source, str)
            or not source.strip()
            or not isinstance(destination, str)
            or not destination.strip()
        ):
            raise ValueError(
                "Every 'client_names' entry must have a non-empty source and destination."
            )
        source_pattern = source.strip()
        try:
            re.compile(source_pattern, re.IGNORECASE)
        except re.error as error:
            raise ValueError(
                f"Invalid 'client_names' source pattern '{source_pattern}': {error}"
            ) from error
        client_names[source_pattern] = destination.strip()

    client_name_exceptions_value = client_settings.get("client_name_exceptions", {})
    if not isinstance(client_name_exceptions_value, dict):
        raise ValueError(
            "Setting 'client_name_exceptions' in clients.json must be a JSON object."
        )

    starts_with_value = cast(dict[object, object], client_name_exceptions_value).get(
        "starts_with", {}
    )
    if not isinstance(starts_with_value, dict):
        raise ValueError(
            "Setting 'client_name_exceptions.starts_with' must be a JSON object."
        )

    starts_with: dict[str, str] = {}
    for source, destination in cast(dict[object, object], starts_with_value).items():
        if (
            not isinstance(source, str)
            or not source.strip()
            or not isinstance(destination, str)
            or not destination.strip()
        ):
            raise ValueError(
                "Every 'client_name_exceptions.starts_with' entry must have "
                "a non-empty source and destination."
            )
        starts_with[source.strip()] = destination.strip()

    client_name_suffixes_value = client_settings.get("client_name_suffixes", [])
    if not isinstance(client_name_suffixes_value, list):
        raise ValueError(
            "Setting 'client_name_suffixes' in clients.json must be a JSON array."
        )

    client_name_suffixes: list[str] = []
    for suffix in cast(list[object], client_name_suffixes_value):
        if not isinstance(suffix, str) or not suffix.strip():
            raise ValueError(
                "Every 'client_name_suffixes' entry must be a non-empty string."
            )
        client_name_suffixes.append(suffix.strip())

    return {
        "client_names": client_names,
        "client_name_exceptions": {"starts_with": starts_with},
        "client_name_suffixes": client_name_suffixes,
    }


def project_folder_name_from_subject(
    subject: str,
    client_names: dict[str, str] | None = None,
    client_name_exceptions: dict[str, dict[str, str]] | None = None,
    client_name_suffixes: list[str] | None = None,
) -> str:
    match = PROJECT_ID_PATTERN.match(subject)
    if match is None:
        raise ValueError(
            "The Outlook message title must start with a 7-digit project ID, "
            "for example '1263108'."
        )

    client_text = subject[match.end():].strip().lstrip("-–—").strip()
    if not client_text:
        return match.group(1)

    client_end = len(client_text)
    for boundary_pattern in (DIMENSION_PATTERN, CLIENT_ORDER_ID_PATTERN):
        boundary_match = boundary_pattern.search(client_text)
        if boundary_match is not None:
            client_end = min(client_end, boundary_match.start())
    client_text = client_text[:client_end]
    client_text = client_text.strip(" -–—.,;:")
    if not client_text:
        return match.group(1)

    client_name = rename_client_name(
        client_text,
        client_names or {},
        client_name_exceptions or {},
        client_name_suffixes or [],
    )
    if not client_name:
        return match.group(1)
    return f"{match.group(1)} {client_name}"


def project_folder_name_from_settings(subject: str, settings: dict[str, object]) -> str:
    return project_folder_name_from_subject(
        subject,
        cast(dict[str, str], settings["client_names"]),
        cast(dict[str, dict[str, str]], settings["client_name_exceptions"]),
        cast(list[str], settings["client_name_suffixes"]),
    )


def rename_client_name(
    client_text: str,
    client_names: dict[str, str],
    client_name_exceptions: dict[str, dict[str, str]],
    client_name_suffixes: list[str],
) -> str:
    client_text = strip_client_name_suffixes(client_text, client_name_suffixes)
    client_name = client_text
    for source, destination in sorted(
        client_names.items(),
        key=lambda mapping: len(mapping[0]),
        reverse=True,
    ):
        source_pattern = source.strip()
        try:
            source_match = re.match(source_pattern, client_text, re.IGNORECASE)
        except re.error as error:
            raise ValueError(
                f"Invalid client name source pattern '{source_pattern}': {error}"
            ) from error
        if source_match is None:
            continue
        if (
            source_match.end() < len(client_text)
            and client_text[source_match.end()].isalnum()
        ):
            continue
        client_name = destination
        break

    client_name = client_name.strip(" -–—.,;:")
    client_name = strip_client_name_suffixes(client_name, client_name_suffixes)
    client_name = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", client_name).rstrip(" .")
    if not client_name:
        return ""
    starts_with_exceptions = client_name_exceptions.get("starts_with", {})
    for source, destination in sorted(
        starts_with_exceptions.items(),
        key=lambda mapping: len(mapping[0]),
        reverse=True,
    ):
        if client_name[:len(source)].casefold() != source.casefold():
            continue
        if len(client_name) > len(source) and client_name[len(source)].isalnum():
            continue
        client_name = destination
        break

    return re.sub(r"\s+", "", client_name.lower())


def strip_client_name_suffixes(client_name: str, suffixes: list[str]) -> str:
    stripped_name = client_name.strip()
    ordered_suffixes = sorted(suffixes, key=len, reverse=True)
    while stripped_name:
        for suffix in ordered_suffixes:
            pattern = rf"(?:^|[\s,;]){re.escape(suffix)}[\s.,;]*$"
            updated_name = re.sub(
                pattern,
                "",
                stripped_name,
                flags=re.IGNORECASE,
            ).strip(" -–—.,;:")
            if updated_name != stripped_name:
                stripped_name = updated_name
                break
        else:
            return stripped_name
    return stripped_name
