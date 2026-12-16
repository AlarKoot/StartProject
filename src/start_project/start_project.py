import base64
import ctypes
import json
import os
import re
import shutil
import subprocess
import sys
from datetime import datetime, timezone
from email import policy
from email.parser import BytesParser
from io import TextIOWrapper
from pathlib import Path
from pathlib import PureWindowsPath
from typing import cast

import extract_msg


SETTINGS_FILE = Path(__file__).with_name("settings.json")
CLIENTS_FILE = Path(__file__).with_name("clients.json")
PROJECT_ID_PATTERN = re.compile(r"^\s*(\d{7})(?!\d)")
DIMENSION_PATTERN = re.compile(
    r"(?<!\w)\d+(?:[.,]\d+)?\s*[x×]\s*\d+(?:[.,]\d+)?",
    re.IGNORECASE,
)
CLIENT_ORDER_ID_PATTERN = re.compile(r"(?<!\w)\d{10}(?!\w)")


DEFAULT_DOWNLOAD_FILE_TYPES = [
    ".pdf",
    ".ai",
    ".eps",
    ".svg",
    ".png",
    ".zip",
    ".7zip",
    ".jpg",
    ".jpeg",
    ".tif",
    ".tiff",
]


def relative_project_path(value: str, setting: str = "save_message_path") -> Path:
    subfolder = PureWindowsPath(value)
    if (
        not value.strip()
        or subfolder.drive
        or subfolder.root
        or not subfolder.parts
        or any(part in {".", ".."} for part in subfolder.parts)
    ):
        raise ValueError(
            f"'{setting}' must be a relative folder path without "
            "'.' or '..' components."
        )
    return Path(*subfolder.parts)


def project_folder_for_message(message_path: Path, save_message_path: Path) -> Path:
    project_folder = message_path.parent
    for component in reversed(save_message_path.parts):
        if project_folder.name.casefold() != component.casefold():
            return message_path.parent
        project_folder = project_folder.parent
    return project_folder


def is_downloadable_file(filename: str, download_file_types: list[str]) -> bool:
    suffix = (
        filename.casefold()
        if filename.startswith(".")
        else Path(filename).suffix.casefold()
    )
    return suffix in download_file_types or (
        suffix == ".7z" and ".7zip" in download_file_types
    )


def normalize_download_file_types(value: object) -> list[str]:
    if not isinstance(value, list) or not value:
        raise ValueError(
            "Setting 'save_attachment_types' must be a non-empty JSON array."
        )

    file_types: list[str] = []
    for file_type in cast(list[object], value):
        if (
            not isinstance(file_type, str)
            or not file_type.startswith(".")
            or file_type in {".", ".."}
            or "/" in file_type
            or "\\" in file_type
        ):
            raise ValueError(
                "Every 'save_attachment_types' entry must be a filename extension "
                "beginning with a dot."
            )
        normalized_type = file_type.casefold()
        if normalized_type not in file_types:
            file_types.append(normalized_type)
    return file_types


def load_settings(settings_path: Path = SETTINGS_FILE) -> dict[str, object]:
    try:
        settings: object = json.loads(settings_path.read_text(encoding="utf-8"))
    except OSError as error:
        raise ValueError(f"Could not read settings file '{settings_path}': {error}") from error
    except json.JSONDecodeError as error:
        raise ValueError(f"Invalid JSON in settings file '{settings_path}': {error}") from error

    if not isinstance(settings, dict):
        raise ValueError(f"Settings file '{settings_path}' must contain a JSON object.")
    settings = cast(dict[str, object], settings)

    try:
        client_settings: object = json.loads(CLIENTS_FILE.read_text(encoding="utf-8"))
    except OSError as error:
        raise ValueError(
            f"Could not read clients file '{CLIENTS_FILE}': {error}"
        ) from error
    except json.JSONDecodeError as error:
        raise ValueError(
            f"Invalid JSON in clients file '{CLIENTS_FILE}': {error}"
        ) from error

    if not isinstance(client_settings, dict):
        raise ValueError(
            f"Clients file '{CLIENTS_FILE}' must contain a JSON object."
        )
    client_settings = cast(dict[str, object], client_settings)

    if "working_folder" not in settings and "destination_folder" in settings:
        settings["working_folder"] = settings["destination_folder"]
    required = ("template_folder", "working_folder")
    for key in required:
        value: object = settings.get(key)
        if not isinstance(value, str) or not value.strip():
            raise ValueError(f"Setting '{key}' must be a non-empty string.")

    save_message_path_value = settings.get(
        "save_message_path",
        settings.get(
            "download_message_path",
            settings.get("message_subfolder"),
        ),
    )
    if not isinstance(save_message_path_value, str) or not save_message_path_value.strip():
        raise ValueError("Setting 'save_message_path' must be a non-empty string.")
    save_message_path = relative_project_path(save_message_path_value)
    save_attachments_path_value = settings.get(
        "save_attachments_path",
        settings.get("download_attachment_path", save_message_path_value),
    )
    if (
        not isinstance(save_attachments_path_value, str)
        or not save_attachments_path_value.strip()
    ):
        raise ValueError("Setting 'save_attachments_path' must be a non-empty string.")
    save_attachments_path = relative_project_path(
        save_attachments_path_value,
        "save_attachments_path",
    )

    save_attachment_types = normalize_download_file_types(
        settings.get(
            "save_attachment_types",
            settings.get(
                "download_attachment_types",
                settings.get("download_file_types", DEFAULT_DOWNLOAD_FILE_TYPES),
            ),
        )
    )

    extract_saved_archives = settings.get(
        "extract_saved_archives", settings.get("extract_archives", True)
    )
    if not isinstance(extract_saved_archives, bool):
        raise ValueError("Setting 'extract_saved_archives' must be true or false.")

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
        client_names[source.strip()] = destination.strip()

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

    read_message_data_by_default = settings.get("read_message_data_by_default", True)
    if not isinstance(read_message_data_by_default, bool):
        raise ValueError("Setting 'read_message_data_by_default' must be true or false.")

    open_after_processing = settings.get("open_after_processing", True)
    if not isinstance(open_after_processing, bool):
        raise ValueError(
            "Setting 'open_after_processing' must be true or false."
        )
    default_open_path_key = "save_attachments_path"
    open_after_processing_path_value = settings.get(
        "open_after_processing_path",
        default_open_path_key,
    )
    if (
        not isinstance(open_after_processing_path_value, str)
        or not open_after_processing_path_value.strip()
    ):
        raise ValueError(
            "Setting 'open_after_processing_path' must be a non-empty string."
        )
    if open_after_processing_path_value in {
        "download_attachment_path",
        "save_attachments_path",
    }:
        open_after_processing_path_value = save_attachments_path_value
    open_after_processing_path = relative_project_path(
        open_after_processing_path_value,
        "open_after_processing_path",
    )

    loaded_settings: dict[str, object] = {
        key: cast(str, settings[key]).strip() for key in required
    }
    loaded_settings["save_message_path"] = save_message_path_value.strip()
    loaded_settings["save_attachments_path"] = save_attachments_path_value.strip()
    loaded_settings["save_attachment_types"] = save_attachment_types
    loaded_settings["extract_saved_archives"] = extract_saved_archives
    loaded_settings["client_names"] = client_names
    loaded_settings["client_name_exceptions"] = {"starts_with": starts_with}
    loaded_settings["client_name_suffixes"] = client_name_suffixes
    loaded_settings["read_message_data_by_default"] = read_message_data_by_default
    loaded_settings["open_after_processing"] = open_after_processing
    loaded_settings["open_after_processing_path"] = str(open_after_processing_path)
    return loaded_settings


def read_message_subject(message_path: Path) -> str:
    if message_path.suffix.casefold() == ".eml":
        with message_path.open("rb") as message_file:
            message = BytesParser(policy=policy.default).parse(
                message_file,
                headersonly=True,
            )
        return str(message.get("subject", ""))

    if message_path.suffix.casefold() != ".msg":
        raise ValueError(f"Expected an Outlook .msg or .eml file: {message_path}")

    try:
        message = extract_msg.Message(str(message_path))
        try:
            return message.subject or ""
        finally:
            message.close()
    except extract_msg.exceptions.ExMsgBaseException as error:
        raise ValueError(f"Could not read Outlook message '{message_path}': {error}") from error


def project_id_from_subject(subject: str) -> str:
    match = PROJECT_ID_PATTERN.match(subject)
    if match is None:
        raise ValueError(
            "The Outlook message title must start with a 7-digit project ID, "
            "for example '1263108'."
        )
    return match.group(1)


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

    client_text = strip_client_name_suffixes(client_text, client_name_suffixes or [])
    client_name = client_text
    for source, destination in sorted(
        (client_names or {}).items(),
        key=lambda mapping: len(mapping[0]),
        reverse=True,
    ):
        source = source.strip()
        if client_text[:len(source)].casefold() != source.casefold():
            continue
        if len(client_text) > len(source) and client_text[len(source)].isalnum():
            continue
        client_name = destination
        break

    client_name = client_name.strip(" -–—.,;:")
    client_name = strip_client_name_suffixes(client_name, client_name_suffixes or [])
    client_name = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", client_name).rstrip(" .")
    if not client_name:
        return match.group(1)
    starts_with_exceptions = (client_name_exceptions or {}).get("starts_with", {}    )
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

    client_name = re.sub(r"\s+", "", client_name.lower())
    return f"{match.group(1)} {client_name}"


def project_folder_name_from_settings(subject: str, settings: dict[str, object]) -> str:
    return project_folder_name_from_subject(
        subject,
        cast(dict[str, str], settings["client_names"]),
        cast(dict[str, dict[str, str]], settings["client_name_exceptions"]),
        cast(list[str], settings["client_name_suffixes"]),
    )


def validate_project_folder_name(name: str) -> str:
    if (
        not name.strip()
        or name in {".", ".."}
        or name.endswith((" ", "."))
        or re.search(r'[<>:"/\\|?*\x00-\x1f]', name)
        or re.fullmatch(
            r"(?:CON|PRN|AUX|NUL|CONIN\$|CONOUT\$|COM[1-9\u00b9\u00b2\u00b3]|LPT[1-9\u00b9\u00b2\u00b3])",
            name.partition(".")[0].rstrip(" "),
            re.IGNORECASE,
        )
    ):
        raise ValueError("Enter a valid Windows folder name without a path.")
    return name


def strip_client_name_suffixes(client_name: str, suffixes: list[str]) -> str:
    stripped_name = client_name.strip()
    ordered_suffixes = sorted(suffixes, key=len, reverse=True)
    while stripped_name:
        for suffix in ordered_suffixes:
            pattern = rf"(?:^|[\s,;]){re.escape(suffix)}[\s.,;]*$"
            updated_name = re.sub(pattern, "", stripped_name, flags=re.IGNORECASE).strip(
                " -–—.,;:"
            )
            if updated_name != stripped_name:
                stripped_name = updated_name
                break
        else:
            return stripped_name
    return stripped_name


def reveal_project_folder(project_folder: Path) -> None:
    if sys.platform == "win32":
        try:
            os.startfile(str(project_folder))
        except OSError as error:
            print(f"Warning: Could not open project folder in Explorer: {error}", file=sys.stderr)


def open_after_processing_directory(
    project_folder: Path,
    settings: dict[str, object],
) -> Path:
    return project_folder / relative_project_path(
        cast(str, settings["open_after_processing_path"]),
        "open_after_processing_path",
    )


def set_folder_creation_time(folder: Path, created_at: datetime) -> None:
    if sys.platform != "win32":
        raise OSError("Setting a folder's creation time is supported only on Windows.")

    class FileTime(ctypes.Structure):
        _fields_ = [("low", ctypes.c_uint32), ("high", ctypes.c_uint32)]

    timestamp = created_at.astimezone(timezone.utc)
    epoch = datetime(1601, 1, 1, tzinfo=timezone.utc)
    elapsed = timestamp - epoch
    ticks = (
        elapsed.days * 864_000_000_000
        + elapsed.seconds * 10_000_000
        + elapsed.microseconds * 10
    )
    file_time = FileTime(ticks & 0xFFFFFFFF, ticks >> 32)

    kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
    create_file = kernel32.CreateFileW
    create_file.argtypes = (
        ctypes.c_wchar_p,
        ctypes.c_uint32,
        ctypes.c_uint32,
        ctypes.c_void_p,
        ctypes.c_uint32,
        ctypes.c_uint32,
        ctypes.c_void_p,
    )
    create_file.restype = ctypes.c_void_p
    handle = create_file(
        str(folder.resolve()),
        0x00000100,
        0x00000001 | 0x00000002 | 0x00000004,
        None,
        3,
        0x02000000,
        None,
    )
    if handle == ctypes.c_void_p(-1).value:
        error_code = ctypes.get_last_error()
        raise OSError(error_code, ctypes.FormatError(error_code), str(folder))

    try:
        set_file_time = kernel32.SetFileTime
        set_file_time.argtypes = (
            ctypes.c_void_p,
            ctypes.POINTER(FileTime),
            ctypes.c_void_p,
            ctypes.c_void_p,
        )
        set_file_time.restype = ctypes.c_int
        if not set_file_time(
            handle,
            ctypes.byref(file_time),
            None,
            ctypes.byref(file_time),
        ):
            error_code = ctypes.get_last_error()
            raise OSError(error_code, ctypes.FormatError(error_code), str(folder))
    finally:
        close_handle = kernel32.CloseHandle
        close_handle.argtypes = (ctypes.c_void_p,)
        close_handle.restype = ctypes.c_int
        close_handle(handle)


def pin_folder_to_quick_access(folder: Path) -> None:
    if sys.platform != "win32":
        raise OSError("Pinning a folder to Quick Access is supported only on Windows.")

    def quote_powershell(value: str) -> str:
        return "'" + value.replace("'", "''") + "'"

    parent = str(folder.resolve().parent)
    name = folder.name
    path = str(folder.resolve())
    command = (
        "$ErrorActionPreference = 'Stop'; "
        "$shell = New-Object -ComObject Shell.Application; "
        f"$parent = $shell.Namespace({quote_powershell(parent)}); "
        "if ($null -eq $parent) { throw 'Could not open the project parent folder.' }; "
        f"$item = $parent.ParseName({quote_powershell(name)}); "
        "if ($null -eq $item) { throw 'Could not find the project folder in Explorer.' }; "
        "$item.InvokeVerb('pintohome'); "
        "$quickAccess = $shell.Namespace('shell:::{679f85cb-0220-4080-b29b-5540cc05aab6}'); "
        "if ($null -eq $quickAccess) { throw 'Could not open the Quick Access namespace.' }; "
        "$pinned = $false; "
        "for ($attempt = 0; $attempt -lt 20 -and -not $pinned; $attempt++) { "
        "foreach ($entry in $quickAccess.Items()) { "
        f"if ([string]::Equals($entry.Path, {quote_powershell(path)}, "
        "[System.StringComparison]::OrdinalIgnoreCase)) { $pinned = $true; break } "
        "}; "
        "if (-not $pinned) { Start-Sleep -Milliseconds 250 } "
        "}; "
        "if (-not $pinned) { throw 'Windows did not confirm the project folder in Quick Access.' }"
    )
    encoded_command = base64.b64encode(command.encode("utf-16le")).decode("ascii")
    result = subprocess.run(
        [
            "powershell.exe",
            "-NoProfile",
            "-NonInteractive",
            "-EncodedCommand",
            encoded_command,
        ],
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="backslashreplace",
        check=False,
    )
    if result.returncode != 0:
        details = result.stderr.strip() or result.stdout.strip()
        raise OSError(f"Could not pin project folder to Quick Access: {details}")

    print(f"Pinned project folder to Quick Access: {folder}")


def create_project(
    message_path: Path,
    settings_path: Path = SETTINGS_FILE,
    launched_at: datetime | None = None,
    *,
    reveal_after_creation: bool = True,
    folder_name: str | None = None,
) -> Path:
    if launched_at is None:
        launched_at = datetime.now(timezone.utc)

    message_path = message_path.resolve()
    if not message_path.is_file():
        raise FileNotFoundError(f"Outlook message file does not exist: {message_path}")
    if message_path.suffix.casefold() not in {".msg", ".eml"}:
        raise ValueError(f"Expected an Outlook .msg or .eml file: {message_path}")

    settings = load_settings(settings_path)
    template = Path(cast(str, settings["template_folder"])).expanduser()
    destination_root = Path(cast(str, settings["working_folder"])).expanduser()
    save_message_path = relative_project_path(
        cast(str, settings["save_message_path"])
    )
    open_after_processing = cast(bool, settings["open_after_processing"])
    if not template.is_dir():
        raise FileNotFoundError(f"Project template folder does not exist: {template}")

    subject = read_message_subject(message_path)
    project_id = project_id_from_subject(subject)
    project_folder_name = (
        project_folder_name_from_settings(subject, settings)
        if folder_name is None else validate_project_folder_name(folder_name)
    )
    project_folder = destination_root / project_folder_name
    open_folder = open_after_processing_directory(project_folder, settings)
    if project_folder.exists():
        existing_message = project_folder / save_message_path / message_path.name
        if existing_message.is_file():
            set_folder_creation_time(project_folder, launched_at)
            pin_folder_to_quick_access(project_folder)
            print(f"Project already exists and contains this message: {project_folder}")
            print(
                "Set project folder created and modified times to: "
                f"{launched_at.astimezone().isoformat(timespec='seconds')}"
            )
            print(f"Outlook message: {existing_message}")
            if open_after_processing:
                open_folder.mkdir(parents=True, exist_ok=True)
                if reveal_after_creation:
                    reveal_project_folder(open_folder)
            return project_folder
        raise FileExistsError(f"Project folder already exists: {project_folder}")

    message_destination_folder = template / save_message_path
    if message_destination_folder.exists() and not message_destination_folder.is_dir():
        raise NotADirectoryError(
            f"The configured message subfolder is not a directory in the template: "
            f"{message_destination_folder}"
        )
    if (message_destination_folder / message_path.name).exists():
        raise FileExistsError(
            "The project template already contains a message with this filename: "
            f"{message_destination_folder / message_path.name}"
        )

    destination_root.mkdir(parents=True, exist_ok=True)
    shutil.copytree(template, project_folder)
    project_message_folder = project_folder / save_message_path
    project_message_folder.mkdir(parents=True, exist_ok=True)
    moved_message = project_message_folder / message_path.name
    shutil.move(str(message_path), str(moved_message))
    if open_after_processing:
        open_folder.mkdir(parents=True, exist_ok=True)
    set_folder_creation_time(project_folder, launched_at)
    pin_folder_to_quick_access(project_folder)

    print(f"Project ID: {project_id}")
    print(f"Created project folder: {project_folder}")
    print(
        "Set project folder created and modified times to: "
        f"{launched_at.astimezone().isoformat(timespec='seconds')}"
    )
    print(f"Moved Outlook message to: {moved_message}")
    if open_after_processing and reveal_after_creation:
        reveal_project_folder(open_folder)
    return project_folder


def main(args: list[str] | None = None) -> int:
    launched_at = datetime.now(timezone.utc)
    arguments = sys.argv[1:] if args is None else args
    create_only = bool(arguments and arguments[0] == "--create-only")
    if create_only:
        arguments = arguments[1:]
    if len(arguments) != 1:
        print(
            "Usage: python -m start_project [--create-only] <Outlook-message.msg-or-eml>",
            file=sys.stderr,
        )
        return 2

    try:
        input_message_path = Path(arguments[0])
        project_folder = create_project(
            input_message_path,
            launched_at=launched_at,
            reveal_after_creation=False,
        )
        settings = load_settings()
        save_message_path = relative_project_path(
            cast(str, settings["save_message_path"])
        )
        message_path = project_folder / save_message_path / input_message_path.name
        read_by_default = cast(bool, settings["read_message_data_by_default"])
        open_after_processing = cast(bool, settings["open_after_processing"])
        open_after_processing_path = open_after_processing_directory(
            project_folder,
            settings,
        )
        print(f"PROJECT_MESSAGE_PATH={message_path}")
        print(
            "READ_MESSAGE_DATA_DEFAULT="
            f"{'yes' if read_by_default else 'no'}"
        )
        print(
            "OPEN_AFTER_PROCESSING="
            f"{'yes' if open_after_processing else 'no'}"
        )
        print(f"OPEN_AFTER_PROCESSING_PATH={open_after_processing_path}")
        if not create_only:
            try:
                if read_by_default:
                    from .get_pdf_from_msg import process

                    return process(message_path, dry_run=False)
            finally:
                if open_after_processing:
                    reveal_project_folder(open_after_processing_path)
    except (OSError, ValueError) as error:
        print(f"Error: {error}", file=sys.stderr)
        return 1
    return 0


def cli() -> None:
    cast(TextIOWrapper, sys.stdout).reconfigure(
        encoding="utf-8", errors="backslashreplace"
    )
    cast(TextIOWrapper, sys.stderr).reconfigure(
        encoding="utf-8", errors="backslashreplace"
    )
    raise SystemExit(main())


if __name__ == "__main__":
    cli()
