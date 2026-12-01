import ftplib
import json
import keyring
import logging
import os
import re
import shutil
import time
import urllib.request
from collections.abc import Iterator
from logging.handlers import RotatingFileHandler
from typing import Any, Literal, cast
from pathlib import Path
from zipfile import BadZipFile, ZipFile

SETTINGS_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "eskaro_settings.json")
FTP_KEYRING_SERVICE = "eskaro"
FTP_KEYRING_USERNAME_KEY = "ftp_username"
FTP_KEYRING_PASSWORD_KEY = "ftp_password"
QUANTITY_SETTINGS_FILE = Path(__file__).with_name("message_settings.json")


class FtpCredentialsError(RuntimeError):
    """Raised when FTP credentials cannot be read from the system keyring."""


def load_quantity_mapping(settings_path: Path = QUANTITY_SETTINGS_FILE) -> tuple[str, list[str]]:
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
    sources = quantity_settings.get("quantity_source")
    if not isinstance(destination, str) or not destination or not destination.isalnum():
        raise ValueError(
            f"'{settings_path}' must contain an alphanumeric 'quantity_destination'."
        )
    if not isinstance(sources, list) or not sources:
        raise ValueError(
            f"'{settings_path}' must contain a non-empty 'quantity_source' list."
        )

    source_units: list[str] = []
    for unit in cast(list[object], sources):
        if not isinstance(unit, str) or not unit or not unit.isalnum():
            raise ValueError(
                f"Every quantity unit in '{settings_path}' must be a non-empty "
                "alphanumeric string."
            )
        source_units.append(unit)

    units = [destination, *source_units]
    if len({unit.casefold() for unit in units}) != len(units):
        raise ValueError(f"Quantity units in '{settings_path}' must be unique.")
    return destination, source_units


QUANTITY_DESTINATION, QUANTITY_SOURCE = load_quantity_mapping()
QUANTITY_UNITS = (QUANTITY_DESTINATION, *QUANTITY_SOURCE)
QUANTITY_FILENAME_SUFFIX = re.compile(
    r"[-_](?:\d+\s*[x×]\s*)?\d+(?:[.,]\d+)?\s*(?:"
    + "|".join(re.escape(unit) for unit in sorted(QUANTITY_UNITS, key=len, reverse=True))
    + r")$",
    re.IGNORECASE,
)


def normalize_quantity(value: str, product_code: str) -> str:
    match = re.fullmatch(r"(\d+(?:[.,]\d+)?)([A-Za-z]*)", value)
    if match is None:
        raise ValueError(
            f"Invalid quantity for product code {product_code}: {value!r}"
        )
    quantity, source_unit = match.groups()
    if source_unit and source_unit.casefold() not in {
        unit.casefold() for unit in QUANTITY_UNITS
    }:
        raise ValueError(
            f"Unsupported quantity unit for product code {product_code}: "
            f"{source_unit!r}"
        )
    return f"{quantity}{QUANTITY_DESTINATION}"


def resolve_settings_file() -> str:
    candidates = [
        os.path.join(os.path.dirname(os.path.abspath(__file__)), "eskaro_settings.json"),
        os.path.join(os.path.dirname(os.path.abspath(__file__)), "ftp_settings.json"),
    ]
    for candidate in candidates:
        if os.path.exists(candidate):
            return candidate
    return candidates[0]


def load_ftp_settings(settings_path: str | None = None) -> dict[str, object]:
    if settings_path is None:
        settings_path = resolve_settings_file()
    if not os.path.exists(settings_path):
        raise FileNotFoundError(f"FTP settings file not found: {settings_path}")

    with open(settings_path, "r", encoding="utf-8") as settings_file:
        settings: object = json.load(settings_file)

    if not isinstance(settings, dict):
        raise ValueError(f"FTP settings file must contain a JSON object: {settings_path}")
    settings = cast(dict[str, object], settings)
    if "username" in settings or "password" in settings:
        raise ValueError(
            "Remove plaintext FTP credentials from the settings file; "
            f"store them in the keyring service '{FTP_KEYRING_SERVICE}'."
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
            f"FTP settings file is missing required keys: {', '.join(missing_keys)}"
        )

    for key, expected_type in required_keys.items():
        value: object = settings[key]
        if not isinstance(value, expected_type):
            raise TypeError(
                f"FTP setting '{key}' must be of type {expected_type.__name__}, "
                f"got {type(value).__name__}"
            )

    settings["path"] = settings.get("path", f"ftp://{settings['host']}/{settings['dir']}/")
    return settings


FTP_SETTINGS = load_ftp_settings()
FTP_HOST = cast(str, FTP_SETTINGS["host"])
FTP_DIR = cast(str, FTP_SETTINGS["dir"])
FTP_PATH = FTP_SETTINGS["path"]
FTP_TIMEOUT = FTP_SETTINGS["timeout"]
FTP_RETRIES = cast(int, FTP_SETTINGS["retries"])
FTP_RETRY_DELAY = cast(int, FTP_SETTINGS["retry_delay"])
LOGGER = logging.getLogger(__name__)


def get_ftp_credentials() -> tuple[str, str]:
    try:
        username = keyring.get_password(
            FTP_KEYRING_SERVICE, FTP_KEYRING_USERNAME_KEY
        )
        password = keyring.get_password(
            FTP_KEYRING_SERVICE, FTP_KEYRING_PASSWORD_KEY
        )
    except keyring.errors.KeyringError as error:
        raise FtpCredentialsError(
            f"Unable to read FTP credentials from keyring service "
            f"'{FTP_KEYRING_SERVICE}'."
        ) from error
    if not username or not password:
        raise FtpCredentialsError(
            f"FTP credentials are missing from keyring service "
            f"'{FTP_KEYRING_SERVICE}'."
        )
    return username, password


def configure_logging(
    settings: dict[str, object], log_path: Path | None = None
) -> None:
    option = settings.get("logging", "Off")
    if not isinstance(option, str) or option.casefold() not in {"on", "off"}:
        raise ValueError("FTP setting 'logging' must be 'On' or 'Off'.")
    if option.casefold() == "off":
        return

    log_path = log_path or Path(__file__).with_name("GetPdfForEskaro.log")
    handler = RotatingFileHandler(
        log_path,
        maxBytes=2_000_000,
        backupCount=3,
        encoding="utf-8",
    )
    handler.setFormatter(logging.Formatter("%(asctime)s %(levelname)s %(message)s"))
    LOGGER.setLevel(logging.INFO)
    LOGGER.addHandler(handler)
    LOGGER.propagate = False


def find_order_files(search_dir: str | None = None) -> list[str]:
    base_dir = os.path.abspath(search_dir or os.path.dirname(os.path.abspath(__file__)))
    files: list[str] = []
    for name in sorted(os.listdir(base_dir)):
        full_path = os.path.join(base_dir, name)
        if os.path.isfile(full_path) and os.path.splitext(name)[1].lower() in {".xlsx", ".msg"}:
            files.append(full_path)
    return sorted(
        files,
        key=lambda path: (
            os.path.splitext(path)[1].casefold() != ".xlsx",
            os.path.basename(path).casefold(),
        ),
    )


def resolve_order_file(explicit_path: str | None = None) -> str:
    if explicit_path:
        if os.path.isdir(explicit_path):
            order_files = find_order_files(explicit_path)
            if not order_files:
                raise FileNotFoundError(f"No Excel or Outlook .msg files found in directory: {explicit_path}")
            return order_files[0]
        if os.path.exists(explicit_path):
            return os.path.abspath(explicit_path)
        raise FileNotFoundError(f"Order file not found: {explicit_path}")

    order_files = find_order_files(os.path.dirname(os.path.abspath(__file__)))
    if not order_files:
        raise FileNotFoundError(
            "No order file was provided and no .xlsx or .msg file was found in the script directory."
        )
    return order_files[0]


def connect_to_ftp():
    LOGGER.info("Connecting to FTP host %s", FTP_HOST)
    username, password = get_ftp_credentials()
    ftp = ftplib.FTP(FTP_HOST, timeout=cast(float | None, FTP_TIMEOUT))
    ftp.encoding = "latin-1"
    ftp.login(username, password)
    if ftp.sock is not None:
        ftp.sock.settimeout(cast(float | None, FTP_TIMEOUT))
    print(f"FTP connection established to {FTP_HOST} using latin-1 encoding")
    LOGGER.info("FTP connection established")
    return ftp


def download_file_from_ftp(remote_path: str, local_path: str) -> bool:
    for attempt in range(1, FTP_RETRIES + 1):
        ftp = None
        try:
            ftp = connect_to_ftp()
            remote_dir, filename = os.path.split(remote_path)
            if remote_dir:
                ftp.cwd(remote_dir)
                print(f"Remote path found: {remote_dir}")
            else:
                print("Remote path is root directory")

            with open(local_path, 'wb') as local_file:
                ftp.retrbinary(f'RETR {filename}', local_file.write)

            print(f"Downloaded {os.path.basename(local_path)} to {local_path}")
            LOGGER.info("Downloaded %s", os.path.basename(local_path))
            return True
        except FtpCredentialsError:
            raise
        except Exception as e:
            print(f"Attempt {attempt}/{FTP_RETRIES} failed: {e}")
            LOGGER.exception(
                "FTP download attempt %d/%d failed for %s",
                attempt,
                FTP_RETRIES,
                os.path.basename(local_path),
            )
            if os.path.exists(local_path):
                try:
                    os.remove(local_path)
                except OSError:
                    pass
            if attempt < FTP_RETRIES:
                print(f"Retrying in {FTP_RETRY_DELAY} seconds...")
                time.sleep(FTP_RETRY_DELAY)
            else:
                print("Giving up after max retries")
        finally:
            if ftp is not None:
                try:
                    ftp.quit()
                except:
                    pass
    return False

def order_cell_text(value: object) -> str:
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def read_order_lines(
    order_file: str, include_order_details: bool = False
) -> list[str]:
    if not os.path.exists(order_file):
        raise FileNotFoundError(f"{order_file} not found")

    extension = os.path.splitext(order_file)[1].lower()
    if extension == ".msg":
        lines, _ = read_msg_order_data(order_file)
        return lines

    if extension == ".xlsx":
        try:
            from openpyxl import load_workbook
        except ImportError as e:
            raise ImportError(
                "Reading .xlsx files requires openpyxl. Install dependencies with "
                "'python -m pip install -r requirements.txt'."
            ) from e

        workbook = load_workbook(order_file, read_only=True, data_only=True)
        try:
            if not workbook.worksheets:
                raise ValueError("The workbook does not contain any worksheets")
            worksheet = workbook.worksheets[0]
            if include_order_details:
                rows = worksheet.iter_rows(values_only=True)
                header_row = next(rows, None)
                normalized_headers = [
                    str(header).strip().casefold() if header is not None else ""
                    for header in header_row or ()
                ]
                try:
                    id_column = next(
                        index
                        for index, header in enumerate(normalized_headers)
                        if header in {"product id", "prod. id", "tootekood"}
                    )
                except StopIteration:
                    lines = [
                        order_cell_text(row[0])
                        for row in worksheet.iter_rows(
                            min_col=1, max_col=1, values_only=True
                        )
                        if row[0] is not None and order_cell_text(row[0])
                    ]
                else:
                    lines: list[str] = []
                    for row in rows:
                        if id_column >= len(row) or row[id_column] is None:
                            continue
                        product_id = order_cell_text(row[id_column])
                        other_values = [
                            order_cell_text(value)
                            for index, value in enumerate(row)
                            if index != id_column
                            and value is not None
                            and order_cell_text(value)
                        ]
                        lines.append(" | ".join([product_id, *other_values]))
            else:
                lines = [
                    order_cell_text(row[0])
                    for row in worksheet.iter_rows(
                        min_col=1, max_col=1, values_only=True
                    )
                    if row[0] is not None and order_cell_text(row[0])
                ]
        finally:
            workbook.close()

        if lines and lines[0].casefold() in {
            "name", "product id", "prod. id", "tootekood",
        }:
            lines.pop(0)
        return lines

    with open(order_file, 'r', encoding='utf-8') as f:
        return [line.strip() for line in f if line.strip()]


def read_quantities(order_file: str) -> dict[str, str]:
    extension = os.path.splitext(order_file)[1].lower()
    if extension == ".msg":
        _, quantities = read_msg_order_data(order_file)
        return quantities
    if extension != ".xlsx":
        return {}

    try:
        from openpyxl import load_workbook
    except ImportError as e:
        raise ImportError(
            "Reading .xlsx files requires openpyxl. Install dependencies with "
            "'python -m pip install -r requirements.txt'."
        ) from e

    workbook = load_workbook(order_file, read_only=True, data_only=True)
    try:
        if not workbook.worksheets:
            raise ValueError("The workbook does not contain any worksheets")

        def find_quantity_columns(
            worksheet: Any,
        ) -> tuple[Iterator[tuple[object, ...]], int, int] | None:
            rows = cast(
                Iterator[tuple[object, ...]],
                worksheet.iter_rows(values_only=True),
            )
            headers: tuple[object, ...] | None = next(rows, None)
            if headers is None:
                return None

            normalized_headers = [
                str(header).strip().casefold() if header is not None else ""
                for header in headers
            ]
            try:
                code_column = next(
                    index
                    for index, header in enumerate(normalized_headers)
                    if header in {"prod. id", "product id"}
                )
                quantity_column = next(
                    index
                    for index, header in enumerate(normalized_headers)
                    if header in {"quantity", "quantities", "quanity", "quanities"}
                )
            except StopIteration:
                return None
            return rows, code_column, quantity_column

        worksheets = [workbook.worksheets[0]]
        quantities_sheet = next(
            (sheet for sheet in workbook.worksheets if sheet.title.casefold() == "quantities"),
            None,
        )
        if quantities_sheet is not None and quantities_sheet is not worksheets[0]:
            worksheets.append(quantities_sheet)

        columns = next(
            (
                result
                for worksheet in worksheets
                if (result := find_quantity_columns(worksheet)) is not None
            ),
            None,
        )
        if columns is None:
            raise ValueError(
                "The first worksheet must contain 'Product ID' and a quantity column, "
                "or the workbook must contain a 'Quantities' worksheet with those columns"
            )
        rows, code_column, quantity_column = columns

        quantities: dict[str, str] = {}
        for row in rows:
            if max(code_column, quantity_column) >= len(row):
                continue

            code_value = row[code_column]
            quantity_value = row[quantity_column]
            if code_value is None or quantity_value is None:
                continue

            if isinstance(code_value, float) and code_value.is_integer():
                code = str(int(code_value))
            else:
                code = str(code_value).strip()
            if len(code) != 5 or not code.isdigit():
                continue

            if isinstance(quantity_value, float) and quantity_value.is_integer():
                raw_quantity = str(int(quantity_value))
            else:
                raw_quantity = "".join(str(quantity_value).split())
            if not raw_quantity:
                continue
            quantity = normalize_quantity(raw_quantity, code)
            previous_quantity = quantities.get(code)
            if previous_quantity is not None and previous_quantity != quantity:
                raise ValueError(
                    f"Conflicting quantities for product code {code}: "
                    f"{previous_quantity} and {quantity}"
                )
            quantities[code] = quantity
        return quantities
    finally:
        workbook.close()


def read_msg_order_data(order_file: str) -> tuple[list[str], dict[str, str]]:
    try:
        import extract_msg
    except ImportError as e:
        raise ImportError(
            "Reading Outlook .msg files requires extract-msg. Install dependencies with "
            "'python -m pip install -r requirements.txt'."
        ) from e

    message = extract_msg.Message(order_file)
    try:
        body = message.body or ""
    finally:
        message.close()

    body_lines = [line.strip() for line in body.splitlines()]
    products = [
        (index, line)
        for index, line in enumerate(body_lines)
        if extract_code_from_order_line(line) is not None
    ]
    order_lines = [line for _, line in products]
    quantities: dict[str, str] = {}
    unit_pattern = "|".join(
        re.escape(unit) for unit in sorted(QUANTITY_UNITS, key=len, reverse=True)
    )
    quantity_pattern = re.compile(
        rf"^\s*(\d+(?:[.,]\d+)?)\s*({unit_pattern})\b",
        re.IGNORECASE,
    )

    for product_index, (line_index, line) in enumerate(products):
        code = extract_code_from_order_line(line)
        if code is None:
            continue
        end_index = products[product_index + 1][0] if product_index + 1 < len(products) else len(body_lines)
        for following_line in body_lines[line_index + 1:end_index]:
            match = quantity_pattern.match(following_line)
            if match:
                quantity = normalize_quantity(
                    f"{match.group(1)}{match.group(2)}",
                    code,
                )
                previous_quantity = quantities.get(code)
                if previous_quantity is not None and previous_quantity != quantity:
                    raise ValueError(
                        f"Conflicting quantities for product code {code}: "
                        f"{previous_quantity} and {quantity}"
                    )
                quantities[code] = quantity
                break

    return order_lines, quantities


NETWORK_PATH_PATTERN = re.compile(
    r"""(?<!\w)(\\\\[^\\/\s<>"']+(?:\\[^\\/\s<>"']+)+)"""
)
URL_PATTERN = re.compile(r"""https?://[^\s<>"']+""", re.IGNORECASE)
DIMENSIONS_PATTERN = re.compile(
    r"(?<!\d)(\d{2,4})\s*x\s*(\d{2,4})(?!\d)",
    re.IGNORECASE,
)


def available_output_path(directory: str, filename: str) -> str:
    base, extension = os.path.splitext(filename)
    destination = os.path.join(directory, filename)
    index = 2
    while os.path.exists(destination):
        destination = os.path.join(directory, f"{base} ({index}){extension}")
        index += 1
    return destination


def safe_filename(value: str) -> str:
    filename = value.replace("\\", "/").rsplit("/", maxsplit=1)[-1].strip()
    filename = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", filename).rstrip(" .")
    return filename or "attachment.pdf"


def save_pdf_attachments(message: object, output_dir: str) -> list[str]:
    attachments = cast(list[object], getattr(message, "attachments", []))
    saved_files: list[str] = []
    for index, attachment in enumerate(attachments, start=1):
        get_filename = getattr(attachment, "getFilename", None)
        filename = get_filename() if callable(get_filename) else None
        filename = filename or getattr(attachment, "longFilename", None)
        filename = filename or getattr(attachment, "shortFilename", None)
        filename = safe_filename(str(filename or f"attachment-{index}.pdf"))
        if os.path.splitext(filename)[1].casefold() != ".pdf":
            continue
        destination = available_output_path(output_dir, filename)
        save = getattr(attachment, "save", None)
        if not callable(save):
            raise TypeError(f"Cannot save Outlook attachment {filename!r}")
        _, saved_path = cast(
            tuple[object, str],
            save(
                customPath=output_dir,
                customFilename=os.path.basename(destination),
                extractEmbedded=True,
            ),
        )
        saved_files.append(os.path.abspath(saved_path))
        print(f"Saved PDF attachment: {os.path.basename(saved_path)}")
    return saved_files


def save_pdf_from_zip(archive_path: str, output_dir: str) -> list[str]:
    saved_files: list[str] = []
    try:
        with ZipFile(archive_path) as archive:
            for entry in archive.infolist():
                if entry.is_dir() or os.path.splitext(entry.filename)[1].casefold() != ".pdf":
                    continue
                filename = safe_filename(entry.filename)
                destination = available_output_path(output_dir, filename)
                with archive.open(entry) as source, open(destination, "wb") as target:
                    shutil.copyfileobj(source, target)
                saved_files.append(os.path.abspath(destination))
                print(f"Downloaded PDF from archive: {filename}")
    except BadZipFile as error:
        raise ValueError(f"Could not read PDF archive '{archive_path}': {error}") from error
    return saved_files


def save_pdfs_from_network_path(path: str, output_dir: str) -> list[str]:
    source = Path(path)
    if not source.exists():
        raise FileNotFoundError(f"Message link does not exist: {path}")
    if source.is_file():
        if source.suffix.casefold() == ".pdf":
            destination = available_output_path(output_dir, safe_filename(source.name))
            shutil.copy2(source, destination)
            print(f"Downloaded PDF from message link: {source.name}")
            return [os.path.abspath(destination)]
        if source.suffix.casefold() == ".zip":
            return save_pdf_from_zip(str(source), output_dir)
        return []

    saved_files: list[str] = []
    for entry in sorted(source.iterdir(), key=lambda item: item.name.casefold()):
        if not entry.is_file():
            continue
        if entry.suffix.casefold() == ".pdf":
            destination = available_output_path(output_dir, safe_filename(entry.name))
            shutil.copy2(entry, destination)
            saved_files.append(os.path.abspath(destination))
            print(f"Downloaded PDF from message link: {entry.name}")
        elif entry.suffix.casefold() == ".zip":
            saved_files.extend(save_pdf_from_zip(str(entry), output_dir))
    return saved_files


def save_pdfs_from_body_links(body: str, output_dir: str) -> list[str]:
    links: list[str] = []
    seen: set[str] = set()
    for pattern in (NETWORK_PATH_PATTERN, URL_PATTERN):
        for match in pattern.finditer(body):
            link = match.group(1) if pattern is NETWORK_PATH_PATTERN else match.group(0)
            link = link.rstrip(".,;:)]}")
            if link.casefold() not in seen:
                links.append(link)
                seen.add(link.casefold())

    saved_files: list[str] = []
    errors: list[str] = []
    for link in links:
        if link.lower().startswith(("http://", "https://")):
            if os.path.splitext(link.split("?", maxsplit=1)[0])[1].casefold() != ".pdf":
                continue
            filename = safe_filename(link.split("?", maxsplit=1)[0])
            destination = available_output_path(output_dir, filename)
            try:
                with urllib.request.urlopen(link, timeout=60) as response:
                    with open(destination, "wb") as target:
                        shutil.copyfileobj(response, target)
                with open(destination, "rb") as downloaded:
                    if downloaded.read(5) != b"%PDF-":
                        os.remove(destination)
                        raise ValueError("The linked resource is not a PDF")
                saved_files.append(os.path.abspath(destination))
                print(f"Downloaded PDF from message URL: {filename}")
            except Exception as error:
                if os.path.exists(destination):
                    os.remove(destination)
                errors.append(f"{link}: {error}")
        else:
            try:
                saved_files.extend(save_pdfs_from_network_path(link, output_dir))
            except (OSError, ValueError) as error:
                errors.append(f"{link}: {error}")

    for error in errors:
        print(f"Could not retrieve message link: {error}")
    return saved_files


def process_outlook_message(message_path: str) -> bool:
    try:
        import extract_msg
    except ImportError as error:
        raise ImportError(
            "Reading Outlook .msg files requires extract-msg. Install dependencies with "
            "'python -m pip install -r requirements.txt'."
        ) from error

    output_dir = os.path.dirname(os.path.abspath(message_path))
    message = extract_msg.Message(message_path)
    try:
        subject = message.subject or ""
        body = message.body or ""
        attachment_pdfs = save_pdf_attachments(message, output_dir)
    finally:
        message.close()

    success = True
    if "eskaro" in subject.casefold():
        print(f"Eskaro message detected by subject: {subject}")
        success = download_files_from_list(message_path, output_dir=output_dir)

    if not attachment_pdfs:
        linked_pdfs = save_pdfs_from_body_links(body, output_dir)
        if not linked_pdfs and not ("eskaro" in subject.casefold() and success):
            print("No PDF attachments or downloadable PDF links were found.")
            success = False

    return success


def extract_code_from_order_line(line: str) -> str | None:
    parts = line.strip().split(None, 1)
    if not parts:
        return None
    product_code = parts[0]
    if len(product_code) == 5 and product_code.isdigit():
        return product_code
    return None


def write_log_file(file_path: str, lines: list[str]):
    with open(file_path, 'w', encoding='utf-8') as f:
        for line in lines:
            f.write(f"{line}\n")


def extract_dimensions_from_filename(filename: str) -> tuple[str, str] | None:
    match = DIMENSIONS_PATTERN.search(filename)
    if match is None:
        return None
    return match.group(1), match.group(2)


def update_order_dimensions(
    order_file: str, updates: list[tuple[str, str, str]]
) -> None:
    if os.path.splitext(order_file)[1].casefold() != ".xlsx" or not updates:
        return

    try:
        from openpyxl import load_workbook
    except ImportError as error:
        raise ImportError(
            "Updating workbook dimensions requires openpyxl."
        ) from error

    workbook = load_workbook(order_file)
    try:
        if not workbook.worksheets:
            raise ValueError("The workbook does not contain any worksheets")
        worksheet = workbook.worksheets[0]
        header_row = next(
            worksheet.iter_rows(min_row=1, max_row=1, values_only=True),
            None,
        )
        if header_row is None:
            raise ValueError("The first worksheet is empty")
        headers = [
            str(value).strip().casefold() if value is not None else ""
            for value in header_row
        ]
        try:
            id_column = next(
                index
                for index, header in enumerate(headers)
                if header in {"product id", "prod. id", "tootekood"}
            ) + 1
        except StopIteration as error:
            raise ValueError(
                "The first worksheet must contain a Product ID column to update dimensions."
            ) from error

        name_column = next(
            (
                index + 1
                for index, header in enumerate(headers)
                if header in {"product name", "name", "toote nimetus"}
            ),
            None,
        )
        width_column = next(
            (
                index + 1
                for index, header in enumerate(headers)
                if header == "width"
            ),
            None,
        )
        height_column = next(
            (
                index + 1
                for index, header in enumerate(headers)
                if header == "height"
            ),
            None,
        )
        if width_column is None:
            width_column = worksheet.max_column + 1
            worksheet.cell(row=1, column=width_column, value="Width")
        if height_column is None:
            height_column = worksheet.max_column + 1
            worksheet.cell(row=1, column=height_column, value="Height")

        updated_count = 0
        for order_line, width, height in updates:
            line_values = order_line.split(" | ")
            product_id = line_values[0].strip()
            product_name = line_values[1].strip() if len(line_values) > 1 else ""
            matched_rows = 0
            for row_number in range(2, worksheet.max_row + 1):
                row_id = worksheet.cell(row=row_number, column=id_column).value
                if row_id is None or order_cell_text(row_id) != product_id:
                    continue
                if name_column is not None and product_name:
                    row_name = worksheet.cell(
                        row=row_number, column=name_column
                    ).value
                    if row_name is None or order_cell_text(row_name).casefold() != product_name.casefold():
                        continue
                worksheet.cell(row=row_number, column=width_column, value=width)
                worksheet.cell(row=row_number, column=height_column, value=height)
                matched_rows += 1
            if matched_rows:
                updated_count += matched_rows
            else:
                LOGGER.warning(
                    "Could not find Product ID %s in the workbook to write dimensions",
                    product_id,
                )

        if updated_count:
            workbook.save(order_file)
            LOGGER.info(
                "Updated Width and Height for %d workbook rows",
                updated_count,
            )
    finally:
        workbook.close()


def download_files_from_list(order_file: str, output_dir: str = ".") -> bool:
    """Download files listed in a text, Excel, or Outlook message order file."""
    try:
        LOGGER.info(
            "Processing order file %s; output directory %s",
            os.path.basename(order_file),
            os.path.basename(os.path.normpath(output_dir)),
        )
        lines = read_order_lines(order_file, include_order_details=True)
        quantities = read_quantities(order_file)

        product_codes: list[tuple[str, str]] = []
        for line in lines:
            code = extract_code_from_order_line(line)
            if code:
                product_codes.append((code, line))
            else:
                print(f"Skipping invalid order line: {line}")

        print(f"Found {len(product_codes)} order codes to process")
        LOGGER.info("Found %d order codes to process", len(product_codes))

        downloaded_files: list[str] = []
        missed_codes: list[str] = []
        duplicate_entries: list[str] = []
        dimension_updates: list[tuple[str, str, str]] = []

        for i, (code, line) in enumerate(product_codes, 1):
            print(f"[{i}/{len(product_codes)}] Searching FTP for code {code}: {line}")
            LOGGER.info("Searching for product code %s (%d/%d)", code, i, len(product_codes))
            success, result = download_file_by_code(
                code,
                order_file=order_file,
                output_dir=output_dir,
                quantities=quantities,
                order_line=line,
            )
            if result:
                downloaded_files.extend(result)
                if len(result) > 1:
                    duplicate_entries.extend(os.path.basename(path) for path in result)
                elif len(result) == 1:
                    dimensions = extract_dimensions_from_filename(
                        Path(result[0]).name
                    )
                    if dimensions is not None:
                        dimension_updates.append((line, *dimensions))
            if not success:
                missed_codes.append(code)

        update_order_dimensions(order_file, dimension_updates)

        os.makedirs(output_dir, exist_ok=True)
        downloaded_log_path = os.path.join(output_dir, "downloaded.txt")
        # log only filenames, not full paths
        downloaded_names = [os.path.basename(f) for f in downloaded_files]
        write_log_file(downloaded_log_path, downloaded_names)
        print(f"Wrote downloaded file log: {downloaded_log_path}")

        if missed_codes:
            missed_log_path = os.path.join(output_dir, "missed.txt")
            write_log_file(missed_log_path, missed_codes)
            print(f"Wrote missed code log: {missed_log_path}")

        if duplicate_entries:
            duplicates_log_path = os.path.join(output_dir, "duplicates.txt")
            write_log_file(duplicates_log_path, duplicate_entries)
            print(f"Wrote duplicate matches log: {duplicates_log_path}")

        print(f"Download complete! Processed {len(product_codes)} codes.")
        LOGGER.info(
            "Download run complete: %d codes, %d files downloaded, %d missed, %d duplicate entries",
            len(product_codes),
            len(downloaded_files),
            len(missed_codes),
            len(duplicate_entries),
        )
        return not missed_codes
    except Exception as e:
        print(f"Error: {e}")
        LOGGER.exception("Order download failed")
        return False


def find_orders_by_code(order_file: str, code: str):
    """Return order lines that start with the given 5-character code."""
    lines = read_order_lines(order_file)
    return [line for line in lines if line.startswith(code)]


def decode_ftp_name(name: str) -> str:
    try:
        return name.encode('latin-1').decode('utf-8')
    except UnicodeDecodeError:
        return name


def choose_primary_remote_match(
    code: str,
    order_line: str,
    remote_matches: list[tuple[str, str]],
) -> int | Literal["all"] | None:
    if len(remote_matches) <= 1:
        return 0 if remote_matches else None

    print(f"Multiple FTP files match Product ID {code}.")
    print(f"Order line: {order_line or code}")
    for index, (_, filename) in enumerate(remote_matches, start=1):
        print(f"  {index}. {safe_filename(filename)}")
    print("  0. Download all files into _duplicates")
    LOGGER.warning(
        "Multiple FTP matches for product code %s; requesting user selection",
        code,
    )

    while True:
        try:
            selection = int(input("Select the correct file number: ").strip())
        except ValueError:
            print("Enter one of the listed numbers.")
            continue
        except EOFError:
            print("No selection received; skipping this order line.")
            LOGGER.warning("No selection received for product code %s", code)
            return None

        if selection == 0:
            LOGGER.info("User selected all duplicate files for product code %s", code)
            return "all"
        if 1 <= selection <= len(remote_matches):
            LOGGER.info(
                "User selected FTP match %s for product code %s",
                remote_matches[selection - 1][1],
                code,
            )
            return selection - 1
        print("Enter one of the listed numbers.")


def find_remote_files_by_code(code: str) -> list[tuple[str, str]]:
    """Return raw FTP filenames and decoded labels matching the given 5-digit code."""
    LOGGER.info("Searching FTP directory for product code %s", code)
    for attempt in range(1, FTP_RETRIES + 1):
        ftp = None
        try:
            ftp = connect_to_ftp()
            ftp.cwd(FTP_DIR)
            raw_names = ftp.nlst()
            candidates: list[tuple[str, str]] = []
            for raw in raw_names:
                decoded = decode_ftp_name(raw)
                if decoded.startswith(code) or code in decoded or raw.startswith(code) or code in raw:
                    candidates.append((raw, decoded))
            LOGGER.info(
                "Found %d FTP matches for product code %s", len(candidates), code
            )
            return candidates
        except FtpCredentialsError:
            raise
        except Exception as e:
            print(f"Attempt {attempt}/{FTP_RETRIES} failed listing FTP directory: {e}")
            LOGGER.exception(
                "FTP listing attempt %d/%d failed for product code %s",
                attempt,
                FTP_RETRIES,
                code,
            )
            if attempt < FTP_RETRIES:
                print(f"Retrying directory listing in {FTP_RETRY_DELAY} seconds...")
                time.sleep(FTP_RETRY_DELAY)
            else:
                print("Giving up on FTP directory listing after max retries")
                return []
        finally:
            if ftp is not None:
                try:
                    ftp.quit()
                except:
                    pass
    return []


def download_file_by_code(
    code: str,
    order_file: str = "order.txt",
    output_dir: str = "downloaded_files",
    quantities: dict[str, str] | None = None,
    order_line: str = "",
) -> tuple[bool, list[str] | None]:
    if not code.isdigit() or len(code) != 5:
        print("Please provide a 5-digit code.")
        return False, None

    if quantities is None:
        quantities = read_quantities(order_file)

    matches = find_orders_by_code(order_file, code)
    if not matches:
        print(f"No entries found in {order_file} for code '{code}'")
        return False, None

    if len(matches) > 1:
        print(f"Multiple order entries found for code '{code}'; downloading all FTP matches.")

    remote_matches = find_remote_files_by_code(code)
    if not remote_matches:
        print(f"No matching file found on FTP for code '{code}'")
        LOGGER.warning("No FTP match found for product code %s", code)
        return False, None

    target_dir = output_dir
    selected_matches = remote_matches
    if len(remote_matches) > 1:
        if not order_line:
            order_line = next(
                (
                    line
                    for line in read_order_lines(
                        order_file, include_order_details=True
                    )
                    if extract_code_from_order_line(line) == code
                ),
                code,
            )
        selected_index = choose_primary_remote_match(
            code, order_line, remote_matches
        )
        if selected_index is None:
            return False, None
        if selected_index == "all":
            target_dir = os.path.join(output_dir, "_duplicates")
        else:
            selected_matches = [remote_matches[selected_index]]

    os.makedirs(target_dir, exist_ok=True)

    downloaded_paths: list[str] = []
    all_downloaded = True
    for remote_raw, remote_decoded in selected_matches:
        print(f"FTP match found: {remote_decoded}")
        remote_path = f"{FTP_DIR}/{remote_raw}"
        local_path = os.path.join(target_dir, safe_filename(remote_decoded))
        if download_file_from_ftp(remote_path, local_path):
            quantity = quantities.get(code)
            if quantity:
                filename, extension = os.path.splitext(local_path)
                filename = QUANTITY_FILENAME_SUFFIX.sub("", filename)
                quantity_path = f"{filename}_{quantity}{extension}"
                os.replace(local_path, quantity_path)
                local_path = quantity_path
                print(f"Added quantity {quantity} to {os.path.basename(local_path)}")
            else:
                print(
                    f"No quantity found in the order file for product code {code}; "
                    f"leaving {os.path.basename(local_path)} unchanged."
                )
            downloaded_paths.append(os.path.abspath(local_path))
            LOGGER.info(
                "Saved product code %s to %s",
                code,
                os.path.relpath(local_path, output_dir),
            )
        else:
            all_downloaded = False
            print(f"Failed to download {remote_decoded}")
            LOGGER.error("Failed to download FTP match %s", remote_decoded)

    return all_downloaded, downloaded_paths or None


if __name__ == "__main__":
    import io
    import sys

    for stream in (sys.stdout, sys.stderr):
        if isinstance(stream, io.TextIOWrapper):
            stream.reconfigure(encoding="utf-8", errors="backslashreplace")

    try:
        configure_logging(FTP_SETTINGS)
    except (OSError, ValueError) as error:
        print(f"Error configuring logging: {error}", file=sys.stderr)
        raise SystemExit(1)
    LOGGER.info("Downloader started")

    args = sys.argv[1:]
    output_dir = "downloaded_files"

    if len(args) == 3 and args[0].lower() == "--output-dir":
        output_dir = args[1]
        order_file = resolve_order_file(args[2])
        if os.path.splitext(order_file)[1].casefold() == ".msg":
            print("A custom output directory is not supported for Outlook message files.")
            LOGGER.warning("Custom output directory is unsupported for Outlook message files")
            raise SystemExit(2)
        LOGGER.info("Using requested output directory %s", output_dir)
        raise SystemExit(
            0 if download_files_from_list(order_file, output_dir=output_dir) else 1
        )
    elif len(args) == 0:
        order_file = resolve_order_file()
        output_dir = os.path.dirname(os.path.abspath(order_file))
    elif len(args) == 1:
        order_file = resolve_order_file(args[0])
        output_dir = os.path.dirname(os.path.abspath(order_file))
    else:
        order_file = resolve_order_file(args[-1]) if args[-1].lower() not in {"find", "download"} else resolve_order_file()

    if len(args) <= 1:
        if os.path.splitext(order_file)[1].casefold() == ".msg":
            raise SystemExit(0 if process_outlook_message(order_file) else 1)
        raise SystemExit(0 if download_files_from_list(order_file, output_dir=output_dir) else 1)
    elif len(args) == 2 and args[0].lower() == "find":
        code = args[1]
        matches = find_orders_by_code(order_file, code)
        if not matches:
            print(f"No entries found for code '{code}'")
        else:
            for match in matches:
                print(match)
    elif len(args) == 2 and args[0].lower() == "download":
        download_file_by_code(args[1], order_file=order_file, output_dir="downloaded_files")
    elif len(args) == 3 and args[0].lower() == "find":
        code = args[1]
        order_file = resolve_order_file(args[2])
        matches = find_orders_by_code(order_file, code)
        if not matches:
            print(f"No entries found for code '{code}'")
        else:
            for match in matches:
                print(match)
    elif len(args) == 3 and args[0].lower() == "download":
        order_file = resolve_order_file(args[2])
        download_file_by_code(args[1], order_file=order_file, output_dir="downloaded_files")
    else:
        print("Usage:")
        print("  python GetEskaroFiles.py")
        print("  python GetEskaroFiles.py <order-text-file-or-xlsx-or-msg-file>")
        print("  python GetEskaroFiles.py --output-dir <directory> <order-file>")
        print("  python GetEskaroFiles.py find <5-digit-code> [order-file]")
        print("  python GetEskaroFiles.py download <5-digit-code> [order-file]")
