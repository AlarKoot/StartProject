"""Extract file attachments from Outlook .msg and .eml messages."""

from __future__ import annotations

import re
from collections.abc import Iterator
from email import policy
from email.message import EmailMessage
from email.parser import BytesParser
from pathlib import Path

import extract_msg


_INVALID_FILENAME_CHARACTERS = re.compile(r'[<>:"/\\|?*\x00-\x1f]')


def _referenced_in_html(content_id: str, html: bytes) -> bool:
    content_id = content_id.strip("<>")
    if not content_id:
        return False
    pattern = rb"cid:" + re.escape(content_id.encode("utf-8")) + rb"(?=[\"'\s>]|$)"
    return re.search(pattern, html, re.IGNORECASE) is not None


def is_inline_msg_attachment(message: object, attachment: object) -> bool:
    if getattr(attachment, "hidden", False):
        return True
    content_id = getattr(attachment, "cid", None)
    if not isinstance(content_id, str) or not content_id:
        return False
    html = getattr(message, "htmlBody", None)
    return isinstance(html, bytes) and _referenced_in_html(content_id, html)


def iter_eml_attachments(message: EmailMessage) -> Iterator[EmailMessage]:
    html = b"\n".join(
        payload
        for part in message.walk()
        if part.get_content_type() == "text/html"
        and part.get_content_disposition() != "attachment"
        and isinstance((payload := part.get_payload(decode=True)), bytes)
    )
    for attachment in message.iter_attachments():
        disposition = attachment.get_content_disposition()
        content_id = attachment.get("Content-ID", "")
        if disposition == "inline" or (
            disposition != "attachment" and _referenced_in_html(content_id, html)
        ):
            continue
        yield attachment


def _safe_filename(filename: str | None, index: int) -> str:
    filename = (filename or f"attachment-{index}").replace("\\", "/")
    filename = filename.rsplit("/", maxsplit=1)[-1].strip()
    filename = _INVALID_FILENAME_CHARACTERS.sub("_", filename).rstrip(" .")
    return filename or f"attachment-{index}"


def _available_path(directory: Path, filename: str) -> Path:
    destination = directory / filename
    index = 2
    while destination.exists():
        destination = directory / (
            f"{Path(filename).stem} ({index}){Path(filename).suffix}"
        )
        index += 1
    return destination


def _extract_msg_attachments(message_path: Path, directory: Path) -> list[Path]:
    try:
        message = extract_msg.Message(str(message_path))
    except (OSError, extract_msg.exceptions.ExMsgBaseException) as error:
        raise ValueError(f"Could not read Outlook message '{message_path}': {error}") from error

    saved: list[Path] = []
    try:
        for index, attachment in enumerate(message.attachments, start=1):
            if is_inline_msg_attachment(message, attachment):
                continue
            get_filename = getattr(attachment, "getFilename", None)
            filename = get_filename() if callable(get_filename) else None
            filename = filename or getattr(attachment, "longFilename", None)
            filename = filename or getattr(attachment, "shortFilename", None)
            destination = _available_path(
                directory,
                _safe_filename(str(filename) if filename else None, index),
            )
            _, saved_path = attachment.save(
                customPath=str(directory),
                customFilename=destination.name,
                extractEmbedded=True,
            )
            saved.append(Path(saved_path))
    except (OSError, ValueError, extract_msg.exceptions.ExMsgBaseException) as error:
        raise ValueError(
            f"Could not extract attachments from Outlook message "
            f"'{message_path}': {error}"
        ) from error
    finally:
        message.close()
    return saved


def _extract_eml_attachments(message_path: Path, directory: Path) -> list[Path]:
    try:
        with message_path.open("rb") as source:
            message = BytesParser(policy=policy.default).parse(source)
    except OSError as error:
        raise ValueError(f"Could not read email message '{message_path}': {error}") from error

    saved: list[Path] = []
    for index, attachment in enumerate(iter_eml_attachments(message), start=1):
        filename = _safe_filename(attachment.get_filename(), index)
        payload = attachment.get_payload(decode=True)
        if payload is None:
            raise ValueError(f"Email attachment '{filename}' has no readable content.")
        destination = _available_path(directory, filename)
        try:
            destination.write_bytes(payload)
        except OSError as error:
            raise ValueError(
                f"Could not save email attachment '{destination.name}': {error}"
            ) from error
        saved.append(destination)
    return saved


def extract_message_attachments(
    message_path: Path,
    output_directory: Path | None = None,
) -> list[Path]:
    """Save message attachments to the configured directory and return their paths."""
    directory = output_directory or message_path.parent
    directory.mkdir(parents=True, exist_ok=True)
    if message_path.suffix.casefold() == ".msg":
        return _extract_msg_attachments(message_path, directory)
    if message_path.suffix.casefold() == ".eml":
        return _extract_eml_attachments(message_path, directory)
    raise ValueError(f"Expected an Outlook .msg or .eml file: {message_path}")
