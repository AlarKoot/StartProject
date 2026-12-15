from email.message import EmailMessage
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch

import pytest

from start_project.get_pdf_from_msg import save_attachments
from start_project.messages.attachments import extract_message_attachments


def test_extracts_eml_attachments_to_message_folder_without_overwriting(
    tmp_path: Path,
) -> None:
    message_path = tmp_path / "order.eml"
    message_path.write_text(
        "\n".join(
            [
                "From: sender@example.com",
                "To: receiver@example.com",
                "Subject: 1234567",
                "MIME-Version: 1.0",
                'Content-Type: multipart/mixed; boundary="boundary"',
                "",
                "--boundary",
                "Content-Type: text/plain; charset=utf-8",
                "",
                "Order details",
                "--boundary",
                'Content-Type: application/pdf; name="order.pdf"',
                "Content-Disposition: attachment; filename=\"order.pdf\"",
                "Content-Transfer-Encoding: base64",
                "",
                "Zmlyc3QgZmlsZQ==",
                "--boundary",
                'Content-Type: application/pdf; name="order.pdf"',
                "Content-Disposition: attachment; filename=\"order.pdf\"",
                "Content-Transfer-Encoding: base64",
                "",
                "c2Vjb25kIGZpbGU=",
                "--boundary--",
                "",
            ]
        ),
        encoding="utf-8",
    )

    extracted = extract_message_attachments(message_path)

    assert [path.name for path in extracted] == ["order.pdf", "order (2).pdf"]
    assert [path.read_bytes() for path in extracted] == [
        b"first file",
        b"second file",
    ]


def test_extracts_all_msg_attachment_types_with_safe_filenames(
    tmp_path: Path,
) -> None:
    message_path = tmp_path / "order.msg"

    class Attachment:
        def getFilename(self) -> str:
            return r"..\original.docx"

        def save(
            self,
            *,
            customPath: str,
            customFilename: str,
            extractEmbedded: bool,
        ) -> tuple[object, str]:
            destination = Path(customPath) / customFilename
            destination.write_bytes(b"attachment data")
            return self, str(destination)

    class Message:
        attachments = [Attachment()]

        def close(self) -> None:
            pass

    with patch(
        "start_project.messages.attachments.extract_msg.Message",
        return_value=Message(),
    ):
        extracted = extract_message_attachments(message_path)

    assert extracted == [tmp_path / "original.docx"]
    assert extracted[0].read_bytes() == b"attachment data"


@pytest.mark.parametrize("dry_run", [True, False])
def test_msg_skips_inline_images_but_keeps_real_image_attachments(
    tmp_path: Path, dry_run: bool
) -> None:
    class Attachment:
        def __init__(self, filename: str, hidden: bool, cid: str = "") -> None:
            self.filename = filename
            self.hidden = hidden
            self.cid = cid

        def getFilename(self) -> str:
            return self.filename

        def save(self, *, customPath: str, customFilename: str, **kwargs: object) -> tuple[None, str]:
            destination = Path(customPath) / customFilename
            destination.write_bytes(self.filename.encode())
            return None, str(destination)

    attachments = [
        Attachment("hidden.png", True, "hidden-id"),
        Attachment("inline.png", False, "inline-id"),
        Attachment("actual.png", False, "not-referenced"),
        Attachment("artwork.pdf", False),
    ]
    message = SimpleNamespace(
        attachments=attachments,
        htmlBody=b'<img src="cid:inline-id"><img src="cid:hidden-id">',
        close=lambda: None,
    )
    saved, _ = save_attachments(message, tmp_path, dry_run)  # type: ignore[arg-type]
    assert [path.name for path in saved] == ["actual.png", "artwork.pdf"]

    if not dry_run:
        other = tmp_path / "other"
        with patch(
            "start_project.messages.attachments.extract_msg.Message",
            return_value=message,
        ):
            extracted = extract_message_attachments(tmp_path / "order.msg", other)
        assert [path.name for path in extracted] == ["actual.png", "artwork.pdf"]


def test_eml_skips_inline_images_but_keeps_attached_images(tmp_path: Path) -> None:
    message = EmailMessage()
    message.set_content("See artwork")
    message.add_alternative(
        '<img src="cid:signature-id"><img src="cid:body-id">',
        subtype="html",
    )
    message.add_attachment(
        b"signature", maintype="image", subtype="png", filename="signature.png",
        disposition="inline", cid="<signature-id>",
    )
    message.add_attachment(
        b"body image", maintype="image", subtype="png", filename="body.png",
        cid="<body-id>",
    )
    del list(message.iter_attachments())[-1]["Content-Disposition"]
    message.add_attachment(
        b"artwork", maintype="image", subtype="png", filename="artwork.png",
        cid="<signature-id>",
    )
    message_path = tmp_path / "order.eml"
    message_path.write_bytes(message.as_bytes())

    extracted = extract_message_attachments(message_path, tmp_path / "output")

    assert [path.name for path in extracted] == ["artwork.png"]
    assert extracted[0].read_bytes() == b"artwork"
