from pathlib import Path
from unittest.mock import patch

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
