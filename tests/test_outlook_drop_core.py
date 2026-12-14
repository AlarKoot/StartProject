import json
import struct
import subprocess
import sys
from pathlib import Path

import pytest

from start_project.messages import outlook_drop


def test_descriptor_decoding_does_not_require_pyside() -> None:
    source_directory = Path(__file__).resolve().parents[1] / "src"
    code = """
import struct
import sys
sys.path.insert(0, sys.argv[1])
sys.modules["PySide6"] = None
from start_project.messages.outlook_drop import descriptor_filename
data = bytearray(4 + 72 + 520)
struct.pack_into("<I", data, 0, 1)
name = "order.msg".encode("utf-16-le")
offset = 4 + 72
data[offset:offset + len(name)] = name
assert descriptor_filename(bytes(data), unicode_name=True) == "order.msg"
"""
    result = subprocess.run(
        [sys.executable, "-c", code, str(source_directory)],
        capture_output=True,
        text=True,
        check=False,
    )
    assert result.returncode == 0, result.stderr


def test_descriptor_reads_current_settings(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    settings_path = tmp_path / "settings.json"
    outlook_settings: dict[str, object] = {
        "file_descriptor_name_offset": 8,
        "file_descriptor_w_name_size": 40,
        "file_descriptor_a_name_size": 20,
        "message_suffixes": [".MSG"],
    }
    settings = {"outlook_drop": outlook_settings}
    settings_path.write_text(json.dumps(settings), encoding="utf-8")
    monkeypatch.setattr(outlook_drop, "SETTINGS_FILE", settings_path)
    descriptor = bytearray(4 + 8 + 40)
    struct.pack_into("<I", descriptor, 0, 1)
    name = "order.msg".encode("utf-16-le")
    descriptor[12:12 + len(name)] = name

    assert outlook_drop.descriptor_filename(bytes(descriptor), unicode_name=True) == "order.msg"

    outlook_settings["message_suffixes"] = [".eml"]
    settings_path.write_text(json.dumps(settings), encoding="utf-8")
    with pytest.raises(ValueError, match=r"\.eml"):
        outlook_drop.descriptor_filename(bytes(descriptor), unicode_name=True)


@pytest.mark.parametrize(
    ("outlook_settings", "error"),
    [
        ({}, "file_descriptor_name_offset"),
        (
            {
                "file_descriptor_name_offset": 8,
                "file_descriptor_w_name_size": 3,
                "file_descriptor_a_name_size": 20,
                "message_suffixes": [".msg"],
            },
            "file_descriptor_w_name_size",
        ),
        (
            {
                "file_descriptor_name_offset": 8,
                "file_descriptor_w_name_size": 40,
                "file_descriptor_a_name_size": 20,
                "message_suffixes": [],
            },
            "message_suffixes",
        ),
    ],
)
def test_invalid_descriptor_settings_are_reported(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
    outlook_settings: dict[str, object],
    error: str,
) -> None:
    settings_path = tmp_path / "settings.json"
    settings_path.write_text(json.dumps({"outlook_drop": outlook_settings}), encoding="utf-8")
    monkeypatch.setattr(outlook_drop, "SETTINGS_FILE", settings_path)

    with pytest.raises(ValueError, match=error):
        outlook_drop.descriptor_filename(b"", unicode_name=True)
