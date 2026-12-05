import json
from pathlib import Path

import pytest

from start_project.ftp_settings import load_ftp_site_settings


def test_loads_selected_customer_site_from_grouped_configuration(
    tmp_path: Path,
) -> None:
    settings_path = tmp_path / "ftp_list.json"
    settings_path.write_text(
        json.dumps(
            {
                "Eskaro": {
                    "host": "ftp.eskaro.test",
                    "dir": "labels",
                    "timeout": 60,
                    "retries": 3,
                    "retry_delay": 2,
                    "logging": "On",
                },
                "OtherCustomer": {
                    "host": "ftp.other.test",
                    "dir": "files",
                    "timeout": 30,
                    "retries": 2,
                    "retry_delay": 1,
                    "logging": "Off",
                },
            }
        ),
        encoding="utf-8",
    )

    settings = load_ftp_site_settings(settings_path, "Eskaro")

    assert settings["host"] == "ftp.eskaro.test"
    assert settings["path"] == "ftp://ftp.eskaro.test/labels/"
    assert settings["logging"] == "On"


def test_unknown_site_error_lists_configured_customers(tmp_path: Path) -> None:
    settings_path = tmp_path / "ftp_list.json"
    settings_path.write_text(
        json.dumps({"OtherCustomer": {}}),
        encoding="utf-8",
    )

    with pytest.raises(ValueError, match="OtherCustomer"):
        load_ftp_site_settings(settings_path, "Eskaro")
