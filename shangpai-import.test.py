"""Regression checks for changing Yuntu Shangpai workbook channel lists."""

import io
import zipfile
from unittest.mock import patch

from importer import (
    ImportValidationError,
    SHANGPAI_CHANNEL_DEFINITIONS,
    parse_price_workbook,
)


def empty_workbook() -> bytes:
    output = io.BytesIO()
    with zipfile.ZipFile(output, "w"):
        pass
    return output.getvalue()


def check_sheet_set(keys: set[str], expected_count: int) -> None:
    definitions = [
        definition for definition in SHANGPAI_CHANNEL_DEFINITIONS
        if definition["key"] in keys
    ]
    paths = {definition["fullName"]: f"sheet-{index}" for index, definition in enumerate(definitions)}

    def extract(definition, _rows):
        return ({"key": definition["key"], "company": definition["company"], "rates": [1]}, [])

    with (
        patch("importer._sheet_paths", return_value=paths),
        patch("importer._load_shared_strings", return_value=[]),
        patch("importer._read_sheet", return_value=[]),
        patch("importer._extract_channel", side_effect=extract),
    ):
        channels = parse_price_workbook(empty_workbook())
    assert len(channels) == expected_count
    assert {channel["key"] for channel in channels} == keys


all_keys = {definition["key"] for definition in SHANGPAI_CHANNEL_DEFINITIONS}
check_sheet_set(all_keys - {"sp_us_economy_battery"}, 9)  # older workbook
check_sheet_set(
    all_keys - {"sp_ca_standard_battery", "sp_ca_economy_battery"}, 8
)  # 2026-11-23 workbook

try:
    check_sheet_set(set(sorted(all_keys)[:6]), 6)
except ImportValidationError as error:
    assert "至少需要 7 张" in " ".join(error.errors)
else:
    raise AssertionError("Incomplete Shangpai workbooks must be rejected")

print("Shangpai workbook detection and changing channel lists: passed")
