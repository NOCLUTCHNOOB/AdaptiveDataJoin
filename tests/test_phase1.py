from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook

from src.inspector import inspect_workbook
from src.matcher import StreamingEngine, normalize_key


def _create_excel(path: Path, headers: list[str], rows: list[list[object]]) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.append(headers)
    for row in rows:
        ws.append(row)
    wb.save(path)
    wb.close()
    return path


def test_normalize_key_handles_mixed_excel_types():
    assert normalize_key(351) == "351"
    assert normalize_key(351.0) == "351"
    assert normalize_key("  351 ") == "351"
    assert normalize_key(None) is None
    assert normalize_key("   ") is None


def test_streaming_engine_matches_and_preserves_duplicates(tmp_path: Path):
    file_a = _create_excel(
        tmp_path / "customers.xlsx",
        ["RefNo", "Customer", "Email"],
        [
            [351, "Alice", "alice@example.com"],
            [352, "Bob", "bob@example.com"],
            [351, "Alice Branch 2", "alice2@example.com"],
        ],
    )
    file_b = _create_excel(
        tmp_path / "transactions.xlsx",
        ["RefNo", "Amount", "Status"],
        [
            [" 351 ", 500, "Approved"],
            [353, 900, "Pending"],
            [351.0, 250, "Approved"],
            [354, 100, "Rejected"],
        ],
    )
    output_file = tmp_path / "report.xlsx"

    result = StreamingEngine().match(file_a, file_b, "RefNo", output_file)

    assert result.unique_matched_keys == 1
    assert result.file_a_matched_rows == 2
    assert result.file_b_matched_rows == 2
    assert output_file.exists()

    wb = load_workbook(output_file, read_only=True)
    try:
        assert wb.sheetnames == ["File_A_Matches", "File_B_Matches"]
        rows_a = list(wb["File_A_Matches"].iter_rows(values_only=True))
        rows_b = list(wb["File_B_Matches"].iter_rows(values_only=True))
        assert rows_a[0] == ("RefNo", "Customer", "Email")
        assert len(rows_a) == 3  # header + 2 rows
        assert rows_b[0] == ("RefNo", "Amount", "Status")
        assert len(rows_b) == 3  # header + 2 rows
    finally:
        wb.close()


def test_inspector_raises_on_missing_key_column(tmp_path: Path):
    bad_file = _create_excel(tmp_path / "bad.xlsx", ["ID", "Name"], [[1, "Test"]])
    with pytest.raises(KeyError, match="RefNo"):
        inspect_workbook(bad_file, "RefNo")