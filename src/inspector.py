from dataclasses import dataclass
from pathlib import Path
from typing import Optional

from openpyxl import load_workbook

SUPPORTED_EXTENSIONS = {".xlsx", ".xlsm"}


@dataclass(frozen=True)
class WorkbookMetadata:
    file_path: Path
    sheet_name: str
    headers: tuple[str, ...]
    key_column: str
    key_index: int
    estimated_rows: int
    file_size_bytes: int


def inspect_workbook(
    file_path: str | Path,
    key_column: str,
    sheet_name: Optional[str] = None,
) -> WorkbookMetadata:
    """Validate an Excel file and extract streaming-safe metadata."""
    path = Path(file_path)

    if not path.exists() or not path.is_file():
        raise FileNotFoundError(f"Excel file not found: {path}")

    if path.suffix.lower() not in SUPPORTED_EXTENSIONS:
        raise ValueError(
            f"Unsupported file format '{path.suffix}'. Supported: {SUPPORTED_EXTENSIONS}"
        )

    wb = load_workbook(filename=path, read_only=True, data_only=True)
    try:
        if not wb.sheetnames:
            raise ValueError(f"Workbook '{path.name}' contains no worksheets.")

        target_sheet = sheet_name or wb.sheetnames[0]
        if target_sheet not in wb.sheetnames:
            raise ValueError(
                f"Worksheet '{target_sheet}' not found in '{path.name}'. "
                f"Available sheets: {wb.sheetnames}"
            )

        ws = wb[target_sheet]
        header_iter = ws.iter_rows(min_row=1, max_row=1, values_only=True)
        raw_headers = next(header_iter, None)

        if not raw_headers:
            raise ValueError(f"Worksheet '{target_sheet}' in '{path.name}' is empty.")

        headers = tuple(
            "" if cell is None else str(cell).strip() for cell in raw_headers
        )

        normalized_key = key_column.strip()
        if normalized_key not in headers:
            raise KeyError(
                f"Key column '{normalized_key}' not found in '{path.name}' "
                f"(sheet '{target_sheet}'). Available columns: {list(headers)}"
            )

        key_index = headers.index(normalized_key)
        raw_max_row = ws.max_row or 0
        estimated_rows = max(0, raw_max_row - 1)

        return WorkbookMetadata(
            file_path=path,
            sheet_name=target_sheet,
            headers=headers,
            key_column=normalized_key,
            key_index=key_index,
            estimated_rows=estimated_rows,
            file_size_bytes=path.stat().st_size,
        )
    finally:
        wb.close()