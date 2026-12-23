from pathlib import Path
from typing import Iterable, Sequence

from openpyxl import Workbook
from openpyxl.worksheet._write_only import WriteOnlyWorksheet


class ExcelReportWriter:
    """Streams matching records into a consolidated two-sheet Excel workbook."""

    SHEET_A = "File_A_Matches"
    SHEET_B = "File_B_Matches"

    def __init__(
        self,
        output_path: str | Path,
        headers_a: Sequence[str],
        headers_b: Sequence[str],
    ) -> None:
        self.output_path = Path(output_path)
        self._wb = Workbook(write_only=True)
        self._sheets: dict[str, WriteOnlyWorksheet] = {
            self.SHEET_A: self._wb.create_sheet(title=self.SHEET_A),
            self.SHEET_B: self._wb.create_sheet(title=self.SHEET_B),
        }
        self._sheets[self.SHEET_A].append(list(headers_a))
        self._sheets[self.SHEET_B].append(list(headers_b))

    def write_row(self, sheet_name: str, row: Iterable[object]) -> None:
        if sheet_name not in self._sheets:
            raise ValueError(f"Unknown output worksheet: {sheet_name}")
        self._sheets[sheet_name].append(list(row))

    def save(self) -> Path:
        self.output_path.parent.mkdir(parents=True, exist_ok=True)
        self._wb.save(self.output_path)
        return self.output_path

    def close(self) -> None:
        self._wb.close()

    def __enter__(self) -> "ExcelReportWriter":
        return self

    def __exit__(self, exc_type, exc_val, exc_tb) -> None:
        self.close()