import math
from abc import ABC, abstractmethod
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Iterator, Optional

from openpyxl import load_workbook

from src.inspector import WorkbookMetadata, inspect_workbook
from src.report import ExcelReportWriter


@dataclass(frozen=True)
class MatchResult:
    output_path: Path
    unique_matched_keys: int
    file_a_matched_rows: int
    file_b_matched_rows: int
    smaller_input: str


def normalize_key(value: Any) -> Optional[str]:
    """Normalize reference values so 351, 351.0, and ' 351 ' match reliably."""
    if value is None:
        return None
    if isinstance(value, bool):
        return str(value).lower()
    if isinstance(value, int):
        return str(value)
    if isinstance(value, float):
        if math.isnan(value) or math.isinf(value):
            return None
        return str(int(value)) if value.is_integer() else str(value)
    cleaned = str(value).strip()
    return cleaned if cleaned else None


class MatchingEngine(ABC):
    """Common interface required by all current and future matching engines."""

    @abstractmethod
    def match(
        self,
        file_a: str | Path,
        file_b: str | Path,
        key_column: str,
        output_path: str | Path,
        sheet_a: Optional[str] = None,
        sheet_b: Optional[str] = None,
    ) -> MatchResult:
        raise NotImplementedError


class StreamingEngine(MatchingEngine):
    """Three-pass hash-set matching engine using openpyxl streaming I/O."""

    @staticmethod
    def _stream_rows(meta: WorkbookMetadata) -> Iterator[tuple[Any, ...]]:
        wb = load_workbook(filename=meta.file_path, read_only=True, data_only=True)
        try:
            ws = wb[meta.sheet_name]
            for row in ws.iter_rows(min_row=2, values_only=True):
                yield row
        finally:
            wb.close()

    @staticmethod
    def _choose_smaller(
        meta_a: WorkbookMetadata, meta_b: WorkbookMetadata
    ) -> tuple[WorkbookMetadata, WorkbookMetadata, str, str]:
        """Return (smaller_meta, larger_meta, smaller_sheet, larger_sheet)."""
        # Prefer row count when available; fall back to file size on disk
        if meta_a.estimated_rows > 0 and meta_b.estimated_rows > 0:
            a_is_smaller = meta_a.estimated_rows <= meta_b.estimated_rows
        else:
            a_is_smaller = meta_a.file_size_bytes <= meta_b.file_size_bytes

        if a_is_smaller:
            return (
                meta_a,
                meta_b,
                ExcelReportWriter.SHEET_A,
                ExcelReportWriter.SHEET_B,
            )
        return (
            meta_b,
            meta_a,
            ExcelReportWriter.SHEET_B,
            ExcelReportWriter.SHEET_A,
        )

    def match(
        self,
        file_a: str | Path,
        file_b: str | Path,
        key_column: str,
        output_path: str | Path,
        sheet_a: Optional[str] = None,
        sheet_b: Optional[str] = None,
    ) -> MatchResult:
        meta_a = inspect_workbook(file_a, key_column, sheet_a)
        meta_b = inspect_workbook(file_b, key_column, sheet_b)

        smaller_meta, larger_meta, smaller_sheet, larger_sheet = self._choose_smaller(
            meta_a, meta_b
        )

        # Pass 1: Build reference hash set from the smaller dataset -> O(m) time, O(u) memory
        smaller_keys: set[str] = set()
        for row in self._stream_rows(smaller_meta):
            if smaller_meta.key_index < len(row):
                key = normalize_key(row[smaller_meta.key_index])
                if key is not None:
                    smaller_keys.add(key)

        matched_keys: set[str] = set()
        row_counts = {
            ExcelReportWriter.SHEET_A: 0,
            ExcelReportWriter.SHEET_B: 0,
        }

        with ExcelReportWriter(output_path, meta_a.headers, meta_b.headers) as writer:
            # Pass 2: Stream larger dataset, identify matches, write larger-side records -> O(n)
            for row in self._stream_rows(larger_meta):
                if larger_meta.key_index < len(row):
                    key = normalize_key(row[larger_meta.key_index])
                    if key is not None and key in smaller_keys:
                        matched_keys.add(key)
                        writer.write_row(larger_sheet, row)
                        row_counts[larger_sheet] += 1

            # Pass 3: Re-stream smaller dataset, write records with matched keys -> O(m)
            if matched_keys:
                for row in self._stream_rows(smaller_meta):
                    if smaller_meta.key_index < len(row):
                        key = normalize_key(row[smaller_meta.key_index])
                        if key is not None and key in matched_keys:
                            writer.write_row(smaller_sheet, row)
                            row_counts[smaller_sheet] += 1

            saved_path = writer.save()

        return MatchResult(
            output_path=saved_path,
            unique_matched_keys=len(matched_keys),
            file_a_matched_rows=row_counts[ExcelReportWriter.SHEET_A],
            file_b_matched_rows=row_counts[ExcelReportWriter.SHEET_B],
            smaller_input=smaller_meta.file_path.name,
        )