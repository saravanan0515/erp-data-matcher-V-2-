
"""
ERP Data Migration Assistant - General Migration Excel Reader.

Responsibilities:
    - Inspect uploaded Excel workbooks.
    - Read legacy ERP source records.
    - Read ERPNext template structures.
    - Read column mapping relationships.
    - Preserve physical row and column positions.
    - Preserve empty cells and leading-zero identifiers.
    - Identify formulas and Excel errors.
    - Validate workbook size and structure.

Original uploaded workbooks are never modified.
All workbook processing takes place in memory.

This module operates independently of Target Migration.
"""

from __future__ import annotations

import hashlib
import re
import warnings

from contextlib import contextmanager
from dataclasses import dataclass
from io import BytesIO
from pathlib import Path
from typing import Iterator
from zipfile import BadZipFile, ZipFile

from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.worksheet.worksheet import Worksheet

from core.general_migration.models import (
    EXCEL_MAX_ROWS,
    EXCEL_MAX_COLUMNS,
    WorkbookRole,
    WorkbookReference,
    ColumnDefinition,
    CellData,
    CellKind,
    SourceRecord,
    SourceData,
    TemplateData,
    ColumnMapping,
    MappingData,
    GeneralMigrationError,
    validate_excel_row,
    validate_excel_column,
)


# ==========================================================
# 1. CONSTANTS
# ==========================================================

READER_VERSION = "1.0.0"

SUPPORTED_EXTENSIONS = (
    ".xlsx",
    ".xlsm",
)

MAX_UPLOAD_SIZE_MB = 200

MAX_UPLOAD_SIZE_BYTES = (
    MAX_UPLOAD_SIZE_MB * 1024 * 1024
)

MAX_EXPANDED_BYTES = 512 * 1024 * 1024

MAX_ZIP_MEMBERS = 10_000

MAX_SCANNED_CELLS = 5_000_000

MAX_SOURCE_RECORDS = 250_000

ZERO_PADDING_PATTERN = re.compile(
    r"^0{2,}$"
)


# ==========================================================
# 2. EXCEPTION
# ==========================================================

class ExcelInputError(GeneralMigrationError):
    """Raised when an Excel workbook cannot be read safely."""


# ==========================================================
# 3. WORKBOOK INSPECTION MODEL
# ==========================================================

@dataclass(frozen=True, slots=True)
class WorkbookInspection:

    filename: str

    sheet_names: tuple[str, ...]

    size_bytes: int

    fingerprint: str

    @property
    def size_mb(self) -> float:

        return round(
            self.size_bytes / (1024 * 1024),
            2,
        )


# ==========================================================
# 4. FILE VALIDATION
# ==========================================================

def validate_workbook_input(
    content: bytes,
    filename: str,
) -> None:

    if not isinstance(content, bytes):

        raise ExcelInputError(
            "Workbook content must be bytes."
        )

    if not content:

        raise ExcelInputError(
            "Uploaded workbook is empty."
        )

    if (
        not isinstance(filename, str)
        or not filename.strip()
    ):

        raise ExcelInputError(
            "Invalid workbook filename."
        )

    extension = Path(filename).suffix.lower()

    if extension not in SUPPORTED_EXTENSIONS:

        raise ExcelInputError(
            "Only XLSX and XLSM workbooks are supported."
        )

    if len(content) > MAX_UPLOAD_SIZE_BYTES:

        raise ExcelInputError(
            "Workbook exceeds the 200 MB upload limit."
        )


# ==========================================================
# 5. ZIP PACKAGE VALIDATION
# ==========================================================

def validate_workbook_package(
    content: bytes,
) -> None:

    try:

        with ZipFile(BytesIO(content)) as archive:

            members = archive.infolist()

            if len(members) > MAX_ZIP_MEMBERS:

                raise ExcelInputError(
                    "Workbook contains too many package entries."
                )

            expanded_size = sum(
                member.file_size
                for member in members
            )

            if expanded_size > MAX_EXPANDED_BYTES:

                raise ExcelInputError(
                    "Expanded workbook exceeds the safety limit."
                )

            names = archive.namelist()

            normalized_names = [
                name.casefold()
                for name in names
            ]

            if len(normalized_names) != len(
                set(normalized_names)
            ):

                raise ExcelInputError(
                    "Duplicate workbook package entries detected."
                )

            required_parts = (
                "[Content_Types].xml",
                "xl/workbook.xml",
            )

            if not all(
                name in names
                for name in required_parts
            ):

                raise ExcelInputError(
                    "Invalid Excel workbook structure."
                )

            for member in members:

                if member.flag_bits & 1:

                    raise ExcelInputError(
                        "Encrypted workbook entries are unsupported."
                    )

                path = Path(
                    member.filename.replace("\\", "/")
                )

                if (
                    path.is_absolute()
                    or ".." in path.parts
                ):

                    raise ExcelInputError(
                        "Unsafe workbook package path."
                    )

    except ExcelInputError:

        raise

    except (
        BadZipFile,
        OSError,
        ValueError,
        RuntimeError,
    ) as exc:

        raise ExcelInputError(
            "Invalid or corrupted Excel workbook."
        ) from exc


# ==========================================================
# 6. WORKBOOK FINGERPRINT
# ==========================================================

def calculate_fingerprint(
    content: bytes,
) -> str:

    return hashlib.sha256(
        content
    ).hexdigest()


# ==========================================================
# 7. SAFE WORKBOOK LOADING
# ==========================================================

@contextmanager
def open_input_workbook(
    content: bytes,
    filename: str,
) -> Iterator:

    validate_workbook_input(
        content,
        filename,
    )

    validate_workbook_package(
        content,
    )

    stream = BytesIO(content)

    workbook = None

    try:

        try:

            with warnings.catch_warnings(
                record=True
            ) as found:

                warnings.simplefilter("always")

                workbook = load_workbook(
                    filename=stream,
                    read_only=False,
                    data_only=False,
                    keep_vba=False,
                    keep_links=False,
                    rich_text=True,
                )

            if found:

                raise ExcelInputError(
                    "Workbook produced loading warnings. "
                    "Review its structure before migration."
                )

        except ExcelInputError:

            raise

        except Exception as exc:

            raise ExcelInputError(
                "Unable to load the Excel workbook safely."
            ) from exc

        yield workbook

    finally:

        try:

            if workbook is not None:

                workbook.close()

        finally:

            stream.close()


# ==========================================================
# 8. WORKBOOK INSPECTION
# ==========================================================

def inspect_workbook(
    content: bytes,
    filename: str,
) -> WorkbookInspection:

    with open_input_workbook(
        content,
        filename,
    ) as workbook:

        sheet_names = tuple(
            sheet.title
            for sheet in workbook.worksheets
        )

        if not sheet_names:

            raise ExcelInputError(
                "Workbook contains no supported worksheets."
            )

        return WorkbookInspection(
            filename=filename,
            sheet_names=sheet_names,
            size_bytes=len(content),
            fingerprint=calculate_fingerprint(
                content
            ),
        )


# ==========================================================
# 9. WORKSHEET SELECTION
# ==========================================================

def select_worksheet(
    workbook,
    sheet_name: str,
) -> Worksheet:

    if (
        not isinstance(sheet_name, str)
        or not sheet_name.strip()
    ):

        raise ExcelInputError(
            "A worksheet must be selected."
        )

    if sheet_name not in workbook.sheetnames:

        raise ExcelInputError(
            "Selected worksheet does not exist."
        )

    worksheet = workbook[sheet_name]

    if not isinstance(
        worksheet,
        Worksheet,
    ):

        raise ExcelInputError(
            "Unsupported worksheet type."
        )

    return worksheet


# ==========================================================
# 10. ROW CONFIGURATION
# ==========================================================

def resolve_data_start_row(
    header_row: int,
    data_start_row: int | None,
) -> int:

    validate_excel_row(header_row)

    if data_start_row is None:

        data_start_row = header_row + 1

    validate_excel_row(data_start_row)

    if data_start_row <= header_row:

        raise ExcelInputError(
            "Data must start after the header row."
        )

    return data_start_row


# ==========================================================
# 11. WORKSHEET SIZE VALIDATION
# ==========================================================

def validate_worksheet_size(
    worksheet: Worksheet,
) -> None:

    rows = worksheet.max_row

    columns = worksheet.max_column

    if rows > EXCEL_MAX_ROWS:

        raise ExcelInputError(
            "Worksheet exceeds Excel row limits."
        )

    if columns > EXCEL_MAX_COLUMNS:

        raise ExcelInputError(
            "Worksheet exceeds Excel column limits."
        )

    if rows * columns > MAX_SCANNED_CELLS:

        raise ExcelInputError(
            "Worksheet exceeds the configured "
            "5-million-cell scanning limit."
        )


# ==========================================================
# 12. PHYSICAL CELL CONTENT CHECK
# ==========================================================

def cell_has_content(cell) -> bool:

    # Numeric zero and False are valid content.
    # Whitespace is not automatically removed.

    return cell.value is not None


def find_last_content_row(
    worksheet: Worksheet,
    data_start_row: int,
    last_column: int,
) -> int:

    last_row = data_start_row - 1

    for row in worksheet.iter_rows(
        min_row=data_start_row,
        max_row=worksheet.max_row,
        min_col=1,
        max_col=last_column,
    ):

        if any(
            cell_has_content(cell)
            for cell in row
        ):

            last_row = row[0].row

    return last_row


# ==========================================================
# 13. COLUMN WIDTH RESOLUTION
# ==========================================================

def resolve_last_column(
    worksheet: Worksheet,
    header_row: int,
    data_start_row: int,
    last_column: int | None = None,
) -> int:

    if last_column is not None:

        validate_excel_column(last_column)

        if (
            worksheet.max_row * last_column
            > MAX_SCANNED_CELLS
        ):

            raise ExcelInputError(
                "Selected column range exceeds scanning limit."
            )

        # Do not allow an explicit boundary to silently
        # exclude populated headers or data columns.

        if last_column < worksheet.max_column:

            for row in worksheet.iter_rows(
                min_row=header_row,
                max_row=worksheet.max_row,
                min_col=last_column + 1,
                max_col=worksheet.max_column,
            ):

                if any(
                    cell_has_content(cell)
                    for cell in row
                ):

                    raise ExcelInputError(
                        "Selected column boundary would "
                        "exclude existing worksheet content."
                    )

        return last_column

    # Preserve the physical worksheet width, including
    # internal blank and formatted template columns.

    width = worksheet.max_column

    validate_excel_column(width)

    return width


# ==========================================================
# 14. HEADER READING
# ==========================================================

def read_column_definitions(
    worksheet: Worksheet,
    header_row: int,
    last_column: int,
) -> tuple[ColumnDefinition, ...]:

    if header_row > worksheet.max_row:

        raise ExcelInputError(
            "Selected header row does not exist."
        )

    columns = []

    for column_number in range(
        1,
        last_column + 1,
    ):

        cell = worksheet.cell(
            row=header_row,
            column=column_number,
        )

        if cell.data_type in ("f", "e"):

            raise ExcelInputError(
                "Formula or error cells cannot be used "
                "as column headers."
            )

        if cell.value is None:

            name = ""

        elif isinstance(cell.value, str):

            name = cell.value

        else:

            raise ExcelInputError(
                "Column headers must contain text."
            )

        columns.append(
            ColumnDefinition(
                name=name,
                excel_column=column_number,
                number_format=cell.number_format,
            )
        )

    if not any(
        column.has_header
        for column in columns
    ):

        raise ExcelInputError(
            "Selected header row contains no usable headers."
        )

    # Duplicate headers and blank positions are retained.

    return tuple(columns)


# ==========================================================
# 15. MERGED CELL PROTECTION
# ==========================================================

def validate_data_region_merges(
    worksheet: Worksheet,
    data_start_row: int,
    last_column: int,
) -> None:

    for merged in worksheet.merged_cells.ranges:

        if (
            merged.max_row >= data_start_row
            and merged.min_col <= last_column
        ):

            raise ExcelInputError(
                "Merged cells detected in the data region. "
                "Unmerge them before migration."
            )


# ==========================================================
# 16. ZERO-PADDED NUMBER HANDLING
# ==========================================================

def preserve_zero_padded_identifier(
    value,
    number_format: str,
):

    if isinstance(value, bool):

        return value

    if not isinstance(value, (int, float)):

        return value

    if not ZERO_PADDING_PATTERN.fullmatch(
        number_format
    ):

        return value

    if isinstance(value, float):

        if not value.is_integer():

            return value

    integer_value = int(value)

    if integer_value < 0:

        return value

    # Excel cannot reliably preserve more than
    # 15 significant numeric digits.

    if len(str(integer_value)) > 15:

        raise ExcelInputError(
            "Numeric identifier exceeds Excel precision. "
            "Store the original identifier as text."
        )

    return str(integer_value).zfill(
        len(number_format)
    )


# ==========================================================
# 17. CELL VALUE READING
# ==========================================================

def read_cell_data(cell) -> CellData:

    if isinstance(cell, MergedCell):

        raise ExcelInputError(
            "Merged data cells are unsupported."
        )

    value = cell.value

    number_format = cell.number_format

    if cell.data_type == "f":

        if not isinstance(value, str):

            raise ExcelInputError(
                "Advanced formula objects are unsupported."
            )

        return CellData(
            value=value,
            kind=CellKind.FORMULA,
            number_format=number_format,
        )

    if cell.data_type == "e":

        return CellData(
            value=value,
            kind=CellKind.ERROR,
            number_format=number_format,
        )

    if value is None:

        return CellData(
            value=None,
            kind=CellKind.BLANK,
            number_format=number_format,
        )

    if cell.data_type == "n":

        value = preserve_zero_padded_identifier(
            value,
            number_format,
        )

    return CellData(
        value=value,
        kind=CellKind.VALUE,
        number_format=number_format,
    )


# ==========================================================
# 18. WORKBOOK REFERENCE CREATION
# ==========================================================

def build_workbook_reference(
    content: bytes,
    filename: str,
    sheet_name: str,
    role: WorkbookRole,
    header_row: int,
    data_start_row: int,
) -> WorkbookReference:

    return WorkbookReference(
        filename=filename,
        sheet_name=sheet_name,
        role=role,
        header_row=header_row,
        data_start_row=data_start_row,
        fingerprint=calculate_fingerprint(
            content
        ),
    )


# ==========================================================
# 19. READ OLD ERP SOURCE DATA
# ==========================================================

def read_source_workbook(
    content: bytes,
    filename: str,
    sheet_name: str,
    header_row: int = 1,
    data_start_row: int | None = None,
    last_column: int | None = None,
) -> SourceData:

    start_row = resolve_data_start_row(
        header_row,
        data_start_row,
    )

    with open_input_workbook(
        content,
        filename,
    ) as workbook:

        worksheet = select_worksheet(
            workbook,
            sheet_name,
        )

        validate_worksheet_size(
            worksheet
        )

        width = resolve_last_column(
            worksheet,
            header_row,
            start_row,
            last_column,
        )

        columns = read_column_definitions(
            worksheet,
            header_row,
            width,
        )

        validate_data_region_merges(
            worksheet,
            start_row,
            width,
        )

        last_row = find_last_content_row(
            worksheet,
            start_row,
            width,
        )

        if last_row < start_row:

            raise ExcelInputError(
                "Source worksheet contains no data records."
            )

        record_count = (
            last_row - start_row + 1
        )

        if record_count > MAX_SOURCE_RECORDS:

            raise ExcelInputError(
                "Source exceeds the 250,000-row "
                "processing safety limit."
            )

        records = []

        # Internal blank rows are deliberately retained.
        # No sorting or record deduplication is performed.

        for row_number in range(
            start_row,
            last_row + 1,
        ):

            cells = tuple(
                read_cell_data(
                    worksheet.cell(
                        row=row_number,
                        column=column_number,
                    )
                )
                for column_number in range(
                    1,
                    width + 1,
                )
            )

            records.append(
                SourceRecord(
                    excel_row=row_number,
                    cells=cells,
                )
            )

        reference = build_workbook_reference(
            content,
            filename,
            sheet_name,
            WorkbookRole.SOURCE,
            header_row,
            start_row,
        )

        return SourceData(
            reference=reference,
            columns=columns,
            records=tuple(records),
        )


# ==========================================================
# 20. READ ERPNEXT TEMPLATE
# ==========================================================

def read_template_workbook(
    content: bytes,
    filename: str,
    sheet_name: str,
    header_row: int = 1,
    data_start_row: int | None = None,
    last_column: int | None = None,
) -> TemplateData:

    start_row = resolve_data_start_row(
        header_row,
        data_start_row,
    )

    with open_input_workbook(
        content,
        filename,
    ) as workbook:

        worksheet = select_worksheet(
            workbook,
            sheet_name,
        )

        validate_worksheet_size(
            worksheet
        )

        width = resolve_last_column(
            worksheet,
            header_row,
            start_row,
            last_column,
        )

        columns = read_column_definitions(
            worksheet,
            header_row,
            width,
        )

        validate_data_region_merges(
            worksheet,
            start_row,
            width,
        )

        existing_rows = []

        for row in worksheet.iter_rows(
            min_row=start_row,
            max_row=worksheet.max_row,
            min_col=1,
            max_col=width,
        ):

            if any(
                cell_has_content(cell)
                for cell in row
            ):

                existing_rows.append(
                    row[0].row
                )

        reference = build_workbook_reference(
            content,
            filename,
            sheet_name,
            WorkbookRole.TEMPLATE,
            header_row,
            start_row,
        )

        # A completely empty data region is valid
        # for a new ERPNext import template.

        return TemplateData(
            reference=reference,
            columns=columns,
            existing_data_rows=tuple(
                existing_rows
            ),
        )


# ==========================================================
# 21. READ MAPPING REFERENCE CELL
# ==========================================================

def read_mapping_reference(cell) -> str:

    if cell.data_type in ("f", "e"):

        raise ExcelInputError(
            "Mapping references cannot contain "
            "formulas or Excel errors."
        )

    if cell.value is None:

        return ""

    if not isinstance(cell.value, str):

        raise ExcelInputError(
            "Mapping references must contain "
            "column names as text."
        )

    # Retain exact header references.
    # Normalization belongs to the mapping engine.

    return cell.value


# ==========================================================
# 22. READ COLUMN MAPPING WORKBOOK
# ==========================================================

def read_mapping_workbook(
    content: bytes,
    filename: str,
    sheet_name: str,
    mapping_source_column: int,
    mapping_destination_column: int,
    header_row: int = 1,
    data_start_row: int | None = None,
) -> MappingData:

    validate_excel_column(
        mapping_source_column
    )

    validate_excel_column(
        mapping_destination_column
    )

    if (
        mapping_source_column
        == mapping_destination_column
    ):

        raise ExcelInputError(
            "Mapping source and destination "
            "columns must be different."
        )

    start_row = resolve_data_start_row(
        header_row,
        data_start_row,
    )

    with open_input_workbook(
        content,
        filename,
    ) as workbook:

        worksheet = select_worksheet(
            workbook,
            sheet_name,
        )

        validate_worksheet_size(
            worksheet
        )

        width = worksheet.max_column

        if max(
            mapping_source_column,
            mapping_destination_column,
        ) > width:

            raise ExcelInputError(
                "Selected mapping column does not exist."
            )

        columns = read_column_definitions(
            worksheet,
            header_row,
            width,
        )

        selected_columns = (
            columns[mapping_source_column - 1],
            columns[mapping_destination_column - 1],
        )

        if not all(
            column.has_header
            for column in selected_columns
        ):

            raise ExcelInputError(
                "Selected mapping columns require headers."
            )

        validate_data_region_merges(
            worksheet,
            start_row,
            width,
        )

        mappings = []

        for row_number in range(
            start_row,
            worksheet.max_row + 1,
        ):

            source_name = read_mapping_reference(
                worksheet.cell(
                    row=row_number,
                    column=mapping_source_column,
                )
            )

            destination_name = read_mapping_reference(
                worksheet.cell(
                    row=row_number,
                    column=mapping_destination_column,
                )
            )

            # Entirely empty mapping rows have no relationship.
            # Partial mappings must remain available for review.

            if (
                source_name == ""
                and destination_name == ""
            ):

                continue

            mappings.append(
                ColumnMapping(
                    mapping_excel_row=row_number,
                    source_column_name=source_name,
                    destination_column_name=destination_name,
                )
            )

        reference = build_workbook_reference(
            content,
            filename,
            sheet_name,
            WorkbookRole.MAPPING,
            header_row,
            start_row,
        )

        return MappingData(
            reference=reference,
            mappings=tuple(mappings),
        )


# ==========================================================
# 23. COLUMN HEADER PREVIEW
# ==========================================================

def inspect_worksheet_columns(
    content: bytes,
    filename: str,
    sheet_name: str,
    header_row: int = 1,
) -> tuple[ColumnDefinition, ...]:

    validate_excel_row(
        header_row
    )

    with open_input_workbook(
        content,
        filename,
    ) as workbook:

        worksheet = select_worksheet(
            workbook,
            sheet_name,
        )

        validate_worksheet_size(
            worksheet
        )

        return read_column_definitions(
            worksheet,
            header_row,
            worksheet.max_column,
        )
