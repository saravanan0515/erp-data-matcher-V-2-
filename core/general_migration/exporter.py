
"""
ERP Data Migration Assistant - General Migration Exporter.

Version: 1.0.1

Responsibilities:
    - Verify original uploaded workbook identities.
    - Reread original source, template and mapping workbooks.
    - Perform fresh independent integrity validation.
    - Populate the original ERPNext XLSX template.
    - Preserve authorized data values and physical positions.
    - Protect existing template content.
    - Save generated workbooks entirely in memory.
    - Reopen and independently verify generated workbooks.
    - Release output only after successful verification.

Corrections in version 1.0.1:
    - Compare HeaderFooter using serialized XML content.
    - Improve protected workbook difference diagnostics.
    - Retain all existing integrity protections.

No permanent files, databases or migration logs are created.

This module operates independently of Target Migration.
"""

from __future__ import annotations

import hashlib
import math
import re
import posixpath

from copy import copy, deepcopy
from dataclasses import dataclass
from datetime import date, datetime, time, timedelta
from decimal import Decimal
from io import BytesIO
from pathlib import Path
from xml.etree import ElementTree
from zipfile import ZipFile

from openpyxl.cell.cell import MergedCell

from core.general_migration.models import (
    CellData,
    CellKind,
    GeneralMigrationConfig,
    GeneralMigrationError,
    GeneralMigrationResult,
    MappingData,
    SourceData,
    TemplateData,
)

from core.general_migration.excel_reader import (
    calculate_fingerprint,
    open_input_workbook,
    read_source_workbook,
    read_template_workbook,
    read_mapping_workbook,
    validate_workbook_input,
    validate_workbook_package,
)

from core.general_migration.validator import (
    authorize_general_migration_export,
    get_excel_cell_error,
    strict_values_equal,
    numeric_requires_lossless_text,
    get_lossless_numeric_text,
)


# ==========================================================
# 1. CONSTANTS
# ==========================================================

EXPORTER_VERSION = "1.0.3"

EXCEL_MIME_TYPE = (
    "application/vnd.openxmlformats-officedocument."
    "spreadsheetml.sheet"
)

MAX_OUTPUT_SIZE_BYTES = 200 * 1024 * 1024

MAX_TEMPLATE_SNAPSHOT_CELLS = 5_000_000

INVALID_FILENAME_CHARACTERS = re.compile(
    r'[<>:"/\\|?*\x00-\x1f]'
)

WINDOWS_RESERVED_NAMES = {
    "CON",
    "PRN",
    "AUX",
    "NUL",
    *(f"COM{i}" for i in range(1, 10)),
    *(f"LPT{i}" for i in range(1, 10)),
}


# ==========================================================
# 2. EXCEPTIONS
# ==========================================================

class GeneralMigrationExportError(GeneralMigrationError):
    """Raised when a migration cannot be exported safely."""


# ==========================================================
# 3. EXPORT DATA MODELS
# ==========================================================

@dataclass(frozen=True, slots=True)
class GeneralExportOptions:

    output_filename: str | None = None

    warnings_acknowledged: bool = False

    def __post_init__(self):

        if (
            self.output_filename is not None
            and not isinstance(
                self.output_filename,
                str,
            )
        ):

            raise GeneralMigrationExportError(
                "Invalid output filename."
            )

        if type(self.warnings_acknowledged) is not bool:

            raise GeneralMigrationExportError(
                "Warning acknowledgement must be boolean."
            )


@dataclass(frozen=True, slots=True)
class GeneralExportedFile:

    filename: str

    content: bytes

    mime_type: str = EXCEL_MIME_TYPE

    @property
    def size_bytes(self) -> int:

        return len(self.content)

    @property
    def size_mb(self) -> float:

        return round(
            self.size_bytes / (1024 * 1024),
            3,
        )

    @property
    def checksum(self) -> str:

        return hashlib.sha256(
            self.content
        ).hexdigest()


@dataclass(frozen=True, slots=True)
class GeneralExportResult:

    import_file: GeneralExportedFile

    verified_result: GeneralMigrationResult

    written_cells: int

    verified_cells: int

    verification_checks: tuple[str, ...]

    integrity_verified: bool = False

    def summary(self) -> dict[str, object]:

        return {
            "exporter_version":
                EXPORTER_VERSION,

            "filename":
                self.import_file.filename,

            "file_size_bytes":
                self.import_file.size_bytes,

            "checksum":
                self.import_file.checksum,

            "total_records":
                self.verified_result.total_records,

            "total_columns":
                self.verified_result.total_columns,

            "mapped_columns":
                self.verified_result.mapped_columns,

            "unmapped_columns":
                self.verified_result.unmapped_columns,

            "written_cells":
                self.written_cells,

            "verified_cells":
                self.verified_cells,

            "verification_checks":
                len(self.verification_checks),

            "integrity_verified":
                self.integrity_verified,
        }


# ==========================================================
# 4. OUTPUT FILENAME
# ==========================================================

def build_import_filename(
    template_filename: str,
) -> str:

    stem = Path(
        template_filename
    ).stem

    stem = INVALID_FILENAME_CHARACTERS.sub(
        "_",
        stem,
    ).strip(" .")

    if not stem:

        stem = "ERPNext"

    stem = stem[:180].rstrip(" .")

    if not stem:

        stem = "ERPNext"

    return f"{stem}_migrated.xlsx"


def validate_output_filename(
    filename: str,
) -> str:

    if (
        not isinstance(filename, str)
        or not filename
    ):

        raise GeneralMigrationExportError(
            "Output filename cannot be empty."
        )

    if filename != filename.strip():

        raise GeneralMigrationExportError(
            "Output filename has surrounding whitespace."
        )

    if len(filename) > 240:

        raise GeneralMigrationExportError(
            "Output filename is too long."
        )

    if INVALID_FILENAME_CHARACTERS.search(
        filename
    ):

        raise GeneralMigrationExportError(
            "Output filename contains invalid characters."
        )

    if Path(filename).name != filename:

        raise GeneralMigrationExportError(
            "Output filename must not contain a directory."
        )

    if Path(filename).suffix.lower() != ".xlsx":

        raise GeneralMigrationExportError(
            "Output filename must use the XLSX extension."
        )

    stem = Path(filename).stem

    if (
        not stem
        or stem.endswith((" ", "."))
        or stem in (".", "..")
    ):

        raise GeneralMigrationExportError(
            "Invalid output filename."
        )

    device_name = stem.split(".")[0].upper()

    if device_name in WINDOWS_RESERVED_NAMES:

        raise GeneralMigrationExportError(
            "Output filename uses a reserved Windows name."
        )

    return filename


# ==========================================================
# 5. ORIGINAL INPUT VERIFICATION
# ==========================================================

def verify_original_content(
    content: bytes,
    reference,
) -> None:

    validate_workbook_input(
        content,
        reference.filename,
    )

    actual_fingerprint = (
        calculate_fingerprint(content)
    )

    if (
        not reference.fingerprint
        or actual_fingerprint
        != reference.fingerprint
    ):

        raise GeneralMigrationExportError(
            "Original workbook fingerprint mismatch. "
            "Process the migration again using the "
            "correct uploaded workbooks."
        )


def reload_original_inputs(
    source_content: bytes,
    template_content: bytes,
    mapping_content: bytes,
    source: SourceData,
    template: TemplateData,
    mapping: MappingData,
    config: GeneralMigrationConfig,
) -> tuple[SourceData, TemplateData, MappingData]:
    """
    Reread original workbook bytes.

    Stored model references alone are not sufficient
    for final export authorization.
    """

    verify_original_content(
        source_content,
        source.reference,
    )

    verify_original_content(
        template_content,
        template.reference,
    )

    verify_original_content(
        mapping_content,
        mapping.reference,
    )

    fresh_source = read_source_workbook(
        content=source_content,
        filename=source.reference.filename,
        sheet_name=source.reference.sheet_name,
        header_row=source.reference.header_row,
        data_start_row=source.reference.data_start_row,
        last_column=source.columns[-1].excel_column,
    )

    fresh_template = read_template_workbook(
        content=template_content,
        filename=template.reference.filename,
        sheet_name=template.reference.sheet_name,
        header_row=template.reference.header_row,
        data_start_row=template.reference.data_start_row,
        last_column=template.columns[-1].excel_column,
    )

    fresh_mapping = read_mapping_workbook(
        content=mapping_content,
        filename=mapping.reference.filename,
        sheet_name=mapping.reference.sheet_name,
        mapping_source_column=(
            config.mapping_source_column
        ),
        mapping_destination_column=(
            config.mapping_destination_column
        ),
        header_row=mapping.reference.header_row,
        data_start_row=mapping.reference.data_start_row,
    )

    if fresh_source.reference != source.reference:

        raise GeneralMigrationExportError(
            "Original source configuration changed."
        )

    if fresh_template != template:

        raise GeneralMigrationExportError(
            "Template structure changed since processing."
        )

    if fresh_mapping != mapping:

        raise GeneralMigrationExportError(
            "Mapping data or selected mapping columns "
            "changed since processing."
        )

    if fresh_source.columns != source.columns:

        raise GeneralMigrationExportError(
            "Source column structure changed."
        )

    if fresh_source.source_excel_rows != (
        source.source_excel_rows
    ):

        raise GeneralMigrationExportError(
            "Source record sequence changed."
        )

    for original, fresh in zip(
        source.records,
        fresh_source.records,
        strict=True,
    ):

        for old_cell, new_cell in zip(
            original.cells,
            fresh.cells,
            strict=True,
        ):

            if (
                old_cell.kind != new_cell.kind
                or old_cell.number_format
                != new_cell.number_format
                or not strict_values_equal(
                    old_cell.value,
                    new_cell.value,
                )
            ):

                raise GeneralMigrationExportError(
                    "Source data model differs from "
                    "the original uploaded workbook."
                )

    return (
        fresh_source,
        fresh_template,
        fresh_mapping,
    )


# ==========================================================
# 6. TEMPLATE PACKAGE PROTECTION
# ==========================================================

SUPPORTED_PACKAGE_PARTS = (
    re.compile(
        r"^\[Content_Types\]\.xml$"
    ),
    re.compile(
        r"^_rels/\.rels$"
    ),
    re.compile(
        r"^docProps/(core|app)\.xml$"
    ),
    re.compile(
        r"^xl/workbook\.xml$"
    ),
    re.compile(
        r"^xl/_rels/workbook\.xml\.rels$"
    ),
    re.compile(
        r"^xl/styles\.xml$"
    ),
    re.compile(
        r"^xl/sharedStrings\.xml$"
    ),
    re.compile(
        r"^xl/theme/theme\d+\.xml$"
    ),
    re.compile(
        r"^xl/worksheets/sheet\d+\.xml$"
    ),
)

SUPPORTED_WORKSHEET_ELEMENTS = {
    "sheetPr",
    "dimension",
    "sheetViews",
    "sheetFormatPr",
    "cols",
    "sheetData",
    "sheetProtection",
    "autoFilter",
    "mergeCells",
    "dataValidations",
    "printOptions",
    "pageMargins",
    "pageSetup",
    "headerFooter",
    "rowBreaks",
    "colBreaks",
}

SUPPORTED_WORKBOOK_ELEMENTS = {
    "fileVersion",
    "workbookPr",
    "bookViews",
    "sheets",
    "definedNames",
    "calcPr",
    "workbookProtection",
}

SPREADSHEET_XML_NAMESPACE = (
    "http://schemas.openxmlformats.org/"
    "spreadsheetml/2006/main"
)


def local_xml_name(
    tag: str,
) -> str:

    return tag.rsplit("}", 1)[-1]


def validate_xml_elements(
    xml_content: bytes,
    allowed_elements: set[str],
) -> None:

    try:
        root = ElementTree.fromstring(xml_content)

    except ElementTree.ParseError as exc:
        raise GeneralMigrationExportError(
            "Invalid template XML structure."
        ) from exc

    expected_prefix = (
        "{" + SPREADSHEET_XML_NAMESPACE + "}"
    )

    workbook_root = expected_prefix + "workbook"

    supported_workbook_metadata = {
        (
            "{http://schemas.openxmlformats.org/"
            "markup-compatibility/2006}"
            "AlternateContent"
        ),
        (
            "{http://schemas.microsoft.com/office/"
            "spreadsheetml/2014/revision}"
            "revisionPtr"
        ),
        expected_prefix + "extLst",
    }

    for child in root:

        if (
            root.tag == workbook_root
            and child.tag in supported_workbook_metadata
        ):
            # Original workbook.xml is preserved by
            # preserve_original_workbook_xml().
            continue

        if not child.tag.startswith(expected_prefix):

            raise GeneralMigrationExportError(
                "Unsupported template XML namespace: "
                + child.tag
            )

        if local_xml_name(child.tag) not in allowed_elements:

            raise GeneralMigrationExportError(
                "Unsupported template XML structure: "
                + local_xml_name(child.tag)
            )

        for element in child.iter():

            if local_xml_name(element.tag) in (
                "extLst",
                "AlternateContent",
            ):

                raise GeneralMigrationExportError(
                    "Unsupported workbook extension: "
                    + local_xml_name(element.tag)
                )


def validate_template_package(
    content: bytes,
    filename: str,
) -> None:
    """
    Allow ordinary XLSX templates only.

    Reject unsupported package features rather than
    risk silently losing them during serialization.
    """

    validate_workbook_input(
        content,
        filename,
    )

    if Path(filename).suffix.lower() != ".xlsx":

        raise GeneralMigrationExportError(
            "Destination template must be an XLSX workbook."
        )

    validate_workbook_package(
        content
    )

    with ZipFile(
        BytesIO(content)
    ) as archive:

        for member in archive.infolist():

            if member.is_dir():

                continue

            name = member.filename

            if not any(
                pattern.fullmatch(name)
                for pattern in SUPPORTED_PACKAGE_PARTS
            ):

                raise GeneralMigrationExportError(
                    "Template contains unsupported "
                    "Excel package features. "
                    "Use a standard ERPNext XLSX template."
                )

            if re.fullmatch(
                r"xl/worksheets/sheet\d+\.xml",
                name,
            ):

                validate_xml_elements(
                    archive.read(name),
                    SUPPORTED_WORKSHEET_ELEMENTS,
                )

            elif name == "xl/workbook.xml":

                validate_xml_elements(
                    archive.read(name),
                    SUPPORTED_WORKBOOK_ELEMENTS,
                )

            elif name.endswith(".rels"):

                try:

                    root = ElementTree.fromstring(
                        archive.read(name)
                    )

                except ElementTree.ParseError as exc:

                    raise GeneralMigrationExportError(
                        "Invalid template relationships."
                    ) from exc

                if any(
                    element.attrib.get(
                        "TargetMode",
                        "",
                    ).casefold() == "external"
                    for element in root
                ):

                    raise GeneralMigrationExportError(
                        "External workbook relationships "
                        "are unsupported."
                    )


# ==========================================================
# 7. TEMPLATE FEATURE VALIDATION
# ==========================================================

def validate_template_features(
    workbook,
    target_sheet_name: str,
) -> None:

    if workbook.defined_names:

        raise GeneralMigrationExportError(
            "Workbook-level defined names are not "
            "supported by this initial exporter."
        )

    if getattr(
        workbook.security,
        "lockStructure",
        False,
    ):

        raise GeneralMigrationExportError(
            "Workbook structure is protected."
        )

    total_cells = 0

    for worksheet in workbook.worksheets:

        total_cells += len(
            worksheet._cells
        )

        if total_cells > MAX_TEMPLATE_SNAPSHOT_CELLS:

            raise GeneralMigrationExportError(
                "Template exceeds the snapshot safety limit."
            )

        if (
            worksheet.tables
            or worksheet._charts
            or worksheet._images
            or worksheet._pivots
            or len(worksheet.conditional_formatting)
        ):

            raise GeneralMigrationExportError(
                "Advanced template worksheet features "
                "are unsupported."
            )

        if getattr(
            worksheet,
            "defined_names",
            None,
        ):

            raise GeneralMigrationExportError(
                "Worksheet-level defined names "
                "are unsupported."
            )

        if (
            worksheet.title == target_sheet_name
            and worksheet.protection.sheet
        ):

            raise GeneralMigrationExportError(
                "Destination worksheet is protected."
            )

        for cell in worksheet._cells.values():

            if isinstance(cell, MergedCell):

                continue

            if cell.data_type == "f":

                raise GeneralMigrationExportError(
                    "Template formula cells are unsupported "
                    "because cached formula results may "
                    "be lost during serialization."
                )

            if (
                cell.comment is not None
                or cell.hyperlink is not None
            ):

                raise GeneralMigrationExportError(
                    "Template comments or hyperlinks "
                    "are unsupported."
                )

            if (
                cell.value is not None
                and not isinstance(
                    cell.value,
                    (
                        str,
                        int,
                        float,
                        bool,
                        date,
                        datetime,
                        time,
                        timedelta,
                        Decimal,
                    ),
                )
            ):

                raise GeneralMigrationExportError(
                    "Unsupported template cell value type."
                )


# ==========================================================
# 8. TEMPLATE STYLE SNAPSHOT
# ==========================================================

def style_signature(
    cell,
    include_number_format: bool = True,
) -> tuple:

    signature = (
        copy(cell.font),
        copy(cell.fill),
        copy(cell.border),
        copy(cell.alignment),
        copy(cell.protection),
        getattr(cell, "style", None),
        getattr(
            getattr(cell, "_style", None),
            "quotePrefix",
            0,
        ),
        getattr(
            getattr(cell, "_style", None),
            "pivotButton",
            0,
        ),
    )

    if include_number_format:

        signature += (
            cell.number_format,
        )

    return signature


def mapped_style_signature(cell) -> tuple:
    """
    Style signature excluding number format.

    Number formats may be selected deliberately
    to preserve migrated source values.
    """

    return (
        copy(cell.font),
        copy(cell.fill),
        copy(cell.border),
        copy(cell.alignment),
        copy(cell.protection),
        getattr(
            getattr(cell, "_style", None),
            "quotePrefix",
            0,
        ),
        getattr(
            getattr(cell, "_style", None),
            "pivotButton",
            0,
        ),
    )


def dimension_signature(
    dimension,
) -> tuple:

    attributes = tuple(
        sorted(dict(dimension).items())
    )

    style = (
        tuple(dimension._style)
        if dimension._style is not None
        else ()
    )

    return (
        attributes,
        style,
    )


# ==========================================================
# 9. HEADER AND FOOTER CONTENT SIGNATURE
# ==========================================================

def header_footer_signature(
    worksheet,
) -> str:
    """
    Compare actual header/footer XML instead of
    Python HeaderFooter object identity.

    Correction introduced in version 1.0.1.
    """

    header_footer = worksheet.HeaderFooter

    if header_footer is None:

        return ""

    tree = header_footer.to_tree()

    if tree is None:

        return ""

    return ElementTree.tostring(
        tree,
        encoding="unicode",
    )


# ==========================================================
# 10. WORKSHEET METADATA SNAPSHOT
# ==========================================================

def snapshot_worksheet_metadata(
    worksheet,
) -> dict[str, object]:

    return {
        "title":
            worksheet.title,

        "sheet_state":
            worksheet.sheet_state,

        "freeze_panes":
            worksheet.freeze_panes,

        "merged_ranges":
            tuple(
                sorted(
                    str(item)
                    for item in worksheet.merged_cells.ranges
                )
            ),

        "row_dimensions":
            tuple(
                (
                    key,
                    dimension_signature(value),
                )
                for key, value in sorted(
                    worksheet.row_dimensions.items()
                )
            ),

        "column_dimensions":
            tuple(
                (
                    key,
                    dimension_signature(value),
                )
                for key, value in sorted(
                    worksheet.column_dimensions.items()
                )
            ),

        "sheet_properties":
            deepcopy(
                worksheet.sheet_properties
            ),

        "sheet_format":
            deepcopy(
                worksheet.sheet_format
            ),

        "views":
            deepcopy(
                worksheet.views
            ),

        "data_validations":
            deepcopy(
                worksheet.data_validations
            ),

        "auto_filter":
            deepcopy(
                worksheet.auto_filter
            ),

        "protection":
            deepcopy(
                worksheet.protection
            ),

        "print_options":
            deepcopy(
                worksheet.print_options
            ),

        "page_margins":
            deepcopy(
                worksheet.page_margins
            ),

        "page_setup":
            deepcopy(
                worksheet.page_setup
            ),

        "print_area":
            str(worksheet.print_area),

        "print_title_rows":
            worksheet.print_title_rows,

        "print_title_cols":
            worksheet.print_title_cols,

        # Corrected: compare serialized content,
        # not independently copied object identities.

        "header_footer":
            header_footer_signature(
                worksheet
            ),

        "row_breaks":
            deepcopy(
                worksheet.row_breaks
            ),

        "column_breaks":
            deepcopy(
                worksheet.col_breaks
            ),
    }


# ==========================================================
# 11. PROTECTED TEMPLATE CELL SNAPSHOT
# ==========================================================

def snapshot_protected_cells(
    worksheet,
    excluded_coordinates: set[
        tuple[int, int]
    ],
) -> dict[tuple[int, int], tuple]:

    snapshot = {}

    for coordinate, cell in (
        worksheet._cells.items()
    ):

        if coordinate in excluded_coordinates:

            continue

        if isinstance(cell, MergedCell):

            continue

        if (
            cell.value is None
            and not cell.has_style
        ):

            continue

        snapshot[coordinate] = (
            type(cell.value),
            repr(cell.value),
            cell.data_type,
            style_signature(cell),
        )

    return snapshot


# ==========================================================
# 12. WORKBOOK SNAPSHOT
# ==========================================================

def snapshot_workbook(
    workbook,
    target_sheet_name: str,
    authorized_coordinates: set[
        tuple[int, int]
    ],
) -> dict[str, object]:

    worksheets = {}

    for worksheet in workbook.worksheets:

        exclusions = (
            authorized_coordinates
            if worksheet.title == target_sheet_name
            else set()
        )

        worksheets[worksheet.title] = {
            "metadata":
                snapshot_worksheet_metadata(
                    worksheet
                ),

            "cells":
                snapshot_protected_cells(
                    worksheet,
                    exclusions,
                ),
        }

    return {
        "sheet_names":
            tuple(workbook.sheetnames),

        "epoch":
            workbook.epoch,

        "active_sheet":
            (
                workbook.active.title
                if workbook.active is not None
                else None
            ),

        "worksheets":
            worksheets,
    }


# ==========================================================
# 13. BUILD AUTHORIZED WRITE SET
# ==========================================================

def build_authorized_coordinates(
    result: GeneralMigrationResult,
) -> set[tuple[int, int]]:

    coordinates = set()

    for record in result.records:

        for cell, relationship in zip(
            record.cells,
            result.mapping_plan.columns,
            strict=True,
        ):

            if (
                relationship.is_mapped
                and not cell.is_blank
            ):

                coordinates.add(
                    (
                        record.destination_excel_row,
                        relationship.destination_column.excel_column,
                    )
                )

    if len(coordinates) != result.populated_cells:

        raise GeneralMigrationExportError(
            "Authorized write count does not match "
            "the populated migration cell count."
        )

    return coordinates


# ==========================================================
# 14. SELECT OUTPUT NUMBER FORMAT
# ==========================================================

def select_output_number_format(
    source_cell: CellData,
) -> str:

    value = source_cell.value

    if isinstance(value, str):
        return "@"

    if isinstance(value, bool):
        return "General"

    if numeric_requires_lossless_text(value):
        return "@"

    if isinstance(value, datetime):
        return "yyyy-mm-dd hh:mm:ss.000"

    if isinstance(value, date):
        return "yyyy-mm-dd"

    if isinstance(value, time):
        return "hh:mm:ss.000"

    if isinstance(value, timedelta):
        return "[h]:mm:ss.000"

    return source_cell.number_format


# ==========================================================
# 15. SAFE EXCEL CELL WRITING
# ==========================================================

def write_migrated_cell(
    destination_cell,
    source_cell: CellData,
) -> None:

    if isinstance(destination_cell, MergedCell):
        raise GeneralMigrationExportError(
            "Cannot write into a merged destination cell."
        )

    if destination_cell.value is not None:
        raise GeneralMigrationExportError(
            "Destination cell already contains data."
        )

    safety_error = get_excel_cell_error(source_cell)

    if safety_error is not None:
        raise GeneralMigrationExportError(
            "Migrated cell failed Excel safety validation."
        )

    if source_cell.is_blank:
        return

    value = source_cell.value

    # Preserve precision-sensitive numeric values
    # without rounding or truncating their digits.

    if numeric_requires_lossless_text(value):
        value = get_lossless_numeric_text(value)

    destination_cell.value = value

    if isinstance(value, str):
        destination_cell.data_type = "s"

    destination_cell.number_format = (
        select_output_number_format(source_cell)
    )


# ==========================================================
# 16. POPULATE ORIGINAL TEMPLATE
# ==========================================================

def populate_template(
    worksheet,
    result: GeneralMigrationResult,
) -> int:

    written_cells = 0

    for record in result.records:

        for source_cell, relationship in zip(
            record.cells,
            result.mapping_plan.columns,
            strict=True,
        ):

            if not relationship.is_mapped:

                if not source_cell.is_blank:

                    raise GeneralMigrationExportError(
                        "Unauthorized value in "
                        "an unmapped column."
                    )

                continue

            if source_cell.is_blank:

                continue

            destination_cell = worksheet.cell(
                row=record.destination_excel_row,
                column=(
                    relationship.destination_column.excel_column
                ),
            )

            write_migrated_cell(
                destination_cell,
                source_cell,
            )

            written_cells += 1

    if written_cells != result.populated_cells:

        raise GeneralMigrationExportError(
            "Unexpected number of written cells."
        )

    return written_cells


# ==========================================================
# 17. SERIALIZE WORKBOOK IN MEMORY
# ==========================================================

def save_workbook_bytes(
    workbook,
) -> bytes:

    try:

        with BytesIO() as stream:

            workbook.save(stream)

            content = stream.getvalue()

    except Exception as exc:

        raise GeneralMigrationExportError(
            "Unable to serialize the Excel workbook."
        ) from exc

    if not content:

        raise GeneralMigrationExportError(
            "Generated workbook is empty."
        )

    if len(content) > MAX_OUTPUT_SIZE_BYTES:

        raise GeneralMigrationExportError(
            "Generated workbook exceeds the output size limit."
        )

    validate_workbook_package(
        content
    )

    return content


# ==========================================================
# 18. SERIALIZED CELL COMPARISON
# ==========================================================

def serialized_values_equal(
    expected,
    actual,
) -> bool:
    """
    Compare Excel values without approximate numeric
    comparison or implicit text conversions.
    """

    if expected is None:

        return actual is None

    if isinstance(expected, str):

        return (
            type(actual) is str
            and expected == actual
        )

    if isinstance(expected, bool):

        return (
            type(actual) is bool
            and expected is actual
        )

    if isinstance(
        expected,
        (int, float, Decimal),
    ):

        if (
            isinstance(actual, bool)
            or not isinstance(
                actual,
                (int, float, Decimal),
            )
        ):

            return False

        if isinstance(actual, float):

            if not math.isfinite(actual):

                return False

        if isinstance(actual, Decimal):

            if not actual.is_finite():

                return False

        return (
            Decimal(str(expected))
            == Decimal(str(actual))
        )

    return strict_values_equal(
        expected,
        actual,
    )


def verify_serialized_cell(
    actual_cell,
    expected_cell: CellData,
    excel_row: int,
    excel_column: int,
) -> None:

    address = (
        f"destination row {excel_row}, "
        f"column {excel_column}"
    )

    if expected_cell.is_blank:

        if actual_cell.value is not None:
            raise GeneralMigrationExportError(
                f"Expected blank cell changed at {address}."
            )

        return

    if actual_cell.data_type in ("f", "e"):
        raise GeneralMigrationExportError(
            f"Unexpected formula or error at {address}."
        )

    expected_value = expected_cell.value

    if numeric_requires_lossless_text(expected_value):

        expected_text = get_lossless_numeric_text(
            expected_value
        )

        if (
            type(actual_cell.value) is not str
            or actual_cell.data_type != "s"
            or actual_cell.value != expected_text
        ):
            raise GeneralMigrationExportError(
                "Lossless numeric representation "
                f"mismatch at {address}."
            )

    else:

        if not serialized_values_equal(
            expected_value,
            actual_cell.value,
        ):
            raise GeneralMigrationExportError(
                f"Serialized value mismatch at {address}."
            )

        if isinstance(expected_value, str):

            if actual_cell.data_type != "s":
                raise GeneralMigrationExportError(
                    f"Text data type changed at {address}."
                )

        elif isinstance(expected_value, bool):

            if actual_cell.data_type != "b":
                raise GeneralMigrationExportError(
                    f"Boolean data type changed at {address}."
                )

    if actual_cell.number_format != (
        select_output_number_format(expected_cell)
    ):
        raise GeneralMigrationExportError(
            f"Output number format changed at {address}."
        )


# ==========================================================
# 19. VERIFY OUTPUT DATA CELLS
# ==========================================================

def verify_output_cells(
    worksheet,
    result: GeneralMigrationResult,
) -> int:

    verified_cells = 0

    for record in result.records:

        for expected_cell, relationship in zip(
            record.cells,
            result.mapping_plan.columns,
            strict=True,
        ):

            row = record.destination_excel_row

            column = (
                relationship.destination_column.excel_column
            )

            actual_cell = worksheet.cell(
                row=row,
                column=column,
            )

            verify_serialized_cell(
                actual_cell,
                expected_cell,
                row,
                column,
            )

            verified_cells += 1

    if verified_cells != result.total_cells:

        raise GeneralMigrationExportError(
            "Not all migrated cells were verified."
        )

    return verified_cells


# ==========================================================
# 20. VERIFY TEMPLATE HEADERS
# ==========================================================

def verify_template_headers(
    worksheet,
    template: TemplateData,
) -> None:

    for expected_column in template.columns:

        actual_cell = worksheet.cell(
            row=template.reference.header_row,
            column=expected_column.excel_column,
        )

        actual_name = (
            ""
            if actual_cell.value is None
            else actual_cell.value
        )

        if actual_name != expected_column.name:

            raise GeneralMigrationExportError(
                "ERPNext template header changed."
            )

        if actual_cell.number_format != (
            expected_column.number_format
        ):

            raise GeneralMigrationExportError(
                "ERPNext template header format changed."
            )


# ==========================================================
# 21. VERIFY PROTECTED WORKBOOK CONTENT
# ==========================================================

def verify_protected_content(
    expected_snapshot: dict[str, object],
    actual_snapshot: dict[str, object],
) -> None:
    """
    Verify protected workbook content.

    Improved diagnostics identify affected metadata
    or cell coordinates without revealing actual
    confidential workbook values.
    """

    if expected_snapshot == actual_snapshot:

        return

    differences = []

    expected_keys = set(
        expected_snapshot
    )

    actual_keys = set(
        actual_snapshot
    )

    if expected_keys != actual_keys:

        differences.append(
            "Workbook snapshot structure changed"
        )

    for key in sorted(
        (
            expected_keys | actual_keys
        ) - {"worksheets"}
    ):

        if expected_snapshot.get(key) != (
            actual_snapshot.get(key)
        ):

            differences.append(
                f"Workbook metadata: {key}"
            )

    expected_sheets = expected_snapshot.get(
        "worksheets",
        {},
    )

    actual_sheets = actual_snapshot.get(
        "worksheets",
        {},
    )

    if set(expected_sheets) != set(actual_sheets):

        differences.append(
            "Worksheet collection changed"
        )

    common_sheets = (
        set(expected_sheets)
        & set(actual_sheets)
    )

    expected_sheet_order = (
        expected_snapshot.get(
            "sheet_names",
            tuple(expected_sheets),
        )
    )

    for sheet_name in expected_sheet_order:

        if sheet_name not in common_sheets:

            continue

        sheet_index = (
            expected_sheet_order.index(sheet_name)
            + 1
        )

        expected_sheet = expected_sheets[sheet_name]

        actual_sheet = actual_sheets[sheet_name]

        expected_metadata = expected_sheet["metadata"]

        actual_metadata = actual_sheet["metadata"]

        metadata_keys = (
            set(expected_metadata)
            | set(actual_metadata)
        )

        for key in sorted(metadata_keys):

            if (
                key not in expected_metadata
                or key not in actual_metadata
                or expected_metadata[key]
                != actual_metadata[key]
            ):

                differences.append(
                    f"Worksheet {sheet_index}: "
                    f"metadata '{key}' changed"
                )

        expected_cells = expected_sheet["cells"]

        actual_cells = actual_sheet["cells"]

        expected_coordinates = set(
            expected_cells
        )

        actual_coordinates = set(
            actual_cells
        )

        removed_coordinates = (
            expected_coordinates
            - actual_coordinates
        )

        added_coordinates = (
            actual_coordinates
            - expected_coordinates
        )

        if removed_coordinates:

            differences.append(
                f"Worksheet {sheet_index}: "
                f"{len(removed_coordinates)} "
                "protected cell(s) removed"
            )

            for row, column in sorted(
                removed_coordinates
            )[:5]:

                differences.append(
                    f"Worksheet {sheet_index}: "
                    f"removed cell at row {row}, "
                    f"column {column}"
                )

        if added_coordinates:

            differences.append(
                f"Worksheet {sheet_index}: "
                f"{len(added_coordinates)} "
                "unexpected protected cell(s) added"
            )

            for row, column in sorted(
                added_coordinates
            )[:5]:

                differences.append(
                    f"Worksheet {sheet_index}: "
                    f"added cell at row {row}, "
                    f"column {column}"
                )

        common_cells = (
            expected_coordinates
            & actual_coordinates
        )

        changed_cells = 0

        for coordinate in sorted(common_cells):

            if expected_cells[coordinate] != (
                actual_cells[coordinate]
            ):

                changed_cells += 1

                if changed_cells <= 10:

                    row, column = coordinate

                    differences.append(
                        f"Worksheet {sheet_index}: "
                        f"protected cell at row {row}, "
                        f"column {column} changed"
                    )

        if changed_cells > 10:

            differences.append(
                f"Worksheet {sheet_index}: "
                f"{changed_cells - 10} additional "
                "protected cell differences"
            )

    details = "; ".join(
        differences[:20]
    )

    if len(differences) > 20:

        details += (
            f"; {len(differences) - 20} "
            "additional diagnostic entries omitted"
        )

    if not details:

        details = (
            "Unclassified workbook snapshot difference"
        )

    raise GeneralMigrationExportError(
        "Protected template content or supported "
        "worksheet metadata changed during export. "
        f"Detected differences: {details}"
    )


# ==========================================================
# 22. VERIFY MAPPED CELL STYLES
# ==========================================================

def verify_mapped_cell_styles(
    worksheet,
    expected_styles: dict,
) -> None:

    for (row, column), expected in (
        expected_styles.items()
    ):

        actual_cell = worksheet.cell(
            row=row,
            column=column,
        )

        if mapped_style_signature(
            actual_cell
        ) != expected:

            raise GeneralMigrationExportError(
                "Mapped destination cell formatting "
                "changed unexpectedly at "
                f"row {row}, column {column}."
            )


# ==========================================================
# 23. VERIFY OUTPUT RECORD BOUNDARY
# ==========================================================

def validate_output_record_boundary(
    result: GeneralMigrationResult,
) -> None:
    """
    Reject outputs with unrepresentable trailing
    blank records.
    """

    if not result.records:

        raise GeneralMigrationExportError(
            "No migration records are available."
        )

    if all(
        cell.is_blank
        for cell in result.records[-1].cells
    ):

        raise GeneralMigrationExportError(
            "The last migrated record is completely blank. "
            "Its physical record boundary cannot be "
            "reliably preserved in a standard XLSX import. "
            "Review the source and column mappings."
        )


def verify_output_record_boundary(
    worksheet,
    result: GeneralMigrationResult,
) -> None:

    final_row = (
        result.records[-1].destination_excel_row
    )

    data_start_row = (
        result.template_reference.data_start_row
    )

    actual_last_data_row = max(
        (
            cell.row
            for cell in worksheet._cells.values()
            if (
                cell.row >= data_start_row
                and cell.value is not None
            )
        ),
        default=data_start_row - 1,
    )

    if actual_last_data_row != final_row:

        raise GeneralMigrationExportError(
            "Final serialized record boundary changed."
        )


# ==========================================================
# 24. MAIN EXPORT FUNCTION
# ==========================================================

def get_workbook_relationships(archive):
    """
    Resolve workbook relationship identities so that
    original workbook.xml is never restored against
    incompatible relationship targets.
    """

    root = ElementTree.fromstring(
        archive.read("xl/_rels/workbook.xml.rels")
    )

    relationships = {}

    for element in root:

        identifier = element.attrib.get("Id")
        target = element.attrib.get("Target", "")
        relationship_type = element.attrib.get("Type")
        mode = element.attrib.get("TargetMode", "Internal")

        if not identifier or identifier in relationships:
            raise GeneralMigrationExportError(
                "Invalid workbook relationship identity."
            )

        if mode == "External":
            normalized_target = target

        elif target.startswith("/"):
            normalized_target = posixpath.normpath(
                target.lstrip("/")
            )

        else:
            normalized_target = posixpath.normpath(
                posixpath.join("xl", target)
            )

        relationships[identifier] = (
            relationship_type,
            normalized_target,
            mode,
        )

    return relationships


def preserve_original_workbook_xml(
    original_content: bytes,
    generated_content: bytes,
) -> bytes:
    """
    Preserve original workbook-level compatibility
    and revision metadata without copying stale
    worksheet data into the generated workbook.
    """

    xml_path = "xl/workbook.xml"

    relationship_namespace = (
        "{http://schemas.openxmlformats.org/"
        "officeDocument/2006/relationships}"
    )

    with ZipFile(BytesIO(original_content)) as original:

        original_xml = original.read(xml_path)
        root = ElementTree.fromstring(original_xml)

        original_relationships = (
            get_workbook_relationships(original)
        )

        referenced_ids = {
            value
            for element in root.iter()
            for name, value in element.attrib.items()
            if name.startswith(relationship_namespace)
        }

    with ZipFile(BytesIO(generated_content)) as generated:

        generated_relationships = (
            get_workbook_relationships(generated)
        )

        for identifier in referenced_ids:

            expected = original_relationships.get(
                identifier
            )

            actual = generated_relationships.get(
                identifier
            )

            if expected is None or expected != actual:
                raise GeneralMigrationExportError(
                    "Workbook relationships changed. "
                    "Original workbook metadata cannot "
                    "be restored safely."
                )

            if (
                actual[2] != "External"
                and actual[1] not in generated.namelist()
            ):
                raise GeneralMigrationExportError(
                    "Required workbook relationship "
                    "target is missing."
                )

        with BytesIO() as stream:

            with ZipFile(stream, "w") as output:

                for member in generated.infolist():

                    content = (
                        original_xml
                        if member.filename == xml_path
                        else generated.read(member.filename)
                    )

                    output.writestr(member, content)

            result = stream.getvalue()

    if len(result) > MAX_OUTPUT_SIZE_BYTES:
        raise GeneralMigrationExportError(
            "Generated workbook exceeds output size limit."
        )

    validate_workbook_package(result)

    with ZipFile(BytesIO(result)) as verified:

        if verified.read(xml_path) != original_xml:
            raise GeneralMigrationExportError(
                "Original workbook XML preservation failed."
            )

    return result


def export_general_migration(
    source_content: bytes,
    template_content: bytes,
    mapping_content: bytes,
    source: SourceData,
    template: TemplateData,
    mapping: MappingData,
    config: GeneralMigrationConfig,
    result: GeneralMigrationResult,
    options: GeneralExportOptions | None = None,
) -> GeneralExportResult:
    """
    Generate a verified ERPNext import workbook.

    No output file is returned until all verification
    stages have completed successfully.
    """

    if options is None:

        options = GeneralExportOptions()

    if not isinstance(
        options,
        GeneralExportOptions,
    ):

        raise GeneralMigrationExportError(
            "Invalid General Migration export options."
        )

    if not (
        isinstance(source, SourceData)
        and isinstance(template, TemplateData)
        and isinstance(mapping, MappingData)
        and isinstance(config, GeneralMigrationConfig)
        and isinstance(result, GeneralMigrationResult)
    ):

        raise GeneralMigrationExportError(
            "Invalid General Migration export input."
        )

    selected_filename = (
        options.output_filename
        if options.output_filename is not None
        else build_import_filename(
            template.reference.filename
        )
    )

    output_filename = validate_output_filename(
        selected_filename
    )

    original_filenames = {
        Path(
            reference.filename
        ).name.casefold()
        for reference in (
            source.reference,
            template.reference,
            mapping.reference,
        )
    }

    if output_filename.casefold() in (
        original_filenames
    ):

        raise GeneralMigrationExportError(
            "Output filename must differ from "
            "all original input filenames."
        )

    # ------------------------------------------------------
    # A. Verify supported destination workbook features.
    # ------------------------------------------------------

    validate_template_package(
        template_content,
        template.reference.filename,
    )

    # ------------------------------------------------------
    # B. Reload original source, template and mapping.
    # ------------------------------------------------------

    (
        fresh_source,
        fresh_template,
        fresh_mapping,
    ) = reload_original_inputs(
        source_content,
        template_content,
        mapping_content,
        source,
        template,
        mapping,
        config,
    )

    # ------------------------------------------------------
    # C. Perform fresh independent integrity verification.
    # ------------------------------------------------------

    verified_result = (
        authorize_general_migration_export(
            fresh_source,
            fresh_template,
            fresh_mapping,
            config,
            result,
            warnings_acknowledged=(
                options.warnings_acknowledged
            ),
        )
    )

    validate_output_record_boundary(
        verified_result
    )

    target_sheet_name = (
        fresh_template.reference.sheet_name
    )

    coordinates = build_authorized_coordinates(
        verified_result
    )

    # ------------------------------------------------------
    # D. Open original template and snapshot protected data.
    # ------------------------------------------------------

    with open_input_workbook(
        template_content,
        fresh_template.reference.filename,
    ) as workbook:

        validate_template_features(
            workbook,
            target_sheet_name,
        )

        worksheet = workbook[
            target_sheet_name
        ]

        protected_snapshot = snapshot_workbook(
            workbook,
            target_sheet_name,
            coordinates,
        )

        expected_mapped_styles = {}

        for row, column in coordinates:

            cell = worksheet.cell(
                row=row,
                column=column,
            )

            if cell.value is not None:

                raise GeneralMigrationExportError(
                    "Authorized destination is not empty."
                )

            expected_mapped_styles[
                (row, column)
            ] = mapped_style_signature(
                cell
            )

        # ISO date serialization preserves supported
        # date and datetime values more explicitly.

        workbook.iso_dates = True

        # --------------------------------------------------
        # E. Transfer approved values.
        # --------------------------------------------------

        written_cells = populate_template(
            worksheet,
            verified_result,
        )

        # --------------------------------------------------
        # F. Verify modified workbook before saving.
        # --------------------------------------------------

        verify_protected_content(
            protected_snapshot,
            snapshot_workbook(
                workbook,
                target_sheet_name,
                coordinates,
            ),
        )

        verify_mapped_cell_styles(
            worksheet,
            expected_mapped_styles,
        )

        verify_template_headers(
            worksheet,
            fresh_template,
        )

        verify_output_cells(
            worksheet,
            verified_result,
        )

        # --------------------------------------------------
        # G. Serialize to bytes.
        # --------------------------------------------------

        output_content = save_workbook_bytes(
            workbook
        )

        output_content = preserve_original_workbook_xml(
            template_content,
            output_content,
        )

    # ------------------------------------------------------
    # H. Reopen the generated Excel workbook.
    # ------------------------------------------------------

    with open_input_workbook(
        output_content,
        output_filename,
    ) as reopened:

        validate_template_features(
            reopened,
            target_sheet_name,
        )

        if target_sheet_name not in reopened.sheetnames:

            raise GeneralMigrationExportError(
                "Destination worksheet is missing."
            )

        output_worksheet = reopened[
            target_sheet_name
        ]

        verify_protected_content(
            protected_snapshot,
            snapshot_workbook(
                reopened,
                target_sheet_name,
                coordinates,
            ),
        )

        verify_template_headers(
            output_worksheet,
            fresh_template,
        )

        verify_mapped_cell_styles(
            output_worksheet,
            expected_mapped_styles,
        )

        verified_cells = verify_output_cells(
            output_worksheet,
            verified_result,
        )

        verify_output_record_boundary(
            output_worksheet,
            verified_result,
        )

    # ------------------------------------------------------
    # I. Confirm original input bytes remain unchanged.
    # ------------------------------------------------------

    verify_original_content(
        source_content,
        source.reference,
    )

    verify_original_content(
        template_content,
        template.reference,
    )

    verify_original_content(
        mapping_content,
        mapping.reference,
    )

    # ------------------------------------------------------
    # J. Release verified output only after all checks pass.
    # ------------------------------------------------------

    return GeneralExportResult(
        import_file=GeneralExportedFile(
            filename=output_filename,
            content=output_content,
        ),
        verified_result=verified_result,
        written_cells=written_cells,
        verified_cells=verified_cells,
        verification_checks=(
            "ORIGINAL_INPUT_FINGERPRINTS",
            "ORIGINAL_INPUT_RELOAD",
            "FRESH_INTEGRITY_VALIDATION",
            "WARNING_AUTHORIZATION",
            "TEMPLATE_FEATURE_SAFETY",
            "AUTHORIZED_WRITE_COUNT",
            "PROTECTED_WORKBOOK_CONTENT",
            "TEMPLATE_HEADER_PRESERVATION",
            "MAPPED_CELL_STYLE_PRESERVATION",
            "SERIALIZED_CELL_VERIFICATION",
            "OUTPUT_RECORD_BOUNDARY",
            "ORIGINAL_INPUTS_UNCHANGED",
        ),
        integrity_verified=True,
    )
