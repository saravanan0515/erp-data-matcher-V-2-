
"""
ERP Data Migration Assistant - General Migration Audit Report.

Responsibilities:
    - Generate a separate Excel migration audit report.
    - Report migration statistics and column relationships.
    - Identify unmapped and missing source columns.
    - Report validation and integrity verification findings.
    - Record source-to-destination row alignment.
    - Protect report text against formula interpretation.
    - Preserve oversized report text using overflow chunks.
    - Reopen and verify the generated audit workbook.

This module does not:
    - Modify the ERPNext import workbook.
    - Modify original uploaded workbooks.
    - Store permanent migration history.
    - Create files automatically on disk.
    - Modify existing Target Migration components.
"""

from __future__ import annotations

import hashlib
import math

from dataclasses import dataclass
from io import BytesIO
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE

from core.general_migration.models import (
    EXCEL_MAX_ROWS,
    EXCEL_MAX_COLUMNS,
    EXCEL_MAX_TEXT_LENGTH,
    GeneralMigrationError,
    GeneralMigrationResult,
    MappingData,
    MappingStatus,
)

from core.general_migration.exporter import (
    GeneralExportResult,
    GeneralExportedFile,
    validate_output_filename,
    verify_output_cells,
    verify_output_record_boundary,
)

from core.general_migration.excel_reader import (
    open_input_workbook,
    validate_workbook_package,
)

from core.general_migration.validator import (
    REQUIRED_INTEGRITY_CHECKS,
    numeric_requires_lossless_text,
    get_excel_numeric_precision_warning,
    get_lossless_numeric_text,
)


# ==========================================================
# 1. CONSTANTS
# ==========================================================

REPORT_VERSION = "1.0.1"

MAX_REPORT_CELLS = 5_000_000

MAX_REPORT_SIZE_BYTES = 200 * 1024 * 1024

OVERFLOW_CHUNK_SIZE = 30_000

OVERFLOW_SHEET_NAME = "Report Text Overflow"

NUMERIC_REPRESENTATION_SHEET = "Numeric Representation"

HEADER_COLOR = "164B35"

HEADER_TEXT_COLOR = "FFFFFF"

REPORT_SHEET_ORDER = (
    "Summary",
    "Column Mapping",
    "Unmapped Columns",
    "Missing Source Columns",
    "Validation Issues",
    "Integrity Verification",
    "Export Verification",
    "Row Alignment",
)

REQUIRED_EXPORT_CHECKS = (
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
)


# ==========================================================
# 2. EXCEPTION
# ==========================================================

class MigrationReportError(GeneralMigrationError):
    """Raised when a migration report cannot be generated."""


# ==========================================================
# 3. REPORT DATA MODELS
# ==========================================================

@dataclass(frozen=True, slots=True)
class ReportTable:

    sheet_name: str

    headers: tuple[str, ...]

    rows: tuple[tuple, ...]

    def __post_init__(self):

        if not self.headers:

            raise MigrationReportError(
                "Report table requires headers."
            )

        if len(self.headers) > EXCEL_MAX_COLUMNS:

            raise MigrationReportError(
                "Report table exceeds Excel column limits."
            )

        if len(self.rows) + 1 > EXCEL_MAX_ROWS:

            raise MigrationReportError(
                "Report table exceeds Excel row limits."
            )

        if not all(
            isinstance(row, tuple)
            and len(row) == len(self.headers)
            for row in self.rows
        ):

            raise MigrationReportError(
                "Report row width does not match its headers."
            )

    @property
    def row_count(self) -> int:

        return len(self.rows)

    @property
    def column_count(self) -> int:

        return len(self.headers)


@dataclass(frozen=True, slots=True)
class GeneralMigrationReport:

    tables: tuple[ReportTable, ...]

    import_checksum: str

    report_version: str = REPORT_VERSION

    def get_table(
        self,
        sheet_name: str,
    ) -> ReportTable:

        for table in self.tables:

            if table.sheet_name == sheet_name:

                return table

        raise MigrationReportError(
            "Requested report worksheet does not exist."
        )

    @property
    def sheet_names(self) -> tuple[str, ...]:

        return tuple(
            table.sheet_name
            for table in self.tables
        )


@dataclass(frozen=True, slots=True)
class GeneralReportExportResult:

    report_file: GeneralExportedFile

    report: GeneralMigrationReport

    verified_cells: int

    integrity_verified: bool = False

    def summary(self) -> dict[str, object]:

        return {
            "report_version": REPORT_VERSION,

            "filename": self.report_file.filename,

            "size_bytes": self.report_file.size_bytes,

            "report_checksum": self.report_file.checksum,

            "import_checksum": self.report.import_checksum,

            "worksheet_count": len(self.report.tables),

            "verified_cells": self.verified_cells,

            "integrity_verified": self.integrity_verified,
        }


# ==========================================================
# 4. REPORT FILENAME
# ==========================================================

def build_report_filename(
    import_filename: str,
) -> str:

    stem = Path(import_filename).stem

    if stem.endswith("_migrated"):

        stem = stem[:-len("_migrated")]

    stem = stem[:175].rstrip(" .")

    if not stem:

        stem = "general_migration"

    return validate_output_filename(
        f"{stem}_migration_report.xlsx"
    )


# ==========================================================
# 5. VERIFY EXPORT CONTEXT
# ==========================================================

def validate_report_inputs(
    export_result: GeneralExportResult,
    mapping: MappingData,
) -> GeneralMigrationResult:
    """
    Validate the supplied export context.

    The import file is reopened and its migrated cells
    are checked again.

    Original input workbook revalidation belongs to
    the General Migration exporter.
    """

    if not isinstance(
        export_result,
        GeneralExportResult,
    ):

        raise MigrationReportError(
            "A valid General Migration export is required."
        )

    if not isinstance(mapping, MappingData):

        raise MigrationReportError(
            "A valid mapping workbook model is required."
        )

    if not export_result.integrity_verified:

        raise MigrationReportError(
            "Cannot report an unverified import export."
        )

    result = export_result.verified_result

    if not isinstance(
        result,
        GeneralMigrationResult,
    ):

        raise MigrationReportError(
            "Invalid verified migration result."
        )

    if not result.can_export:

        raise MigrationReportError(
            "Migration integrity approval is unavailable."
        )

    if mapping.reference != result.mapping_reference:

        raise MigrationReportError(
            "Mapping workbook reference does not match "
            "the exported migration."
        )

    checks = result.integrity_report.checks

    if tuple(
        check.code
        for check in checks
    ) != REQUIRED_INTEGRITY_CHECKS:

        raise MigrationReportError(
            "Required integrity checks are incomplete."
        )

    if not all(
        check.passed and check.critical
        for check in checks
    ):

        raise MigrationReportError(
            "Migration contains failed integrity checks."
        )

    if (
        export_result.verification_checks
        != REQUIRED_EXPORT_CHECKS
    ):

        raise MigrationReportError(
            "Required export verification stages "
            "are incomplete."
        )

    if (
        export_result.written_cells
        != result.populated_cells
    ):

        raise MigrationReportError(
            "Exported populated cell count is inconsistent."
        )

    if (
        export_result.verified_cells
        != result.total_cells
    ):

        raise MigrationReportError(
            "Exported verification cell count is inconsistent."
        )

    if not isinstance(
        export_result.import_file,
        GeneralExportedFile,
    ):

        raise MigrationReportError(
            "Invalid exported import file."
        )

    # Check that mapping row references are present
    # and identify the expected raw relationships.

    mapping_rows = {
        relationship.mapping_excel_row: relationship
        for relationship in mapping.mappings
    }

    for relationship in result.mapping_plan.columns:

        if any(
            row not in mapping_rows
            for row in relationship.mapping_excel_rows
        ):

            raise MigrationReportError(
                "A mapping row reference is missing "
                "from the supplied mapping model."
            )

    # Reopen the import file and check its data values.

    with open_input_workbook(
        export_result.import_file.content,
        export_result.import_file.filename,
    ) as workbook:

        target_sheet = result.template_reference.sheet_name

        if target_sheet not in workbook.sheetnames:

            raise MigrationReportError(
                "Exported destination worksheet is missing."
            )

        worksheet = workbook[target_sheet]

        for relationship in result.mapping_plan.columns:

            column = relationship.destination_column

            header = worksheet.cell(
                row=result.template_reference.header_row,
                column=column.excel_column,
            ).value

            actual_header = (
                "" if header is None else header
            )

            if actual_header != column.name:

                raise MigrationReportError(
                    "Exported template header mismatch."
                )

        verified_cells = verify_output_cells(
            worksheet,
            result,
        )

        if verified_cells != result.total_cells:

            raise MigrationReportError(
                "Import file verification is incomplete."
            )

        verify_output_record_boundary(
            worksheet,
            result,
        )

    return result


# ==========================================================
# 6. SUMMARY REPORT
# ==========================================================

def build_summary_table(
    export_result: GeneralExportResult,
) -> ReportTable:

    result = export_result.verified_result

    total_mapped_cells = (
        result.total_records
        * result.mapped_columns
    )

    unresolved_cells = (
        result.total_records
        * result.unmapped_columns
    )

    rows = (
        ("Report Version", REPORT_VERSION),

        ("Migration Type", "General Migration"),

        ("Source Workbook",
         result.source_reference.filename),

        ("Source Worksheet",
         result.source_reference.sheet_name),

        ("Source Header Row",
         result.source_reference.header_row),

        ("Source Data Start Row",
         result.source_reference.data_start_row),

        ("Template Workbook",
         result.template_reference.filename),

        ("Template Worksheet",
         result.template_reference.sheet_name),

        ("Template Header Row",
         result.template_reference.header_row),

        ("Template Data Start Row",
         result.template_reference.data_start_row),

        ("Mapping Workbook",
         result.mapping_reference.filename),

        ("Mapping Worksheet",
         result.mapping_reference.sheet_name),

        ("Total Source Records",
         result.total_records),

        ("Total Template Columns",
         result.total_columns),

        ("Mapped Columns",
         result.mapped_columns),

        ("Unresolved Columns",
         result.unmapped_columns),

        ("Total Output Cells",
         result.total_cells),

        ("Total Mapped Cells",
         total_mapped_cells),

        ("Populated Cells",
         result.populated_cells),

        ("Blank Mapped Cells",
         total_mapped_cells - result.populated_cells),

        ("Unresolved Template Cells",
         unresolved_cells),

        ("Total Blank Cells",
         result.blank_cells),

        ("Validation Errors",
         result.error_count),

        ("Validation Warnings",
         result.warning_count),

        ("Integrity Checks",
         result.integrity_report.total_checks),

        ("Passed Integrity Checks",
         result.integrity_report.passed_checks),

        ("Failed Integrity Checks",
         result.integrity_report.failed_checks),

        ("Written Excel Cells",
         export_result.written_cells),

        ("Verified Excel Cells",
         export_result.verified_cells),

        ("Export Verification Stages",
         len(export_result.verification_checks)),

        ("Migration Status",
         result.status.value),

        ("Import Filename",
         export_result.import_file.filename),

        ("Import File Size (Bytes)",
         export_result.import_file.size_bytes),

        ("Import SHA-256",
         export_result.import_file.checksum),

        ("Source SHA-256",
         result.source_reference.fingerprint),

        ("Template SHA-256",
         result.template_reference.fingerprint),

        ("Mapping SHA-256",
         result.mapping_reference.fingerprint),

        ("In-Memory Integrity Verified",
         result.integrity_verified),

        ("Serialized Import Verified",
         export_result.integrity_verified),

        ("ERPNext Import Acceptance",
         "Not tested by this application"),

        ("Validation Detail Policy",
         "All detected failures counted; "
         "individual integrity findings are limited "
         "by the validator's diagnostic policy."),

        ("Report Data Policy",
         "No individual migrated business values "
         "are intentionally included."),
    )

    numeric_summary = (
        get_numeric_representation_summary(result)
    )

    rows += (
        (
            "Total Numeric Cells",
            numeric_summary["total_numeric_cells"],
        ),
        (
            "Ordinary Numeric Cells",
            numeric_summary["ordinary_numeric_cells"],
        ),
        (
            "Numeric Cells Exported as Text",
            numeric_summary["numeric_as_text_cells"],
        ),
        (
            "Numeric Representation Affected Columns",
            numeric_summary["affected_destination_columns"],
        ),
        (
            "Numeric Representation Affected Records",
            numeric_summary["affected_records"],
        ),
        (
            "Numeric Representation Policy",
            "Precision-sensitive numeric values are "
            "preserved using verified text representation. "
            "No intentional numeric rounding, truncation "
            "or record removal is performed.",
        ),
        (
            "Numeric ERPNext Compatibility",
            "ERPNext numeric field conversion and field "
            "precision require import acceptance testing.",
        ),
    )

    return ReportTable(
        sheet_name="Summary",
        headers=("Parameter", "Value"),
        rows=rows,
    )


# ==========================================================
# 7. COLUMN MAPPING REPORT
# ==========================================================

def build_mapping_table(
    result: GeneralMigrationResult,
    mapping: MappingData,
) -> ReportTable:

    raw_mapping_rows = {
        item.mapping_excel_row: item
        for item in mapping.mappings
    }

    rows = []

    for relationship in result.mapping_plan.columns:

        source = relationship.source_column

        raw_sources = tuple(
            dict.fromkeys(
                raw_mapping_rows[row].source_column_name
                for row in relationship.mapping_excel_rows
            )
        )

        rows.append(
            (
                relationship.destination_column.excel_column,

                relationship.destination_column.name,

                source.excel_column
                if source is not None
                else None,

                source.name
                if source is not None
                else None,

                "\n".join(raw_sources) or None,

                relationship.status.value,

                ", ".join(
                    str(row)
                    for row in relationship.mapping_excel_rows
                ) or None,

                relationship.details or None,
            )
        )

    return ReportTable(
        sheet_name="Column Mapping",
        headers=(
            "Template Position",
            "ERPNext Column",
            "Source Position",
            "Resolved ePROMIS Column",
            "Requested ePROMIS Column",
            "Status",
            "Mapping Excel Rows",
            "Details",
        ),
        rows=tuple(rows),
    )


# ==========================================================
# 8. UNMAPPED COLUMN REPORT
# ==========================================================

def build_unmapped_table(
    result: GeneralMigrationResult,
) -> ReportTable:

    rows = []

    for relationship in result.mapping_plan.columns:

        if (
            relationship.status
            != MappingStatus.UNMAPPED
        ):

            continue

        rows.append(
            (
                relationship.destination_column.excel_column,

                relationship.destination_column.name,

                relationship.status.value,

                result.total_records,

                relationship.details or None,

                "Retained as blank",
            )
        )

    return ReportTable(
        sheet_name="Unmapped Columns",
        headers=(
            "Template Position",
            "ERPNext Column",
            "Status",
            "Affected Records",
            "Details",
            "Export Action",
        ),
        rows=tuple(rows),
    )


# ==========================================================
# 9. MISSING SOURCE COLUMN REPORT
# ==========================================================

def build_missing_source_table(
    result: GeneralMigrationResult,
    mapping: MappingData,
) -> ReportTable:

    mapping_rows = {
        item.mapping_excel_row: item
        for item in mapping.mappings
    }

    rows = []

    for relationship in result.mapping_plan.columns:

        if (
            relationship.status
            != MappingStatus.MISSING_SOURCE
        ):

            continue

        requested_sources = tuple(
            dict.fromkeys(
                mapping_rows[row].source_column_name
                for row in relationship.mapping_excel_rows
            )
        )

        rows.append(
            (
                relationship.destination_column.excel_column,

                relationship.destination_column.name,

                "\n".join(requested_sources) or None,

                ", ".join(
                    str(row)
                    for row in relationship.mapping_excel_rows
                ) or None,

                result.total_records,

                "Retained as blank",

                "Verify the source column reference.",
            )
        )

    return ReportTable(
        sheet_name="Missing Source Columns",
        headers=(
            "Template Position",
            "ERPNext Column",
            "Missing ePROMIS Column",
            "Mapping Excel Rows",
            "Affected Records",
            "Export Action",
            "Recommendation",
        ),
        rows=tuple(rows),
    )


# ==========================================================
# 10. VALIDATION FINDINGS REPORT
# ==========================================================

def build_validation_table(
    result: GeneralMigrationResult,
) -> ReportTable:

    rows = []

    finding_groups = (
        (
            "Column Mapping",
            result.mapping_plan.findings,
        ),
        (
            "Migration Processing",
            result.findings,
        ),
        (
            "Integrity Verification",
            result.integrity_report.findings,
        ),
    )

    for stage, findings in finding_groups:

        for finding in findings:

            rows.append(
                (
                    stage,

                    finding.severity.value,

                    finding.code,

                    finding.message,

                    finding.source_excel_row,

                    finding.source_excel_column,

                    finding.destination_excel_row,

                    finding.destination_excel_column,

                    finding.recommendation or None,
                )
            )

    return ReportTable(
        sheet_name="Validation Issues",
        headers=(
            "Stage",
            "Severity",
            "Code",
            "Message",
            "Source Excel Row",
            "Source Excel Column",
            "Destination Excel Row",
            "Destination Excel Column",
            "Recommendation",
        ),
        rows=tuple(rows),
    )


# ==========================================================
# 11. INTEGRITY VERIFICATION REPORT
# ==========================================================

def build_integrity_table(
    result: GeneralMigrationResult,
) -> ReportTable:

    rows = tuple(
        (
            index,

            check.code,

            check.description,

            check.critical,

            "Passed" if check.passed else "Failed",

            check.details or None,
        )
        for index, check in enumerate(
            result.integrity_report.checks,
            start=1,
        )
    )

    return ReportTable(
        sheet_name="Integrity Verification",
        headers=(
            "No.",
            "Check Code",
            "Description",
            "Critical",
            "Status",
            "Details",
        ),
        rows=rows,
    )


# ==========================================================
# 12. EXPORT VERIFICATION REPORT
# ==========================================================

def build_export_verification_table(
    export_result: GeneralExportResult,
) -> ReportTable:

    rows = tuple(
        (
            index,

            code,

            "Passed",

            "Recorded by verified import exporter",
        )
        for index, code in enumerate(
            export_result.verification_checks,
            start=1,
        )
    )

    return ReportTable(
        sheet_name="Export Verification",
        headers=(
            "No.",
            "Check Code",
            "Status",
            "Verification Source",
        ),
        rows=rows,
    )


# ==========================================================
# 13. ROW ALIGNMENT REPORT
# ==========================================================

def build_row_alignment_table(
    result: GeneralMigrationResult,
) -> ReportTable:
    """
    Record physical source and destination row positions.

    Actual migrated business values are not included.
    """

    rows = []

    for index, record in enumerate(
        result.records,
        start=1,
    ):

        populated = sum(
            not cell.is_blank
            for cell in record.cells
        )

        blank = (
            len(record.cells) - populated
        )

        rows.append(
            (
                index,

                record.source_excel_row,

                record.destination_excel_row,

                populated,

                blank,

                (
                    "Blank output row"
                    if populated == 0
                    else "Populated output row"
                ),

                "Verified",
            )
        )

    return ReportTable(
        sheet_name="Row Alignment",
        headers=(
            "Record No.",
            "Source Excel Row",
            "Destination Excel Row",
            "Populated Cells",
            "Blank Cells",
            "Record Type",
            "Integrity Status",
        ),
        rows=tuple(rows),
    )


# ==========================================================
# 14. BUILD ALL REPORT TABLES
# ==========================================================

def get_numeric_type_name(value) -> str:
    """Return the original numeric model type."""

    names = {
        "int": "Integer",
        "float": "Float",
        "Decimal": "Decimal",
    }

    return names.get(
        type(value).__name__,
        type(value).__name__,
    )


def get_numeric_representation_summary(
    result: GeneralMigrationResult,
) -> dict[str, int]:
    """
    Count all populated numerical values.

    Booleans and original text identifiers are not
    counted as ordinary numeric cells.
    """

    numeric_cells = 0
    numeric_as_text = 0
    affected_columns = set()
    affected_records = 0

    for record in result.records:

        record_affected = False

        for cell, relationship in zip(
            record.cells,
            result.mapping_plan.columns,
            strict=True,
        ):

            if (
                not relationship.is_mapped
                or cell.is_blank
            ):
                continue

            value = cell.value

            if type(value).__name__ not in (
                "int",
                "float",
                "Decimal",
            ):
                continue

            numeric_cells += 1

            if numeric_requires_lossless_text(value):

                numeric_as_text += 1

                record_affected = True

                affected_columns.add(
                    relationship.destination_column.excel_column
                )

        if record_affected:
            affected_records += 1

    return {
        "total_numeric_cells":
            numeric_cells,

        "ordinary_numeric_cells":
            numeric_cells - numeric_as_text,

        "numeric_as_text_cells":
            numeric_as_text,

        "affected_destination_columns":
            len(affected_columns),

        "affected_records":
            affected_records,
    }


def build_numeric_representation_table(
    export_result: GeneralExportResult,
) -> ReportTable:
    """
    Record every mapped numeric value exported as text.

    The actual import workbook is reopened so that
    report entries describe verified serialized cells,
    not merely predicted conversions.

    Confidential numeric values are not included.
    """

    result = export_result.verified_result

    rows = []

    # Resolve precision-sensitive cells using the
    # same policy used by the working exporter.

    with open_input_workbook(
        export_result.import_file.content,
        export_result.import_file.filename,
    ) as workbook:

        worksheet = workbook[
            result.template_reference.sheet_name
        ]

        for record in result.records:

            for cell, relationship in zip(
                record.cells,
                result.mapping_plan.columns,
                strict=True,
            ):

                if (
                    not relationship.is_mapped
                    or cell.is_blank
                ):
                    continue

                value = cell.value

                if not numeric_requires_lossless_text(
                    value
                ):
                    continue

                source_column = (
                    relationship.source_column
                )

                destination_column = (
                    relationship.destination_column
                )

                if source_column is None:

                    raise MigrationReportError(
                        "Numeric representation source "
                        "column is unavailable."
                    )

                output_cell = worksheet.cell(
                    row=record.destination_excel_row,
                    column=destination_column.excel_column,
                )

                expected_text = (
                    get_lossless_numeric_text(value)
                )

                # Independently confirm that the
                # actual serialized Excel cell contains
                # the complete expected representation.

                if (
                    type(output_cell.value) is not str
                    or output_cell.data_type != "s"
                    or output_cell.number_format != "@"
                    or output_cell.value != expected_text
                ):

                    raise MigrationReportError(
                        "Numeric representation verification "
                        "failed at destination row "
                        f"{record.destination_excel_row}, "
                        "column "
                        f"{destination_column.excel_column}."
                    )

                reason = (
                    get_excel_numeric_precision_warning(
                        value
                    )
                )

                rows.append(
                    (
                        record.source_excel_row,

                        source_column.excel_column,

                        source_column.name,

                        record.destination_excel_row,

                        destination_column.excel_column,

                        destination_column.name,

                        get_numeric_type_name(value),

                        "Text",

                        reason or (
                            "Lossless numeric representation"
                        ),

                        "Verified",
                    )
                )

    return ReportTable(
        sheet_name=NUMERIC_REPRESENTATION_SHEET,

        headers=(
            "Source Excel Row",
            "Source Excel Column",
            "Source Column Name",
            "Destination Excel Row",
            "Destination Excel Column",
            "ERPNext Column Name",
            "Original Data Type",
            "Exported Data Type",
            "Reason",
            "Verification Status",
        ),

        rows=tuple(rows),
    )


def validate_numeric_representation_report(
    report: GeneralMigrationReport,
    export_result: GeneralExportResult,
) -> None:
    """
    Verify that all required numeric conversion
    entries are present and correctly positioned.
    """

    result = export_result.verified_result

    summary = get_numeric_representation_summary(
        result
    )

    expected_count = summary[
        "numeric_as_text_cells"
    ]

    has_sheet = (
        NUMERIC_REPRESENTATION_SHEET
        in report.sheet_names
    )

    if expected_count == 0:

        if has_sheet:
            raise MigrationReportError(
                "Unexpected numeric representation sheet."
            )

    else:

        if not has_sheet:
            raise MigrationReportError(
                "Numeric representation worksheet missing."
            )

        table = report.get_table(
            NUMERIC_REPRESENTATION_SHEET
        )

        if table.row_count != expected_count:
            raise MigrationReportError(
                "Numeric representation count mismatch."
            )

        # Independently reconstruct all expected
        # report entries in their original record order.

        expected_rows = []

        for record in result.records:

            for cell, relationship in zip(
                record.cells,
                result.mapping_plan.columns,
                strict=True,
            ):

                if (
                    not relationship.is_mapped
                    or cell.is_blank
                    or not numeric_requires_lossless_text(
                        cell.value
                    )
                ):
                    continue

                src = relationship.source_column
                dst = relationship.destination_column

                expected_rows.append(
                    (
                        record.source_excel_row,
                        src.excel_column,
                        src.name,
                        record.destination_excel_row,
                        dst.excel_column,
                        dst.name,
                        get_numeric_type_name(cell.value),
                        "Text",
                        (
                            get_excel_numeric_precision_warning(
                                cell.value
                            )
                            or "Lossless numeric representation"
                        ),
                        "Verified",
                    )
                )

        if table.rows != tuple(expected_rows):

            raise MigrationReportError(
                "Numeric representation report entries "
                "do not match the migrated records."
            )

    summary_rows = dict(
        report.get_table("Summary").rows
    )

    expected_summary = {
        "Total Numeric Cells":
            summary["total_numeric_cells"],

        "Ordinary Numeric Cells":
            summary["ordinary_numeric_cells"],

        "Numeric Cells Exported as Text":
            summary["numeric_as_text_cells"],

        "Numeric Representation Affected Columns":
            summary["affected_destination_columns"],

        "Numeric Representation Affected Records":
            summary["affected_records"],
    }

    for label, expected in expected_summary.items():

        actual = summary_rows.get(label)

        if (
            type(actual) is not int
            or actual != expected
        ):

            raise MigrationReportError(
                "Numeric representation summary mismatch."
            )


def generate_general_migration_report(
    export_result: GeneralExportResult,
    mapping: MappingData,
) -> GeneralMigrationReport:

    result = validate_report_inputs(
        export_result,
        mapping,
    )

    tables = (
        build_summary_table(export_result),

        build_mapping_table(result, mapping),

        build_unmapped_table(result),

        build_missing_source_table(result, mapping),

        build_validation_table(result),

        build_integrity_table(result),

        build_export_verification_table(export_result),

        build_row_alignment_table(result),
    )

    numeric_summary = (
        get_numeric_representation_summary(result)
    )

    expected_sheet_order = REPORT_SHEET_ORDER

    if numeric_summary["numeric_as_text_cells"] > 0:

        numeric_table = (
            build_numeric_representation_table(
                export_result
            )
        )

        tables += (numeric_table,)

        expected_sheet_order += (
            NUMERIC_REPRESENTATION_SHEET,
        )

    actual_sheet_order = tuple(
        table.sheet_name
        for table in tables
    )

    if actual_sheet_order != expected_sheet_order:

        raise MigrationReportError(
            "Migration report worksheet order is invalid."
        )

    report = GeneralMigrationReport(
        tables=tables,
        import_checksum=export_result.import_file.checksum,
    )

    validate_report_consistency(
        report,
        export_result,
    )

    validate_numeric_representation_report(
        report,
        export_result,
    )

    return report


# ==========================================================
# 15. REPORT CONSISTENCY VALIDATION
# ==========================================================

def validate_report_consistency(
    report: GeneralMigrationReport,
    export_result: GeneralExportResult,
) -> None:

    result = export_result.verified_result

    if (
        report.import_checksum
        != export_result.import_file.checksum
    ):

        raise MigrationReportError(
            "Report is associated with another import file."
        )

    mapping_table = report.get_table(
        "Column Mapping"
    )

    if mapping_table.row_count != result.total_columns:

        raise MigrationReportError(
            "Column mapping report count mismatch."
        )

    unmapped = report.get_table(
        "Unmapped Columns"
    ).row_count

    missing = report.get_table(
        "Missing Source Columns"
    ).row_count

    if unmapped + missing != result.unmapped_columns:

        raise MigrationReportError(
            "Unresolved column report count mismatch."
        )

    alignment = report.get_table(
        "Row Alignment"
    )

    if alignment.row_count != result.total_records:

        raise MigrationReportError(
            "Row alignment report count mismatch."
        )

    if sum(
        row[3]
        for row in alignment.rows
    ) != result.populated_cells:

        raise MigrationReportError(
            "Reported populated cell count mismatch."
        )

    if sum(
        row[4]
        for row in alignment.rows
    ) != result.blank_cells:

        raise MigrationReportError(
            "Reported blank cell count mismatch."
        )

    for row, record in zip(
        alignment.rows,
        result.records,
        strict=True,
    ):

        if (
            row[1] != record.source_excel_row
            or row[2] != record.destination_excel_row
        ):

            raise MigrationReportError(
                "Reported row alignment is incorrect."
            )

    if report.get_table(
        "Integrity Verification"
    ).row_count != len(REQUIRED_INTEGRITY_CHECKS):

        raise MigrationReportError(
            "Integrity report check count mismatch."
        )

    if report.get_table(
        "Export Verification"
    ).row_count != len(REQUIRED_EXPORT_CHECKS):

        raise MigrationReportError(
            "Export verification report count mismatch."
        )

    if report.get_table(
        "Validation Issues"
    ).row_count != len(result.all_findings):

        raise MigrationReportError(
            "Validation findings report count mismatch."
        )


# ==========================================================
# 16. TEXT SAFETY
# ==========================================================

def get_utf16_length(
    value: str,
) -> int:

    try:

        return len(
            value.encode("utf-16-le")
        ) // 2

    except UnicodeEncodeError as exc:

        raise MigrationReportError(
            "Report contains invalid Unicode text."
        ) from exc


def validate_report_text(
    value: str,
) -> None:

    if ILLEGAL_CHARACTERS_RE.search(value):

        raise MigrationReportError(
            "Report contains unsupported control characters."
        )

    if "\ufffe" in value or "\uffff" in value:

        raise MigrationReportError(
            "Report contains unsupported XML characters."
        )

    get_utf16_length(value)


def split_report_text(
    value: str,
    chunk_size: int = OVERFLOW_CHUNK_SIZE,
) -> tuple[str, ...]:
    """
    Split text by UTF-16 code-unit count.

    Unicode characters are never split in the middle.
    """

    if (
        type(chunk_size) is not int
        or not 2 <= chunk_size <= EXCEL_MAX_TEXT_LENGTH
    ):

        raise MigrationReportError(
            "Invalid report overflow chunk size."
        )

    validate_report_text(value)

    chunks = []

    current = []

    current_length = 0

    for character in value:

        units = (
            2 if ord(character) > 0xFFFF else 1
        )

        if current_length + units > chunk_size:

            chunks.append(
                "".join(current)
            )

            current = []

            current_length = 0

        current.append(character)

        current_length += units

    if current:

        chunks.append(
            "".join(current)
        )

    return tuple(chunks)


# ==========================================================
# 17. PREPARE REPORT OVERFLOW TABLE
# ==========================================================

def prepare_report_export_tables(
    report: GeneralMigrationReport,
) -> tuple[ReportTable, ...]:
    """
    Preserve long report text without truncation.

    Each overflow entry records its original worksheet
    and physical cell coordinates.
    """

    prepared_tables = []

    overflow_rows = []

    overflow_id = 0

    for table in report.tables:

        prepared_rows = []

        for excel_row, row in enumerate(
            table.rows,
            start=2,
        ):

            prepared_row = []

            for excel_column, value in enumerate(
                row,
                start=1,
            ):

                if not isinstance(value, str):

                    prepared_row.append(value)

                    continue

                validate_report_text(value)

                # Empty report text represents no
                # available reporting information.

                if value == "":

                    prepared_row.append(None)

                    continue

                if (
                    get_utf16_length(value)
                    <= EXCEL_MAX_TEXT_LENGTH
                ):

                    prepared_row.append(value)

                    continue

                overflow_id += 1

                chunks = split_report_text(value)

                reference = (
                    f"[Report Text Overflow: {overflow_id}]"
                )

                prepared_row.append(reference)

                text_checksum = hashlib.sha256(
                    value.encode("utf-8")
                ).hexdigest()

                for part_number, chunk in enumerate(
                    chunks,
                    start=1,
                ):

                    overflow_rows.append(
                        (
                            overflow_id,

                            table.sheet_name,

                            excel_row,

                            excel_column,

                            part_number,

                            len(chunks),

                            text_checksum,

                            chunk,
                        )
                    )

            prepared_rows.append(
                tuple(prepared_row)
            )

        prepared_tables.append(
            ReportTable(
                sheet_name=table.sheet_name,
                headers=table.headers,
                rows=tuple(prepared_rows),
            )
        )

    if overflow_rows:

        prepared_tables.append(
            ReportTable(
                sheet_name=OVERFLOW_SHEET_NAME,

                headers=(
                    "Overflow ID",
                    "Original Worksheet",
                    "Original Excel Row",
                    "Original Excel Column",
                    "Part No.",
                    "Total Parts",
                    "Original Text SHA-256",
                    "Text Chunk",
                ),

                rows=tuple(overflow_rows),
            )
        )

    tables = tuple(prepared_tables)

    validate_report_table_limits(tables)

    return tables


# ==========================================================
# 18. REPORT SIZE PROTECTION
# ==========================================================

def validate_report_table_limits(
    tables: tuple[ReportTable, ...],
) -> None:

    total_cells = 0

    sheet_names = set()

    for table in tables:

        if table.sheet_name in sheet_names:

            raise MigrationReportError(
                "Duplicate report worksheet name."
            )

        sheet_names.add(
            table.sheet_name
        )

        total_cells += (
            (table.row_count + 1)
            * table.column_count
        )

        if total_cells > MAX_REPORT_CELLS:

            raise MigrationReportError(
                "Audit report exceeds the configured "
                "5-million-cell safety limit."
            )


# ==========================================================
# 19. SAFE REPORT CELL WRITING
# ==========================================================

def write_report_cell(
    cell,
    value,
) -> None:

    if value is None:

        return

    if isinstance(value, str):

        validate_report_text(value)

        if (
            get_utf16_length(value)
            > EXCEL_MAX_TEXT_LENGTH
        ):

            raise MigrationReportError(
                "Report text was not safely "
                "prepared for Excel export."
            )

        if value == "":

            return

        cell.value = value

        # Prevent formula and Excel error interpretation.

        cell.data_type = "s"

        cell.number_format = "@"

        return

    if type(value) is bool:

        cell.value = value

        return

    if type(value) is int:

        if abs(value) > 999_999_999_999_999:

            raise MigrationReportError(
                "Report integer exceeds the safe "
                "Excel precision limit."
            )

        cell.value = value

        return

    if type(value) is float:

        if not math.isfinite(value):

            raise MigrationReportError(
                "Report contains an invalid numeric value."
            )

        cell.value = value

        return

    raise MigrationReportError(
        "Unsupported report cell value type."
    )


# ==========================================================
# 20. REPORT WORKSHEET FORMATTING
# ==========================================================

def format_report_worksheet(
    worksheet,
    table: ReportTable,
) -> None:

    worksheet.freeze_panes = "A2"

    worksheet.sheet_view.showGridLines = False

    worksheet.sheet_properties.tabColor = HEADER_COLOR

    header_fill = PatternFill(
        fill_type="solid",
        fgColor=HEADER_COLOR,
    )

    header_font = Font(
        name="Calibri",
        bold=True,
        color=HEADER_TEXT_COLOR,
    )

    header_alignment = Alignment(
        vertical="center",
        wrap_text=True,
    )

    for cell in worksheet[1]:

        cell.fill = header_fill

        cell.font = header_font

        cell.alignment = header_alignment

    worksheet.row_dimensions[1].height = 30

    worksheet.auto_filter.ref = (
        f"A1:{get_column_letter(table.column_count)}"
        f"{table.row_count + 1}"
    )

    long_text_headers = {
        "Details",
        "Description",
        "Message",
        "Recommendation",
        "Value",
        "Text Chunk",
        "Original Text SHA-256",
        "Mapping Excel Rows",
        "Reason",
        "Source Column Name",
        "ERPNext Column Name",
    }

    for index, header in enumerate(
        table.headers,
        start=1,
    ):

        letter = get_column_letter(index)

        if header in long_text_headers:

            width = 58

        elif header == "Parameter":

            width = 38

        else:

            width = min(
                38,
                max(16, len(header) + 4),
            )

        worksheet.column_dimensions[
            letter
        ].width = width


# ==========================================================
# 21. WRITE REPORT TABLE
# ==========================================================

def write_report_table(
    workbook: Workbook,
    table: ReportTable,
) -> None:

    worksheet = workbook.create_sheet(
        title=table.sheet_name
    )

    for column, header in enumerate(
        table.headers,
        start=1,
    ):

        write_report_cell(
            worksheet.cell(
                row=1,
                column=column,
            ),
            header,
        )

    for row_index, row in enumerate(
        table.rows,
        start=2,
    ):

        for column_index, value in enumerate(
            row,
            start=1,
        ):

            if value is None:

                continue

            write_report_cell(
                worksheet.cell(
                    row=row_index,
                    column=column_index,
                ),
                value,
            )

    format_report_worksheet(
        worksheet,
        table,
    )


# ==========================================================
# 22. SERIALIZE REPORT WORKBOOK
# ==========================================================

def save_report_workbook(
    tables: tuple[ReportTable, ...],
) -> bytes:

    validate_report_table_limits(tables)

    workbook = Workbook()

    try:

        workbook.remove(
            workbook.active
        )

        for table in tables:

            write_report_table(
                workbook,
                table,
            )

        with BytesIO() as stream:

            workbook.save(stream)

            content = stream.getvalue()

    except GeneralMigrationError:

        raise

    except Exception as exc:

        raise MigrationReportError(
            "Unable to generate the Excel audit report."
        ) from exc

    finally:

        workbook.close()

    if not content:

        raise MigrationReportError(
            "Generated audit report is empty."
        )

    if len(content) > MAX_REPORT_SIZE_BYTES:

        raise MigrationReportError(
            "Audit report exceeds the configured "
            "output file size limit."
        )

    validate_workbook_package(content)

    return content


# ==========================================================
# 23. STRICT REPORT CELL VERIFICATION
# ==========================================================

def report_values_equal(
    expected,
    actual,
) -> bool:

    if expected is None:

        return actual is None

    if type(expected) is not type(actual):

        return False

    return expected == actual


def verify_report_cell(
    cell,
    expected,
    sheet_name: str,
    row: int,
    column: int,
) -> None:

    if not report_values_equal(
        expected,
        cell.value,
    ):

        raise MigrationReportError(
            "Audit report cell value mismatch at "
            f"'{sheet_name}', row {row}, "
            f"column {column}."
        )

    if cell.data_type in ("f", "e"):

        raise MigrationReportError(
            "Unexpected formula or error in audit report."
        )

    if (
        isinstance(expected, str)
        and cell.data_type != "s"
    ):

        raise MigrationReportError(
            "Audit report text data type changed."
        )


# ==========================================================
# 24. VERIFY OVERFLOW RECONSTRUCTION
# ==========================================================

def verify_overflow_reconstruction(
    original_report: GeneralMigrationReport,
    exported_tables: tuple[ReportTable, ...],
) -> None:

    original_tables = {
        table.sheet_name: table
        for table in original_report.tables
    }

    prepared_tables = {
        table.sheet_name: table
        for table in exported_tables
    }

    expected_coordinates = {}

    for table in original_report.tables:

        for row_number, row in enumerate(
            table.rows,
            start=2,
        ):

            for column_number, value in enumerate(
                row,
                start=1,
            ):

                if (
                    isinstance(value, str)
                    and get_utf16_length(value)
                    > EXCEL_MAX_TEXT_LENGTH
                ):

                    expected_coordinates[
                        (
                            table.sheet_name,
                            row_number,
                            column_number,
                        )
                    ] = value

    overflow_table = prepared_tables.get(
        OVERFLOW_SHEET_NAME
    )

    if not expected_coordinates:

        if overflow_table is not None:

            raise MigrationReportError(
                "Unexpected report overflow worksheet."
            )

        return

    if overflow_table is None:

        raise MigrationReportError(
            "Required report overflow worksheet is missing."
        )

    groups = {}

    for row in overflow_table.rows:

        groups.setdefault(
            row[0],
            [],
        ).append(row)

    reconstructed_coordinates = set()

    for overflow_id, rows in groups.items():

        rows = sorted(
            rows,
            key=lambda item: item[4],
        )

        first = rows[0]

        sheet_name = first[1]

        row_number = first[2]

        column_number = first[3]

        total_parts = first[5]

        text_checksum = first[6]

        coordinate = (
            sheet_name,
            row_number,
            column_number,
        )

        if coordinate in reconstructed_coordinates:

            raise MigrationReportError(
                "Duplicate overflow cell reference."
            )

        if coordinate not in expected_coordinates:

            raise MigrationReportError(
                "Unexpected overflow cell reference."
            )

        if len(rows) != total_parts:

            raise MigrationReportError(
                "Report overflow chunk count mismatch."
            )

        for index, chunk_row in enumerate(
            rows,
            start=1,
        ):

            if (
                chunk_row[1] != sheet_name
                or chunk_row[2] != row_number
                or chunk_row[3] != column_number
                or chunk_row[4] != index
                or chunk_row[5] != total_parts
                or chunk_row[6] != text_checksum
            ):

                raise MigrationReportError(
                    "Report overflow chunk sequence changed."
                )

        reconstructed = "".join(
            row[7]
            for row in rows
        )

        expected = original_tables[
            sheet_name
        ].rows[
            row_number - 2
        ][
            column_number - 1
        ]

        if reconstructed != expected:

            raise MigrationReportError(
                "Original report text could not be "
                "reconstructed exactly."
            )

        actual_checksum = hashlib.sha256(
            reconstructed.encode("utf-8")
        ).hexdigest()

        if actual_checksum != text_checksum:

            raise MigrationReportError(
                "Report overflow text checksum mismatch."
            )

        pointer = prepared_tables[
            sheet_name
        ].rows[
            row_number - 2
        ][
            column_number - 1
        ]

        if pointer != (
            f"[Report Text Overflow: {overflow_id}]"
        ):

            raise MigrationReportError(
                "Report overflow reference mismatch."
            )

        reconstructed_coordinates.add(
            coordinate
        )

    if reconstructed_coordinates != set(
        expected_coordinates
    ):

        raise MigrationReportError(
            "Not all original overflow text was reconstructed."
        )


# ==========================================================
# 25. VERIFY SERIALIZED REPORT WORKBOOK
# ==========================================================

def verify_exported_report(
    content: bytes,
    tables: tuple[ReportTable, ...],
    original_report: GeneralMigrationReport,
) -> int:
    """
    Reopen and verify every generated report cell.

    No report file is released if verification fails.
    """

    validate_report_table_limits(tables)

    if not isinstance(content, bytes) or not content:

        raise MigrationReportError(
            "Invalid serialized report content."
        )

    if len(content) > MAX_REPORT_SIZE_BYTES:

        raise MigrationReportError(
            "Serialized report exceeds the size limit."
        )

    validate_workbook_package(content)

    verified_cells = 0

    with BytesIO(content) as stream:

        workbook = load_workbook(
            stream,
            read_only=False,
            data_only=False,
            keep_links=False,
        )

        try:

            expected_sheet_names = [
                table.sheet_name
                for table in tables
            ]

            if (
                workbook.sheetnames
                != expected_sheet_names
            ):

                raise MigrationReportError(
                    "Audit worksheet names or order changed."
                )

            for table in tables:

                worksheet = workbook[
                    table.sheet_name
                ]

                expected_rows = (
                    table.row_count + 1
                )

                if (
                    worksheet.max_row > expected_rows
                    or worksheet.max_column
                    != table.column_count
                ):

                    raise MigrationReportError(
                        "Audit worksheet dimensions changed."
                    )

                # Verify header cells.

                for column, header in enumerate(
                    table.headers,
                    start=1,
                ):

                    verify_report_cell(
                        worksheet.cell(
                            row=1,
                            column=column,
                        ),
                        header,
                        table.sheet_name,
                        1,
                        column,
                    )

                    verified_cells += 1

                # Verify every expected data cell.

                for row_index, row in enumerate(
                    table.rows,
                    start=2,
                ):

                    for column_index, expected in enumerate(
                        row,
                        start=1,
                    ):

                        verify_report_cell(
                            worksheet.cell(
                                row=row_index,
                                column=column_index,
                            ),
                            expected,
                            table.sheet_name,
                            row_index,
                            column_index,
                        )

                        verified_cells += 1

                if worksheet.freeze_panes != "A2":

                    raise MigrationReportError(
                        "Audit report freeze panes changed."
                    )

                expected_filter = (
                    f"A1:"
                    f"{get_column_letter(table.column_count)}"
                    f"{expected_rows}"
                )

                if (
                    worksheet.auto_filter.ref
                    != expected_filter
                ):

                    raise MigrationReportError(
                        "Audit report filter range changed."
                    )

        finally:

            workbook.close()

    expected_cells = sum(
        (table.row_count + 1)
        * table.column_count
        for table in tables
    )

    if verified_cells != expected_cells:

        raise MigrationReportError(
            "Not all audit report cells were verified."
        )

    # The serialized cells have already been checked
    # against the prepared tables. Now verify that those
    # tables reconstruct all original oversized text.

    verify_overflow_reconstruction(
        original_report,
        tables,
    )

    return verified_cells


# ==========================================================
# 26. MAIN AUDIT REPORT EXPORT FUNCTION
# ==========================================================

def export_general_migration_report(
    export_result: GeneralExportResult,
    mapping: MappingData,
    filename: str | None = None,
) -> GeneralReportExportResult:
    """
    Generate and verify the separate migration report.

    All processing is in memory.
    """

    report = generate_general_migration_report(
        export_result,
        mapping,
    )

    if filename is None:

        filename = build_report_filename(
            export_result.import_file.filename
        )

    filename = validate_output_filename(
        filename
    )

    result = export_result.verified_result

    protected_filenames = {
        Path(
            reference.filename
        ).name.casefold()

        for reference in (
            result.source_reference,
            result.template_reference,
            result.mapping_reference,
        )
    }

    protected_filenames.add(
        export_result.import_file.filename.casefold()
    )

    if filename.casefold() in protected_filenames:

        raise MigrationReportError(
            "Report filename conflicts with an "
            "original workbook or the generated import file."
        )

    tables = prepare_report_export_tables(
        report
    )

    content = save_report_workbook(
        tables
    )

    verified_cells = verify_exported_report(
        content,
        tables,
        report,
    )

    if (
        export_result.import_file.checksum
        != report.import_checksum
    ):

        raise MigrationReportError(
            "Import file changed during report generation."
        )

    # Return the physical report table collection,
    # including the overflow sheet when applicable.

    exported_report = GeneralMigrationReport(
        tables=tables,
        import_checksum=report.import_checksum,
    )

    return GeneralReportExportResult(
        report_file=GeneralExportedFile(
            filename=filename,
            content=content,
        ),

        report=exported_report,

        verified_cells=verified_cells,

        integrity_verified=True,
    )


# ==========================================================
# 27. REPORT PREVIEW
# ==========================================================

def get_report_preview(
    report: GeneralMigrationReport,
    sheet_name: str,
    limit: int = 20,
) -> tuple[tuple, ...]:

    if not isinstance(
        report,
        GeneralMigrationReport,
    ):

        raise MigrationReportError(
            "Invalid migration report."
        )

    if (
        type(limit) is not int
        or not 1 <= limit <= 1000
    ):

        raise MigrationReportError(
            "Report preview limit must be "
            "between 1 and 1000."
        )

    table = report.get_table(
        sheet_name
    )

    return table.rows[:limit]
