
"""
ERP Data Migration Assistant - General Migration Data Models.

Responsibilities:
    - Define independent General Migration data structures.
    - Preserve source row order and physical row references.
    - Preserve ERPNext template column order.
    - Represent explicit column mapping relationships.
    - Retain blank cell positions.
    - Represent migration and integrity verification results.

This module does not:
    - Read or write Excel files.
    - Execute migration operations.
    - Store data permanently.
    - Depend on the existing Target Migration engine.
    - Import Streamlit.

All migration data is intended for temporary in-memory use.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from datetime import date, datetime, time, timedelta
from decimal import Decimal
from enum import Enum
from typing import TypeAlias


# ==========================================================
# 1. CONSTANTS
# ==========================================================

MODEL_VERSION = "1.0.0"

EXCEL_MAX_ROWS = 1_048_576
EXCEL_MAX_COLUMNS = 16_384
EXCEL_MAX_TEXT_LENGTH = 32_767

DEFAULT_HEADER_ROW = 1


# ==========================================================
# 2. EXCEPTIONS
# ==========================================================

class GeneralMigrationError(ValueError):
    """Base exception for General Migration."""


class ModelValidationError(GeneralMigrationError):
    """Raised when a migration model is invalid."""


# ==========================================================
# 3. SUPPORTED CELL VALUE TYPES
# ==========================================================

CellValue: TypeAlias = (
    str
    | int
    | float
    | bool
    | Decimal
    | date
    | datetime
    | time
    | timedelta
    | None
)


# ==========================================================
# 4. ENUMERATIONS
# ==========================================================

class WorkbookRole(str, Enum):

    SOURCE = "Source"
    TEMPLATE = "Template"
    MAPPING = "Mapping"


class MappingStatus(str, Enum):

    MAPPED = "Mapped"

    UNMAPPED = "Unmapped"

    MISSING_SOURCE = "Missing Source Column"

    MISSING_DESTINATION = "Missing Template Column"

    AMBIGUOUS_SOURCE = "Ambiguous Source Column"

    AMBIGUOUS_DESTINATION = "Ambiguous Template Column"

    CONFLICTING = "Conflicting Mapping"

    INVALID = "Invalid Mapping"


class ValidationSeverity(str, Enum):

    ERROR = "ERROR"
    WARNING = "WARNING"
    INFO = "INFO"


class MigrationStatus(str, Enum):

    NOT_STARTED = "Not Started"
    COMPLETED = "Completed"
    REVIEW_REQUIRED = "Review Required"
    BLOCKED = "Blocked"
    FAILED = "Failed"


class CellKind(str, Enum):

    VALUE = "Value"
    BLANK = "Blank"
    FORMULA = "Formula"
    ERROR = "Excel Error"


# ==========================================================
# 5. BASIC MODEL VALIDATION
# ==========================================================

def validate_excel_row(value: int) -> None:

    if (
        type(value) is not int
        or not 1 <= value <= EXCEL_MAX_ROWS
    ):
        raise ModelValidationError(
            "Invalid Excel row number."
        )


def validate_excel_column(value: int) -> None:

    if (
        type(value) is not int
        or not 1 <= value <= EXCEL_MAX_COLUMNS
    ):
        raise ModelValidationError(
            "Invalid Excel column number."
        )


def validate_non_empty_text(
    value: str,
    field_name: str,
) -> None:

    if (
        not isinstance(value, str)
        or not value.strip()
    ):
        raise ModelValidationError(
            f"{field_name} must contain text."
        )


# ==========================================================
# 6. WORKBOOK REFERENCE
# ==========================================================

@dataclass(frozen=True, slots=True)
class WorkbookReference:
    """
    Identifies an uploaded workbook and worksheet.

    No workbook contents are written to disk.
    """

    filename: str

    sheet_name: str

    role: WorkbookRole

    header_row: int = DEFAULT_HEADER_ROW

    data_start_row: int = 2

    fingerprint: str = ""

    def __post_init__(self) -> None:

        validate_non_empty_text(
            self.filename,
            "Workbook filename",
        )

        validate_non_empty_text(
            self.sheet_name,
            "Worksheet name",
        )

        if not isinstance(self.role, WorkbookRole):
            raise ModelValidationError(
                "Invalid workbook role."
            )

        validate_excel_row(self.header_row)

        validate_excel_row(self.data_start_row)

        if self.data_start_row <= self.header_row:
            raise ModelValidationError(
                "Data must start after the header row."
            )

        if not isinstance(self.fingerprint, str):
            raise ModelValidationError(
                "Invalid workbook fingerprint."
            )


# ==========================================================
# 7. COLUMN DEFINITION
# ==========================================================

@dataclass(frozen=True, slots=True)
class ColumnDefinition:
    """
    Represents a physical Excel column.

    The Excel position distinguishes columns with
    identical header names.
    """

    name: str

    excel_column: int

    number_format: str = "General"

    def __post_init__(self) -> None:

        if not isinstance(self.name, str):
            raise ModelValidationError(
                "Column name must be a string."
            )

        validate_excel_column(
            self.excel_column
        )

        if not isinstance(self.number_format, str):
            raise ModelValidationError(
                "Invalid column number format."
            )

    @property
    def has_header(self) -> bool:

        return bool(self.name.strip())


# ==========================================================
# 8. CELL DATA
# ==========================================================

@dataclass(frozen=True, slots=True)
class CellData:
    """
    Represents an original cell value and its type.

    A formula or Excel error is recorded explicitly,
    rather than being treated as an ordinary value.
    """

    value: CellValue = None

    kind: CellKind = CellKind.VALUE

    number_format: str = "General"

    def __post_init__(self) -> None:

        if not isinstance(self.kind, CellKind):
            raise ModelValidationError(
                "Invalid cell kind."
            )

        if not isinstance(
            self.value,
            (
                str,
                int,
                float,
                bool,
                Decimal,
                date,
                datetime,
                time,
                timedelta,
                type(None),
            ),
        ):
            raise ModelValidationError(
                "Unsupported cell value type."
            )

        if not isinstance(self.number_format, str):
            raise ModelValidationError(
                "Invalid cell number format."
            )

        if self.kind == CellKind.BLANK:

            if self.value is not None:
                raise ModelValidationError(
                    "Blank cell must contain None."
                )

        elif self.kind in (
            CellKind.FORMULA,
            CellKind.ERROR,
        ):

            if (
                not isinstance(self.value, str)
                or not self.value
            ):
                raise ModelValidationError(
                    "Formula or error cell must contain text."
                )

        elif self.value is None:

            object.__setattr__(
                self,
                "kind",
                CellKind.BLANK,
            )

    @property
    def is_blank(self) -> bool:

        return self.kind == CellKind.BLANK

    @property
    def is_protected(self) -> bool:

        return self.kind in (
            CellKind.FORMULA,
            CellKind.ERROR,
        )


# ==========================================================
# 9. SOURCE RECORD
# ==========================================================

@dataclass(frozen=True, slots=True)
class SourceRecord:
    """
    Represents one original source record.

    Cell positions must never be compressed or
    independently rearranged.
    """

    excel_row: int

    cells: tuple[CellData, ...]

    def __post_init__(self) -> None:

        validate_excel_row(self.excel_row)

        if not isinstance(self.cells, tuple):
            raise ModelValidationError(
                "Source cells must be an ordered tuple."
            )

        if not all(
            isinstance(cell, CellData)
            for cell in self.cells
        ):
            raise ModelValidationError(
                "Invalid source cell."
            )

    @property
    def column_count(self) -> int:

        return len(self.cells)


# ==========================================================
# 10. SOURCE DATA
# ==========================================================

@dataclass(frozen=True, slots=True)
class SourceData:
    """
    Complete ordered legacy ERP source dataset.
    """

    reference: WorkbookReference

    columns: tuple[ColumnDefinition, ...]

    records: tuple[SourceRecord, ...]

    def __post_init__(self) -> None:

        if not isinstance(
            self.reference,
            WorkbookReference,
        ):
            raise ModelValidationError(
                "Invalid source workbook reference."
            )

        if self.reference.role != WorkbookRole.SOURCE:
            raise ModelValidationError(
                "Source workbook role is required."
            )

        validate_column_structure(self.columns)

        if not isinstance(self.records, tuple):
            raise ModelValidationError(
                "Source records must be an ordered tuple."
            )

        previous_row = (
            self.reference.data_start_row - 1
        )

        for record in self.records:

            if not isinstance(record, SourceRecord):
                raise ModelValidationError(
                    "Invalid source record."
                )

            if record.excel_row <= previous_row:
                raise ModelValidationError(
                    "Source row sequence is invalid."
                )

            if record.column_count != len(self.columns):
                raise ModelValidationError(
                    "Source record column count mismatch."
                )

            previous_row = record.excel_row

    @property
    def row_count(self) -> int:

        return len(self.records)

    @property
    def column_count(self) -> int:

        return len(self.columns)

    @property
    def headers(self) -> tuple[str, ...]:

        return tuple(
            column.name
            for column in self.columns
        )

    @property
    def source_excel_rows(self) -> tuple[int, ...]:

        return tuple(
            record.excel_row
            for record in self.records
        )


# ==========================================================
# 11. COLUMN STRUCTURE VALIDATION
# ==========================================================

def validate_column_structure(
    columns: tuple[ColumnDefinition, ...],
) -> None:

    if not isinstance(columns, tuple):
        raise ModelValidationError(
            "Columns must be an ordered tuple."
        )

    if not columns:
        raise ModelValidationError(
            "At least one column is required."
        )

    previous_position = 0

    for column in columns:

        if not isinstance(column, ColumnDefinition):
            raise ModelValidationError(
                "Invalid column definition."
            )

        if column.excel_column <= previous_position:
            raise ModelValidationError(
                "Column positions must be unique "
                "and in ascending order."
            )

        previous_position = column.excel_column


# ==========================================================
# 12. ERPNEXT TEMPLATE DATA
# ==========================================================

@dataclass(frozen=True, slots=True)
class TemplateData:
    """
    Represents the destination template structure.

    Original template bytes will be retained separately
    by the future Excel input and export modules.
    """

    reference: WorkbookReference

    columns: tuple[ColumnDefinition, ...]

    existing_data_rows: tuple[int, ...] = ()

    def __post_init__(self) -> None:

        if not isinstance(
            self.reference,
            WorkbookReference,
        ):
            raise ModelValidationError(
                "Invalid template workbook reference."
            )

        if self.reference.role != WorkbookRole.TEMPLATE:
            raise ModelValidationError(
                "Template workbook role is required."
            )

        validate_column_structure(self.columns)

        if not isinstance(
            self.existing_data_rows,
            tuple,
        ):
            raise ModelValidationError(
                "Template row references must be a tuple."
            )

        previous_row = (
            self.reference.data_start_row - 1
        )

        for row in self.existing_data_rows:

            validate_excel_row(row)

            if row <= previous_row:
                raise ModelValidationError(
                    "Invalid template data row sequence."
                )

            previous_row = row

    @property
    def column_count(self) -> int:

        return len(self.columns)

    @property
    def headers(self) -> tuple[str, ...]:

        return tuple(
            column.name
            for column in self.columns
        )

    @property
    def has_existing_data(self) -> bool:

        return bool(self.existing_data_rows)


# ==========================================================
# 13. RAW COLUMN MAPPING
# ==========================================================

@dataclass(frozen=True, slots=True)
class ColumnMapping:
    """
    One relationship from the uploaded mapping workbook.

    Example:
        source_column_name = "acc_code"
        destination_column_name = "Supplier Code"

    Blank references remain available for validation.
    """

    mapping_excel_row: int

    source_column_name: str

    destination_column_name: str

    source_excel_column: int | None = None

    destination_excel_column: int | None = None

    def __post_init__(self) -> None:

        validate_excel_row(
            self.mapping_excel_row
        )

        if not isinstance(
            self.source_column_name,
            str,
        ):
            raise ModelValidationError(
                "Source column reference must be text."
            )

        if not isinstance(
            self.destination_column_name,
            str,
        ):
            raise ModelValidationError(
                "Destination column reference must be text."
            )

        if self.source_excel_column is not None:

            validate_excel_column(
                self.source_excel_column
            )

        if self.destination_excel_column is not None:

            validate_excel_column(
                self.destination_excel_column
            )


# ==========================================================
# 14. MAPPING WORKBOOK DATA
# ==========================================================

@dataclass(frozen=True, slots=True)
class MappingData:

    reference: WorkbookReference

    mappings: tuple[ColumnMapping, ...]

    def __post_init__(self) -> None:

        if not isinstance(
            self.reference,
            WorkbookReference,
        ):
            raise ModelValidationError(
                "Invalid mapping workbook reference."
            )

        if self.reference.role != WorkbookRole.MAPPING:
            raise ModelValidationError(
                "Mapping workbook role is required."
            )

        if not isinstance(self.mappings, tuple):
            raise ModelValidationError(
                "Mappings must be an ordered tuple."
            )

        previous_row = (
            self.reference.data_start_row - 1
        )

        for mapping in self.mappings:

            if not isinstance(mapping, ColumnMapping):
                raise ModelValidationError(
                    "Invalid column mapping."
                )

            if mapping.mapping_excel_row <= previous_row:
                raise ModelValidationError(
                    "Invalid mapping row sequence."
                )

            previous_row = mapping.mapping_excel_row

    @property
    def mapping_count(self) -> int:

        return len(self.mappings)


# ==========================================================
# 15. GENERAL MIGRATION CONFIGURATION
# ==========================================================

@dataclass(frozen=True, slots=True)
class GeneralMigrationConfig:
    """
    Configuration for the column mapping workbook.

    Defaults use strict column-header comparison.

    Existing template data must not be overwritten
    automatically.
    """

    mapping_source_column: int

    mapping_destination_column: int

    case_sensitive_headers: bool = True

    trim_header_whitespace: bool = False

    overwrite_existing_template_data: bool = False

    block_missing_source_columns: bool = False

    def __post_init__(self) -> None:

        validate_excel_column(
            self.mapping_source_column
        )

        validate_excel_column(
            self.mapping_destination_column
        )

        if (
            self.mapping_source_column
            == self.mapping_destination_column
        ):
            raise ModelValidationError(
                "Source and destination mapping columns "
                "must be different."
            )

        for value in (
            self.case_sensitive_headers,
            self.trim_header_whitespace,
            self.overwrite_existing_template_data,
            self.block_missing_source_columns,
        ):

            if type(value) is not bool:
                raise ModelValidationError(
                    "Configuration flags must be boolean."
                )


# ==========================================================
# 16. RESOLVED COLUMN MAPPING
# ==========================================================

@dataclass(frozen=True, slots=True)
class ResolvedColumnMapping:
    """
    Represents one destination template column and
    its resolved source column, if available.

    The final mapping plan follows template order,
    not the uploaded mapping workbook order.
    """

    destination_column: ColumnDefinition

    source_column: ColumnDefinition | None

    status: MappingStatus

    mapping_excel_rows: tuple[int, ...] = ()

    details: str = ""

    def __post_init__(self) -> None:

        if not isinstance(
            self.destination_column,
            ColumnDefinition,
        ):
            raise ModelValidationError(
                "Invalid destination column."
            )

        if not isinstance(
            self.status,
            MappingStatus,
        ):
            raise ModelValidationError(
                "Invalid mapping status."
            )

        if self.source_column is not None:

            if not isinstance(
                self.source_column,
                ColumnDefinition,
            ):
                raise ModelValidationError(
                    "Invalid resolved source column."
                )

        if self.status == MappingStatus.MAPPED:

            if self.source_column is None:
                raise ModelValidationError(
                    "Mapped column requires a source column."
                )

        elif self.source_column is not None:

            raise ModelValidationError(
                "Unresolved mapping cannot authorize "
                "a source column."
            )

        if not isinstance(
            self.mapping_excel_rows,
            tuple,
        ):
            raise ModelValidationError(
                "Mapping row references must be a tuple."
            )

        previous_row = 0

        for row in self.mapping_excel_rows:

            validate_excel_row(row)

            if row <= previous_row:
                raise ModelValidationError(
                    "Mapping row references must be unique "
                    "and ordered."
                )

            previous_row = row

        if not isinstance(self.details, str):
            raise ModelValidationError(
                "Mapping details must be text."
            )

    @property
    def is_mapped(self) -> bool:

        return self.status == MappingStatus.MAPPED


# ==========================================================
# 17. VALIDATION FINDING
# ==========================================================

@dataclass(frozen=True, slots=True)
class ValidationFinding:

    severity: ValidationSeverity

    code: str

    message: str

    source_excel_row: int | None = None

    source_excel_column: int | None = None

    destination_excel_row: int | None = None

    destination_excel_column: int | None = None

    recommendation: str = ""

    def __post_init__(self) -> None:

        if not isinstance(
            self.severity,
            ValidationSeverity,
        ):
            raise ModelValidationError(
                "Invalid validation severity."
            )

        validate_non_empty_text(
            self.code,
            "Validation code",
        )

        validate_non_empty_text(
            self.message,
            "Validation message",
        )

        for row in (
            self.source_excel_row,
            self.destination_excel_row,
        ):

            if row is not None:
                validate_excel_row(row)

        for column in (
            self.source_excel_column,
            self.destination_excel_column,
        ):

            if column is not None:
                validate_excel_column(column)

        if not isinstance(self.recommendation, str):
            raise ModelValidationError(
                "Recommendation must be text."
            )


# ==========================================================
# 18. COLUMN MAPPING PLAN
# ==========================================================

@dataclass(frozen=True, slots=True)
class ColumnMappingPlan:
    """
    Ordered and validated destination column plan.

    Every template column must appear exactly once.
    Completeness against the original template will
    be verified by the future mapping engine.
    """

    columns: tuple[ResolvedColumnMapping, ...]

    findings: tuple[ValidationFinding, ...] = ()

    def __post_init__(self) -> None:

        if not isinstance(self.columns, tuple):
            raise ModelValidationError(
                "Mapping plan must use an ordered tuple."
            )

        if not self.columns:
            raise ModelValidationError(
                "Mapping plan cannot be empty."
            )

        if not all(
            isinstance(item, ResolvedColumnMapping)
            for item in self.columns
        ):
            raise ModelValidationError(
                "Invalid resolved mapping."
            )

        validate_column_structure(
            tuple(
                item.destination_column
                for item in self.columns
            )
        )

        validate_findings(self.findings)

    @property
    def total_columns(self) -> int:

        return len(self.columns)

    @property
    def mapped_columns(self) -> int:

        return sum(
            item.is_mapped
            for item in self.columns
        )

    @property
    def unmapped_columns(self) -> int:

        return (
            self.total_columns
            - self.mapped_columns
        )

    @property
    def can_process(self) -> bool:

        blocking_statuses = (
            MappingStatus.CONFLICTING,
            MappingStatus.INVALID,
            MappingStatus.AMBIGUOUS_SOURCE,
            MappingStatus.AMBIGUOUS_DESTINATION,
            MappingStatus.MISSING_DESTINATION,
        )

        return (
            self.mapped_columns > 0
            and not any(
                item.status in blocking_statuses
                for item in self.columns
            )
            and not any(
                item.severity == ValidationSeverity.ERROR
                for item in self.findings
            )
        )


# ==========================================================
# 19. VALIDATION FINDING COLLECTION
# ==========================================================

def validate_findings(
    findings: tuple[ValidationFinding, ...],
) -> None:

    if not isinstance(findings, tuple):
        raise ModelValidationError(
            "Validation findings must be a tuple."
        )

    if not all(
        isinstance(item, ValidationFinding)
        for item in findings
    ):
        raise ModelValidationError(
            "Invalid validation finding."
        )


# ==========================================================
# 20. MIGRATED RECORD
# ==========================================================

@dataclass(frozen=True, slots=True)
class MigratedRecord:
    """
    Represents one output record.

    Retains the original source row reference and
    the corresponding destination row reference.
    """

    source_excel_row: int

    destination_excel_row: int

    cells: tuple[CellData, ...]

    def __post_init__(self) -> None:

        validate_excel_row(
            self.source_excel_row
        )

        validate_excel_row(
            self.destination_excel_row
        )

        if not isinstance(self.cells, tuple):
            raise ModelValidationError(
                "Migrated cells must be an ordered tuple."
            )

        if not all(
            isinstance(cell, CellData)
            for cell in self.cells
        ):
            raise ModelValidationError(
                "Invalid migrated cell."
            )

    @property
    def column_count(self) -> int:

        return len(self.cells)


# ==========================================================
# 21. INTEGRITY VERIFICATION CHECK
# ==========================================================

@dataclass(frozen=True, slots=True)
class IntegrityCheck:

    code: str

    description: str

    passed: bool

    critical: bool = True

    details: str = ""

    def __post_init__(self) -> None:

        validate_non_empty_text(
            self.code,
            "Integrity check code",
        )

        validate_non_empty_text(
            self.description,
            "Integrity check description",
        )

        if type(self.passed) is not bool:
            raise ModelValidationError(
                "Integrity check result must be boolean."
            )

        if type(self.critical) is not bool:
            raise ModelValidationError(
                "Critical flag must be boolean."
            )

        if not isinstance(self.details, str):
            raise ModelValidationError(
                "Integrity details must be text."
            )


# ==========================================================
# 22. INTEGRITY REPORT
# ==========================================================

@dataclass(frozen=True, slots=True)
class IntegrityReport:

    checks: tuple[IntegrityCheck, ...] = ()

    findings: tuple[ValidationFinding, ...] = ()

    verification_completed: bool = False

    def __post_init__(self) -> None:

        if not isinstance(self.checks, tuple):
            raise ModelValidationError(
                "Integrity checks must be a tuple."
            )

        if not all(
            isinstance(check, IntegrityCheck)
            for check in self.checks
        ):
            raise ModelValidationError(
                "Invalid integrity check."
            )

        codes = tuple(
            check.code
            for check in self.checks
        )

        if len(codes) != len(set(codes)):
            raise ModelValidationError(
                "Duplicate integrity check codes."
            )

        validate_findings(self.findings)

        if type(self.verification_completed) is not bool:
            raise ModelValidationError(
                "Invalid verification completion flag."
            )

        if self.verification_completed and not self.checks:
            raise ModelValidationError(
                "Completed verification requires checks."
            )

    @property
    def total_checks(self) -> int:

        return len(self.checks)

    @property
    def passed_checks(self) -> int:

        return sum(
            check.passed
            for check in self.checks
        )

    @property
    def failed_checks(self) -> int:

        return (
            self.total_checks
            - self.passed_checks
        )

    @property
    def integrity_verified(self) -> bool:

        return (
            self.verification_completed
            and bool(self.checks)
            and all(
                check.passed
                for check in self.checks
                if check.critical
            )
            and any(
                check.critical
                for check in self.checks
            )
            and not any(
                item.severity == ValidationSeverity.ERROR
                for item in self.findings
            )
        )


# ==========================================================
# 23. COMPLETE GENERAL MIGRATION RESULT
# ==========================================================

@dataclass(frozen=True, slots=True)
class GeneralMigrationResult:

    source_reference: WorkbookReference

    template_reference: WorkbookReference

    mapping_reference: WorkbookReference

    mapping_plan: ColumnMappingPlan

    records: tuple[MigratedRecord, ...]

    integrity_report: IntegrityReport = field(
        default_factory=IntegrityReport
    )

    findings: tuple[ValidationFinding, ...] = ()

    def __post_init__(self) -> None:

        references = (
            (
                self.source_reference,
                WorkbookRole.SOURCE,
            ),
            (
                self.template_reference,
                WorkbookRole.TEMPLATE,
            ),
            (
                self.mapping_reference,
                WorkbookRole.MAPPING,
            ),
        )

        for reference, expected_role in references:

            if (
                not isinstance(
                    reference,
                    WorkbookReference,
                )
                or reference.role != expected_role
            ):
                raise ModelValidationError(
                    "Invalid migration workbook reference."
                )

        if not isinstance(
            self.mapping_plan,
            ColumnMappingPlan,
        ):
            raise ModelValidationError(
                "Invalid migration mapping plan."
            )

        if not isinstance(self.records, tuple):
            raise ModelValidationError(
                "Migrated records must be an ordered tuple."
            )

        if not isinstance(
            self.integrity_report,
            IntegrityReport,
        ):
            raise ModelValidationError(
                "Invalid integrity report."
            )

        validate_findings(self.findings)

        previous_source_row = (
            self.source_reference.data_start_row - 1
        )

        expected_destination_row = (
            self.template_reference.data_start_row
        )

        for record in self.records:

            if not isinstance(record, MigratedRecord):
                raise ModelValidationError(
                    "Invalid migrated record."
                )

            if record.source_excel_row <= previous_source_row:
                raise ModelValidationError(
                    "Migrated source row sequence is invalid."
                )

            if (
                record.destination_excel_row
                != expected_destination_row
            ):
                raise ModelValidationError(
                    "Destination row sequence is invalid."
                )

            if (
                record.column_count
                != self.mapping_plan.total_columns
            ):
                raise ModelValidationError(
                    "Migrated record column count mismatch."
                )

            for cell, mapping in zip(
                record.cells,
                self.mapping_plan.columns,
                strict=True,
            ):

                if not mapping.is_mapped:

                    if not cell.is_blank:
                        raise ModelValidationError(
                            "Unmapped destination column "
                            "must remain blank."
                        )

            previous_source_row = (
                record.source_excel_row
            )

            expected_destination_row += 1

    @property
    def total_records(self) -> int:

        return len(self.records)

    @property
    def total_columns(self) -> int:

        return self.mapping_plan.total_columns

    @property
    def mapped_columns(self) -> int:

        return self.mapping_plan.mapped_columns

    @property
    def unmapped_columns(self) -> int:

        return self.mapping_plan.unmapped_columns

    @property
    def total_cells(self) -> int:

        return (
            self.total_records
            * self.total_columns
        )

    @property
    def populated_cells(self) -> int:

        return sum(
            not cell.is_blank
            for record in self.records
            for cell in record.cells
        )

    @property
    def blank_cells(self) -> int:

        return (
            self.total_cells
            - self.populated_cells
        )

    @property
    def all_findings(
        self,
    ) -> tuple[ValidationFinding, ...]:

        return (
            self.mapping_plan.findings
            + self.findings
            + self.integrity_report.findings
        )

    @property
    def error_count(self) -> int:

        return sum(
            item.severity == ValidationSeverity.ERROR
            for item in self.all_findings
        )

    @property
    def warning_count(self) -> int:

        return sum(
            item.severity == ValidationSeverity.WARNING
            for item in self.all_findings
        )

    @property
    def integrity_verified(self) -> bool:

        return self.integrity_report.integrity_verified

    @property
    def can_export(self) -> bool:
        """
        Preliminary model-level export eligibility.

        The future exporter must independently verify
        source values, template structure and the final
        serialized workbook before returning any file.
        """

        return (
            self.total_records > 0
            and self.mapping_plan.can_process
            and self.error_count == 0
            and self.integrity_verified
            and not any(
                cell.is_protected
                for record in self.records
                for cell in record.cells
            )
        )

    @property
    def status(self) -> MigrationStatus:

        if (
            self.error_count > 0
            or not self.mapping_plan.can_process
        ):
            return MigrationStatus.BLOCKED

        if any(
            check.critical and not check.passed
            for check in self.integrity_report.checks
        ):
            return MigrationStatus.BLOCKED

        if not self.can_export:
            return MigrationStatus.REVIEW_REQUIRED

        if self.warning_count > 0:
            return MigrationStatus.REVIEW_REQUIRED

        return MigrationStatus.COMPLETED

    def summary(self) -> dict[str, object]:

        return {
            "model_version": MODEL_VERSION,
            "total_records": self.total_records,
            "total_columns": self.total_columns,
            "mapped_columns": self.mapped_columns,
            "unmapped_columns": self.unmapped_columns,
            "total_cells": self.total_cells,
            "populated_cells": self.populated_cells,
            "blank_cells": self.blank_cells,
            "validation_errors": self.error_count,
            "validation_warnings": self.warning_count,
            "integrity_verified": self.integrity_verified,
            "can_export": self.can_export,
            "status": self.status.value,
        }
