
"""
ERP Data Migration Assistant - General Migration Integrity Validator.

Version: 1.0.1

Numeric precision correction:
    - Preserve all original finite numerical values.
    - Do not round, truncate or remove numerical data.
    - Treat Excel precision limitations as warnings.
    - Identify numbers requiring lossless text representation.
    - Continue blocking genuine data integrity failures.
    - Preserve all existing integrity check codes.

Final serialization must be independently verified
by the General Migration exporter.

No permanent migration data is stored.
"""

from __future__ import annotations

import math

from dataclasses import replace
from datetime import date, datetime, time, timedelta
from decimal import Decimal, InvalidOperation

from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE

from core.general_migration.models import (
    EXCEL_MAX_ROWS,
    EXCEL_MAX_COLUMNS,
    EXCEL_MAX_TEXT_LENGTH,
    CellData,
    CellKind,
    GeneralMigrationConfig,
    GeneralMigrationError,
    GeneralMigrationResult,
    IntegrityCheck,
    IntegrityReport,
    MappingData,
    SourceData,
    TemplateData,
    ValidationFinding,
    ValidationSeverity,
)

from core.general_migration.column_mapper import (
    build_column_mapping_plan,
)


# ==========================================================
# 1. CONSTANTS
# ==========================================================

VALIDATOR_VERSION = "1.0.1"

MAX_MIGRATION_RECORDS = 250_000
MAX_MIGRATION_CELLS = 5_000_000

MAX_EXCEL_SIGNIFICANT_DIGITS = 15

MAX_DETAILED_FINDINGS_PER_CHECK = 20

MIN_EXCEL_NUMBER = Decimal("2.2251e-308")
MAX_EXCEL_NUMBER = Decimal("1.7976931348623157e308")

NUMERIC_PRECISION_WARNING_CODE = (
    "EXCEL_NUMERIC_PRECISION_REVIEW"
)

REQUIRED_INTEGRITY_CHECKS = (
    "WORKBOOK_REFERENCES",
    "MAPPING_AUTHORIZATION",
    "TEMPLATE_STRUCTURE",
    "TEMPLATE_DATA_PROTECTION",
    "OUTPUT_SIZE",
    "RECORD_COUNT",
    "SOURCE_ROW_SEQUENCE",
    "DESTINATION_ROW_SEQUENCE",
    "RECORD_WIDTH",
    "MAPPED_CELL_VALUES",
    "UNMAPPED_CELL_VALUES",
    "BLANK_CELL_POSITIONS",
    "CELL_DATA_TYPES",
    "CELL_NUMBER_FORMATS",
    "EXCEL_VALUE_SAFETY",
)


# ==========================================================
# 2. EXCEPTION
# ==========================================================

class MigrationIntegrityError(GeneralMigrationError):
    """Raised when migration integrity cannot be verified."""


# ==========================================================
# 3. VALIDATION COLLECTOR
# ==========================================================

class ValidationCollector:

    def __init__(self) -> None:

        self.checks = []
        self.findings = []

    def add_check(
        self,
        code: str,
        description: str,
        failure_count: int = 0,
        details: str = "",
    ) -> None:

        passed = failure_count == 0

        if passed:
            message = details or "Verification passed."
        else:
            message = (
                f"{failure_count} integrity failure(s)."
            )

            if details:
                message += f" {details}"

        self.checks.append(
            IntegrityCheck(
                code=code,
                description=description,
                passed=passed,
                critical=True,
                details=message,
            )
        )

        if not passed:

            self.findings.append(
                ValidationFinding(
                    severity=ValidationSeverity.ERROR,
                    code=code,
                    message=message,
                    recommendation=(
                        "Correct the underlying issue "
                        "and process the migration again."
                    ),
                )
            )

    def build_report(self) -> IntegrityReport:

        return IntegrityReport(
            checks=tuple(self.checks),
            findings=tuple(self.findings),
            verification_completed=True,
        )


# ==========================================================
# 4. FAILURE TRACKER
# ==========================================================

class FailureTracker:

    def __init__(self, code: str) -> None:

        self.code = code
        self.count = 0
        self.findings = []

    def record(
        self,
        message: str,
        source_excel_row: int | None = None,
        source_excel_column: int | None = None,
        destination_excel_row: int | None = None,
        destination_excel_column: int | None = None,
    ) -> None:

        self.count += 1

        if (
            len(self.findings)
            >= MAX_DETAILED_FINDINGS_PER_CHECK
        ):
            return

        self.findings.append(
            ValidationFinding(
                severity=ValidationSeverity.ERROR,
                code=self.code + "_DETAIL",
                message=message,
                source_excel_row=source_excel_row,
                source_excel_column=source_excel_column,
                destination_excel_row=destination_excel_row,
                destination_excel_column=destination_excel_column,
            )
        )

    def publish(
        self,
        collector: ValidationCollector,
        description: str,
    ) -> None:

        omitted = self.count - len(self.findings)

        details = ""

        if omitted > 0:
            details = (
                f"{omitted} additional failure(s) counted "
                "but not individually displayed."
            )

        collector.add_check(
            code=self.code,
            description=description,
            failure_count=self.count,
            details=details,
        )

        collector.findings.extend(self.findings)


# ==========================================================
# 5. INPUT VALIDATION
# ==========================================================

def validate_integrity_inputs(
    source: SourceData,
    template: TemplateData,
    mapping: MappingData,
    config: GeneralMigrationConfig,
    result: GeneralMigrationResult,
) -> None:

    expected_inputs = (
        (source, SourceData),
        (template, TemplateData),
        (mapping, MappingData),
        (config, GeneralMigrationConfig),
        (result, GeneralMigrationResult),
    )

    for value, expected_type in expected_inputs:

        if not isinstance(value, expected_type):

            raise MigrationIntegrityError(
                "Invalid General Migration validation input."
            )


# ==========================================================
# 6. STRICT VALUE COMPARISON
# ==========================================================

def strict_values_equal(expected, actual) -> bool:

    if type(expected) is not type(actual):
        return False

    if isinstance(expected, float):

        if not (
            math.isfinite(expected)
            and math.isfinite(actual)
        ):
            return False

        if expected == 0 and actual == 0:

            return (
                math.copysign(1, expected)
                == math.copysign(1, actual)
            )

    if isinstance(expected, Decimal):

        if not (
            expected.is_finite()
            and actual.is_finite()
        ):
            return False

        return (
            expected.as_tuple()
            == actual.as_tuple()
        )

    if isinstance(expected, (datetime, time)):

        return (
            expected == actual
            and expected.tzinfo == actual.tzinfo
            and expected.fold == actual.fold
        )

    return expected == actual


def strict_cells_equal(
    expected: CellData,
    actual: CellData,
) -> bool:

    return (
        expected.kind == actual.kind
        and expected.number_format == actual.number_format
        and strict_values_equal(
            expected.value,
            actual.value,
        )
    )


# ==========================================================
# 7. EXCEL TEXT SAFETY
# ==========================================================

def get_excel_text_error(
    value: str,
) -> str | None:

    if value == "":

        return (
            "An explicit empty string cannot be "
            "reliably distinguished from a blank "
            "cell after an Excel round trip."
        )

    try:

        utf16_length = (
            len(value.encode("utf-16-le")) // 2
        )

    except UnicodeEncodeError:

        return "Text contains invalid Unicode."

    if (
        len(value) > EXCEL_MAX_TEXT_LENGTH
        or utf16_length > EXCEL_MAX_TEXT_LENGTH
    ):

        return "Text exceeds Excel's cell length limit."

    if ILLEGAL_CHARACTERS_RE.search(value):

        return "Text contains unsupported Excel characters."

    if "\ufffe" in value or "\uffff" in value:

        return "Text contains unsupported XML characters."

    return None


# ==========================================================
# 8. NUMERIC VALUE VALIDATION
# ==========================================================

def get_decimal_representation(
    value: int | float | Decimal,
) -> Decimal:

    if isinstance(value, bool):

        raise MigrationIntegrityError(
            "Boolean is not an ordinary numeric value."
        )

    if not isinstance(value, (int, float, Decimal)):

        raise MigrationIntegrityError(
            "Unsupported numeric value type."
        )

    try:

        if isinstance(value, Decimal):
            return value

        if isinstance(value, int):
            return Decimal(value)

        return Decimal(str(value))

    except (
        InvalidOperation,
        ValueError,
        OverflowError,
    ) as exc:

        raise MigrationIntegrityError(
            "Invalid numeric representation."
        ) from exc


def get_excel_number_error(
    value: int | float | Decimal,
) -> str | None:
    """
    Critical numeric validation.

    Finite values are accepted even when they exceed
    ordinary Excel numerical precision.

    Actual serialization limitations are handled
    separately by get_excel_numeric_precision_warning.
    """

    try:

        decimal_value = get_decimal_representation(value)

    except GeneralMigrationError:

        return "Invalid numeric value."

    if not decimal_value.is_finite():

        return "Numeric value is not finite."

    return None


# ==========================================================
# 9. LOSSLESS NUMERIC TEXT REPRESENTATION
# ==========================================================

def get_lossless_numeric_text(
    value: int | float | Decimal,
) -> str:
    """
    Preserve the numeric representation without rounding.

    For floats, repr preserves a round-trip representation
    of the Python value.

    For Decimal values, str preserves the Decimal
    representation, including significant trailing zeros.

    Scientific notation may be retained where necessary.
    """

    error = get_excel_number_error(value)

    if error is not None:

        raise MigrationIntegrityError(error)

    if isinstance(value, float):

        text = repr(value)

    else:

        try:
            text = str(value)
        except (ValueError, OverflowError) as exc:
            raise MigrationIntegrityError(
                "Numeric text representation is unavailable."
            ) from exc

    text_error = get_excel_text_error(text)

    if text_error is not None:

        raise MigrationIntegrityError(
            "Numeric value cannot fit into a single "
            "Excel text cell without data loss."
        )

    return text


# ==========================================================
# 10. NUMERIC PRECISION WARNINGS
# ==========================================================

def get_excel_numeric_precision_warning(
    value: int | float | Decimal,
) -> str | None:
    """
    Identify numeric values that may not be safely
    represented as ordinary Excel numeric cells.

    A warning does not change the original source value.

    The exporter must use a lossless representation
    or independently verify an exact numeric round trip.
    """

    if get_excel_number_error(value) is not None:

        return None

    decimal_value = get_decimal_representation(value)

    if decimal_value == 0:

        if decimal_value.is_signed():

            return (
                "Negative zero requires lossless "
                "representation review."
            )

        return None

    absolute_value = decimal_value.copy_abs()

    if absolute_value > MAX_EXCEL_NUMBER:

        return (
            "Numeric value exceeds the ordinary "
            "Excel numeric range."
        )

    if absolute_value < MIN_EXCEL_NUMBER:

        return (
            "Numeric value is below the conservative "
            "Excel numeric range."
        )

    digits = decimal_value.as_tuple().digits

    significant_count = len(digits)

    while (
        significant_count > 0
        and digits[significant_count - 1] == 0
    ):

        significant_count -= 1

    if (
        significant_count
        > MAX_EXCEL_SIGNIFICANT_DIGITS
    ):

        return (
            "Numeric value exceeds 15 significant "
            "digits and requires lossless "
            "representation review."
        )

    try:

        numeric_value = float(decimal_value)

    except (OverflowError, ValueError):

        return (
            "Numeric conversion may overflow."
        )

    if not math.isfinite(numeric_value):

        return (
            "Numeric conversion would not be finite."
        )

    if numeric_value == 0 and decimal_value != 0:

        return (
            "Numeric conversion may underflow."
        )

    if (
        Decimal(str(numeric_value))
        != decimal_value
    ):

        return (
            "Ordinary numeric conversion could "
            "change the original value."
        )

    # Decimal scale is not guaranteed to survive
    # ordinary Excel numeric serialization.

    if isinstance(value, Decimal):

        round_trip = Decimal(str(numeric_value))

        if value.as_tuple() != round_trip.as_tuple():

            return (
                "Decimal representation requires "
                "lossless text review."
            )

    return None


def numeric_requires_lossless_text(
    value,
) -> bool:
    """
    Shared precision decision for the future exporter.

    Boolean values are excluded from numeric fallback.
    """

    if isinstance(value, bool):

        return False

    if not isinstance(
        value,
        (int, float, Decimal),
    ):

        return False

    return (
        get_excel_numeric_precision_warning(value)
        is not None
    )


# ==========================================================
# 11. DATE AND TIME VALIDATION
# ==========================================================

def get_excel_datetime_error(
    value,
) -> str | None:

    if isinstance(value, datetime):

        if value.tzinfo is not None:

            return "Timezone-aware datetime is unsupported."

        if value.date() < date(1900, 1, 1):

            return "Date is outside the supported date range."

        if value.microsecond % 1000:

            return "Datetime exceeds millisecond precision."

    elif isinstance(value, date):

        if value < date(1900, 1, 1):

            return "Date is outside the supported date range."

    elif isinstance(value, time):

        if value.tzinfo is not None:

            return "Timezone-aware time is unsupported."

        if value.microsecond % 1000:

            return "Time exceeds millisecond precision."

    elif isinstance(value, timedelta):

        if value.microseconds % 1000:

            return "Duration exceeds millisecond precision."

        if value < timedelta(0):

            return (
                "Negative durations require explicit "
                "Excel format compatibility verification."
            )

        if value.days > 2_958_465:

            return "Duration exceeds the supported range."

    return None


# ==========================================================
# 12. COMPLETE CELL SAFETY
# ==========================================================

def get_excel_cell_error(
    cell: CellData,
) -> str | None:

    if cell.kind == CellKind.FORMULA:

        return "Formula cannot be transferred safely."

    if cell.kind == CellKind.ERROR:

        return "Excel error cannot be transferred safely."

    if cell.is_blank:

        if cell.value is not None:

            return "Blank cell contains an unexpected value."

        return None

    value = cell.value

    if isinstance(value, str):

        return get_excel_text_error(value)

    if isinstance(value, bool):

        return None

    if isinstance(value, (int, float, Decimal)):

        numeric_error = get_excel_number_error(value)

        if numeric_error is not None:

            return numeric_error

        if numeric_requires_lossless_text(value):

            try:

                get_lossless_numeric_text(value)

            except GeneralMigrationError:

                return (
                    "Numeric value cannot be represented "
                    "losslessly within the Excel cell limit."
                )

        return None

    if isinstance(
        value,
        (datetime, date, time, timedelta),
    ):

        return get_excel_datetime_error(value)

    return "Unsupported Excel cell value type."


# ==========================================================
# 13. WORKBOOK REFERENCE VERIFICATION
# ==========================================================

def verify_workbook_references(
    source: SourceData,
    template: TemplateData,
    mapping: MappingData,
    result: GeneralMigrationResult,
    collector: ValidationCollector,
) -> None:

    comparisons = (
        (source.reference, result.source_reference),
        (template.reference, result.template_reference),
        (mapping.reference, result.mapping_reference),
    )

    collector.add_check(
        code="WORKBOOK_REFERENCES",
        description=(
            "Result references the supplied input models."
        ),
        failure_count=sum(
            expected != actual
            for expected, actual in comparisons
        ),
    )


# ==========================================================
# 14. MAPPING AUTHORIZATION
# ==========================================================

def verify_mapping_authorization(
    source: SourceData,
    template: TemplateData,
    mapping: MappingData,
    config: GeneralMigrationConfig,
    result: GeneralMigrationResult,
    collector: ValidationCollector,
):

    fresh_plan = build_column_mapping_plan(
        source,
        template,
        mapping,
        config,
    )

    failures = (
        int(not fresh_plan.can_process)
        + int(result.mapping_plan != fresh_plan)
    )

    collector.add_check(
        code="MAPPING_AUTHORIZATION",
        description=(
            "Migration mapping matches a freshly "
            "reconstructed authorized plan."
        ),
        failure_count=failures,
    )

    return fresh_plan


# ==========================================================
# 15. TEMPLATE STRUCTURE
# ==========================================================

def verify_template_structure(
    template: TemplateData,
    result: GeneralMigrationResult,
    collector: ValidationCollector,
) -> None:

    actual_columns = tuple(
        relationship.destination_column
        for relationship in result.mapping_plan.columns
    )

    failures = (
        int(actual_columns != template.columns)
        + int(
            result.total_columns
            != template.column_count
        )
    )

    collector.add_check(
        code="TEMPLATE_STRUCTURE",
        description=(
            "Template headers, column positions "
            "and column order are unchanged."
        ),
        failure_count=failures,
    )


# ==========================================================
# 16. TEMPLATE DATA PROTECTION
# ==========================================================

def verify_template_data_protection(
    template: TemplateData,
    config: GeneralMigrationConfig,
    collector: ValidationCollector,
) -> None:

    failures = (
        int(template.has_existing_data)
        + int(config.overwrite_existing_template_data)
    )

    collector.add_check(
        code="TEMPLATE_DATA_PROTECTION",
        description=(
            "Existing template data is not "
            "authorized for overwrite."
        ),
        failure_count=failures,
    )


# ==========================================================
# 17. OUTPUT SIZE VERIFICATION
# ==========================================================

def verify_output_size(
    source: SourceData,
    template: TemplateData,
    result: GeneralMigrationResult,
    collector: ValidationCollector,
) -> None:

    physical_width = (
        template.columns[-1].excel_column
    )

    final_row = (
        template.reference.data_start_row
        + result.total_records
        - 1
    )

    conditions = (
        source.row_count > 0,
        result.total_records > 0,
        source.row_count <= MAX_MIGRATION_RECORDS,
        result.total_records <= MAX_MIGRATION_RECORDS,
        final_row <= EXCEL_MAX_ROWS,
        physical_width <= EXCEL_MAX_COLUMNS,
        (
            result.total_records * physical_width
            <= MAX_MIGRATION_CELLS
        ),
    )

    collector.add_check(
        code="OUTPUT_SIZE",
        description=(
            "Migration remains within configured "
            "Excel and processing limits."
        ),
        failure_count=sum(
            not condition
            for condition in conditions
        ),
    )


# ==========================================================
# 18. RECORD ARRANGEMENT
# ==========================================================

def verify_record_arrangement(
    source: SourceData,
    template: TemplateData,
    result: GeneralMigrationResult,
    collector: ValidationCollector,
) -> None:

    collector.add_check(
        code="RECORD_COUNT",
        description=(
            "All original source records are retained."
        ),
        failure_count=abs(
            source.row_count - result.total_records
        ),
    )

    sequence_tracker = FailureTracker(
        "SOURCE_ROW_SEQUENCE"
    )

    destination_tracker = FailureTracker(
        "DESTINATION_ROW_SEQUENCE"
    )

    width_tracker = FailureTracker(
        "RECORD_WIDTH"
    )

    for index, actual_record in enumerate(
        result.records
    ):

        expected_row = (
            template.reference.data_start_row
            + index
        )

        if index >= source.row_count:

            sequence_tracker.record(
                "Unexpected additional migrated record.",
                source_excel_row=actual_record.source_excel_row,
                destination_excel_row=actual_record.destination_excel_row,
            )

        else:

            original_record = source.records[index]

            if (
                actual_record.source_excel_row
                != original_record.excel_row
            ):

                sequence_tracker.record(
                    "Source record sequence changed.",
                    source_excel_row=original_record.excel_row,
                    destination_excel_row=actual_record.destination_excel_row,
                )

        if (
            actual_record.destination_excel_row
            != expected_row
        ):

            destination_tracker.record(
                "Incorrect destination row position.",
                source_excel_row=actual_record.source_excel_row,
                destination_excel_row=actual_record.destination_excel_row,
            )

        if (
            actual_record.column_count
            != template.column_count
        ):

            width_tracker.record(
                "Incorrect migrated record width.",
                source_excel_row=actual_record.source_excel_row,
                destination_excel_row=actual_record.destination_excel_row,
            )

    sequence_tracker.publish(
        collector,
        "Source row sequence is preserved.",
    )

    destination_tracker.publish(
        collector,
        "Destination row positions are correct.",
    )

    width_tracker.publish(
        collector,
        "Every record has the required template width.",
    )


# ==========================================================
# 19. NUMERIC PRECISION WARNING COLLECTION
# ==========================================================

class NumericPrecisionTracker:
    """
    Count all precision-sensitive values.

    Aggregate them into a single warning instead of
    generating hundreds of blocking error findings.

    No confidential numeric values are displayed.
    """

    def __init__(self) -> None:

        self.count = 0
        self.affected_columns = {}

    def record(
        self,
        destination_excel_column: int,
    ) -> None:

        self.count += 1

        self.affected_columns[
            destination_excel_column
        ] = (
            self.affected_columns.get(
                destination_excel_column,
                0,
            ) + 1
        )

    def publish(
        self,
        collector: ValidationCollector,
    ) -> None:

        if self.count == 0:
            return

        displayed_columns = sorted(
            self.affected_columns.items()
        )[:10]

        details = "; ".join(
            f"Column {column}: {count:,} cell(s)"
            for column, count in displayed_columns
        )

        omitted_columns = (
            len(self.affected_columns)
            - len(displayed_columns)
        )

        if omitted_columns > 0:

            details += (
                f"; {omitted_columns:,} additional column(s)"
            )

        collector.findings.append(
            ValidationFinding(
                severity=ValidationSeverity.WARNING,
                code=NUMERIC_PRECISION_WARNING_CODE,
                message=(
                    f"{self.count:,} numeric cell(s) require "
                    "lossless Excel representation review. "
                    "All original values are retained "
                    "unchanged in memory. "
                    f"Affected destination columns: {details}."
                ),
                recommendation=(
                    "Preserve every digit during export. "
                    "Where ordinary Excel numbers cannot "
                    "retain the value, use verified text "
                    "representation and report the conversion. "
                    "Confirm ERPNext field compatibility."
                ),
            )
        )


# ==========================================================
# 20. INDEPENDENT CELL-BY-CELL VERIFICATION
# ==========================================================

def verify_migrated_cells(
    source: SourceData,
    template: TemplateData,
    fresh_plan,
    result: GeneralMigrationResult,
    collector: ValidationCollector,
) -> None:

    codes = (
        "MAPPED_CELL_VALUES",
        "UNMAPPED_CELL_VALUES",
        "BLANK_CELL_POSITIONS",
        "CELL_DATA_TYPES",
        "CELL_NUMBER_FORMATS",
        "EXCEL_VALUE_SAFETY",
    )

    trackers = {
        code: FailureTracker(code)
        for code in codes
    }

    descriptions = {
        "MAPPED_CELL_VALUES":
            "All mapped cell values match their source.",

        "UNMAPPED_CELL_VALUES":
            "Unresolved template columns remain blank.",

        "BLANK_CELL_POSITIONS":
            "Original blank cell positions are preserved.",

        "CELL_DATA_TYPES":
            "Original in-memory cell data types are preserved.",

        "CELL_NUMBER_FORMATS":
            "Mapped source number-format metadata is retained.",

        "EXCEL_VALUE_SAFETY":
            "Values satisfy critical Excel safety requirements.",
    }

    numeric_tracker = NumericPrecisionTracker()

    source_positions = {
        column.excel_column: index
        for index, column in enumerate(source.columns)
    }

    destination_positions = {
        relationship.destination_column.excel_column: index

        for index, relationship in enumerate(
            result.mapping_plan.columns
        )
    }

    expected_positions = []

    for relationship in fresh_plan.columns:

        source_column = (
            relationship.source_column
            if relationship.is_mapped
            else None
        )

        source_position = (
            source_positions.get(
                source_column.excel_column
            )
            if source_column is not None
            else None
        )

        expected_positions.append(
            (
                relationship.destination_column,
                source_column,
                source_position,
            )
        )

    for index, original_record in enumerate(
        source.records
    ):

        expected_destination_row = (
            template.reference.data_start_row
            + index
        )

        if index >= result.total_records:

            for tracker in trackers.values():

                tracker.record(
                    "Expected migrated record is missing.",
                    source_excel_row=original_record.excel_row,
                    destination_excel_row=(
                        expected_destination_row
                        if expected_destination_row <= EXCEL_MAX_ROWS
                        else None
                    ),
                )

            continue

        actual_record = result.records[index]

        for (
            destination_column,
            source_column,
            source_position,
        ) in expected_positions:

            destination_position = (
                destination_positions.get(
                    destination_column.excel_column
                )
            )

            coordinates = {
                "source_excel_row":
                    original_record.excel_row,

                "source_excel_column": (
                    source_column.excel_column
                    if source_column is not None
                    else None
                ),

                "destination_excel_row":
                    actual_record.destination_excel_row,

                "destination_excel_column":
                    destination_column.excel_column,
            }

            if (
                destination_position is None
                or destination_position
                >= actual_record.column_count
            ):

                for tracker in trackers.values():

                    tracker.record(
                        "Expected destination cell is missing.",
                        **coordinates,
                    )

                continue

            actual_cell = actual_record.cells[
                destination_position
            ]

            if source_position is None:

                if (
                    not actual_cell.is_blank
                    or actual_cell.value is not None
                ):

                    trackers[
                        "UNMAPPED_CELL_VALUES"
                    ].record(
                        "Unmapped column contains data.",
                        **coordinates,
                    )

                    trackers[
                        "BLANK_CELL_POSITIONS"
                    ].record(
                        "Expected blank cell contains data.",
                        **coordinates,
                    )

            else:

                expected_cell = original_record.cells[
                    source_position
                ]

                if not strict_values_equal(
                    expected_cell.value,
                    actual_cell.value,
                ):

                    trackers[
                        "MAPPED_CELL_VALUES"
                    ].record(
                        "Migrated value differs from source.",
                        **coordinates,
                    )

                if (
                    expected_cell.is_blank
                    != actual_cell.is_blank
                ):

                    trackers[
                        "BLANK_CELL_POSITIONS"
                    ].record(
                        "Original blank position changed.",
                        **coordinates,
                    )

                if (
                    type(expected_cell.value)
                    is not type(actual_cell.value)
                    or expected_cell.kind != actual_cell.kind
                ):

                    trackers[
                        "CELL_DATA_TYPES"
                    ].record(
                        "Original cell data type changed.",
                        **coordinates,
                    )

                if (
                    expected_cell.number_format
                    != actual_cell.number_format
                ):

                    trackers[
                        "CELL_NUMBER_FORMATS"
                    ].record(
                        "Source number-format metadata changed.",
                        **coordinates,
                    )

            safety_error = get_excel_cell_error(
                actual_cell
            )

            if safety_error is not None:

                trackers[
                    "EXCEL_VALUE_SAFETY"
                ].record(
                    safety_error,
                    **coordinates,
                )

            elif numeric_requires_lossless_text(
                actual_cell.value
            ):

                numeric_tracker.record(
                    destination_column.excel_column
                )

    for code, tracker in trackers.items():

        tracker.publish(
            collector,
            descriptions[code],
        )

    numeric_tracker.publish(collector)


# ==========================================================
# 21. PROCESSING FINDINGS
# ==========================================================

def rebuild_processing_findings(
    source: SourceData,
    result: GeneralMigrationResult,
) -> tuple[ValidationFinding, ...]:

    findings = []

    blank_source_rows = sum(
        all(
            cell.is_blank
            for cell in record.cells
        )
        for record in source.records
    )

    if blank_source_rows:

        findings.append(
            ValidationFinding(
                severity=ValidationSeverity.WARNING,
                code="BLANK_SOURCE_ROWS_RETAINED",
                message=(
                    f"{blank_source_rows:,} completely "
                    "blank source row(s) were retained."
                ),
                recommendation=(
                    "Review blank rows before importing "
                    "the final file into ERPNext."
                ),
            )
        )

    empty_migrated_records = sum(
        (
            not all(
                cell.is_blank
                for cell in original.cells
            )
            and all(
                cell.is_blank
                for cell in migrated.cells
            )
        )

        for original, migrated in zip(
            source.records,
            result.records,
        )
    )

    if empty_migrated_records:

        findings.append(
            ValidationFinding(
                severity=ValidationSeverity.WARNING,
                code="EMPTY_MIGRATED_RECORDS",
                message=(
                    f"{empty_migrated_records:,} nonblank "
                    "source record(s) produced completely "
                    "blank output rows."
                ),
                recommendation=(
                    "Review source values and column mappings."
                ),
            )
        )

    return tuple(findings)


# ==========================================================
# 22. MAIN INTEGRITY VALIDATION
# ==========================================================

def validate_general_migration(
    source: SourceData,
    template: TemplateData,
    mapping: MappingData,
    config: GeneralMigrationConfig,
    result: GeneralMigrationResult,
) -> IntegrityReport:

    validate_integrity_inputs(
        source,
        template,
        mapping,
        config,
        result,
    )

    collector = ValidationCollector()

    verify_workbook_references(
        source, template, mapping, result, collector
    )

    fresh_plan = verify_mapping_authorization(
        source, template, mapping, config, result, collector
    )

    verify_template_structure(
        template, result, collector
    )

    verify_template_data_protection(
        template, config, collector
    )

    verify_output_size(
        source, template, result, collector
    )

    verify_record_arrangement(
        source, template, result, collector
    )

    verify_migrated_cells(
        source, template, fresh_plan, result, collector
    )

    collector.findings.extend(
        rebuild_processing_findings(
            source,
            result,
        )
    )

    report = collector.build_report()

    actual_check_codes = tuple(
        check.code
        for check in report.checks
    )

    if actual_check_codes != REQUIRED_INTEGRITY_CHECKS:

        raise MigrationIntegrityError(
            "Required integrity checks were not completed."
        )

    return report


# ==========================================================
# 23. ATTACH FRESH INTEGRITY REPORT
# ==========================================================

def verify_general_migration_result(
    source: SourceData,
    template: TemplateData,
    mapping: MappingData,
    config: GeneralMigrationConfig,
    result: GeneralMigrationResult,
) -> GeneralMigrationResult:

    report = validate_general_migration(
        source,
        template,
        mapping,
        config,
        result,
    )

    reconstructed_codes = {
        "BLANK_SOURCE_ROWS_RETAINED",
        "EMPTY_MIGRATED_RECORDS",
        NUMERIC_PRECISION_WARNING_CODE,
    }

    retained_findings = tuple(
        finding
        for finding in result.findings

        if (
            finding.code not in reconstructed_codes
            or finding.severity == ValidationSeverity.ERROR
        )
    )

    return replace(
        result,
        integrity_report=report,
        findings=retained_findings,
    )


# ==========================================================
# 24. EXPORT AUTHORIZATION
# ==========================================================

def authorize_general_migration_export(
    source: SourceData,
    template: TemplateData,
    mapping: MappingData,
    config: GeneralMigrationConfig,
    result: GeneralMigrationResult,
    warnings_acknowledged: bool = False,
) -> GeneralMigrationResult:

    if type(warnings_acknowledged) is not bool:

        raise MigrationIntegrityError(
            "Warning acknowledgement must be boolean."
        )

    verified_result = verify_general_migration_result(
        source,
        template,
        mapping,
        config,
        result,
    )

    if not verified_result.can_export:

        raise MigrationIntegrityError(
            "Migration failed critical integrity "
            "verification. Export is blocked."
        )

    if (
        verified_result.warning_count > 0
        and not warnings_acknowledged
    ):

        raise MigrationIntegrityError(
            "Review and acknowledge validation "
            "warnings before export."
        )

    return verified_result


# ==========================================================
# 25. INTEGRITY SUMMARY
# ==========================================================

def get_integrity_summary(
    report: IntegrityReport,
) -> dict[str, object]:

    if not isinstance(report, IntegrityReport):

        raise MigrationIntegrityError(
            "Invalid integrity report."
        )

    errors = sum(
        finding.severity == ValidationSeverity.ERROR
        for finding in report.findings
    )

    warnings = sum(
        finding.severity == ValidationSeverity.WARNING
        for finding in report.findings
    )

    information = sum(
        finding.severity == ValidationSeverity.INFO
        for finding in report.findings
    )

    return {
        "validator_version": VALIDATOR_VERSION,

        "verification_completed":
            report.verification_completed,

        "total_checks":
            report.total_checks,

        "passed_checks":
            report.passed_checks,

        "failed_checks":
            report.failed_checks,

        "error_findings":
            errors,

        "warning_findings":
            warnings,

        "information_findings":
            information,

        "integrity_verified":
            report.integrity_verified,
    }


# ==========================================================
# 26. INTEGRITY CHECK PREVIEW
# ==========================================================

def get_integrity_check_preview(
    report: IntegrityReport,
) -> tuple[dict[str, object], ...]:

    if not isinstance(report, IntegrityReport):

        raise MigrationIntegrityError(
            "Invalid integrity report."
        )

    return tuple(
        {
            "Check Code": check.code,
            "Description": check.description,

            "Status": (
                "Passed"
                if check.passed
                else "Failed"
            ),

            "Critical": check.critical,
            "Details": check.details,
        }

        for check in report.checks
    )


# ==========================================================
# 27. INTEGRITY FINDINGS PREVIEW
# ==========================================================

def get_integrity_findings_preview(
    report: IntegrityReport,
) -> tuple[dict[str, object], ...]:

    if not isinstance(report, IntegrityReport):

        raise MigrationIntegrityError(
            "Invalid integrity report."
        )

    return tuple(
        {
            "Severity": finding.severity.value,
            "Code": finding.code,
            "Message": finding.message,

            "Source Excel Row":
                finding.source_excel_row,

            "Source Excel Column":
                finding.source_excel_column,

            "Destination Excel Row":
                finding.destination_excel_row,

            "Destination Excel Column":
                finding.destination_excel_column,

            "Recommendation":
                finding.recommendation,
        }

        for finding in report.findings
    )
