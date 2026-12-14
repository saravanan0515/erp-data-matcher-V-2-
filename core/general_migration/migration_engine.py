
"""
ERP Data Migration Assistant - General Migration Engine.

Responsibilities:
    - Build and authorize the column mapping plan.
    - Transfer legacy ERP data into ERPNext template order.
    - Preserve source row order and record alignment.
    - Preserve blank cells and unmapped template columns.
    - Preserve supported original cell values and types.
    - Prevent unsafe formula and Excel error transfers.
    - Enforce output size limits.
    - Produce an immutable migration result.

This module does not:
    - Modify original uploaded workbooks.
    - Generate Excel files.
    - Automatically sort or remove duplicate records.
    - Perform fuzzy matching.
    - Authorize final Excel export.
    - Store migration data permanently.
    - Modify existing Target Migration components.
"""

from __future__ import annotations

import math

from decimal import Decimal

from core.general_migration.models import (
    EXCEL_MAX_ROWS,
    EXCEL_MAX_COLUMNS,
    CellData,
    CellKind,
    ColumnMappingPlan,
    GeneralMigrationConfig,
    GeneralMigrationError,
    GeneralMigrationResult,
    IntegrityReport,
    MappingData,
    MigratedRecord,
    SourceData,
    SourceRecord,
    TemplateData,
    ValidationFinding,
    ValidationSeverity,
)

from core.general_migration.column_mapper import (
    authorize_mapping_plan,
    build_column_mapping_plan,
    verify_mapping_plan_structure,
)


# ==========================================================
# 1. CONSTANTS
# ==========================================================

MIGRATION_ENGINE_VERSION = "1.0.0"

MAX_MIGRATION_RECORDS = 250_000

MAX_MIGRATION_CELLS = 5_000_000

BLANK_CELL = CellData(
    value=None,
    kind=CellKind.BLANK,
)


# ==========================================================
# 2. EXCEPTION
# ==========================================================

class MigrationProcessingError(GeneralMigrationError):
    """Raised when General Migration cannot proceed safely."""


# ==========================================================
# 3. INPUT VALIDATION
# ==========================================================

def validate_migration_inputs(
    source: SourceData,
    template: TemplateData,
    mapping: MappingData,
    config: GeneralMigrationConfig,
) -> None:

    if not isinstance(source, SourceData):

        raise MigrationProcessingError(
            "Invalid General Migration source data."
        )

    if not isinstance(template, TemplateData):

        raise MigrationProcessingError(
            "Invalid ERPNext template data."
        )

    if not isinstance(mapping, MappingData):

        raise MigrationProcessingError(
            "Invalid column mapping data."
        )

    if not isinstance(
        config,
        GeneralMigrationConfig,
    ):

        raise MigrationProcessingError(
            "Invalid General Migration configuration."
        )

    if source.row_count == 0:

        raise MigrationProcessingError(
            "Source workbook contains no records."
        )

    if template.has_existing_data:

        raise MigrationProcessingError(
            "ERPNext template contains existing data. "
            "Use an empty import template."
        )

    if config.overwrite_existing_template_data:

        raise MigrationProcessingError(
            "Template overwrite mode is not supported."
        )


# ==========================================================
# 4. OUTPUT SIZE VALIDATION
# ==========================================================

def validate_output_size(
    source: SourceData,
    template: TemplateData,
) -> None:

    total_records = source.row_count

    total_columns = template.column_count

    final_row = (
        template.reference.data_start_row
        + total_records
        - 1
    )

    if total_records > MAX_MIGRATION_RECORDS:

        raise MigrationProcessingError(
            "Migration exceeds the configured "
            "250,000-record safety limit."
        )

    if final_row > EXCEL_MAX_ROWS:

        raise MigrationProcessingError(
            "Migrated records would exceed Excel's "
            "maximum worksheet row limit."
        )

    if (
        template.columns[-1].excel_column
        > EXCEL_MAX_COLUMNS
    ):

        raise MigrationProcessingError(
            "Template exceeds Excel's "
            "maximum column limit."
        )

    # Use physical worksheet width instead of only
    # counting represented template columns.

    physical_width = (
        template.columns[-1].excel_column
    )

    total_cells = (
        total_records * physical_width
    )

    if total_cells > MAX_MIGRATION_CELLS:

        raise MigrationProcessingError(
            "Migration exceeds the configured "
            "5-million-cell output safety limit."
        )


# ==========================================================
# 5. SOURCE POSITION INDEX
# ==========================================================

def build_source_position_index(
    source: SourceData,
) -> dict[int, int]:
    """
    Map physical Excel column numbers to tuple indexes.

    Physical Excel columns are one-based.
    Python tuple indexes are zero-based.

    Do not assume physical column number minus one
    always equals its position in the model.
    """

    return {
        column.excel_column: index
        for index, column in enumerate(
            source.columns
        )
    }


# ==========================================================
# 6. TRANSFER POSITION PLAN
# ==========================================================

def build_transfer_positions(
    source: SourceData,
    template: TemplateData,
    plan: ColumnMappingPlan,
) -> tuple[int | None, ...]:
    """
    Create a source position for every template column.

    None represents a destination column that must
    remain blank.

    The returned tuple always follows template order.
    """

    verify_mapping_plan_structure(
        plan,
        source,
        template,
    )

    authorize_mapping_plan(plan)

    source_positions = (
        build_source_position_index(source)
    )

    transfer_positions = []

    for relationship in plan.columns:

        if not relationship.is_mapped:

            transfer_positions.append(None)

            continue

        source_column = (
            relationship.source_column
        )

        if source_column is None:

            raise MigrationProcessingError(
                "Mapped relationship has no source column."
            )

        position = source_positions.get(
            source_column.excel_column
        )

        if position is None:

            raise MigrationProcessingError(
                "Mapped source position does not exist."
            )

        transfer_positions.append(position)

    if len(transfer_positions) != (
        template.column_count
    ):

        raise MigrationProcessingError(
            "Transfer positions do not match "
            "the ERPNext template width."
        )

    return tuple(transfer_positions)


# ==========================================================
# 7. CELL TRANSFER SAFETY
# ==========================================================

def validate_transfer_cell(
    cell: CellData,
    source_excel_row: int,
    source_excel_column: int,
) -> None:
    """
    Reject unsafe values from mapped source columns.

    Errors include coordinates only, rather than
    confidential source values.
    """

    address = (
        f"source row {source_excel_row}, "
        f"column {source_excel_column}"
    )

    if cell.kind == CellKind.FORMULA:

        raise MigrationProcessingError(
            f"Formula detected at {address}. "
            "Convert the formula to its verified "
            "value before migration."
        )

    if cell.kind == CellKind.ERROR:

        raise MigrationProcessingError(
            f"Excel error detected at {address}. "
            "Correct the source value before migration."
        )

    if isinstance(cell.value, float):

        if not math.isfinite(cell.value):

            raise MigrationProcessingError(
                f"Non-finite numeric value at {address}."
            )

    if isinstance(cell.value, Decimal):

        if not cell.value.is_finite():

            raise MigrationProcessingError(
                f"Non-finite decimal value at {address}."
            )


# ==========================================================
# 8. PREFLIGHT MAPPED SOURCE VALUES
# ==========================================================

def validate_mapped_source_values(
    source: SourceData,
    transfer_positions: tuple[int | None, ...],
) -> None:
    """
    Validate every source cell that will be transferred.

    Unused source columns are not included.

    Reused source columns are checked only once
    per source record.
    """

    used_positions = tuple(
        sorted({
            position
            for position in transfer_positions
            if position is not None
        })
    )

    for position in used_positions:

        if (
            type(position) is not int
            or not 0 <= position < source.column_count
        ):

            raise MigrationProcessingError(
                "Invalid mapped source position."
            )

    for record in source.records:

        for position in used_positions:

            source_column = source.columns[
                position
            ]

            cell = record.cells[position]

            validate_transfer_cell(
                cell,
                record.excel_row,
                source_column.excel_column,
            )


# ==========================================================
# 9. TRANSFER ONE SOURCE RECORD
# ==========================================================

def transfer_source_record(
    record: SourceRecord,
    destination_excel_row: int,
    transfer_positions: tuple[int | None, ...],
) -> MigratedRecord:
    """
    Transfer one complete source record.

    All destination values are fetched from the
    same original source row.

    CellData objects are immutable, so transferring
    references cannot alter the original source.
    """

    destination_cells = []

    for position in transfer_positions:

        if position is None:

            destination_cells.append(
                BLANK_CELL
            )

            continue

        if (
            type(position) is not int
            or not 0 <= position < record.column_count
        ):

            raise MigrationProcessingError(
                "Source record does not contain "
                "the required cell position."
            )

        original_cell = record.cells[
            position
        ]

        if original_cell.is_protected:

            raise MigrationProcessingError(
                "Protected source cell cannot "
                "be transferred."
            )

        destination_cells.append(
            original_cell
        )

    return MigratedRecord(
        source_excel_row=record.excel_row,
        destination_excel_row=destination_excel_row,
        cells=tuple(destination_cells),
    )


# ==========================================================
# 10. TRANSFER ALL SOURCE RECORDS
# ==========================================================

def transfer_all_records(
    source: SourceData,
    template: TemplateData,
    transfer_positions: tuple[int | None, ...],
) -> tuple[MigratedRecord, ...]:
    """
    Preserve source record order.

    Destination rows begin at the configured
    ERPNext template data start row.

    No sorting, filtering or deduplication occurs.
    """

    records = []

    for index, record in enumerate(
        source.records
    ):

        destination_excel_row = (
            template.reference.data_start_row
            + index
        )

        migrated_record = (
            transfer_source_record(
                record,
                destination_excel_row,
                transfer_positions,
            )
        )

        records.append(
            migrated_record
        )

    return tuple(records)


# ==========================================================
# 11. PROCESSING STRUCTURE VERIFICATION
# ==========================================================

def verify_processing_structure(
    source: SourceData,
    template: TemplateData,
    plan: ColumnMappingPlan,
    records: tuple[MigratedRecord, ...],
) -> None:
    """
    Perform initial structural checks.

    These checks do not replace the independent
    integrity validator or serialized Excel checks.
    """

    if len(records) != source.row_count:

        raise MigrationProcessingError(
            "Migrated record count does not match "
            "the original source record count."
        )

    if plan.total_columns != (
        template.column_count
    ):

        raise MigrationProcessingError(
            "Migrated column count does not match "
            "the ERPNext template."
        )

    expected_columns = template.columns

    actual_columns = tuple(
        relationship.destination_column
        for relationship in plan.columns
    )

    if actual_columns != expected_columns:

        raise MigrationProcessingError(
            "ERPNext template column order changed."
        )

    for index, (original, migrated) in enumerate(
        zip(
            source.records,
            records,
            strict=True,
        )
    ):

        if migrated.source_excel_row != (
            original.excel_row
        ):

            raise MigrationProcessingError(
                "Source record order changed "
                "during migration."
            )

        expected_destination_row = (
            template.reference.data_start_row
            + index
        )

        if migrated.destination_excel_row != (
            expected_destination_row
        ):

            raise MigrationProcessingError(
                "Destination row sequence is invalid."
            )

        if migrated.column_count != (
            template.column_count
        ):

            raise MigrationProcessingError(
                "Migrated record width is invalid."
            )

        for cell, relationship in zip(
            migrated.cells,
            plan.columns,
            strict=True,
        ):

            if (
                not relationship.is_mapped
                and not cell.is_blank
            ):

                raise MigrationProcessingError(
                    "Unmapped template column "
                    "contains unexpected data."
                )


# ==========================================================
# 12. PROCESSING FINDINGS
# ==========================================================

def build_processing_findings(
    source: SourceData,
    records: tuple[MigratedRecord, ...],
) -> tuple[ValidationFinding, ...]:
    """
    Record relevant processing findings.

    Do not aggregate thousands of row references
    into a single report cell.
    """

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
                    f"{blank_source_rows} completely "
                    "blank source row(s) were retained."
                ),
                recommendation=(
                    "Review blank rows before importing "
                    "the final file into ERPNext."
                ),
            )
        )

    blank_output_rows = sum(
        all(
            cell.is_blank
            for cell in record.cells
        )
        for record in records
    )

    if blank_output_rows > blank_source_rows:

        findings.append(
            ValidationFinding(
                severity=ValidationSeverity.WARNING,
                code="EMPTY_MIGRATED_RECORDS",
                message=(
                    f"{blank_output_rows - blank_source_rows} "
                    "nonblank source record(s) produced "
                    "completely blank output rows."
                ),
                recommendation=(
                    "Review source values and column mappings."
                ),
            )
        )

    findings.append(
        ValidationFinding(
            severity=ValidationSeverity.INFO,
            code="SOURCE_ORDER_RETAINED",
            message=(
                "Source record sequence was retained "
                "without sorting or deduplication."
            ),
        )
    )

    findings.append(
        ValidationFinding(
            severity=ValidationSeverity.INFO,
            code="TEMPLATE_ORDER_RETAINED",
            message=(
                "Migrated values follow the "
                "ERPNext template column order."
            ),
        )
    )

    return tuple(findings)


# ==========================================================
# 13. MAIN GENERAL MIGRATION ENGINE
# ==========================================================

def execute_general_migration(
    source: SourceData,
    template: TemplateData,
    mapping: MappingData,
    config: GeneralMigrationConfig,
) -> GeneralMigrationResult:
    """
    Execute the complete in-memory data migration.

    Workflow:
        1. Validate input models.
        2. Validate output size.
        3. Build a fresh mapping plan.
        4. Authorize column relationships.
        5. Resolve physical source positions.
        6. Validate all mapped source values.
        7. Transfer records in source order.
        8. Check output structure.
        9. Return an unverified migration result.

    Final export must remain unauthorized until
    independent integrity verification is complete.
    """

    validate_migration_inputs(
        source,
        template,
        mapping,
        config,
    )

    validate_output_size(
        source,
        template,
    )

    # Always build a fresh mapping plan instead
    # of accepting a potentially stale UI plan.

    plan = build_column_mapping_plan(
        source,
        template,
        mapping,
        config,
    )

    authorize_mapping_plan(plan)

    transfer_positions = (
        build_transfer_positions(
            source,
            template,
            plan,
        )
    )

    # Complete validation before constructing
    # any migrated output records.

    validate_mapped_source_values(
        source,
        transfer_positions,
    )

    records = transfer_all_records(
        source,
        template,
        transfer_positions,
    )

    verify_processing_structure(
        source,
        template,
        plan,
        records,
    )

    findings = build_processing_findings(
        source,
        records,
    )

    result = GeneralMigrationResult(
        source_reference=source.reference,
        template_reference=template.reference,
        mapping_reference=mapping.reference,
        mapping_plan=plan,
        records=records,
        integrity_report=IntegrityReport(),
        findings=findings,
    )

    # Fail closed if an unverified result is
    # somehow marked as eligible for export.

    if result.can_export:

        raise MigrationProcessingError(
            "Unverified migration result "
            "cannot authorize export."
        )

    return result


# ==========================================================
# 14. MIGRATION PREVIEW
# ==========================================================

def get_migration_preview(
    result: GeneralMigrationResult,
    limit: int = 20,
) -> tuple[tuple, ...]:
    """
    Return preview rows in exact template order.

    Duplicate template headers are supported
    because rows are tuples, not dictionaries.

    This preview includes temporary source data.
    It must not be written to permanent logs.
    """

    if not isinstance(
        result,
        GeneralMigrationResult,
    ):

        raise MigrationProcessingError(
            "Invalid General Migration result."
        )

    if (
        type(limit) is not int
        or limit < 1
        or limit > 1000
    ):

        raise MigrationProcessingError(
            "Preview limit must be between 1 and 1000."
        )

    return tuple(
        tuple(
            cell.value
            for cell in record.cells
        )
        for record in result.records[:limit]
    )


# ==========================================================
# 15. OUTPUT COLUMN HEADERS
# ==========================================================

def get_migration_headers(
    result: GeneralMigrationResult,
) -> tuple[str, ...]:

    if not isinstance(
        result,
        GeneralMigrationResult,
    ):

        raise MigrationProcessingError(
            "Invalid General Migration result."
        )

    return tuple(
        relationship.destination_column.name
        for relationship in result.mapping_plan.columns
    )


# ==========================================================
# 16. MIGRATION SUMMARY
# ==========================================================

def get_migration_summary(
    result: GeneralMigrationResult,
) -> dict[str, object]:

    if not isinstance(
        result,
        GeneralMigrationResult,
    ):

        raise MigrationProcessingError(
            "Invalid General Migration result."
        )

    summary = result.summary()

    total_mapped_cells = (
        result.total_records
        * result.mapped_columns
    )

    summary.update({
        "engine_version":
            MIGRATION_ENGINE_VERSION,

        "total_mapped_cells":
            total_mapped_cells,

        "blank_mapped_cells":
            total_mapped_cells
            - result.populated_cells,

        "unresolved_template_cells":
            result.total_records
            * result.unmapped_columns,

        "source_header_row":
            result.source_reference.header_row,

        "template_header_row":
            result.template_reference.header_row,

        "template_data_start_row":
            result.template_reference.data_start_row,

        "first_source_excel_row":
            (
                result.records[0].source_excel_row
                if result.records
                else None
            ),

        "last_source_excel_row":
            (
                result.records[-1].source_excel_row
                if result.records
                else None
            ),

        "first_destination_excel_row":
            (
                result.records[0].destination_excel_row
                if result.records
                else None
            ),

        "last_destination_excel_row":
            (
                result.records[-1].destination_excel_row
                if result.records
                else None
            ),
    })

    return summary
