
"""
ERP Data Migration Assistant - General Migration Column Mapper.

Responsibilities:
    - Resolve explicit source-to-template column relationships.
    - Preserve ERPNext template column order.
    - Identify unmapped and missing source columns.
    - Detect duplicate and ambiguous column headers.
    - Prevent conflicting column assignments.
    - Generate an ordered column mapping plan.
    - Provide validation findings before migration.

This module does not:
    - Transfer actual data.
    - Modify uploaded workbooks.
    - Perform fuzzy matching.
    - Store data permanently.
    - Modify existing Target Migration components.
"""

from __future__ import annotations

from collections import defaultdict
from dataclasses import dataclass

from core.general_migration.models import (
    ColumnDefinition,
    ColumnMapping,
    ColumnMappingPlan,
    GeneralMigrationConfig,
    GeneralMigrationError,
    MappingData,
    MappingStatus,
    ResolvedColumnMapping,
    SourceData,
    TemplateData,
    ValidationFinding,
    ValidationSeverity,
)


# ==========================================================
# 1. CONSTANTS
# ==========================================================

COLUMN_MAPPER_VERSION = "1.0.0"


# ==========================================================
# 2. EXCEPTION
# ==========================================================

class ColumnMappingError(GeneralMigrationError):
    """Raised when a column mapping cannot be processed."""


# ==========================================================
# 3. COLUMN RESOLUTION MODEL
# ==========================================================

@dataclass(frozen=True, slots=True)
class ColumnResolution:

    column: ColumnDefinition | None

    status: MappingStatus

    details: str = ""

    @property
    def resolved(self) -> bool:

        return (
            self.column is not None
            and self.status == MappingStatus.MAPPED
        )


# ==========================================================
# 4. INTERNAL MAPPING CANDIDATE
# ==========================================================

@dataclass(frozen=True, slots=True)
class MappingCandidate:

    mapping: ColumnMapping

    source_resolution: ColumnResolution


# ==========================================================
# 5. HEADER NORMALIZATION
# ==========================================================

def normalize_header(
    value: str,
    config: GeneralMigrationConfig,
) -> str:
    """
    Normalize headers only according to explicit settings.

    Default behaviour:
        - Case sensitive.
        - No whitespace trimming.
        - No fuzzy matching.
    """

    if not isinstance(value, str):

        raise ColumnMappingError(
            "Column reference must contain text."
        )

    if config.trim_header_whitespace:

        value = value.strip()

    if not config.case_sensitive_headers:

        value = value.casefold()

    return value


# ==========================================================
# 6. BLANK HEADER CHECK
# ==========================================================

def is_blank_reference(value: str) -> bool:

    return not value.strip()


# ==========================================================
# 7. BUILD HEADER INDEX
# ==========================================================

def build_header_index(
    columns: tuple[ColumnDefinition, ...],
    config: GeneralMigrationConfig,
) -> dict[str, tuple[ColumnDefinition, ...]]:
    """
    Build a header index without losing duplicate positions.
    """

    index = defaultdict(list)

    for column in columns:

        if is_blank_reference(column.name):

            continue

        key = normalize_header(
            column.name,
            config,
        )

        index[key].append(column)

    return {
        key: tuple(values)
        for key, values in index.items()
    }


# ==========================================================
# 8. BUILD PHYSICAL POSITION INDEX
# ==========================================================

def build_position_index(
    columns: tuple[ColumnDefinition, ...],
) -> dict[int, ColumnDefinition]:

    return {
        column.excel_column: column
        for column in columns
    }


# ==========================================================
# 9. RESOLVE A COLUMN REFERENCE
# ==========================================================

def resolve_column_reference(
    column_name: str,
    excel_column: int | None,
    header_index: dict[
        str,
        tuple[ColumnDefinition, ...],
    ],
    position_index: dict[int, ColumnDefinition],
    config: GeneralMigrationConfig,
    missing_status: MappingStatus,
    ambiguous_status: MappingStatus,
) -> ColumnResolution:
    """
    Resolve a column by its header or explicit position.

    When a position is supplied, the header must also
    agree with the column at that position.
    """

    if is_blank_reference(column_name):

        if excel_column is not None:

            return ColumnResolution(
                None,
                MappingStatus.INVALID,
                "A physical column position requires "
                "a valid header reference.",
            )

        return ColumnResolution(
            None,
            MappingStatus.UNMAPPED,
            "No column reference was supplied.",
        )

    normalized = normalize_header(
        column_name,
        config,
    )

    # Explicit position takes precedence, but it must
    # agree with the supplied column name.

    if excel_column is not None:

        column = position_index.get(
            excel_column
        )

        if column is None:

            return ColumnResolution(
                None,
                MappingStatus.INVALID,
                "Specified physical column position "
                "does not exist.",
            )

        if (
            normalize_header(
                column.name,
                config,
            )
            != normalized
        ):

            return ColumnResolution(
                None,
                MappingStatus.INVALID,
                "Column header does not agree with "
                "the specified physical position.",
            )

        return ColumnResolution(
            column,
            MappingStatus.MAPPED,
            "Resolved using explicit column position.",
        )

    matches = header_index.get(
        normalized,
        (),
    )

    if not matches:

        return ColumnResolution(
            None,
            missing_status,
            "Referenced column does not exist.",
        )

    if len(matches) > 1:

        return ColumnResolution(
            None,
            ambiguous_status,
            "Multiple columns have the same matching "
            "header. An explicit physical position "
            "is required.",
        )

    return ColumnResolution(
        matches[0],
        MappingStatus.MAPPED,
        "Column header matched successfully.",
    )


# ==========================================================
# 10. INPUT VALIDATION
# ==========================================================

def validate_mapping_inputs(
    source: SourceData,
    template: TemplateData,
    mapping: MappingData,
    config: GeneralMigrationConfig,
) -> None:

    if not isinstance(source, SourceData):

        raise ColumnMappingError(
            "Invalid General Migration source data."
        )

    if not isinstance(template, TemplateData):

        raise ColumnMappingError(
            "Invalid ERPNext template data."
        )

    if not isinstance(mapping, MappingData):

        raise ColumnMappingError(
            "Invalid column mapping data."
        )

    if not isinstance(
        config,
        GeneralMigrationConfig,
    ):

        raise ColumnMappingError(
            "Invalid General Migration configuration."
        )


# ==========================================================
# 11. CREATE VALIDATION FINDING
# ==========================================================

def create_finding(
    severity: ValidationSeverity,
    code: str,
    message: str,
    destination_column: ColumnDefinition | None = None,
    source_column: ColumnDefinition | None = None,
    recommendation: str = "",
) -> ValidationFinding:

    return ValidationFinding(
        severity=severity,
        code=code,
        message=message,
        source_excel_column=(
            source_column.excel_column
            if source_column is not None
            else None
        ),
        destination_excel_column=(
            destination_column.excel_column
            if destination_column is not None
            else None
        ),
        recommendation=recommendation,
    )


# ==========================================================
# 12. CANDIDATE SIGNATURE
# ==========================================================

def candidate_signature(
    candidate: MappingCandidate,
    config: GeneralMigrationConfig,
) -> tuple:
    """
    Determine whether two relationships represent the
    same assignment.

    Resolved columns are compared by physical position.
    Unresolved references remain distinguishable.
    """

    resolution = candidate.source_resolution

    if resolution.resolved:

        return (
            MappingStatus.MAPPED,
            resolution.column.excel_column,
        )

    if resolution.status == MappingStatus.UNMAPPED:

        return (
            MappingStatus.UNMAPPED,
        )

    return (
        resolution.status,
        normalize_header(
            candidate.mapping.source_column_name,
            config,
        ),
        candidate.mapping.source_excel_column,
    )


# ==========================================================
# 13. RESOLVE TEMPLATE COLUMN ASSIGNMENT
# ==========================================================

def resolve_template_assignment(
    destination: ColumnDefinition,
    candidates: tuple[MappingCandidate, ...],
    config: GeneralMigrationConfig,
) -> tuple[
    ResolvedColumnMapping,
    tuple[ValidationFinding, ...],
]:
    """
    Resolve one ERPNext template column.

    Conflicting relationships are never resolved by
    choosing the first or last mapping row.
    """

    findings = []

    # No mapping relationship exists.

    if not candidates:

        resolved = ResolvedColumnMapping(
            destination_column=destination,
            source_column=None,
            status=MappingStatus.UNMAPPED,
            details=(
                "No mapping relationship supplied. "
                "Destination column will remain blank."
            ),
        )

        findings.append(
            create_finding(
                ValidationSeverity.INFO,
                "UNMAPPED_TEMPLATE_COLUMN",
                "Template column has no mapping.",
                destination_column=destination,
            )
        )

        return resolved, tuple(findings)

    mapping_rows = tuple(
        sorted(
            candidate.mapping.mapping_excel_row
            for candidate in candidates
        )
    )

    signatures = {
        candidate_signature(
            candidate,
            config,
        )
        for candidate in candidates
    }

    # Different relationships for the same destination
    # column must always block processing.

    if len(signatures) > 1:

        findings.append(
            create_finding(
                ValidationSeverity.ERROR,
                "CONFLICTING_COLUMN_MAPPING",
                "Multiple conflicting source assignments "
                "exist for the same template column.",
                destination_column=destination,
                recommendation=(
                    "Keep only one intended source "
                    "assignment for this column."
                ),
            )
        )

        return (
            ResolvedColumnMapping(
                destination_column=destination,
                source_column=None,
                status=MappingStatus.CONFLICTING,
                mapping_excel_rows=mapping_rows,
                details="Conflicting assignments detected.",
            ),
            tuple(findings),
        )

    # Identical repeated mapping relationships are safe.
    # Retain all original mapping row references.

    if len(candidates) > 1:

        findings.append(
            create_finding(
                ValidationSeverity.INFO,
                "DUPLICATE_IDENTICAL_MAPPING",
                "Identical repeated mapping relationships "
                "were consolidated.",
                destination_column=destination,
            )
        )

    candidate = candidates[0]

    resolution = candidate.source_resolution

    if resolution.resolved:

        return (
            ResolvedColumnMapping(
                destination_column=destination,
                source_column=resolution.column,
                status=MappingStatus.MAPPED,
                mapping_excel_rows=mapping_rows,
                details=resolution.details,
            ),
            tuple(findings),
        )

    # Explicitly blank source reference.

    if resolution.status == MappingStatus.UNMAPPED:

        findings.append(
            create_finding(
                ValidationSeverity.INFO,
                "EXPLICIT_UNMAPPED_COLUMN",
                "Mapping contains a blank source reference.",
                destination_column=destination,
            )
        )

    # Source column missing from the old workbook.

    elif resolution.status == MappingStatus.MISSING_SOURCE:

        severity = (
            ValidationSeverity.ERROR
            if config.block_missing_source_columns
            else ValidationSeverity.WARNING
        )

        findings.append(
            create_finding(
                severity,
                "MISSING_SOURCE_COLUMN",
                "Mapped source column does not exist. "
                "Destination column will remain blank "
                "if processing is permitted.",
                destination_column=destination,
                recommendation=(
                    "Verify the old ERP column reference."
                ),
            )
        )

    # Ambiguous source header.

    elif resolution.status == MappingStatus.AMBIGUOUS_SOURCE:

        findings.append(
            create_finding(
                ValidationSeverity.ERROR,
                "AMBIGUOUS_SOURCE_COLUMN",
                "Multiple source columns match "
                "the supplied header.",
                destination_column=destination,
                recommendation=(
                    "Use a unique source header or "
                    "an explicit physical column position."
                ),
            )
        )

    else:

        findings.append(
            create_finding(
                ValidationSeverity.ERROR,
                "INVALID_SOURCE_REFERENCE",
                "Source column reference is invalid.",
                destination_column=destination,
                recommendation=(
                    "Correct the source column reference."
                ),
            )
        )

    return (
        ResolvedColumnMapping(
            destination_column=destination,
            source_column=None,
            status=resolution.status,
            mapping_excel_rows=mapping_rows,
            details=resolution.details,
        ),
        tuple(findings),
    )


# ==========================================================
# 14. BUILD COLUMN MAPPING PLAN
# ==========================================================

def build_column_mapping_plan(
    source: SourceData,
    template: TemplateData,
    mapping: MappingData,
    config: GeneralMigrationConfig,
) -> ColumnMappingPlan:
    """
    Construct the complete mapping plan.

    Critical guarantees:
        - Every template column is retained.
        - Template column order is authoritative.
        - No source records are modified.
        - Missing source columns remain unresolved.
        - Ambiguous assignments block processing.
    """

    validate_mapping_inputs(
        source,
        template,
        mapping,
        config,
    )

    findings = []

    source_headers = build_header_index(
        source.columns,
        config,
    )

    template_headers = build_header_index(
        template.columns,
        config,
    )

    source_positions = build_position_index(
        source.columns
    )

    template_positions = build_position_index(
        template.columns
    )

    candidates_by_destination = defaultdict(list)

    # Track ambiguous template positions so they
    # cannot be mistaken for ordinary unmapped fields.

    ambiguous_destinations = defaultdict(set)

    # Existing template records are protected.
    # Overwrite support is deliberately deferred
    # until the migration and export engines are ready.

    if template.has_existing_data:

        findings.append(
            create_finding(
                ValidationSeverity.ERROR,
                "EXISTING_TEMPLATE_DATA",
                "ERPNext template contains existing data.",
                recommendation=(
                    "Use an empty ERPNext import template. "
                    "Existing data overwrite is not yet supported."
                ),
            )
        )

    # Process relationships from the mapping workbook.

    for relationship in mapping.mappings:

        destination_resolution = resolve_column_reference(
            column_name=(
                relationship.destination_column_name
            ),
            excel_column=(
                relationship.destination_excel_column
            ),
            header_index=template_headers,
            position_index=template_positions,
            config=config,
            missing_status=(
                MappingStatus.MISSING_DESTINATION
            ),
            ambiguous_status=(
                MappingStatus.AMBIGUOUS_DESTINATION
            ),
        )

        if not destination_resolution.resolved:

            # Entirely blank relationships are ignored.

            if (
                is_blank_reference(
                    relationship.source_column_name
                )
                and is_blank_reference(
                    relationship.destination_column_name
                )
                and relationship.source_excel_column is None
                and relationship.destination_excel_column is None
            ):

                continue

            mapping_row = (
                relationship.mapping_excel_row
            )

            if (
                destination_resolution.status
                == MappingStatus.AMBIGUOUS_DESTINATION
            ):

                key = normalize_header(
                    relationship.destination_column_name,
                    config,
                )

                for column in template_headers.get(
                    key,
                    (),
                ):

                    ambiguous_destinations[
                        column.excel_column
                    ].add(mapping_row)

                code = "AMBIGUOUS_TEMPLATE_COLUMN"

            elif (
                destination_resolution.status
                == MappingStatus.MISSING_DESTINATION
            ):

                code = "MISSING_TEMPLATE_COLUMN"

            else:

                code = "INVALID_TEMPLATE_REFERENCE"

            findings.append(
                create_finding(
                    ValidationSeverity.ERROR,
                    code,
                    (
                        f"Mapping workbook row {mapping_row}: "
                        f"{destination_resolution.details}"
                    ),
                    recommendation=(
                        "Correct the ERPNext template "
                        "column reference."
                    ),
                )
            )

            continue

        destination = destination_resolution.column

        source_resolution = resolve_column_reference(
            column_name=relationship.source_column_name,
            excel_column=relationship.source_excel_column,
            header_index=source_headers,
            position_index=source_positions,
            config=config,
            missing_status=MappingStatus.MISSING_SOURCE,
            ambiguous_status=MappingStatus.AMBIGUOUS_SOURCE,
        )

        candidate = MappingCandidate(
            mapping=relationship,
            source_resolution=source_resolution,
        )

        candidates_by_destination[
            destination.excel_column
        ].append(candidate)

    # Construct the final plan strictly in the order
    # of the original ERPNext template.

    resolved_columns = []

    for destination in template.columns:

        position = destination.excel_column

        candidates = tuple(
            candidates_by_destination.get(
                position,
                (),
            )
        )

        if position in ambiguous_destinations:

            rows = set(
                ambiguous_destinations[position]
            )

            rows.update(
                candidate.mapping.mapping_excel_row
                for candidate in candidates
            )

            resolved_columns.append(
                ResolvedColumnMapping(
                    destination_column=destination,
                    source_column=None,
                    status=(
                        MappingStatus.AMBIGUOUS_DESTINATION
                    ),
                    mapping_excel_rows=tuple(sorted(rows)),
                    details=(
                        "An ambiguous mapping references "
                        "this template column."
                    ),
                )
            )

            continue

        resolved, column_findings = (
            resolve_template_assignment(
                destination,
                candidates,
                config,
            )
        )

        resolved_columns.append(resolved)

        findings.extend(column_findings)

    if not any(
        column.is_mapped
        for column in resolved_columns
    ):

        findings.append(
            create_finding(
                ValidationSeverity.ERROR,
                "NO_VALID_COLUMN_MAPPINGS",
                "No valid source-to-template column "
                "relationships were found.",
                recommendation=(
                    "Verify the selected mapping "
                    "columns and header references."
                ),
            )
        )

    plan = ColumnMappingPlan(
        columns=tuple(resolved_columns),
        findings=tuple(findings),
    )

    verify_mapping_plan_structure(
        plan,
        source,
        template,
    )

    return plan


# ==========================================================
# 15. VERIFY MAPPING PLAN STRUCTURE
# ==========================================================

def verify_mapping_plan_structure(
    plan: ColumnMappingPlan,
    source: SourceData,
    template: TemplateData,
) -> None:
    """
    Verify structural consistency of the mapping plan.

    This does not replace independent migration
    integrity validation.
    """

    if not isinstance(plan, ColumnMappingPlan):

        raise ColumnMappingError(
            "Invalid column mapping plan."
        )

    if plan.total_columns != template.column_count:

        raise ColumnMappingError(
            "Mapping plan column count does not "
            "match the ERPNext template."
        )

    expected_columns = template.columns

    actual_columns = tuple(
        item.destination_column
        for item in plan.columns
    )

    if actual_columns != expected_columns:

        raise ColumnMappingError(
            "Mapping plan does not preserve "
            "the original ERPNext template structure."
        )

    source_positions = build_position_index(
        source.columns
    )

    for relationship in plan.columns:

        if relationship.is_mapped:

            source_column = relationship.source_column

            original_column = source_positions.get(
                source_column.excel_column
            )

            if original_column != source_column:

                raise ColumnMappingError(
                    "Mapping plan references an "
                    "unauthorized source column."
                )


# ==========================================================
# 16. MAPPING PLAN SUMMARY
# ==========================================================

def get_mapping_plan_summary(
    plan: ColumnMappingPlan,
) -> dict[str, object]:

    if not isinstance(plan, ColumnMappingPlan):

        raise ColumnMappingError(
            "Invalid column mapping plan."
        )

    status_counts = {
        status.value: 0
        for status in MappingStatus
    }

    for relationship in plan.columns:

        status_counts[
            relationship.status.value
        ] += 1

    error_count = sum(
        finding.severity == ValidationSeverity.ERROR
        for finding in plan.findings
    )

    warning_count = sum(
        finding.severity == ValidationSeverity.WARNING
        for finding in plan.findings
    )

    information_count = sum(
        finding.severity == ValidationSeverity.INFO
        for finding in plan.findings
    )

    return {
        "mapper_version": COLUMN_MAPPER_VERSION,
        "total_template_columns": plan.total_columns,
        "mapped_columns": plan.mapped_columns,
        "unresolved_columns": plan.unmapped_columns,
        "unmapped_columns": status_counts[
            MappingStatus.UNMAPPED.value
        ],
        "missing_source_columns": status_counts[
            MappingStatus.MISSING_SOURCE.value
        ],
        "conflicting_columns": status_counts[
            MappingStatus.CONFLICTING.value
        ],
        "ambiguous_source_columns": status_counts[
            MappingStatus.AMBIGUOUS_SOURCE.value
        ],
        "ambiguous_template_columns": status_counts[
            MappingStatus.AMBIGUOUS_DESTINATION.value
        ],
        "validation_errors": error_count,
        "validation_warnings": warning_count,
        "validation_information": information_count,
        "can_process": plan.can_process,
        "status_counts": status_counts,
    }


# ==========================================================
# 17. MAPPING PLAN PREVIEW
# ==========================================================

def get_mapping_plan_preview(
    plan: ColumnMappingPlan,
) -> tuple[dict[str, object], ...]:
    """
    Return a display-friendly ordered mapping preview.

    Only column relationships are included.
    Source record values are not included.
    """

    if not isinstance(plan, ColumnMappingPlan):

        raise ColumnMappingError(
            "Invalid column mapping plan."
        )

    return tuple(
        {
            "Template Position": (
                relationship.destination_column.excel_column
            ),
            "ERPNext Column": (
                relationship.destination_column.name
            ),
            "ePROMIS Column": (
                relationship.source_column.name
                if relationship.source_column is not None
                else ""
            ),
            "Source Position": (
                relationship.source_column.excel_column
                if relationship.source_column is not None
                else None
            ),
            "Status": relationship.status.value,
            "Mapping Excel Rows": (
                relationship.mapping_excel_rows
            ),
            "Details": relationship.details,
        }
        for relationship in plan.columns
    )


# ==========================================================
# 18. PROCESSING AUTHORIZATION
# ==========================================================

def authorize_mapping_plan(
    plan: ColumnMappingPlan,
) -> None:
    """
    Prevent data transfer when mapping errors exist.
    """

    if not isinstance(plan, ColumnMappingPlan):

        raise ColumnMappingError(
            "Invalid column mapping plan."
        )

    if not plan.can_process:

        raise ColumnMappingError(
            "Column mapping contains blocking issues. "
            "Resolve the validation errors before "
            "processing the migration."
        )
