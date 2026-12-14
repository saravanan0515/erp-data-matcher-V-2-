
"""
ERP Data Migration Assistant - General Migration User Interface.

Responsibilities:
    - Provide an independent two-screen Streamlit workflow.
    - Manage three uploaded Excel workbooks.
    - Configure worksheet and header selections.
    - Configure explicit column mapping relationships.
    - Execute General Migration.
    - Perform independent data integrity verification.
    - Generate the verified ERPNext import file.
    - Generate the verified migration audit report.
    - Provide both files for explicit user download.
    - Maintain independent temporary session state.

Privacy:
    - No permanent migration history.
    - No automatic Excel file creation on disk.
    - No database storage.
    - No application-level migration logging.
    - No external data processing services.

This page operates independently of Target Migration.
"""

from __future__ import annotations

import hashlib
import sys

from pathlib import Path


# ==========================================================
# 1. PROJECT PATH
# ==========================================================

PROJECT_ROOT = Path(__file__).resolve().parents[1]

if str(PROJECT_ROOT) not in sys.path:

    sys.path.insert(
        0,
        str(PROJECT_ROOT),
    )


# ==========================================================
# 2. IMPORTS
# ==========================================================

import pandas as pd
import streamlit as st

from openpyxl.utils import get_column_letter

from core.general_migration.models import (
    EXCEL_MAX_ROWS,
    GeneralMigrationConfig,
    GeneralMigrationError,
    GeneralMigrationResult,
    ValidationSeverity,
)

from core.general_migration.excel_reader import (
    MAX_UPLOAD_SIZE_BYTES,
    inspect_workbook,
    inspect_worksheet_columns,
    read_source_workbook,
    read_template_workbook,
    read_mapping_workbook,
)

from core.general_migration.column_mapper import (
    build_column_mapping_plan,
    get_mapping_plan_summary,
)

from core.general_migration.migration_engine import (
    execute_general_migration,
    get_migration_headers,
    get_migration_preview,
)

from core.general_migration.validator import (
    verify_general_migration_result,
    get_integrity_check_preview,
)

from core.general_migration.exporter import (
    GeneralExportOptions,
    GeneralExportResult,
    build_import_filename,
    validate_output_filename,
    export_general_migration,
)

from core.general_migration.migration_report import (
    GeneralReportExportResult,
    build_report_filename,
    export_general_migration_report,
)


# ==========================================================
# 3. CONSTANTS
# ==========================================================

PAGE_VERSION = "1.0.0"

SESSION_PREFIX = "general_migration_"

STATE_KEY = SESSION_PREFIX + "state"

RESET_GENERATION_KEY = (
    SESSION_PREFIX + "reset_generation"
)

SCREEN_UPLOAD = "upload"

SCREEN_EXPORT = "export"

PREVIEW_LIMIT = 20

DETAIL_PAGE_SIZE = 100

WORKBOOK_ROLES = (
    "source",
    "template",
    "mapping",
)

ROLE_LABELS = {
    "source": "Old ERP Data",
    "template": "ERPNext Template",
    "mapping": "Column Mapping File",
}

ROLE_DESCRIPTIONS = {
    "source":
        "Upload the original ePROMIS data.",

    "template":
        "Upload the empty ERPNext import template.",

    "mapping":
        "Upload the source-to-template column relationships.",
}


# ==========================================================
# 4. INTERFACE EXCEPTION
# ==========================================================

class GeneralMigrationInterfaceError(
    GeneralMigrationError
):
    """Raised when the interface workflow is invalid."""


# ==========================================================
# 5. SESSION STATE MODELS
# ==========================================================

def create_empty_role_state(
    nonce: int = 0,
) -> dict:

    return {
        "filename": None,

        "content": None,

        "fingerprint": None,

        "inspection": None,

        "sheet_name": None,

        "header_row": 1,

        "data_start_row": 2,

        "columns": (),

        "column_signature": None,

        "inspection_error": None,

        "column_error": None,

        "nonce": nonce,
    }


def create_default_configuration() -> dict:

    return {
        "mapping_source_column": None,

        "mapping_destination_column": None,

        "case_sensitive_headers": True,

        "trim_header_whitespace": False,

        "block_missing_source_columns": False,
    }


def create_initial_state(
    generation: int = 0,
) -> dict:

    return {
        "generation": generation,

        "screen": SCREEN_UPLOAD,

        "roles": {
            role: create_empty_role_state()
            for role in WORKBOOK_ROLES
        },

        "configuration":
            create_default_configuration(),

        "configuration_nonce": 0,

        "input_signature": None,

        "inputs": None,

        "config": None,

        "mapping_plan": None,

        "result": None,

        "import_export": None,

        "report_export": None,

        "export_signature": None,

        "import_filename": "",

        "report_filename": "",

        "processing": False,

        "exporting": False,

        "processing_error": None,

        "export_error": None,
    }


# ==========================================================
# 6. SESSION INITIALIZATION
# ==========================================================

def initialize_session_state() -> dict:

    if RESET_GENERATION_KEY not in st.session_state:

        st.session_state[
            RESET_GENERATION_KEY
        ] = 0

    if STATE_KEY not in st.session_state:

        st.session_state[STATE_KEY] = (
            create_initial_state(
                st.session_state[
                    RESET_GENERATION_KEY
                ]
            )
        )

    state = st.session_state[STATE_KEY]

    if not isinstance(state, dict):

        state = create_initial_state(
            st.session_state[
                RESET_GENERATION_KEY
            ]
        )

        st.session_state[STATE_KEY] = state

    return state


def get_state() -> dict:

    return initialize_session_state()


# ==========================================================
# 7. WIDGET KEY MANAGEMENT
# ==========================================================

def widget_key(
    state: dict,
    name: str,
) -> str:

    return (
        f"{SESSION_PREFIX}"
        f"{state['generation']}_{name}"
    )


def role_widget_key(
    state: dict,
    role: str,
    field: str,
) -> str:

    nonce = state["roles"][role]["nonce"]

    return widget_key(
        state,
        f"{role}_{nonce}_{field}",
    )


def configuration_widget_key(
    state: dict,
    field: str,
) -> str:

    nonce = state["configuration_nonce"]

    return widget_key(
        state,
        f"configuration_{nonce}_{field}",
    )


# ==========================================================
# 8. INVALIDATE EXPORT RESULTS
# ==========================================================

def invalidate_export_results(
    state: dict,
) -> None:

    state["import_export"] = None

    state["report_export"] = None

    state["export_signature"] = None

    state["export_error"] = None

    state["exporting"] = False


# ==========================================================
# 9. INVALIDATE MIGRATION RESULTS
# ==========================================================

def invalidate_migration_results(
    state: dict,
) -> None:

    invalidate_export_results(state)

    state["input_signature"] = None

    state["inputs"] = None

    state["config"] = None

    state["mapping_plan"] = None

    state["result"] = None

    state["processing_error"] = None

    state["import_filename"] = ""

    state["report_filename"] = ""

    state["processing"] = False

    state["screen"] = SCREEN_UPLOAD


# ==========================================================
# 10. RESET MAPPING CONFIGURATION
# ==========================================================

def reset_mapping_configuration(
    state: dict,
) -> None:

    state["configuration"][
        "mapping_source_column"
    ] = None

    state["configuration"][
        "mapping_destination_column"
    ] = None

    state["configuration_nonce"] += 1

    invalidate_migration_results(state)


# ==========================================================
# 11. RESET GENERAL MIGRATION SESSION
# ==========================================================

def reset_general_migration_session() -> None:
    """
    Clear only General Migration data.

    Target Migration session state is not modified.
    """

    state = get_state()

    generation = max(
        state["generation"],
        st.session_state.get(
            RESET_GENERATION_KEY,
            0,
        ),
    ) + 1

    for key in list(st.session_state.keys()):

        if (
            isinstance(key, str)
            and key.startswith(SESSION_PREFIX)
        ):

            del st.session_state[key]

    st.session_state[
        RESET_GENERATION_KEY
    ] = generation

    st.session_state[STATE_KEY] = (
        create_initial_state(generation)
    )


# ==========================================================
# 12. WORKBOOK UPLOAD HANDLING
# ==========================================================

def store_uploaded_workbook(
    state: dict,
    role: str,
    filename: str,
    content: bytes,
) -> None:

    if role not in WORKBOOK_ROLES:

        raise GeneralMigrationInterfaceError(
            "Invalid workbook role."
        )

    invalidate_migration_results(state)

    if role == "mapping":

        reset_mapping_configuration(state)

    old_nonce = state["roles"][role]["nonce"]

    role_state = create_empty_role_state(
        nonce=old_nonce + 1,
    )

    state["roles"][role] = role_state

    if (
        not isinstance(content, bytes)
        or not content
    ):

        role_state["inspection_error"] = (
            "Uploaded workbook is empty."
        )

        return

    if len(content) > MAX_UPLOAD_SIZE_BYTES:

        role_state["inspection_error"] = (
            "Workbook exceeds the configured upload limit."
        )

        return

    if (
        role == "template"
        and Path(filename).suffix.lower() != ".xlsx"
    ):

        role_state["inspection_error"] = (
            "ERPNext destination templates must use XLSX."
        )

        return

    try:

        inspection = inspect_workbook(
            content,
            filename,
        )

    except GeneralMigrationError as exc:

        role_state["inspection_error"] = str(exc)

        return

    except Exception:

        role_state["inspection_error"] = (
            "Unable to inspect the uploaded workbook."
        )

        return

    role_state["filename"] = filename

    role_state["content"] = content

    role_state["fingerprint"] = (
        inspection.fingerprint
    )

    role_state["inspection"] = inspection

    role_state["sheet_name"] = (
        inspection.sheet_names[0]
    )


# ==========================================================
# 13. REMOVE OR REPLACE WORKBOOK
# ==========================================================

def remove_uploaded_workbook(
    state: dict,
    role: str,
) -> None:

    if role not in WORKBOOK_ROLES:

        raise GeneralMigrationInterfaceError(
            "Invalid workbook role."
        )

    nonce = state["roles"][role]["nonce"] + 1

    state["roles"][role] = (
        create_empty_role_state(
            nonce=nonce,
        )
    )

    if role == "mapping":

        reset_mapping_configuration(state)

    else:

        invalidate_migration_results(state)


# ==========================================================
# 14. UPDATE WORKSHEET SELECTION
# ==========================================================

def update_worksheet_settings(
    state: dict,
    role: str,
    sheet_name: str,
    header_row: int,
    data_start_row: int,
) -> None:

    role_state = state["roles"][role]

    previous = (
        role_state["sheet_name"],
        role_state["header_row"],
        role_state["data_start_row"],
    )

    current = (
        sheet_name,
        header_row,
        data_start_row,
    )

    if previous == current:

        return

    role_state["sheet_name"] = sheet_name

    role_state["header_row"] = header_row

    role_state["data_start_row"] = data_start_row

    role_state["columns"] = ()

    role_state["column_signature"] = None

    role_state["column_error"] = None

    if role == "mapping":

        reset_mapping_configuration(state)

    else:

        invalidate_migration_results(state)


# ==========================================================
# 15. LOAD WORKSHEET COLUMN DEFINITIONS
# ==========================================================

def load_role_columns(
    state: dict,
    role: str,
) -> tuple:

    role_state = state["roles"][role]

    if role_state["content"] is None:

        return ()

    signature = (
        role_state["fingerprint"],
        role_state["sheet_name"],
        role_state["header_row"],
        role_state["data_start_row"],
    )

    if role_state["column_signature"] == signature:

        return role_state["columns"]

    role_state["column_signature"] = signature

    role_state["columns"] = ()

    role_state["column_error"] = None

    try:

        if (
            role_state["data_start_row"]
            <= role_state["header_row"]
        ):

            raise GeneralMigrationInterfaceError(
                "Data must start after the header row."
            )

        columns = inspect_worksheet_columns(
            content=role_state["content"],
            filename=role_state["filename"],
            sheet_name=role_state["sheet_name"],
            header_row=role_state["header_row"],
        )

        role_state["columns"] = columns

    except GeneralMigrationError as exc:

        role_state["column_error"] = str(exc)

    except Exception:

        role_state["column_error"] = (
            "Unable to read the selected worksheet headers."
        )

    return role_state["columns"]


# ==========================================================
# 16. WORKBOOK READINESS
# ==========================================================

def workbook_is_ready(
    role_state: dict,
) -> bool:

    return (
        isinstance(
            role_state["content"],
            bytes,
        )
        and bool(role_state["content"])
        and role_state["inspection"] is not None
        and role_state["sheet_name"] is not None
        and bool(role_state["columns"])
        and not role_state["inspection_error"]
        and not role_state["column_error"]
        and (
            1 <= role_state["header_row"]
            < role_state["data_start_row"]
            <= EXCEL_MAX_ROWS
        )
    )


def all_workbooks_are_ready(
    state: dict,
) -> bool:

    return all(
        workbook_is_ready(
            state["roles"][role]
        )

        for role in WORKBOOK_ROLES
    )


# ==========================================================
# 17. MAPPING CONFIGURATION
# ==========================================================

def update_configuration(
    state: dict,
    values: dict,
) -> None:

    current = state["configuration"]

    updated = {
        **current,
        **values,
    }

    if updated == current:

        return

    state["configuration"] = updated

    invalidate_migration_results(state)


def configuration_is_complete(
    state: dict,
) -> bool:

    config = state["configuration"]

    source_column = config[
        "mapping_source_column"
    ]

    destination_column = config[
        "mapping_destination_column"
    ]

    valid_positions = {
        column.excel_column

        for column in state["roles"][
            "mapping"
        ]["columns"]

        if column.has_header
    }

    return (
        type(source_column) is int
        and type(destination_column) is int
        and source_column in valid_positions
        and destination_column in valid_positions
        and source_column != destination_column
    )


def build_general_migration_config(
    state: dict,
) -> GeneralMigrationConfig:

    if not configuration_is_complete(state):

        raise GeneralMigrationInterfaceError(
            "Select different source and template "
            "column references."
        )

    values = state["configuration"]

    return GeneralMigrationConfig(
        mapping_source_column=(
            values["mapping_source_column"]
        ),

        mapping_destination_column=(
            values["mapping_destination_column"]
        ),

        case_sensitive_headers=(
            values["case_sensitive_headers"]
        ),

        trim_header_whitespace=(
            values["trim_header_whitespace"]
        ),

        overwrite_existing_template_data=False,

        block_missing_source_columns=(
            values["block_missing_source_columns"]
        ),
    )


# ==========================================================
# 18. INPUT SIGNATURE
# ==========================================================

def build_input_signature(
    state: dict,
) -> tuple:
    """
    Bind completed processing to the exact current
    workbook selections and configuration.
    """

    workbook_signature = tuple(
        (
            role,

            state["roles"][role]["filename"],

            state["roles"][role]["fingerprint"],

            state["roles"][role]["sheet_name"],

            state["roles"][role]["header_row"],

            state["roles"][role]["data_start_row"],
        )

        for role in WORKBOOK_ROLES
    )

    configuration_signature = tuple(
        sorted(
            state["configuration"].items()
        )
    )

    return (
        workbook_signature,
        configuration_signature,
    )


# ==========================================================
# 19. READ COMPLETE MIGRATION INPUTS
# ==========================================================

def load_migration_inputs(
    state: dict,
    config: GeneralMigrationConfig,
) -> dict:

    if not all_workbooks_are_ready(state):

        raise GeneralMigrationInterfaceError(
            "All three workbooks must be ready."
        )

    source_role = state["roles"]["source"]

    template_role = state["roles"]["template"]

    mapping_role = state["roles"]["mapping"]

    source = read_source_workbook(
        content=source_role["content"],
        filename=source_role["filename"],
        sheet_name=source_role["sheet_name"],
        header_row=source_role["header_row"],
        data_start_row=source_role["data_start_row"],
    )

    template = read_template_workbook(
        content=template_role["content"],
        filename=template_role["filename"],
        sheet_name=template_role["sheet_name"],
        header_row=template_role["header_row"],
        data_start_row=template_role["data_start_row"],
    )

    mapping = read_mapping_workbook(
        content=mapping_role["content"],
        filename=mapping_role["filename"],
        sheet_name=mapping_role["sheet_name"],

        mapping_source_column=(
            config.mapping_source_column
        ),

        mapping_destination_column=(
            config.mapping_destination_column
        ),

        header_row=mapping_role["header_row"],

        data_start_row=(
            mapping_role["data_start_row"]
        ),
    )

    return {
        "source": source,
        "template": template,
        "mapping": mapping,
    }


# ==========================================================
# 20. MIGRATION PROCESSING WORKFLOW
# ==========================================================

def process_general_migration(
    state: dict,
    stage_callback=None,
) -> bool:

    if state["processing"]:

        return False

    invalidate_migration_results(state)

    state["processing"] = True

    def notify(message: str):

        if stage_callback is not None:

            stage_callback(message)

    try:

        notify("Validating workbook selections...")

        if not all_workbooks_are_ready(state):

            raise GeneralMigrationInterfaceError(
                "Upload and configure all three workbooks."
            )

        config = build_general_migration_config(
            state
        )

        signature = build_input_signature(state)

        notify("Reading original Excel data...")

        inputs = load_migration_inputs(
            state,
            config,
        )

        source = inputs["source"]

        template = inputs["template"]

        mapping = inputs["mapping"]

        notify("Validating column relationships...")

        plan = build_column_mapping_plan(
            source,
            template,
            mapping,
            config,
        )

        state["mapping_plan"] = plan

        if not plan.can_process:

            raise GeneralMigrationInterfaceError(
                "Column mapping contains blocking issues. "
                "Review the validation findings below."
            )

        notify("Transferring source records...")

        result = execute_general_migration(
            source,
            template,
            mapping,
            config,
        )

        notify("Performing independent integrity checks...")

        verified = verify_general_migration_result(
            source,
            template,
            mapping,
            config,
            result,
        )

        if signature != build_input_signature(state):

            raise GeneralMigrationInterfaceError(
                "Migration inputs changed during processing."
            )

        state["inputs"] = inputs

        state["config"] = config

        state["mapping_plan"] = (
            verified.mapping_plan
        )

        state["result"] = verified

        state["input_signature"] = signature

        state["import_filename"] = (
            build_import_filename(
                template.reference.filename
            )
        )

        state["report_filename"] = (
            build_report_filename(
                state["import_filename"]
            )
        )

        state["screen"] = SCREEN_EXPORT

        return True

    except GeneralMigrationError as exc:

        state["processing_error"] = str(exc)

        return False

    except Exception:

        state["processing_error"] = (
            "Migration could not be completed. "
            "Review the workbook structure and try again."
        )

        return False

    finally:

        state["processing"] = False


# ==========================================================
# 21. CURRENT MIGRATION RESULT VALIDATION
# ==========================================================

def migration_context_is_current(
    state: dict,
) -> bool:

    result = state["result"]

    inputs = state["inputs"]

    config = state["config"]

    if not isinstance(
        result,
        GeneralMigrationResult,
    ):

        return False

    if not isinstance(inputs, dict):

        return False

    if not isinstance(
        config,
        GeneralMigrationConfig,
    ):

        return False

    if not all(
        role in inputs
        for role in WORKBOOK_ROLES
    ):

        return False

    if not all_workbooks_are_ready(state):

        return False

    if state["input_signature"] != (
        build_input_signature(state)
    ):

        return False

    if config != build_general_migration_config(
        state
    ):

        return False

    return (
        result.source_reference
        == inputs["source"].reference

        and result.template_reference
        == inputs["template"].reference

        and result.mapping_reference
        == inputs["mapping"].reference
    )


# ==========================================================
# 22. EXPORT SIGNATURE
# ==========================================================

def build_export_signature(
    state: dict,
) -> tuple:

    return (
        state["input_signature"],

        id(state["result"]),

        state["import_filename"],

        state["report_filename"],
    )


# ==========================================================
# 23. OUTPUT FILENAME VALIDATION
# ==========================================================

def validate_export_filenames(
    state: dict,
) -> tuple[str, str]:

    import_filename = validate_output_filename(
        state["import_filename"]
    )

    report_filename = validate_output_filename(
        state["report_filename"]
    )

    if (
        import_filename.casefold()
        == report_filename.casefold()
    ):

        raise GeneralMigrationInterfaceError(
            "Import and audit report filenames "
            "must be different."
        )

    original_filenames = {
        Path(
            state["roles"][role]["filename"]
        ).name.casefold()

        for role in WORKBOOK_ROLES
    }

    if (
        import_filename.casefold()
        in original_filenames

        or report_filename.casefold()
        in original_filenames
    ):

        raise GeneralMigrationInterfaceError(
            "Output filenames must not match "
            "the original uploaded filenames."
        )

    return import_filename, report_filename


# ==========================================================
# 24. VERIFY COMPLETE EXPORT PAIR
# ==========================================================

def verify_complete_export_pair(
    imported: GeneralExportResult,
    reported: GeneralReportExportResult,
) -> None:

    if not isinstance(
        imported,
        GeneralExportResult,
    ):

        raise GeneralMigrationInterfaceError(
            "Invalid ERPNext import export."
        )

    if not isinstance(
        reported,
        GeneralReportExportResult,
    ):

        raise GeneralMigrationInterfaceError(
            "Invalid migration report export."
        )

    if not (
        imported.integrity_verified
        and reported.integrity_verified
    ):

        raise GeneralMigrationInterfaceError(
            "Both files must pass integrity verification."
        )

    if not imported.verified_result.can_export:

        raise GeneralMigrationInterfaceError(
            "Import integrity authorization is unavailable."
        )

    if (
        imported.written_cells
        != imported.verified_result.populated_cells
    ):

        raise GeneralMigrationInterfaceError(
            "Import written-cell count is inconsistent."
        )

    if (
        imported.verified_cells
        != imported.verified_result.total_cells
    ):

        raise GeneralMigrationInterfaceError(
            "Import verified-cell count is inconsistent."
        )

    if (
        reported.report.import_checksum
        != imported.import_file.checksum
    ):

        raise GeneralMigrationInterfaceError(
            "Audit report does not belong to "
            "the generated import file."
        )

    if not (
        imported.import_file.content
        and reported.report_file.content
    ):

        raise GeneralMigrationInterfaceError(
            "Generated export files are empty."
        )

    if (
        imported.import_file.filename.casefold()
        == reported.report_file.filename.casefold()
    ):

        raise GeneralMigrationInterfaceError(
            "Generated output filenames conflict."
        )

    expected_report_cells = sum(
        (table.row_count + 1)
        * table.column_count

        for table in reported.report.tables
    )

    if (
        reported.verified_cells
        != expected_report_cells
    ):

        raise GeneralMigrationInterfaceError(
            "Audit report verified-cell count "
            "is inconsistent."
        )


# ==========================================================
# 25. GENERATE BOTH VERIFIED FILES
# ==========================================================

def generate_verified_files(
    state: dict,
    warnings_acknowledged: bool = False,
    stage_callback=None,
) -> bool:
    """
    Both files are committed to session state only
    after both export operations succeed.

    If either operation fails, neither download
    becomes available.
    """

    if state["exporting"]:

        return False

    invalidate_export_results(state)

    state["exporting"] = True

    def notify(message: str):

        if stage_callback is not None:

            stage_callback(message)

    try:

        if type(warnings_acknowledged) is not bool:

            raise GeneralMigrationInterfaceError(
                "Invalid warning acknowledgement."
            )

        if not migration_context_is_current(state):

            raise GeneralMigrationInterfaceError(
                "Migration result is no longer current. "
                "Process the migration again."
            )

        result = state["result"]

        if not result.can_export:

            raise GeneralMigrationInterfaceError(
                "Migration contains blocking "
                "integrity issues."
            )

        if (
            result.warning_count > 0
            and not warnings_acknowledged
        ):

            raise GeneralMigrationInterfaceError(
                "Review and acknowledge the "
                "validation warnings."
            )

        (
            import_filename,
            report_filename,
        ) = validate_export_filenames(state)

        signature = build_export_signature(state)

        inputs = state["inputs"]

        config = state["config"]

        notify(
            "Generating and verifying ERPNext import file..."
        )

        imported = export_general_migration(
            source_content=(
                state["roles"]["source"]["content"]
            ),

            template_content=(
                state["roles"]["template"]["content"]
            ),

            mapping_content=(
                state["roles"]["mapping"]["content"]
            ),

            source=inputs["source"],

            template=inputs["template"],

            mapping=inputs["mapping"],

            config=config,

            result=result,

            options=GeneralExportOptions(
                output_filename=import_filename,

                warnings_acknowledged=(
                    warnings_acknowledged
                ),
            ),
        )

        notify(
            "Generating and verifying migration audit report..."
        )

        reported = export_general_migration_report(
            imported,

            inputs["mapping"],

            filename=report_filename,
        )

        notify("Checking both generated files...")

        verify_complete_export_pair(
            imported,
            reported,
        )

        if (
            imported.import_file.filename
            != import_filename

            or reported.report_file.filename
            != report_filename
        ):

            raise GeneralMigrationInterfaceError(
                "Generated filenames do not match "
                "the requested filenames."
            )

        if not migration_context_is_current(state):

            raise GeneralMigrationInterfaceError(
                "Migration context changed during export."
            )

        if signature != build_export_signature(
            state
        ):

            raise GeneralMigrationInterfaceError(
                "Export settings changed during generation."
            )

        state["import_export"] = imported

        state["report_export"] = reported

        state["export_signature"] = signature

        return True

    except GeneralMigrationError as exc:

        invalidate_export_results(state)

        state["export_error"] = str(exc)

        return False

    except Exception:

        invalidate_export_results(state)

        state["export_error"] = (
            "Verified Excel files could not be generated. "
            "No files have been released for download."
        )

        return False

    finally:

        state["exporting"] = False


# ==========================================================
# 26. CURRENT EXPORT AVAILABILITY
# ==========================================================

def exports_are_available(
    state: dict,
) -> bool:

    imported = state["import_export"]

    reported = state["report_export"]

    if imported is None or reported is None:

        return False

    if not migration_context_is_current(state):

        return False

    if state["export_signature"] != (
        build_export_signature(state)
    ):

        return False

    try:

        verify_complete_export_pair(
            imported,
            reported,
        )

    except GeneralMigrationError:

        return False

    return (
        imported.import_file.filename
        == state["import_filename"]

        and reported.report_file.filename
        == state["report_filename"]
    )


# ==========================================================
# 27. PAGE HEADER
# ==========================================================

def render_page_header(
    state: dict,
) -> None:

    title_column, reset_column = st.columns(
        [5, 1]
    )

    with title_column:

        st.title("General Migration")

        st.caption(
            "Transfer legacy ERP data into ERPNext "
            "import templates with independent verification."
        )

    with reset_column:

        if st.button(
            "Reset",
            key=widget_key(state, "reset"),
            help=(
                "Clear this General Migration session only."
            ),
        ):

            reset_general_migration_session()

            st.rerun()

    if state["screen"] == SCREEN_UPLOAD:

        st.progress(
            0.5,
            text="Step 1 of 2 — Upload & Process",
        )

    else:

        st.progress(
            1.0,
            text="Step 2 of 2 — Results & Export",
        )


# ==========================================================
# 28. WORKSHEET SETTINGS UI
# ==========================================================

def render_worksheet_settings(
    state: dict,
    role: str,
) -> None:

    role_state = state["roles"][role]

    inspection = role_state["inspection"]

    if inspection is None:

        return

    sheet_names = list(
        inspection.sheet_names
    )

    selected_sheet = role_state["sheet_name"]

    if selected_sheet not in sheet_names:

        selected_sheet = sheet_names[0]

    with st.expander(
        "Worksheet settings",
        expanded=False,
    ):

        sheet_name = st.selectbox(
            "Worksheet",

            options=sheet_names,

            index=sheet_names.index(
                selected_sheet
            ),

            key=role_widget_key(
                state,
                role,
                "sheet",
            ),
        )

        header_row = st.number_input(
            "Header row",

            min_value=1,

            max_value=EXCEL_MAX_ROWS - 1,

            value=role_state["header_row"],

            step=1,

            key=role_widget_key(
                state,
                role,
                "header",
            ),
        )

        data_start_row = st.number_input(
            "Data starts at row",

            min_value=2,

            max_value=EXCEL_MAX_ROWS,

            value=role_state["data_start_row"],

            step=1,

            key=role_widget_key(
                state,
                role,
                "data_start",
            ),

            help=(
                "Usually the first row after the header. "
                "For multi-row templates, select the "
                "actual first data row."
            ),
        )

        if data_start_row <= header_row:

            st.warning(
                "Data must start after the header row."
            )

        st.caption(
            "Header and data row numbers use "
            "the original Excel row positions."
        )

    update_worksheet_settings(
        state,

        role,

        sheet_name,

        int(header_row),

        int(data_start_row),
    )

    load_role_columns(
        state,
        role,
    )


# ==========================================================
# 29. WORKBOOK UPLOAD CARD
# ==========================================================

def render_workbook_card(
    state: dict,
    role: str,
) -> None:

    role_state = state["roles"][role]

    with st.container(border=True):

        st.markdown(
            f"**{ROLE_LABELS[role]}**"
        )

        st.caption(
            ROLE_DESCRIPTIONS[role]
        )

        if role_state["content"] is None:

            extensions = (
                ["xlsx"]
                if role == "template"
                else ["xlsx", "xlsm"]
            )

            uploaded = st.file_uploader(
                ROLE_LABELS[role],

                type=extensions,

                accept_multiple_files=False,

                key=role_widget_key(
                    state,
                    role,
                    "upload",
                ),

                label_visibility="collapsed",
            )

            if role_state["inspection_error"]:

                st.error(
                    role_state["inspection_error"]
                )

            if uploaded is not None:

                store_uploaded_workbook(
                    state,

                    role,

                    uploaded.name,

                    uploaded.getvalue(),
                )

                st.rerun()

            return

        st.text(role_state["filename"])

        size_mb = len(
            role_state["content"]
        ) / (1024 * 1024)

        st.caption(
            f"{size_mb:.2f} MB"
        )

        if st.button(
            "Replace / Remove",

            key=role_widget_key(
                state,
                role,
                "remove",
            ),
        ):

            remove_uploaded_workbook(
                state,
                role,
            )

            st.rerun()

        render_worksheet_settings(
            state,
            role,
        )

        if workbook_is_ready(role_state):

            st.success(
                f"{len(role_state['columns'])} "
                "columns detected",
                icon="✅",
            )

            st.caption(
                f"Worksheet: {role_state['sheet_name']} | "
                f"Header: {role_state['header_row']} | "
                f"Data: {role_state['data_start_row']}"
            )

        elif role_state["column_error"]:

            st.error(
                role_state["column_error"]
            )


# ==========================================================
# 30. THREE-WORKBOOK UPLOAD INTERFACE
# ==========================================================

def render_workbook_uploads(
    state: dict,
) -> None:

    columns = st.columns(3)

    for container, role in zip(
        columns,
        WORKBOOK_ROLES,
        strict=True,
    ):

        with container:

            render_workbook_card(
                state,
                role,
            )


# ==========================================================
# 31. MAPPING COLUMN SELECTORS
# ==========================================================

def render_mapping_configuration(
    state: dict,
) -> None:

    mapping_role = state["roles"]["mapping"]

    if not workbook_is_ready(mapping_role):

        return

    st.subheader(
        "Column Mapping Configuration"
    )

    st.caption(
        "Select the two columns in the mapping workbook "
        "that contain old ERP and ERPNext header names."
    )

    available_columns = {
        column.excel_column: column.name

        for column in mapping_role["columns"]

        if column.has_header
    }

    options = [
        None,
        *available_columns.keys(),
    ]

    current = state["configuration"]

    def format_option(position):

        if position is None:

            return "Select a column"

        return (
            f"{get_column_letter(position)} — "
            f"{available_columns[position]}"
        )

    def option_index(position):

        return (
            options.index(position)
            if position in options
            else 0
        )

    left, right = st.columns(2)

    with left:

        source_column = st.selectbox(
            "Source Column Reference",

            options=options,

            index=option_index(
                current[
                    "mapping_source_column"
                ]
            ),

            format_func=format_option,

            key=configuration_widget_key(
                state,
                "source_column",
            ),

            help=(
                "Mapping workbook column containing "
                "original ePROMIS header names."
            ),
        )

    with right:

        destination_column = st.selectbox(
            "Template Column Reference",

            options=options,

            index=option_index(
                current[
                    "mapping_destination_column"
                ]
            ),

            format_func=format_option,

            key=configuration_widget_key(
                state,
                "destination_column",
            ),

            help=(
                "Mapping workbook column containing "
                "ERPNext template header names."
            ),
        )

    update_configuration(
        state,
        {
            "mapping_source_column":
                source_column,

            "mapping_destination_column":
                destination_column,
        },
    )

    if (
        source_column is not None
        and source_column == destination_column
    ):

        st.error(
            "Source and template references "
            "must use different columns."
        )


# ==========================================================
# 32. ADVANCED CONFIGURATION
# ==========================================================

def render_advanced_configuration(
    state: dict,
) -> None:

    current = state["configuration"]

    with st.expander(
        "Advanced settings and workbook headers",
        expanded=False,
    ):

        case_sensitive = st.checkbox(
            "Case-sensitive column matching",

            value=current[
                "case_sensitive_headers"
            ],

            key=configuration_widget_key(
                state,
                "case_sensitive",
            ),
        )

        trim_whitespace = st.checkbox(
            "Ignore surrounding header whitespace",

            value=current[
                "trim_header_whitespace"
            ],

            key=configuration_widget_key(
                state,
                "trim_whitespace",
            ),
        )

        strict_missing = st.checkbox(
            "Block migration when a mapped source "
            "column is missing",

            value=current[
                "block_missing_source_columns"
            ],

            key=configuration_widget_key(
                state,
                "strict_missing",
            ),
        )

        update_configuration(
            state,
            {
                "case_sensitive_headers":
                    case_sensitive,

                "trim_header_whitespace":
                    trim_whitespace,

                "block_missing_source_columns":
                    strict_missing,
            },
        )

        st.caption(
            "Fuzzy matching and existing template "
            "data overwrite are disabled."
        )

        show_headers = st.checkbox(
            "Show detected workbook headers",

            value=False,

            key=widget_key(
                state,
                "show_workbook_headers",
            ),
        )

        if show_headers:

            for role in WORKBOOK_ROLES:

                role_state = state["roles"][role]

                if not role_state["columns"]:

                    continue

                st.markdown(
                    f"**{ROLE_LABELS[role]}**"
                )

                frame = pd.DataFrame(
                    [
                        {
                            "Excel Column":
                                get_column_letter(
                                    column.excel_column
                                ),

                            "Header":
                                column.name,
                        }

                        for column in role_state["columns"]
                    ]
                )

                st.dataframe(
                    frame,
                    hide_index=True,
                    height=180,
                )


# ==========================================================
# 33. VALIDATION FINDINGS DISPLAY
# ==========================================================

def render_validation_findings(
    state: dict,
    findings: tuple,
    name: str,
    errors_and_warnings_only: bool = False,
) -> None:

    if errors_and_warnings_only:

        findings = tuple(
            finding

            for finding in findings

            if finding.severity in (
                ValidationSeverity.ERROR,
                ValidationSeverity.WARNING,
            )
        )

    if not findings:

        st.caption(
            "No validation findings."
        )

        return

    errors = sum(
        finding.severity == ValidationSeverity.ERROR

        for finding in findings
    )

    warnings = sum(
        finding.severity == ValidationSeverity.WARNING

        for finding in findings
    )

    st.caption(
        f"{len(findings):,} findings | "
        f"{errors:,} errors | "
        f"{warnings:,} warnings"
    )

    page_count = (
        len(findings) + DETAIL_PAGE_SIZE - 1
    ) // DETAIL_PAGE_SIZE

    page = 1

    if page_count > 1:

        page = int(
            st.number_input(
                "Findings page",

                min_value=1,

                max_value=page_count,

                value=1,

                step=1,

                key=widget_key(
                    state,
                    f"{name}_findings_page",
                ),
            )
        )

    start = (
        page - 1
    ) * DETAIL_PAGE_SIZE

    selected = findings[
        start:start + DETAIL_PAGE_SIZE
    ]

    frame = pd.DataFrame(
        [
            {
                "Severity":
                    finding.severity.value,

                "Code":
                    finding.code,

                "Message":
                    finding.message,

                "Source Row":
                    finding.source_excel_row,

                "Source Column":
                    finding.source_excel_column,

                "Destination Row":
                    finding.destination_excel_row,

                "Destination Column":
                    finding.destination_excel_column,

                "Recommendation":
                    finding.recommendation,
            }

            for finding in selected
        ]
    )

    st.dataframe(
        frame,
        hide_index=True,
        height=260,
    )


# ==========================================================
# 34. BLOCKED MAPPING PLAN DISPLAY
# ==========================================================

def render_blocked_mapping_plan(
    state: dict,
) -> None:

    plan = state["mapping_plan"]

    if plan is None or plan.can_process:

        return

    summary = get_mapping_plan_summary(
        plan
    )

    first, second, third = st.columns(3)

    first.metric(
        "Mapped columns",
        summary["mapped_columns"],
    )

    second.metric(
        "Unresolved columns",
        summary["unresolved_columns"],
    )

    third.metric(
        "Blocking errors",
        summary["validation_errors"],
    )

    render_validation_findings(
        state,

        plan.findings,

        name="blocked_mapping",

        errors_and_warnings_only=True,
    )


# ==========================================================
# 35. SCREEN 1 - UPLOAD AND PROCESS
# ==========================================================

def render_upload_screen(
    state: dict,
) -> None:

    render_workbook_uploads(state)

    render_mapping_configuration(state)

    if all_workbooks_are_ready(state):

        render_advanced_configuration(
            state
        )

    ready = (
        all_workbooks_are_ready(state)
        and configuration_is_complete(state)
        and not state["processing"]
    )

    if not ready:

        st.caption(
            "Upload all three workbooks and select "
            "the source and template column references."
        )

    if st.button(
        "Confirm & Process Migration",

        type="primary",

        key=widget_key(
            state,
            "process",
        ),

        disabled=not ready,

        use_container_width=True,
    ):

        with st.status(
            "Processing General Migration...",
            expanded=True,
        ) as status:

            def update_status(message):

                status.update(
                    label=message,
                    state="running",
                )

            completed = process_general_migration(
                state,
                stage_callback=update_status,
            )

            if completed:

                status.update(
                    label="Migration processing completed",
                    state="complete",
                    expanded=False,
                )

            else:

                status.update(
                    label="Migration could not be completed",
                    state="error",
                )

        if completed:

            st.rerun()

    if state["processing_error"]:

        st.error(
            state["processing_error"]
        )

        render_blocked_mapping_plan(state)

    st.caption(
        "Original workbook files are never modified. "
        "Data remains in the current application session."
    )


# ==========================================================
# 36. MIGRATION RESULTS METRICS
# ==========================================================

def render_migration_metrics(
    result: GeneralMigrationResult,
) -> None:

    first, second, third, fourth = st.columns(4)

    first.metric(
        "Source records",
        f"{result.total_records:,}",
    )

    second.metric(
        "Mapped columns",
        f"{result.mapped_columns:,} / "
        f"{result.total_columns:,}",
    )

    third.metric(
        "Populated cells",
        f"{result.populated_cells:,}",
    )

    fourth.metric(
        "Integrity checks",

        f"{result.integrity_report.passed_checks} / "
        f"{result.integrity_report.total_checks}",
    )

    st.caption(
        f"{result.unmapped_columns:,} unresolved columns | "
        f"{result.blank_cells:,} blank cells | "
        f"{result.error_count:,} errors | "
        f"{result.warning_count:,} warnings"
    )


# ==========================================================
# 37. COLUMN MAPPING DETAILS
# ==========================================================

def render_mapping_details(
    state: dict,
    result: GeneralMigrationResult,
) -> None:

    plan = result.mapping_plan

    mapping_rows = {
        item.mapping_excel_row: item

        for item in state[
            "inputs"
        ]["mapping"].mappings
    }

    with st.expander(
        "Column mapping details",
        expanded=False,
    ):

        page_count = (
            len(plan.columns) + DETAIL_PAGE_SIZE - 1
        ) // DETAIL_PAGE_SIZE

        page = 1

        if page_count > 1:

            page = int(
                st.number_input(
                    "Mapping details page",

                    min_value=1,

                    max_value=page_count,

                    value=1,

                    step=1,

                    key=widget_key(
                        state,
                        "mapping_details_page",
                    ),
                )
            )

        start = (
            page - 1
        ) * DETAIL_PAGE_SIZE

        selected = plan.columns[
            start:start + DETAIL_PAGE_SIZE
        ]

        rows = []

        for relationship in selected:

            source = relationship.source_column

            requested = []

            for row_number in (
                relationship.mapping_excel_rows[:10]
            ):

                raw = mapping_rows.get(
                    row_number
                )

                if raw is not None:

                    if raw.source_column_name not in requested:

                        requested.append(
                            raw.source_column_name
                        )

            reference_count = len(
                relationship.mapping_excel_rows
            )

            references = ", ".join(
                str(row_number)

                for row_number in (
                    relationship.mapping_excel_rows[:10]
                )
            )

            if reference_count > 10:

                references += (
                    f" (+{reference_count - 10:,} more)"
                )

            rows.append(
                {
                    "Position":
                        relationship.destination_column.excel_column,

                    "ERPNext Column":
                        relationship.destination_column.name,

                    "Resolved Source":
                        source.name
                        if source is not None
                        else "",

                    "Requested Source":
                        " | ".join(requested),

                    "Status":
                        relationship.status.value,

                    "Mapping Rows":
                        references,
                }
            )

        st.dataframe(
            pd.DataFrame(rows),

            hide_index=True,

            height=300,
        )

        st.caption(
            "Columns are shown in the original ERPNext "
            "template order. The audit report contains "
            "complete recorded mapping row references."
        )


# ==========================================================
# 38. MIGRATION VALIDATION DETAILS
# ==========================================================

def render_result_validation(
    state: dict,
    result: GeneralMigrationResult,
) -> None:

    if result.integrity_verified:

        st.success(
            "In-memory data integrity verification passed."
        )

    else:

        st.error(
            "Critical integrity verification failed. "
            "Export is blocked."
        )

    if result.warning_count:

        st.warning(
            f"{result.warning_count:,} validation "
            "warning(s) require review."
        )

    if result.error_count:

        st.error(
            f"{result.error_count:,} validation "
            "error finding(s) detected."
        )

    with st.expander(
        "Validation warnings and errors",

        expanded=(
            result.warning_count > 0
            or result.error_count > 0
        ),
    ):

        render_validation_findings(
            state,

            result.all_findings,

            name="result_validation",

            errors_and_warnings_only=True,
        )

    with st.expander(
        "Independent integrity verification",
        expanded=False,
    ):

        frame = pd.DataFrame(
            get_integrity_check_preview(
                result.integrity_report
            )
        )

        st.dataframe(
            frame,
            hide_index=True,
            height=300,
        )


# ==========================================================
# 39. OPTIONAL MIGRATED DATA PREVIEW
# ==========================================================

def render_migration_data_preview(
    state: dict,
    result: GeneralMigrationResult,
) -> None:

    with st.expander(
        "Migrated data preview",
        expanded=False,
    ):

        show_preview = st.checkbox(
            "Show migrated record values",

            value=False,

            key=widget_key(
                state,
                "show_migrated_values",
            ),
        )

        if not show_preview:

            st.caption(
                "Preview is hidden by default "
                "to protect confidential data."
            )

            return

        headers = get_migration_headers(
            result
        )

        # Unique display headers are used only for
        # the preview. They never alter export headers.

        display_headers = [
            f"{relationship.destination_column.excel_column}. "
            f"{header or '[Blank header]'}"

            for header, relationship in zip(
                headers,
                result.mapping_plan.columns,
                strict=True,
            )
        ]

        rows = get_migration_preview(
            result,
            limit=PREVIEW_LIMIT,
        )

        # Display strings only, avoiding pandas'
        # automatic numeric and date conversions.

        display_rows = [
            tuple(
                "" if value is None else str(value)

                for value in row
            )

            for row in rows
        ]

        frame = pd.DataFrame(
            display_rows,
            columns=display_headers,
            dtype=object,
        )

        frame.insert(
            0,

            "Destination Excel Row",

            [
                record.destination_excel_row

                for record in result.records[
                    :len(display_rows)
                ]
            ],
        )

        frame.insert(
            0,

            "Source Excel Row",

            [
                record.source_excel_row

                for record in result.records[
                    :len(display_rows)
                ]
            ],
        )

        st.dataframe(
            frame,

            hide_index=True,

            height=300,
        )

        st.caption(
            f"Showing {len(rows):,} of "
            f"{result.total_records:,} records. "
            "This is a display-only preview."
        )


# ==========================================================
# 40. OUTPUT FILENAME CONTROLS
# ==========================================================

def render_output_filename_controls(
    state: dict,
) -> bool:

    left, right = st.columns(2)

    # Bind filename widgets to this migration result.
    # Reprocessing creates a different widget context.

    context = hashlib.sha256(
        repr(
            (
                state["input_signature"],
                id(state["result"]),
            )
        ).encode("utf-8")
    ).hexdigest()[:20]

    with left:

        import_filename = st.text_input(
            "ERPNext import filename",

            value=state["import_filename"],

            key=widget_key(
                state,
                f"import_filename_{context}",
            ),

            max_chars=240,
        )

    with right:

        report_filename = st.text_input(
            "Audit report filename",

            value=state["report_filename"],

            key=widget_key(
                state,
                f"report_filename_{context}",
            ),

            max_chars=240,
        )

    if (
        import_filename != state["import_filename"]

        or report_filename != state["report_filename"]
    ):

        invalidate_export_results(state)

        state["import_filename"] = import_filename

        state["report_filename"] = report_filename

    try:

        validate_export_filenames(state)

    except GeneralMigrationError as exc:

        st.error(str(exc))

        return False

    return True


# ==========================================================
# 41. GENERATED FILE DOWNLOADS
# ==========================================================

def render_download_controls(
    state: dict,
) -> None:

    if not exports_are_available(state):

        invalidate_export_results(state)

        return

    imported = state["import_export"]

    reported = state["report_export"]

    st.success(
        "Both Excel files generated and verified successfully."
    )

    import_column, report_column = st.columns(2)

    with import_column:

        with st.container(border=True):

            st.markdown(
                "**ERPNext Import File**"
            )

            st.text(
                imported.import_file.filename
            )

            st.caption(
                f"{imported.import_file.size_mb:.3f} MB | "
                f"{imported.verified_cells:,} "
                "destination cells verified"
            )

            st.download_button(
                label="Download ERPNext Import",

                data=imported.import_file.content,

                file_name=imported.import_file.filename,

                mime=imported.import_file.mime_type,

                key=widget_key(
                    state,
                    "download_import",
                ),

                type="primary",

                on_click="ignore",

                use_container_width=True,
            )

    with report_column:

        with st.container(border=True):

            st.markdown(
                "**Migration Audit Report**"
            )

            st.text(
                reported.report_file.filename
            )

            st.caption(
                f"{reported.report_file.size_mb:.3f} MB | "
                f"{len(reported.report.tables)} worksheets"
            )

            st.download_button(
                label="Download Audit Report",

                data=reported.report_file.content,

                file_name=reported.report_file.filename,

                mime=reported.report_file.mime_type,

                key=widget_key(
                    state,
                    "download_report",
                ),

                on_click="ignore",

                use_container_width=True,
            )

    with st.expander(
        "File verification details",
        expanded=False,
    ):

        st.markdown(
            "**ERPNext import checksum — SHA-256**"
        )

        st.code(
            imported.import_file.checksum,
            language=None,
        )

        st.markdown(
            "**Audit report checksum — SHA-256**"
        )

        st.code(
            reported.report_file.checksum,
            language=None,
        )

        st.caption(
            f"{len(imported.verification_checks)} "
            "import verification stages completed."
        )

        st.caption(
            f"{reported.verified_cells:,} "
            "audit report cells verified."
        )

        verification_frame = pd.DataFrame(
            [
                {
                    "Verification": check,
                    "Status": "Passed",
                }

                for check in imported.verification_checks
            ]
        )

        st.dataframe(
            verification_frame,

            hide_index=True,

            height=250,
        )

    st.caption(
        "Excel integrity verification is complete. "
        "Actual ERPNext import acceptance must still "
        "be confirmed."
    )


# ==========================================================
# 42. EXPORT INTERFACE
# ==========================================================

def render_export_controls(
    state: dict,
    result: GeneralMigrationResult,
) -> None:

    st.subheader(
        "Export Verified Excel Files"
    )

    if not result.can_export:

        st.error(
            "Resolve critical integrity issues "
            "before exporting."
        )

        return

    filenames_valid = (
        render_output_filename_controls(state)
    )

    if exports_are_available(state):

        render_download_controls(state)

        return

    if (
        state["import_export"] is not None
        or state["report_export"] is not None
    ):

        invalidate_export_results(state)

    if result.warning_count:

        st.caption(
            "By clicking Generate Verified Excel Files, "
            "you acknowledge the displayed validation "
            "warnings. Unmapped and missing source "
            "fields will remain blank."
        )

    if st.button(
        "Generate Verified Excel Files",

        type="primary",

        disabled=(
            not filenames_valid
            or state["exporting"]
        ),

        key=widget_key(
            state,
            "generate_files",
        ),

        use_container_width=True,
    ):

        with st.status(
            "Generating verified Excel files...",
            expanded=True,
        ) as status:

            def update_status(message):

                status.update(
                    label=message,
                    state="running",
                )

            completed = generate_verified_files(
                state,

                warnings_acknowledged=(
                    result.warning_count > 0
                ),

                stage_callback=update_status,
            )

            if completed:

                status.update(
                    label="Both files generated and verified",
                    state="complete",
                    expanded=False,
                )

            else:

                status.update(
                    label="Excel generation failed",
                    state="error",
                )

        if completed:

            st.rerun()

    if state["export_error"]:

        st.error(
            state["export_error"]
        )

    st.caption(
        "Both files must pass verification before "
        "either download is released."
    )


# ==========================================================
# 43. RETURN TO INPUT EDITING
# ==========================================================

def return_to_input_editing(
    state: dict,
) -> None:
    """
    Preserve uploaded workbooks and their settings.

    Previously processed data and generated output
    files are invalidated.
    """

    invalidate_migration_results(state)

    state["screen"] = SCREEN_UPLOAD


# ==========================================================
# 44. SCREEN 2 - RESULTS AND EXPORT
# ==========================================================

def render_results_screen(
    state: dict,
) -> None:

    if not migration_context_is_current(state):

        return_to_input_editing(state)

        st.rerun()

    result = state["result"]

    title_column, edit_column = st.columns(
        [4, 1]
    )

    with title_column:

        st.subheader(
            "Migration Results"
        )

    with edit_column:

        if st.button(
            "Edit Inputs",

            key=widget_key(
                state,
                "edit_inputs",
            ),
        ):

            return_to_input_editing(state)

            st.rerun()

    render_migration_metrics(result)

    render_result_validation(
        state,
        result,
    )

    render_mapping_details(
        state,
        result,
    )

    render_migration_data_preview(
        state,
        result,
    )

    render_export_controls(
        state,
        result,
    )


# ==========================================================
# 45. INTERRUPTED WORKFLOW RECOVERY
# ==========================================================

def recover_interrupted_workflow(
    state: dict,
) -> None:

    if state["processing"]:

        invalidate_migration_results(state)

        state["processing_error"] = (
            "The previous migration was interrupted. "
            "Process the migration again."
        )

    if state["exporting"]:

        invalidate_export_results(state)

        state["export_error"] = (
            "The previous export was interrupted. "
            "Generate the verified Excel files again."
        )


# ==========================================================
# 46. MAIN PAGE RENDERER
# ==========================================================

def render_general_migration() -> None:
    """
    Public page entry point.

    Phase 11 will connect this function to the
    existing application's navigation.
    """

    state = initialize_session_state()

    recover_interrupted_workflow(state)

    if state["screen"] not in (
        SCREEN_UPLOAD,
        SCREEN_EXPORT,
    ):

        invalidate_migration_results(state)

    try:

        render_page_header(state)

        if state["screen"] == SCREEN_UPLOAD:

            render_upload_screen(state)

        else:

            render_results_screen(state)

    except GeneralMigrationError as exc:

        invalidate_export_results(state)

        st.error(str(exc))

    except Exception:

        invalidate_export_results(state)

        st.error(
            "An unexpected General Migration "
            "interface error occurred. "
            "Reset this migration session and try again."
        )


# ==========================================================
# 47. STANDALONE DEVELOPMENT ENTRY POINT
# ==========================================================

def main() -> None:
    """
    Allow independent development testing without
    modifying the existing application navigation.
    """

    st.set_page_config(
        page_title="General Migration",
        page_icon="📊",
        layout="wide",
    )

    render_general_migration()


if __name__ == "__main__":

    main()
