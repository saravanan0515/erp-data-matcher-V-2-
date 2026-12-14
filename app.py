"""
ERP Matcher - Main Application.

Phase 11.1 - Integrated VLOOKUP and General Migration.

Responsibilities:
- Main application navigation.
- Session-based dashboard statistics.
- Excel matching workflow integration.
- Validation findings.
- Temporary migration history.
- Application settings and help.
- Private application logging.
- Privacy diagnostics.
- Complete session data cleanup.

Privacy policy:
- No persistent migration database.
- No permanent application log files.
- No automatic workbook storage.
- No automatic report storage.
- User-controlled Excel downloads.
- Session-based processing.
"""

from __future__ import annotations

import html
import logging

from datetime import datetime
from typing import Any

import pandas as pd
import streamlit as st


# ==========================================================
# 1. PROJECT IMPORTS
# ==========================================================

from config.settings import (
    APP_NAME,
    APP_SHORT_NAME,
    APP_VERSION,
    BASE_DIR,
    REPORTS_DIR,
    LOGS_DIR,
    SAMPLE_DATA_DIR,
    MAX_UPLOAD_SIZE_MB,
    PREVIEW_ROW_COUNT,
    DEFAULT_HEADER_ROW,
    DEFAULT_OVERWRITE,
    ENABLE_FUZZY_MATCHING,
)

from core.excel_reader import (
    MAX_ROWS,
    MAX_COLUMNS,
    MAX_SCANNED_CELLS,
    MAX_EXPANDED_BYTES,
)

from core.privacy_manager import (
    DEFAULT_PRIVACY_POLICY,
    configure_private_logging,
    verify_private_logging,
    get_privacy_status,
)

from pages.excel_matching import (
    render_excel_matching,
    create_initial_state,
    STATE_KEY as MATCHING_STATE_KEY,
)

from pages import general_migration as general_ui
from core.general_migration.excel_reader import (
    MAX_SCANNED_CELLS as GENERAL_MAX_SCANNED_CELLS,
    MAX_EXPANDED_BYTES as GENERAL_MAX_EXPANDED_BYTES,
)
from core.general_migration.models import GeneralMigrationResult


# ==========================================================
# 2. STREAMLIT PAGE CONFIGURATION
# ==========================================================

st.set_page_config(
    page_title=APP_NAME,

    page_icon="📊",

    layout="wide",

    initial_sidebar_state="expanded",

    menu_items={
        "About": (
            f"{APP_NAME}\n\n"
            f"Version: {APP_VERSION}\n\n"
            "Local, session-based ERP data migration."
        )
    },
)


# ==========================================================
# 3. APPLICATION CONSTANTS
# ==========================================================

NAVIGATION_ITEMS = (
    "Dashboard",
    "VLOOKUP Migration",
    "General Migration",
    "Data Validation",
    "Session History",
    "Settings",
    "Help & Guide",
)

DEFAULT_NAVIGATION = "Dashboard"

NAVIGATION_KEY = "navigation"

SESSION_RESET_CONFIRMATION_KEY = (
    "privacy_confirm_session_reset"
)

SESSION_RESET_NOTICE_KEY = (
    "privacy_session_reset_notice"
)

SESSION_RESET_GENERATION_KEY = (
    "privacy_session_reset_generation"
)

DEFAULT_MIGRATION_STATS = {
    "total_jobs": 0,
    "total_records": 0,
    "exact_matches": 0,
    "mapping_matches": 0,
    "unmatched_records": 0,
    "ambiguous_records": 0,
    "existing_preserved": 0,
    "missing_source_values": 0,
}

NAVIGATION_DESCRIPTIONS = {
    "Dashboard": (
        "View migration statistics for the current session."
    ),

    "VLOOKUP Migration": (
        "Upload, configure, migrate, review and export."
    ),

    "General Migration": (
        "Transfer complete source datasets into empty ERPNext templates."
    ),

    "Data Validation": (
        "Review current migration validation findings."
    ),

    "Session History": (
        "View temporary migration activity in this session."
    ),

    "Settings": (
        "View application configuration and privacy status."
    ),

    "Help & Guide": (
        "Learn how to use the migration workflow."
    ),
}

logger = logging.getLogger(
    "erp_matcher.application"
)


# ==========================================================
# 4. PRIVATE APPLICATION LOGGING
# ==========================================================

def configure_logging() -> logging.Logger:
    """
    Configure private application logging.

    No file-based or console-based ERP Matcher
    application logging is created.
    """

    application_logger = configure_private_logging()

    if not verify_private_logging():

        raise RuntimeError(
            "Private logging verification failed."
        )

    return application_logger


# ==========================================================
# 5. APPLICATION INITIALIZATION
# ==========================================================

def initialize_application() -> logging.Logger:
    """
    Initialize the application without persistent storage.

    Intentionally not cached.

    No database, log file, workbook file or report
    file is created by this function.
    """

    return configure_logging()


# ==========================================================
# 6. SESSION STATE INITIALIZATION
# ==========================================================

def initialize_session_state() -> None:
    """Initialize application session state safely."""

    if (
        NAVIGATION_KEY not in st.session_state

        or st.session_state[NAVIGATION_KEY]
        not in NAVIGATION_ITEMS
    ):

        st.session_state[NAVIGATION_KEY] = (
            DEFAULT_NAVIGATION
        )

    general_ui.initialize_session_state()

    existing_stats = st.session_state.get(
        "migration_stats"
    )

    if not isinstance(existing_stats, dict):

        st.session_state["migration_stats"] = (
            DEFAULT_MIGRATION_STATS.copy()
        )

    else:

        st.session_state["migration_stats"] = {
            **DEFAULT_MIGRATION_STATS,
            **existing_stats,
        }

    if not isinstance(
        st.session_state.get("migration_history"),
        list,
    ):

        st.session_state["migration_history"] = []

    if "matching_result" not in st.session_state:

        st.session_state["matching_result"] = None

    if SESSION_RESET_GENERATION_KEY not in st.session_state:

        st.session_state[
            SESSION_RESET_GENERATION_KEY
        ] = 0

    if SESSION_RESET_NOTICE_KEY not in st.session_state:

        st.session_state[
            SESSION_RESET_NOTICE_KEY
        ] = False


# ==========================================================
# 7. COMPLETE SESSION DATA CLEANUP
# ==========================================================

def clear_all_session_data() -> None:
    """
    Clear all current application session data.

    This removes references to:
    - Uploaded source, destination and mapping workbooks.
    - Parsed worksheet data.
    - Workbook confirmation.
    - Matching configuration.
    - Validation options.
    - Migration execution objects.
    - Matching results.
    - Validation reports.
    - Detailed matching reports.
    - Generated Excel files.
    - Export metadata and warning acknowledgement.
    - Temporary migration history.
    - Dashboard statistics.
    - Previous widget state.

    This operation affects only the current Streamlit
    session.

    It does not delete files from the user's computer.
    """

    previous_generation = st.session_state.get(
        SESSION_RESET_GENERATION_KEY,
        0,
    )

    if type(previous_generation) is not int:

        previous_generation = 0

    matching_state = st.session_state.get(
        MATCHING_STATE_KEY
    )

    previous_upload_generation = 0

    if isinstance(matching_state, dict):

        value = matching_state.get(
            "upload_generation",
            0,
        )

        if type(value) is int:

            previous_upload_generation = value

    # Change uploader widget identity so cleared
    # upload controls cannot reuse the old widget keys.

    general_state = st.session_state.get(general_ui.STATE_KEY, {})
    general_generation = (general_state.get("generation", 0)
                          if isinstance(general_state, dict) else 0)
    general_reset_generation = st.session_state.get(general_ui.RESET_GENERATION_KEY, 0)
    next_generation = max(
        previous_generation, previous_upload_generation,
        general_generation if type(general_generation) is int else 0,
        general_reset_generation if type(general_reset_generation) is int else 0,
    ) + 1

    # Remove every public session-state key.
    # Use a snapshot of the keys to avoid modifying
    # the collection while iterating.

    for key in list(st.session_state.keys()):

        del st.session_state[key]

    # Initialize a new, empty matching workflow.

    new_matching_state = create_initial_state()

    new_matching_state["upload_generation"] = (
        next_generation
    )

    st.session_state[MATCHING_STATE_KEY] = (
        new_matching_state
    )

    st.session_state[general_ui.RESET_GENERATION_KEY] = next_generation
    st.session_state[general_ui.STATE_KEY] = general_ui.create_initial_state(next_generation)

    # Restore only the minimum application state.

    st.session_state[NAVIGATION_KEY] = (
        DEFAULT_NAVIGATION
    )

    st.session_state["migration_stats"] = (
        DEFAULT_MIGRATION_STATS.copy()
    )

    st.session_state["migration_history"] = []

    st.session_state["matching_result"] = None

    st.session_state[
        SESSION_RESET_GENERATION_KEY
    ] = next_generation

    st.session_state[
        SESSION_RESET_NOTICE_KEY
    ] = True


# ==========================================================
# 8. CONFIRMED SESSION RESET CALLBACK
# ==========================================================

def confirm_session_cleanup() -> bool:
    """
    Clear all session data only after explicit confirmation.

    Returns True when cleanup is performed.
    """

    confirmed = st.session_state.get(
        SESSION_RESET_CONFIRMATION_KEY,
        False,
    )

    if confirmed is not True:

        return False

    clear_all_session_data()

    return True


# ==========================================================
# 9. DISMISS SESSION RESET NOTICE
# ==========================================================

def dismiss_session_reset_notice() -> None:
    """Dismiss the session cleanup success notice."""

    st.session_state[
        SESSION_RESET_NOTICE_KEY
    ] = False


# ==========================================================
# 10. SESSION CLEANUP DIAGNOSTICS
# ==========================================================

def get_session_data_status() -> dict[str, Any]:
    """
    Inspect current session data availability.

    Returns only counts and Boolean indicators.
    Does not display confidential workbook values.
    """

    matching_state = st.session_state.get(
        MATCHING_STATE_KEY
    )

    uploaded_workbooks = 0

    loaded_worksheets = 0

    upload_bytes = 0

    if isinstance(matching_state, dict):

        roles = matching_state.get(
            "roles",
            {},
        )

        if isinstance(roles, dict):

            for role in (
                "source",
                "destination",
                "mapping",
            ):

                role_state = roles.get(role)

                if not isinstance(role_state, dict):

                    continue

                content = role_state.get(
                    "content"
                )

                if isinstance(content, bytes) and content:

                    uploaded_workbooks += 1

                    upload_bytes += len(content)

                if role_state.get("sheet_data") is not None:

                    loaded_worksheets += 1

    history = st.session_state.get(
        "migration_history",
        [],
    )

    stats = st.session_state.get(
        "migration_stats",
        {},
    )

    if not isinstance(history, list):

        history = []

    if not isinstance(stats, dict):

        stats = {}

    confirmed_inputs_available = (
        st.session_state.get(
            "excel_matching_confirmed_inputs"
        )
        is not None
    )

    configuration_available = (
        st.session_state.get(
            "excel_matching_migration_config"
        )
        is not None
    )

    migration_available = (
        st.session_state.get(
            "excel_matching_migration_result"
        )
        is not None

        or st.session_state.get(
            "matching_result"
        )
        is not None
    )

    validation_available = (
        st.session_state.get(
            "excel_matching_validation_result"
        )
        is not None
    )

    report_available = (
        st.session_state.get(
            "excel_matching_match_report"
        )
        is not None
    )

    export_available = (
        st.session_state.get(
            "excel_matching_export_result"
        )
        is not None
    )

    # Include draft and wrapper states because they may
    # hold references to confidential migration data.

    dependent_state_keys = (
        "excel_matching_configuration_state",
        "excel_matching_execution_state",
        "excel_matching_report_context",
        "excel_matching_export_state",
        "excel_matching_export_context",
        "excel_matching_validation_options",
    )

    dependent_state_available = any(
        st.session_state.get(key) is not None
        for key in dependent_state_keys
    )

    matching_widget_keys = sum(
        1

        for key in st.session_state.keys()

        if isinstance(key, str)

        and key.startswith((
            "excel_matching_upload_",
            "excel_matching_config_",
            "excel_matching_report_widget_",
            "excel_matching_export_widget_",
        ))
    )

    general = get_general_session_status()
    uploaded_workbooks += general["uploaded_workbooks"]
    loaded_worksheets += general["loaded_worksheets"]
    upload_bytes += general["uploaded_workbook_bytes"]
    has_working_data = any((
        general["working_data_detected"],
        uploaded_workbooks > 0,

        loaded_worksheets > 0,

        confirmed_inputs_available,

        configuration_available,

        migration_available,

        validation_available,

        report_available,

        export_available,

        dependent_state_available,

        bool(history),

        stats.get("total_jobs", 0) > 0,

        stats.get("total_records", 0) > 0,
    ))

    return {
        "uploaded_workbooks":
            uploaded_workbooks,

        "loaded_worksheets":
            loaded_worksheets,

        "uploaded_workbook_bytes":
            upload_bytes,

        "confirmed_inputs_available":
            confirmed_inputs_available,

        "configuration_available":
            configuration_available,

        "migration_result_available":
            migration_available,

        "validation_result_available":
            validation_available,

        "matching_report_available":
            report_available,

        "generated_export_available":
            export_available,

        "dependent_state_available":
            dependent_state_available,

        "matching_widget_keys":
            matching_widget_keys,

        "session_history_jobs":
            len(history),

        "dashboard_total_jobs":
            stats.get("total_jobs", 0),

        "dashboard_total_records":
            stats.get("total_records", 0),

        "working_data_detected":
            has_working_data,

        "general_migration": general,

        "session_reset_generation":
            st.session_state.get(
                SESSION_RESET_GENERATION_KEY,
                0,
            ),
    }


# ==========================================================
# 11. GLOBAL APPLICATION STYLING
# ==========================================================

def get_general_session_status() -> dict[str, Any]:
    """Count General Migration session data without exposing cell values."""
    state = st.session_state.get(general_ui.STATE_KEY, {})
    if not isinstance(state, dict):
        state = {}
    roles = state.get("roles", {})
    roles = roles if isinstance(roles, dict) else {}
    uploads = [r["content"] for r in roles.values()
               if isinstance(r, dict) and isinstance(r.get("content"), bytes)
               and r["content"]]
    inputs = state.get("inputs")
    loaded = sum(inputs.get(role) is not None for role in general_ui.WORKBOOK_ROLES) if isinstance(inputs, dict) else 0
    configuration = state.get("configuration", {})
    selected = isinstance(configuration, dict) and any(
        configuration.get(k) is not None for k in ("mapping_source_column", "mapping_destination_column"))
    active = any(state.get(k) is not None for k in (
        "inputs", "config", "mapping_plan", "result", "import_export", "report_export", "input_signature", "export_signature"))
    return {
        "uploaded_workbooks": len(uploads),
        "uploaded_workbook_bytes": sum(map(len, uploads)),
        "loaded_worksheets": loaded,
        "configuration_available": bool(selected),
        "migration_result_available": state.get("result") is not None,
        "generated_export_available": state.get("import_export") is not None or state.get("report_export") is not None,
        "working_data_detected": bool(uploads or loaded or selected or active),
    }


def apply_global_styles() -> None:
    """Apply global application styling."""

    st.markdown(
        """
<style>

.block-container {
    padding-top: 2rem;
    padding-bottom: 2rem;
    max-width: 1800px;
}

.erp-sidebar-brand {
    padding: 12px 0 16px 0;
}

.erp-sidebar-title {
    color: #86efac;
    font-size: 23px;
    font-weight: 700;
    margin-bottom: 6px;
}

.erp-sidebar-description {
    color: #94a3b8;
    font-size: 12px;
    line-height: 1.5;
}

.erp-sidebar-version {
    color: #64748b;
    font-size: 11px;
    margin-top: 8px;
}

.erp-page-hero {
    background: linear-gradient(
        120deg,
        #102b20 0%,
        #111827 75%,
        #111827 100%
    );

    border: 1px solid #244438;
    border-radius: 16px;
    padding: 26px;
    margin-bottom: 24px;
}

.erp-page-eyebrow {
    color: #86efac;
    font-weight: 700;
    font-size: 11px;
    letter-spacing: 1.5px;
    margin-bottom: 12px;
}

.erp-page-hero h1 {
    color: #f0fdf4;
    margin: 0 0 10px 0;
    padding: 0;
    font-size: 30px;
    font-weight: 700;
}

.erp-page-hero p {
    color: #a7b8b0;
    font-size: 14px;
    line-height: 1.65;
    margin: 0;
}

.erp-footer {
    border-top: 1px solid #273449;
    margin-top: 36px;
    padding-top: 18px;
    text-align: center;
    color: #64748b;
    font-size: 12px;
}

</style>
""",
        unsafe_allow_html=True,
    )


# ==========================================================
# 12. STANDARD PAGE HEADER
# ==========================================================

def render_page_header(
    title: str,
    description: str,
) -> None:
    """Render a consistent application page heading."""

    safe_title = html.escape(title)

    safe_description = html.escape(
        description
    )

    markup = (
        '<div class="erp-page-hero">'

        '<div class="erp-page-eyebrow">'
        'ERP DATA MIGRATION ASSISTANT'
        '</div>'

        f'<h1>{safe_title}</h1>'

        f'<p>{safe_description}</p>'

        '</div>'
    )

    st.markdown(
        markup,
        unsafe_allow_html=True,
    )


# ==========================================================
# 13. APPLICATION NAVIGATION
# ==========================================================

def navigate_to(
    page_name: str,
) -> None:
    """Navigate to one of the supported sections."""

    if page_name not in NAVIGATION_ITEMS:

        return

    st.session_state[NAVIGATION_KEY] = (
        page_name
    )


# ==========================================================
# 14. SIDEBAR PRIVACY CONTROLS
# ==========================================================

def render_sidebar_privacy_controls() -> None:
    """Render confirmed session cleanup controls."""

    st.markdown(
        "### 🔒 Data privacy"
    )

    if verify_private_logging():

        st.caption(
            "Private application logging enabled."
        )

    else:

        st.error(
            "Application logging requires attention."
        )

    st.caption(
        "No permanent migration database."
    )

    st.caption(
        "Workbooks and results are processed "
        "within the current session."
    )

    with st.expander(
        "Clear All Session Data",
        expanded=False,
    ):

        st.warning(
            "This removes all current uploads, "
            "configuration, migration results, "
            "generated files, session history "
            "and dashboard statistics."
        )

        st.caption(
            "Original and previously downloaded files "
            "on your computer will not be deleted."
        )

        confirmed = st.checkbox(
            "I understand and want to clear all session data.",

            key=SESSION_RESET_CONFIRMATION_KEY,
        )

        st.button(
            "Clear All Session Data",

            key="privacy_clear_session_button",

            type="primary",

            disabled=not confirmed,

            on_click=confirm_session_cleanup,

            use_container_width=True,
        )


# ==========================================================
# 15. APPLICATION SIDEBAR
# ==========================================================

def render_sidebar() -> str:
    """Render application navigation and privacy controls."""

    with st.sidebar:

        brand_markup = (
            '<div class="erp-sidebar-brand">'

            '<div class="erp-sidebar-title">'
            f'{html.escape(APP_SHORT_NAME)}'
            '</div>'

            '<div class="erp-sidebar-description">'
            'Controlled ERP data matching and migration'
            '</div>'

            '<div class="erp-sidebar-version">'
            f'Version {html.escape(APP_VERSION)}'
            '</div>'

            '</div>'
        )

        st.markdown(
            brand_markup,
            unsafe_allow_html=True,
        )

        st.divider()

        selected_page = st.radio(
            "Navigation",

            options=NAVIGATION_ITEMS,

            key=NAVIGATION_KEY,

            label_visibility="collapsed",
        )

        st.caption(
            NAVIGATION_DESCRIPTIONS[
                selected_page
            ]
        )

        st.divider()

        st.markdown(
            "### System status"
        )

        st.caption(
            "🟢 Application available"
        )

        st.caption(
            "Processing mode: Local"
        )

        st.caption(
            f"Upload limit: "
            f"{MAX_UPLOAD_SIZE_MB} MB per file"
        )

        st.caption(
            f"VLOOKUP scan limit: {MAX_SCANNED_CELLS:,} cells"
        )

        st.caption(
            f"General scan limit: {GENERAL_MAX_SCANNED_CELLS:,} cells"
        )

        st.caption(
            "General destination: XLSX only; other uploads: XLSX, XLSM"
        )

        st.divider()

        render_sidebar_privacy_controls()

    return selected_page


# ==========================================================
# 16. SESSION CLEANUP SUCCESS NOTICE
# ==========================================================

def render_session_reset_notice() -> None:
    """Display the session cleanup confirmation."""

    if not st.session_state.get(
        SESSION_RESET_NOTICE_KEY,
        False,
    ):

        return

    with st.container(border=True):

        st.success(
            "Current application session data cleared."
        )

        st.caption(
            "Uploaded workbooks, migration results, "
            "matching reports, generated files, "
            "temporary history and dashboard statistics "
            "have been reset."
        )

        st.caption(
            "Original files and previously downloaded "
            "files remain unchanged."
        )

        st.button(
            "Dismiss",

            key="privacy_dismiss_reset_notice",

            on_click=dismiss_session_reset_notice,
        )


# ==========================================================
# 17. DASHBOARD STATISTICS
# ==========================================================

def get_dashboard_statistics() -> dict[str, Any]:
    """Retrieve current-session migration statistics."""

    raw_stats = st.session_state.get(
        "migration_stats",
        {},
    )

    if not isinstance(raw_stats, dict):

        raw_stats = {}

    stats = DEFAULT_MIGRATION_STATS.copy()

    for key in stats:

        try:

            value = int(
                raw_stats.get(key, 0)
            )

            stats[key] = max(0, value)

        except (TypeError, ValueError):

            stats[key] = 0

    stats["total_matched"] = (
        stats["exact_matches"]
        + stats["mapping_matches"]
    )

    stats["success_rate"] = (
        round(
            stats["total_matched"]
            / stats["total_records"]
            * 100,
            2,
        )

        if stats["total_records"] > 0

        else 0.0
    )

    return stats


# ==========================================================
# 18. DASHBOARD PRIMARY METRICS
# ==========================================================

def render_dashboard_metrics(
    stats: dict[str, Any],
) -> None:
    """Display primary dashboard metrics."""

    columns = st.columns(4)

    metrics = (
        (
            "Migration jobs",
            f'{stats["total_jobs"]:,}',
        ),

        (
            "Processed records",
            f'{stats["total_records"]:,}',
        ),

        (
            "Matched records",
            f'{stats["total_matched"]:,}',
        ),

        (
            "Matching success rate",
            f'{stats["success_rate"]:.2f}%',
        ),
    )

    for index, (label, value) in enumerate(
        metrics
    ):

        with columns[index]:

            with st.container(border=True):

                st.metric(
                    label,
                    value,
                )


# ==========================================================
# 19. MATCHING OUTCOME STATISTICS
# ==========================================================

def render_matching_statistics(
    stats: dict[str, Any],
) -> None:
    """Display detailed matching outcome metrics."""

    st.markdown(
        "### Matching outcomes"
    )

    columns = st.columns(3)

    metrics = (
        (
            "Exact matches",
            stats["exact_matches"],
        ),

        (
            "Mapping matches",
            stats["mapping_matches"],
        ),

        (
            "Unmatched records",
            stats["unmatched_records"],
        ),

        (
            "Ambiguous records",
            stats["ambiguous_records"],
        ),

        (
            "Existing values preserved",
            stats["existing_preserved"],
        ),

        (
            "Missing source values",
            stats["missing_source_values"],
        ),
    )

    for index, (label, value) in enumerate(
        metrics
    ):

        with columns[index % 3]:

            with st.container(border=True):

                st.metric(
                    label,
                    f"{value:,}",
                )


# ==========================================================
# 20. MATCHING OUTCOME CHART
# ==========================================================

def render_matching_chart(
    stats: dict[str, Any],
) -> None:
    """Render current-session matching distribution."""

    st.markdown(
        "### Matching distribution"
    )

    if stats["total_records"] == 0:

        st.info(
            "No migration records are available "
            "in the current session."
        )

        return

    chart_data = pd.DataFrame({
        "Matching outcome": [
            "Exact Match",
            "Mapping Match",
            "Unmatched",
            "Ambiguous",
            "Existing Preserved",
            "Missing Source",
        ],

        "Records": [
            stats["exact_matches"],
            stats["mapping_matches"],
            stats["unmatched_records"],
            stats["ambiguous_records"],
            stats["existing_preserved"],
            stats["missing_source_values"],
        ],
    })

    st.bar_chart(
        chart_data,

        x="Matching outcome",

        y="Records",

        color="#22c55e",
    )

    st.caption(
        "Selected matching outcomes for the current "
        "application session."
    )


# ==========================================================
# 21. DASHBOARD QUICK ACTIONS
# ==========================================================

def render_quick_actions() -> None:
    """Render application navigation shortcuts."""

    st.markdown(
        "### Quick actions"
    )

    columns = st.columns(4)

    actions = (
        (
            "Open VLOOKUP Migration",
            "VLOOKUP Migration",
        ),
        ("Open General Migration", "General Migration"),

        (
            "Review validation",
            "Data Validation",
        ),

        (
            "View session history",
            "Session History",
        ),
    )

    for index, (label, destination) in enumerate(
        actions
    ):

        with columns[index]:

            st.button(
                label,

                key=f"dashboard_quick_action_{index}",

                on_click=navigate_to,

                args=(destination,),

                use_container_width=True,

                type=(
                    "primary"
                    if index == 0
                    else "secondary"
                ),
            )


# ==========================================================
# 22. RECENT MIGRATION ACTIVITY
# ==========================================================

def render_recent_activity() -> None:
    """Display recent activity from session memory."""

    st.markdown(
        "### Recent VLOOKUP Migration activity"
    )

    history = st.session_state.get(
        "migration_history",
        [],
    )

    if not history:

        st.info(
            "No migration activity is available."
        )

        return

    recent_records = list(
        reversed(history[-5:])
    )

    st.dataframe(
        pd.DataFrame(recent_records),

        use_container_width=True,

        hide_index=True,
    )

    st.caption(
        "This activity is temporary and is not "
        "saved to a migration database."
    )


# ==========================================================
# 23. DASHBOARD PAGE
# ==========================================================

def render_dashboard() -> None:
    """Render the main application dashboard."""

    render_page_header(
        "Dashboard",

        "Monitor matching performance and migration "
        "activity within the current application session.",
    )

    st.caption(
        "Session-based statistics · No permanent "
        "migration history"
    )

    render_quick_actions()
    st.divider()
    st.subheader("VLOOKUP Migration — session statistics")
    stats = get_dashboard_statistics()

    render_dashboard_metrics(
        stats
    )

    st.divider()

    render_matching_statistics(
        stats
    )

    st.divider()

    render_matching_chart(
        stats
    )

    st.divider()

    st.subheader("General Migration — current job")
    state = st.session_state[general_ui.STATE_KEY]
    result = state.get("result")
    if isinstance(result, GeneralMigrationResult):
        a, b, c, d = st.columns(4)
        a.metric("Source records", f"{result.total_records:,}")
        b.metric("Mapped columns", f"{result.mapped_columns}/{result.total_columns}")
        c.metric("Populated cells", f"{result.populated_cells:,}")
        d.metric("Integrity checks", f"{result.integrity_report.passed_checks}/{result.integrity_report.total_checks}")
        st.caption(f"Current job status: {result.status.value}")
    else:
        st.info("No processed General Migration job in this session.")
    st.divider()
    render_recent_activity()


# ==========================================================
# 24. DATA VALIDATION PAGE
# ==========================================================

def render_data_validation() -> None:
    """Keep each engine's validation results separate."""
    target_tab, general_tab = st.tabs(["VLOOKUP Migration", "General Migration"])
    with target_tab:
        render_target_validation()
    with general_tab:
        state = st.session_state[general_ui.STATE_KEY]
        result = state.get("result")
        if isinstance(result, GeneralMigrationResult):
            general_ui.render_migration_metrics(result)
            general_ui.render_result_validation(state, result)
        elif state.get("mapping_plan") is not None:
            general_ui.render_blocked_mapping_plan(state)
        else:
            st.info("No General Migration validation results available.")
        st.button("Open General Migration", key="validation_open_general",
                  on_click=navigate_to, args=("General Migration",))


def render_target_validation() -> None:
    """Display current migration validation findings."""

    render_page_header(
        "Data Validation",

        "Inspect validation errors, warnings and "
        "information before exporting ERP data.",
    )

    validation = st.session_state.get(
        "excel_matching_validation_result"
    )

    if validation is None:

        st.info(
            "No migration validation results are "
            "available in the current session."
        )

        st.button(
            "Go to VLOOKUP Migration",

            key="validation_open_matching",

            on_click=navigate_to,

            args=("VLOOKUP Migration",),

            type="primary",
        )

        return

    columns = st.columns(3)

    metrics = (
        (
            "Validation errors",
            validation.error_count,
        ),

        (
            "Validation warnings",
            validation.warning_count,
        ),

        (
            "Information findings",
            validation.info_count,
        ),
    )

    for index, (label, value) in enumerate(
        metrics
    ):

        with columns[index]:

            with st.container(border=True):

                st.metric(
                    label,
                    value,
                )

    if not validation.can_export:

        st.error(
            "Blocking validation errors prevent "
            "Excel export."
        )

    elif validation.requires_review:

        st.warning(
            "Validation warnings require review "
            "before Excel generation."
        )

    else:

        st.success(
            "Migration validation passed."
        )

    findings = validation.to_dataframe()

    if findings.empty:

        st.info(
            "No validation findings were reported."
        )

    else:

        severity_options = [
            "All",
            "ERROR",
            "WARNING",
            "INFO",
        ]

        severity = st.selectbox(
            "Severity",

            severity_options,

            key="validation_page_severity",
        )

        displayed = findings

        if (
            severity != "All"

            and "Severity" in findings.columns
        ):

            displayed = findings.loc[
                findings["Severity"] == severity
            ]

        st.dataframe(
            displayed,

            use_container_width=True,

            hide_index=True,
        )

        st.caption(
            f"Showing {len(displayed):,} "
            f"of {len(findings):,} validation findings."
        )

    st.caption(
        "Validation findings are retained only in "
        "the current application session."
    )


# ==========================================================
# 25. SAFE CSV DISPLAY VALUES
# ==========================================================

def prepare_history_csv(
    records: pd.DataFrame,
) -> bytes:
    """
    Prepare a user-requested history CSV download.

    Formula-like text is escaped to reduce accidental
    spreadsheet formula interpretation.

    No CSV file is automatically written to disk.
    """

    output = records.copy(deep=True)

    def safe_value(value):

        if isinstance(value, str):

            stripped = value.lstrip()

            if (
                stripped.startswith((
                    "=",
                    "+",
                    "-",
                    "@",
                ))

                or value.startswith((
                    "\t",
                    "\r",
                    "\n",
                ))
            ):

                return "'" + value

        return value

    for column in output.columns:

        output[column] = output[column].map(
            safe_value
        )

    return output.to_csv(
        index=False
    ).encode("utf-8-sig")


# ==========================================================
# 26. TEMPORARY MIGRATION HISTORY PAGE
# ==========================================================

def render_migration_history() -> None:
    """Render current-session migration history."""

    render_page_header(
        "Session History",

        "Review VLOOKUP Migration activity recorded during "
        "the current application session.",
    )

    st.info(
        "Temporary session history only. "
        "No SQLite database or persistent migration "
        "history is used."
    )

    st.caption("General Migration retains only its current job, not a job history. Its audit report is available from the General Migration page.")

    history = st.session_state.get(
        "migration_history",
        [],
    )

    stats = get_dashboard_statistics()

    first, second = st.columns(2)

    with first:

        st.metric(
            "Session migration jobs",

            f"{len(history):,}",
        )

    with second:

        st.metric(
            "Processed records",

            f'{stats["total_records"]:,}',
        )

    if not history:

        st.info(
            "No migration history is available."
        )

        st.button(
            "Open VLOOKUP Migration",

            key="history_open_matching",

            on_click=navigate_to,

            args=("VLOOKUP Migration",),

            type="primary",
        )

        return

    records = pd.DataFrame(
        list(reversed(history))
    )

    st.dataframe(
        records,

        use_container_width=True,

        hide_index=True,
    )

    # Retain the existing user-controlled CSV download.

    timestamp = datetime.now().strftime(
        "%Y%m%d_%H%M%S"
    )

    st.download_button(
        "Download session history CSV",

        data=prepare_history_csv(records),

        file_name=(
            f"session_migration_history_{timestamp}.csv"
        ),

        mime="text/csv",

        key="history_csv_download",
    )

    st.caption(
        "Downloading is optional. The application does "
        "not automatically save migration history."
    )

    st.caption(
        "Use Clear All Session Data to remove temporary "
        "history and dashboard statistics."
    )


# ==========================================================
# 27. APPLICATION SETTINGS
# ==========================================================

def render_application_settings() -> None:
    """Display read-only application configuration."""

    st.markdown(
        "### Application information"
    )

    records = [
        {
            "Setting": "Application name",

            "Value": APP_NAME,
        },

        {
            "Setting": "Version",

            "Value": APP_VERSION,
        },

        {
            "Setting": "Processing",

            "Value": "Local, session-based",
        },

        {
            "Setting": "Persistent migration history",

            "Value": "Disabled",
        },

        {
            "Setting": "Database storage",

            "Value": "Not used",
        },
    ]

    st.dataframe(
        pd.DataFrame(records),

        use_container_width=True,

        hide_index=True,
    )

    st.markdown(
        "### VLOOKUP Migration workbook capacity"
    )

    capacity = [
        {
            "Setting": "Maximum upload size",

            "Value": f"{MAX_UPLOAD_SIZE_MB} MB",
        },

        {
            "Setting": "Maximum worksheet rows",

            "Value": f"{MAX_ROWS:,}",
        },

        {
            "Setting": "Maximum worksheet columns",

            "Value": f"{MAX_COLUMNS:,}",
        },

        {
            "Setting": "Maximum scanned cells",

            "Value": f"{MAX_SCANNED_CELLS:,}",
        },

        {
            "Setting": "Maximum expanded workbook size",

            "Value": (
                f"{MAX_EXPANDED_BYTES / (1024 ** 2):,.0f} MB"
            ),
        },

        {
            "Setting": "Preview row count",

            "Value": str(PREVIEW_ROW_COUNT),
        },
    ]

    st.dataframe(
        pd.DataFrame(capacity),

        use_container_width=True,

        hide_index=True,
    )

    st.markdown(
        "### General Migration workbook capacity"
    )
    st.caption(f"Scan limit: {GENERAL_MAX_SCANNED_CELLS:,} cells; expanded input limit: {GENERAL_MAX_EXPANDED_BYTES / 1024**2:,.0f} MB. Output: XLSX only. Existing template data overwrite disabled.")
    st.markdown(
        "### Default VLOOKUP Migration matching preferences"
    )

    preferences = [
        {
            "Setting": "Default header row",

            "Value": str(DEFAULT_HEADER_ROW),
        },

        {
            "Setting": "Overwrite existing values",

            "Value": (
                "Enabled"
                if DEFAULT_OVERWRITE
                else "Disabled"
            ),
        },

        {
            "Setting": "Fuzzy matching",

            "Value": (
                "Enabled"
                if ENABLE_FUZZY_MATCHING
                else "Disabled"
            ),
        },

        {
            "Setting": "Match priority",

            "Value": "Exact, then mapping fallback",
        },

        {
            "Setting": "Conflicting matches",

            "Value": "Do not guess",
        },

        {
            "Setting": "Leading zeros",

            "Value": "Preserve",
        },
    ]

    st.dataframe(
        pd.DataFrame(preferences),

        use_container_width=True,

        hide_index=True,
    )


# ==========================================================
# 28. APPLICATION PRIVACY SETTINGS
# ==========================================================

def render_privacy_settings() -> None:
    """Display privacy policy and observed status."""

    st.markdown(
        "### Privacy and data handling"
    )

    status = get_privacy_status()

    logging_status = status["logging"]

    policy = DEFAULT_PRIVACY_POLICY.summary()

    if logging_status["logging_safe"]:

        st.success(
            "ERP Matcher private logging is enabled."
        )

    else:

        st.error(
            "Application logging privacy "
            "requires attention."
        )

    privacy_rows = [
        {
            "Privacy control":
                "Permanent application logging",

            "Policy":
                "Disabled",

            "Observed status":
                (
                    "Verified"
                    if logging_status["logging_safe"]
                    else "Requires attention"
                ),
        },

        {
            "Privacy control":
                "Permanent migration history",

            "Policy":
                "Disabled",

            "Observed status":
                "No database integration",
        },

        {
            "Privacy control":
                "Automatic workbook storage",

            "Policy":
                "Disabled",

            "Observed status":
                "Runtime verification required",
        },

        {
            "Privacy control":
                "Automatic report storage",

            "Policy":
                "Disabled",

            "Observed status":
                "Runtime verification required",
        },

        {
            "Privacy control":
                "Complete session reset",

            "Policy":
                "Enabled",

            "Observed status":
                "Available from sidebar",
        },

        {
            "Privacy control":
                "User-controlled downloads",

            "Policy":
                "Enabled",

            "Observed status":
                "Both migration export interfaces",
        },

        {
            "Privacy control":
                "Network and telemetry restrictions",

            "Policy":
                "Local application",

            "Observed status":
                "Verification pending",
        },
    ]

    st.dataframe(
        pd.DataFrame(privacy_rows),

        use_container_width=True,

        hide_index=True,
    )

    columns = st.columns(3)

    with columns[0]:

        st.metric(
            "File logging handlers",

            logging_status[
                "persistent_file_handlers"
            ],
        )

    with columns[1]:

        st.metric(
            "Other application output handlers",

            logging_status[
                "external_output_handlers"
            ],
        )

    with columns[2]:

        st.metric(
            "Existing database files",

            status["storage"][
                "total_database_files"
            ],
        )

    with st.expander(
        "Privacy policy diagnostics",

        expanded=False,
    ):

        st.json(policy)

        st.json(logging_status)

    st.caption(
        "Private logging applies to the ERP Matcher "
        "application logger. Third-party framework "
        "logging is handled separately."
    )


# ==========================================================
# 29. CURRENT SESSION PRIVACY STATUS
# ==========================================================

def render_session_privacy_status() -> None:
    """Display current session data indicators."""

    st.markdown(
        "### Current session data"
    )

    status = get_session_data_status()

    columns = st.columns(3)

    with columns[0]:

        st.metric(
            "Uploaded workbooks",

            status["uploaded_workbooks"],
        )

    with columns[1]:

        st.metric(
            "Loaded worksheets",

            status["loaded_worksheets"],
        )

    with columns[2]:

        st.metric(
            "Session history jobs",

            status["session_history_jobs"],
        )

    if status["working_data_detected"]:

        st.info(
            "Temporary working data is currently "
            "available in this session."
        )

    else:

        st.success(
            "No working migration data detected "
            "in the inspected session state."
        )

    with st.expander(
        "Developer verification - Session data",

        expanded=False,
    ):

        st.json(status)

    st.caption(
        "Use the Clear All Session Data control "
        "in the sidebar to reset the complete session."
    )


# ==========================================================
# 30. LOCAL STORAGE INSPECTION
# ==========================================================

def render_storage_privacy_status() -> None:
    """Inspect known project storage locations."""

    st.markdown(
        "### Local storage inspection"
    )

    status = get_privacy_status()

    storage = status["storage"]

    records = []

    for item in storage["directories"]:

        records.append({
            "Directory":
                item["category"],

            "Exists":
                item["directory_exists"],

            "Files":
                item["file_count"],

            "Log files":
                item["log_files"],

            "Database files":
                item["database_files"],

            "Database companion files":
                item["database_companion_files"],

            "Workbook files":
                item["workbook_files"],

            "Scan errors":
                item["scan_errors"],
        })

    st.dataframe(
        pd.DataFrame(records),

        use_container_width=True,

        hide_index=True,
    )

    if status["findings"]:

        for finding in status["findings"]:

            st.warning(finding)

    else:

        st.success(
            "No privacy findings detected in "
            "the inspected project directories."
        )

    st.caption(
        "This is a read-only inspection. Existing "
        "logs, databases, reports and workbook files "
        "are not automatically deleted."
    )

    with st.expander(
        "Project directory locations",

        expanded=False,
    ):

        directories = [
            {
                "Directory": "Project root",

                "Path": str(BASE_DIR),
            },

            {
                "Directory": "Reports",

                "Path": str(REPORTS_DIR),
            },

            {
                "Directory": "Logs",

                "Path": str(LOGS_DIR),
            },

            {
                "Directory": "Sample data",

                "Path": str(SAMPLE_DATA_DIR),
            },
        ]

        st.dataframe(
            pd.DataFrame(directories),

            use_container_width=True,

            hide_index=True,
        )


# ==========================================================
# 31. SETTINGS PAGE
# ==========================================================

def render_settings() -> None:
    """Render application settings and privacy diagnostics."""

    render_page_header(
        "Settings",

        "Review workbook limits, matching preferences, "
        "privacy controls and session data status.",
    )

    configuration_tab, privacy_tab, storage_tab = (
        st.tabs([
            "Configuration",
            "Privacy & Session",
            "Local Storage",
        ])
    )

    with configuration_tab:

        render_application_settings()

    with privacy_tab:

        render_privacy_settings()

        st.divider()

        render_session_privacy_status()

    with storage_tab:

        render_storage_privacy_status()


# ==========================================================
# 32. HELP AND GUIDE PAGE
# ==========================================================

def render_help_guide() -> None:
    """Display application workflow and privacy guidance."""

    render_page_header(
        "Help & Guide",

        "Learn how to perform safe Excel-based "
        "ERP data matching and migration.",
    )

    st.markdown(
        "### General Migration workflow"
    )
    st.markdown("""
1. Upload old ERP data, an empty ERPNext XLSX template and a column mapping workbook.
2. Select worksheets, header rows and first data rows.
3. Select the mapping workbook columns containing source and ERPNext header names.
4. Click **Confirm & Process Migration**.
5. Review mappings, warnings and integrity checks.
6. Click **Generate Verified Excel Files** and download both files.
""")
    st.button("Open General Migration", key="help_open_general", on_click=navigate_to, args=("General Migration",))
    st.divider()
    st.markdown(
        "### VLOOKUP Migration workflow"
    )

    st.markdown(
        """
1. Upload the source workbook.
2. Upload the destination workbook.
3. Upload the mapping workbook.
4. Select worksheets and header rows.
5. Select matching and retrieval columns.
6. Click Confirm & Process Migration.
7. Review matching results and validation findings.
8. Click Generate Verified Excel Files to acknowledge applicable warnings and generate both files.
9. Download the updated destination and audit report.
10. Clear all session data when finished.
"""
    )

    st.divider()

    st.markdown(
        "### Frequently asked questions"
    )

    with st.expander(
        "What happens when a supplier appears "
        "multiple times in the destination?"
    ):

        st.write(
            "Every eligible destination row is "
            "processed independently. The same supplier "
            "account ID can be mapped to multiple rows."
        )

        st.write(
            "Repeated supplier names do not prevent "
            "matching unless strict duplicate validation "
            "is enabled."
        )

    with st.expander(
        "What happens when the source contains "
        "conflicting account IDs?"
    ):

        st.write(
            "The application identifies the match "
            "as ambiguous and does not guess which "
            "account ID should be transferred."
        )

    with st.expander(
        "Can the destination workbook be empty?"
    ):

        st.write(
            "VLOOKUP Migration updates existing "
            "destination records. A header-only "
            "template without data records is not "
            "supported by this matching mode. Use General Migration for empty templates."
        )

    with st.expander(
        "Are existing destination values overwritten?"
    ):

        st.write(
            "Existing destination values are "
            "preserved by default. Overwriting must "
            "be explicitly enabled in the matching "
            "configuration."
        )

    with st.expander(
        "Does the application modify my original files?"
    ):

        st.write(
            "No. The application generates a separate "
            "updated destination workbook and a matching "
            "audit report."
        )

    with st.expander(
        "Is company data permanently stored?"
    ):

        st.write(
            "The normal matching workflow uses "
            "temporary session memory. No permanent "
            "migration database is integrated."
        )

        st.write(
            "Excel files and optional session-history "
            "CSV files are downloaded only through "
            "user-controlled actions."
        )

    with st.expander(
        "How do I clear all company data "
        "from the current session?"
    ):

        st.write(
            "Open Clear All Session Data in the sidebar, "
            "review the confirmation message, select "
            "the acknowledgement checkbox and click "
            "Clear All Session Data."
        )

        st.write(
            "This resets uploaded workbooks, "
            "configuration, results, generated files, "
            "temporary history and statistics."
        )

    with st.expander(
        "Does clearing the session delete "
        "downloaded Excel files?"
    ):

        st.write(
            "No. Files saved on your computer remain "
            "under your control."
        )

    with st.expander(
        "Does successful Excel export guarantee "
        "ERPNext import success?"
    ):

        st.write(
            "No. ERPNext performs additional "
            "server-side validation during import."
        )

    st.divider()

    st.button(
        "Open VLOOKUP Migration",

        key="help_open_matching",

        on_click=navigate_to,

        args=("VLOOKUP Migration",),

        type="primary",
    )


# ==========================================================
# 33. APPLICATION FOOTER
# ==========================================================

def render_footer() -> None:
    """Render the application footer."""

    footer = (
        '<div class="erp-footer">'

        f'{html.escape(APP_NAME)}'

        ' · '

        f'Version {html.escape(APP_VERSION)}'

        ' · Local processing'

        ' · Session-based data'

        '</div>'
    )

    st.markdown(
        footer,

        unsafe_allow_html=True,
    )


# ==========================================================
# 34. PAGE ROUTING
# ==========================================================

def render_selected_page(
    selected_page: str,
) -> None:
    """Render the selected application section."""

    page_renderers = {
        "Dashboard":
            render_dashboard,

        "VLOOKUP Migration":
            render_excel_matching,

        "General Migration":
            general_ui.render_general_migration,

        "Data Validation":
            render_data_validation,

        "Session History":
            render_migration_history,

        "Settings":
            render_settings,

        "Help & Guide":
            render_help_guide,
    }

    renderer = page_renderers.get(
        selected_page,
        render_dashboard,
    )

    renderer()


# ==========================================================
# 35. MAIN APPLICATION RENDERER
# ==========================================================

def render_application() -> None:
    """Initialize and render the privacy-enabled application."""

    try:

        initialize_application()

    except Exception:

        # Do not show exception contents because they
        # may contain local paths or sensitive details.

        st.error(
            "Application privacy initialization failed. "
            "Workbook processing has been disabled."
        )

        return

    initialize_session_state()

    apply_global_styles()

    selected_page = render_sidebar()

    render_session_reset_notice()

    try:

        render_selected_page(
            selected_page
        )

    except Exception:

        # Avoid displaying raw unexpected exception
        # details or confidential data in a traceback.

        st.error(
            "An unexpected application error occurred. "
            "Review the current inputs or clear the "
            "session and try again."
        )

    render_footer()


# ==========================================================
# 36. APPLICATION ENTRY POINT
# ==========================================================

def main() -> None:
    """
    Run the application using the existing hidden
    Streamlit navigation integration.

    Retains the custom sidebar navigation and avoids
    duplicate automatically generated page menus.
    """

    application_page = st.Page(
        render_application,

        title=APP_SHORT_NAME,

        default=True,
    )

    navigation = st.navigation(
        [application_page],

        position="hidden",
    )

    navigation.run()


if __name__ == "__main__":

    main()