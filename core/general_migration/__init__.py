"""
ERP Data Migration Assistant - General Migration Module.

Purpose:
    Transfer legacy ERP data into ERPNext import templates
    using explicit column-to-column mapping.

Core principles:
    - Preserve ERPNext template column order.
    - Preserve source record order.
    - Preserve row alignment and blank cell positions.
    - Retain unmatched template columns.
    - Preserve identifiers and leading zeros.
    - Never modify original uploaded files.
    - Verify migrated data before export.
    - Process confidential data locally.

This module operates independently of Target Migration.
"""

MODULE_NAME = "General Migration"

MODULE_VERSION = "0.1.0-dev"