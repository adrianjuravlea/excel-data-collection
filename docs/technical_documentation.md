# Workbook architecture

```mermaid
erDiagram
    SURVEY_SESSIONS ||--o{ FIELD_OBSERVATIONS : contains
    CAMERA_DEPLOYMENTS ||--o{ CAMERA_INSPECTIONS : receives
    CAMERA_INSPECTIONS ||--o{ CAMERA_SPECIES : reports
    CAMERA_INSPECTIONS ||--o{ CAMERA_DISTURBANCES : describes
```

The Excel COM builder creates ListObjects, worksheets, named lookup ranges, documentation, reporting formulas, one chart and a one-page summary print area. PowerShell is used for read-only legacy Word inspection. The questionnaire schema lives in one JSON file. The same schema populates the dictionary, native validation, sample dataset, form designer controls and verification. COM uses a dedicated Excel instance and saves as format 52. The template and the installed workbook use distinct paths. The installer requires an empty VBA project and respects Trust Center settings.

VBA separates data access and identifiers, editors, validation, search, audit, reporting and UTF-8 export. The UserForm event source is under `vba/forms`. The installer first creates real design-time forms and controls, then attaches this event code. Modules use late-bound Windows Office-compatible COM objects for dictionaries, streams and filesystem operations. No external network service is used.

Audit is an application-level change log. Users can edit the workbook directly, and those edits do not generate audit events. The audit can be edited by users with workbook access. Use a single writer for each workbook instance. The form saves records and audit rows together and attempts to restore both if a write fails. Saving the Excel workbook persists changes after form operations.

Export writes each batch to a new directory. The seven output tables use CRLF, UTF-8 without a BOM, stable headers and CSV escaping. Excel regional settings drive the accepted form numeric notation. Export serialises numeric output with an invariant decimal point. A date-filter for child tables inherits the parent's survey or inspection date. A filtered validation report resolves the current record location. Refresh validation before export. Optional PostgreSQL DDL is provided in `sql/`, with separate reference and cross-record constraints implemented in the workbook source. SQL execution was outside the local tests.

The legacy questionnaire was opened read-only in Word 16.0. Its two tables had 263 and 210 physical cells; the first contains merged headers and the second repeats inspection slots. See the [mapping](source_to_target_mapping.md). The original SHA-256 is recorded in the portfolio execution report.
