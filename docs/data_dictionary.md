# Workbook data dictionary

The workbook DATA_DICTIONARY table and `reference_data/entities.json` contain a field-level dictionary with technical names, field types, display labels and requiredness. Source-mandated fields are marked `source`. Application requirements are marked `system`. All main tables start with an immutable text ID and end with an Active flag.

| Table | Unit represented | Key relationships |
|---|---|---|
| SURVEY_SESSIONS | One visit to one plot | session_id is the parent key for field observations |
| FIELD_OBSERVATIONS | One presence or species record in a session | session_id plus species, presence, habitat and substrate lookup codes |
| CAMERA_DEPLOYMENTS | One installation of a specified camera | camera_code from the camera list |
| CAMERA_INSPECTIONS | One check of one deployment | deployment_id and the matching camera code |
| CAMERA_SPECIES | One reported species and count from a check | inspection_id and camera species code |
| CAMERA_DISTURBANCES | One disturbance entry | inspection_id and disturbance code |
| VALIDATION_REPORT | One rule finding for one table row | Record type, identifier and worksheet row in context |
| AUDIT_LOG | One application audit event or changed field | Timestamp, user identifier, record type and ID, action and values |
| LOOKUP tables | One permissible code with source and English labels | Lookup scope and context distinguish repeated codes |
| CONFIG | Project settings and scoped species lists | Named workbook ranges |
| DATA_DICTIONARY | One field definition per entity | Drives the VBA form installer and validation |

Dates export as ISO 8601, flags as true/false, counts as integers and track measurements as decimal centimetres. Coordinates are stored as a pair. Use numeric values for decimal degrees or projected formats. For an unspecified format, preserve the as-entered pair as text. Empty CSV fields represent null in PostgreSQL CSV mode.
