# Validation rules

## Original instrument requirements

A survey requires plot code, general area, survey date, GPS device code, observers and the specialist from the summary section. A field observation requires species, indicator, point code, N/E, habitat, total individuals and substrate. Weather and supporting notes are optional. Source track measurements use 0.5 cm increments. A printable survey summary flags unfilled manual counts for the seven named mammal species.

## Application quality checks

- Each record has an ID, valid parent where required, valid controlled codes and a Boolean active state. Invalid worksheet cells receive a finding.
- Active children require active parents. A parent with active children cannot be deactivated through the form. Historical inactive children retain their references.
- Nonnegative integer counts, nonnegative weather duration and snow depth, positive half-centimetre measurements and comparable sex/age counts are checked. A missing partner for a supplied paw measurement produces a warning. A sex/age code and its count are paired.
- Other species, Other presence and Other disturbances require text descriptions.
- A coordinate pair is checked using the selected format. Geographic bounds apply to decimal degrees only. Projected coordinates require a CRS label. The unspecified format preserves the source notation.
- Monitoring start and end dates must be paired and ordered, and the start must be on or after installation. Inspections before installation are errors. Inspections outside a defined monitoring period are warnings. Inspection and deployment camera codes must agree.
- IDs are unique per table. The same camera and installation day triggers a duplicate deployment error when active. The same survey, species, Other description, presence and GPS point combination triggers a warning for possible duplicate field observations. This key can identify repeated detections that deserve review.
- Native Excel validations provide dropdowns, dates, number constraints and paw increment checks. Full VBA validation reads structured-table rows, including those entered directly, when the VBA project has been installed.

Blocking errors prevent form saves. An accepted warning is written with the audit event. The application preserves user data values and requires users to make any correction.
