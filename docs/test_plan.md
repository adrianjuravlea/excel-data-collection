# Workbook acceptance test plan

On a disposable copy of the synthetic workbook with the VBA project installed:

1. Open the workbook, compile the project in the VBA editor, and open each menu or form. Run the COM smoke test.
2. Add a survey and field observation. Reopen both using survey, plot, species and inclusive date filters. Update a note and verify the audit records previous and new values.
3. Add a deployment and two inspections. Add at least two species and two disturbance rows to one inspection. Verify the relationship and the original-style species summary.
4. Attempt to save a missing mandatory field, bad ISO date, absent parent, negative count, fractional count, out-of-range decimal degrees, projected coordinates without a CRS, 7.3 cm paw length and an inspection earlier than installation. Confirm rejection. Confirm a warning appears for an unpaired paw length and duplicate field encounter. Confirm duplicate active deployment fails.
5. Paste the invalid fixture into a copy of the corresponding ListObject and run full validation. Confirm report fields and open a finding. Check deactivation handling with active child records.
6. Recalculate the dashboard, select a survey and preview its one-page report. Report frequencies and reported individuals separately.
7. Export all tables, then export a date-limited selection. Test a line containing quotes, commas, newlines and Romanian characters. Verify ISO dates, nulls, decimal points, preserved IDs and paths. Save and reopen the workbook to confirm records and audit history persist.
