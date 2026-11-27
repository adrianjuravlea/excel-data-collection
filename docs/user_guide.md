# User guide

## Review the supplied workbook

Open HOME and follow its links to the tables and reports. The workbook is marked synthetic. Use table filters to browse data. The survey ID selector on SURVEY_SUMMARY switches the printable report. In direct entry, type inside the correct structured table or append using Tab from its last cell. Preserve column names, individual rows and IDs. Native validation covers supported entry cells through row 5,000. Paste and external edits can bypass native checks.

## Workflows after VBA installation

1. Open HOME and choose Application menu.
2. Choose New Survey. Enter the plot, area, date, GPS device, observers and specialist. Enter dates in YYYY-MM-DD. Tick weather options independently as applicable. Enter a duration with its Days or Hours unit.
3. Choose Field Observations. Select the survey, species, presence indicator, GPS point, coordinate format, N/E, habitat, count and substrate. Optional tracks use 0.5 cm increments. Choose Add record.
4. Choose Camera Deployment. Select a camera and enter the plot and installation date. Supply the monitoring dates as a pair or use the original period text.
5. Choose Camera Inspection. Select the deployment and enter the inspection date. The camera code defaults to the selected deployment. Save the inspection, then choose Add species and Add disturbance for each associated record. The Species summary button displays original-style count and code notation.
6. Use Search Records to locate an existing record, then Open record and Update record. Clear Active and update the record to deactivate it. Deactivate dependent records first when applicable. Save the workbook itself to persist changes to disk.
7. Choose Validate Data to check the stored table rows. Review each blocking error and acknowledge warnings individually at save if appropriate. Open applicable issues in the editor. If an ID is missing, the report can navigate to the worksheet row.
8. Choose Dashboard to recalculate and view record frequencies. The monthly chart covers the first 12 months from the earliest survey or inspection in the workbook, falling back to the current calendar year when there are no dates. Monitored plots are counted once across active survey sessions and active camera deployments.
9. Choose Export Data. Pick a local directory, then choose all record types or one table. To filter by date, select the checkbox and supply either or both bounds. The export creates a new subdirectory. Run validation before exporting if you need the report to reflect the latest edits.

A relational export may contain inactive historical records. A single-table export or a date filter can omit referenced parents. Preserve associated parent rows when importing to a database. Treat exported text as data and use a text-aware import when opening any CSV in a spreadsheet.

The printable summary keeps specialist assessment values independent of field observation frequency and reported counts. The active indicator filters field observations in the summary and dashboard. Source and converted document files are local materials.
