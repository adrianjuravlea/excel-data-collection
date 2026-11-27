# Work sample for UNESCO vacancy 24494

## Wildlife field data collection and validation

This newly developed demonstration adapts a Romanian 2021 field instrument for mammal monitoring and camera inspections in the Apuseni and Buteasa protected areas. It translates a paper questionnaire into an Excel collection design with bilingual controlled classifications, documented mandatory and optional fields, and relational records. The supplied historical instrument informs the design. The demonstration workbook contains fictional data and was developed for this portfolio.

The Excel COM builder creates six entity tables, separate reference lists, native Excel entry checks, a printable survey summary and a record-frequency dashboard. An explicit coordinate format lets an operator distinguish geographic values from projected and unspecified source notation. The VBA sources implement editors, hierarchical record selection, quality checks, an application-level audit trail, record search and UTF-8 relational CSV export. The field and camera datasets use stable IDs and independent child rows for species and disturbances.

Excel 16.0 created and reopened a 22-sheet XLSM template. The native checks confirmed 3 survey sessions, 6 field observations, 2 camera deployments, 4 inspections, 8 camera species rows and 6 disturbance rows. Sample verification checked all 29 clean records and detected five expected issues in a separate invalid fixture. Excel Trust Center policy blocked access to the VBA project, so the local workbook contains no VBA project. Design-time UserForm creation, compilation, macro execution and interactive acceptance remain unverified. The installation script and editable source are provided for an authorised Excel session.

The sample is relevant to UIS vacancy 24494 through questionnaire analysis, instrument design, controlled classifications, entry and relational validation, reporting, and structured export. The historical field instrument and the newly authored demonstration retain separate provenance.

The supplied legacy questionnaire is retained locally with a matching checksum. Publication of the synthetic demonstration and its source files is pending manual upload. [Target GitHub repository](https://github.com/adrianjuravlea/excel-data-collection)
