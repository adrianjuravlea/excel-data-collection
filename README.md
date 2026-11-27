# Wildlife field data collection

This portfolio sample adapts the supplied 2021 Apuseni and Buteasa mammal and camera monitoring forms into relational Excel tables. It uses controlled bilingual labels, source-specific mandatory fields, an explicit coordinate format, structured camera inspections and child records, and separate reported counts and specialist assessments.

The [workbook](workbook/Wildlife_Field_Data_Collection_System.xlsm) contains **synthetic demonstration data**. Excel saved it as FileFormat 52. The supplied workbook contains worksheets, native validation and formulas. The local Excel Trust Center blocks programmatic access to VBProject, so the VBA project and UserForms are supplied as source and installer code. They require installation before VBA navigation, entry, reporting, auditing and export are available. See the [verified results](docs/test_results.md).

## Open and review

Open the workbook in desktop Excel for Windows. HOME links to data entry tables, the dashboard, the survey summary and the validation table. The dashboard counts field observation records and monitoring activity. SURVEY_SUMMARY uses a Survey ID to populate the printable view. The clean and intentionally invalid sample datasets are separate.

## Rebuild in Windows PowerShell

Use a Python 3 installation and a logged-in Windows desktop session where Excel COM can start. From this directory:

```powershell
py -3 -m venv .venv
$python = ".\.venv\Scripts\python.exe"
& $python -m pip install -r requirements.txt
& $python scripts\build_workbook.py --sample --output workbook\Demo_Template.xlsm
& $python scripts\verify_workbook.py --demo --input workbook\Demo_Template.xlsm
& $python scripts\verify_samples.py
```

Omit `--sample` to build a blank instrument. For a VBA-enabled build, an authorised operator can enable **Trust access to the VBA project object model** in Excel's **File → Options → Trust Center → Trust Center Settings → Macro Settings**, subject to local policy, and reopen Excel. This setting grants programmatic access for installation. Keep the normal macro execution policy in place. Build and verify the code in a local trusted development context.

```powershell
& $python scripts\install_vba.py --template workbook\Demo_Template.xlsm --output workbook\Demo_With_VBA.xlsm --export-vba workbook\exported-vba
& $python scripts\verify_workbook.py --demo --run-macros --input workbook\Demo_With_VBA.xlsm
```

The installer creates actual Excel UserForm designer controls and wires their event handlers. With project access it exports editable BAS, CLS and FRM files and FRX companions when present. The installer also offers a rebuild path directly through `build_workbook.py --install-vba`. Excel's programmatic project access and macro execution settings are separate. Use Developer → Visual Basic → Debug → Compile VBAProject to check compilation before use. The [test plan](docs/test_plan.md) covers interactive workflows.

## Documentation

- [User guide](docs/user_guide.md)
- [Source-to-target mapping](docs/source_to_target_mapping.md)
- [Data dictionary](docs/data_dictionary.md)
- [Validation rules](docs/validation_rules.md)
- [Technical documentation](docs/technical_documentation.md)
- [Publication checklist](PUBLICATION_CHECKLIST.md)

The historical instrument remains private. The [MIT license](LICENSE) applies to newly developed code and original documentation. Release of the source-derived references or protocol extracts depends on the applicable rights and approval.

`scripts/` contains the build and verification tools. `vba/` contains importable modules, UserForm event sources and workbook code. `reference_data/` defines controlled classifications and field requirements. `sample_data/` separates clean and invalid records, and `output/` contains synthetic relational CSVs and verifications. VBA export is implemented in source. The published demonstration CSVs were generated and checked in Python. The [source note](data/raw/README.md) records provenance and explains why the original questionnaire stays local.
