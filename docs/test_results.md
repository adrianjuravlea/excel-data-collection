# Workbook test results

| Check | Result |
|---|---|
| Word opens the legacy document read-only and reads both tables and notes | Passed |
| Excel COM saves a genuine FileFormat 52 workbook | Passed |
| Excel reopens the saved workbook and retains 22 worksheets and the six entity tables | Passed |
| Relational sample rows, lookup dropdowns and the 0.5 cm validation rule persist | Passed |
| Excel recalculates the dashboard, activity chart and selected survey summary | Passed |
| Camera-only plot contributes once to the distinct plot total | Passed |
| Blank rebuild reopens with empty tables and zero dashboard counts | Passed |
| Synthetic CSV fixtures preserve keys, references and expected invalid values | Passed using independent Python verification |
| VBA project installation and actual UserForm creation | Blocked by Excel Trust Center |
| VBA compilation, UserForm navigation and save/update, custom validation and warnings, audit, and live export workflow | Not executed |
| Native FRM/FRX export | Blocked by VBA project access |
| Optional PostgreSQL integration | Not executed |

Excel's error was “Programmatic access to Visual Basic Project is not trusted” (`-2146827284`). No Office settings were changed. The XLSM package contains the template and no `xl/vbaProject.bin`. Results for native workbook reconstruction and synthetic fixtures can be reproduced with `scripts/verify_workbook.py` and `scripts/verify_samples.py`. JSON verification artifacts are under `output/`.
