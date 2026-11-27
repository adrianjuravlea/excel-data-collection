"""Reopen in Excel, confirm native features and optionally run VBA smoke tests."""
import argparse
import json
from pathlib import Path
from zipfile import ZipFile

from model import ENTITIES, LOOKUPS, fields

def require(condition, message):
    if not condition:
        raise AssertionError(message)

def verify(path, demo=False, run_macros=False, empty=False):
    import win32com.client
    with ZipFile(path) as package:
        members = package.namelist()
        require("macroEnabled.main+xml" in package.read("[Content_Types].xml").decode(), "Expected XLSM content type")
        vba = "xl/vbaProject.bin" in members
        require(not run_macros or vba, "The workbook does not contain a VBA project")
    excel = win32com.client.DispatchEx("Excel.Application")
    excel.DisplayAlerts = False
    if not run_macros:
        excel.AutomationSecurity = 3
    book = None
    try:
        book = excel.Workbooks.Open(str(path.resolve()), 0, True)
        require(book.FileFormat == 52, "Workbook was not saved by Excel in FileFormat 52")
        names = [book.Worksheets(index).Name for index in range(1, book.Worksheets.Count+1)]
        expected = {"HOME", "DASHBOARD", "SURVEY_SUMMARY", "VALIDATION_REPORT", "CONFIG", "AUDIT_LOG",
                    "DATA_DICTIONARY", *ENTITIES, *LOOKUPS}
        require(set(names) == expected and len(names) == len(expected), "Expected worksheet set")
        excel.CalculateFull()
        sizes = {}
        for entity, spec in ENTITIES.items():
            table = book.Worksheets(entity).ListObjects(1)
            require(list(table.HeaderRowRange.Value2[0]) == fields(entity), f"{entity} headers")
            sizes[entity] = int(excel.WorksheetFunction.CountA(table.ListColumns(1).Range)) - 1
            for index, item in enumerate(spec, 1):
                if item["type"].startswith("ref/") or "," in item["type"]:
                    require(book.Worksheets(entity).Cells(4, index).Validation.Type == 3, f"{entity}.{item['field']} dropdown")
                if item["type"] == "half":
                    require(book.Worksheets(entity).Cells(4, index).Validation.Type == 7, f"{entity}.{item['field']} paw validation")
        dashboard = book.Worksheets("DASHBOARD")
        values = [row[0] for row in dashboard.Range("B4:B10").Value2]
        require(dashboard.ChartObjects().Count == 1, "Missing dashboard chart")
        summary = book.Worksheets("SURVEY_SUMMARY")
        if demo:
            require(list(sizes.values()) == [3,6,2,4,8,6], "Synthetic records did not persist")
            require(values == [3,6,3,2,4,0,0], f"Unexpected dashboard calculation: {values}")
            require(summary.Range("B4").Value2 == "DEMO-01" and summary.Range("B5").Value2 == "2026-04-12",
                    "Survey summary lookup or date failed")
            deployment = book.Worksheets("CAMERA_DEPLOYMENTS").ListObjects(1)
            deployment.ListColumns("plot_code").DataBodyRange.Cells(1, 1).Value2 = "DEMO-CAMERA-ONLY"
            excel.CalculateFull()
            require(dashboard.Range("B6").Value2 == 4, "Camera-only plot missing from deduplicated plot metric")
        if empty:
            require(not any(sizes.values()), f"Empty build contains rows: {sizes}")
            require(values == [0] * 7, f"Empty dashboard must evaluate to zeros: {values}")
        macro_result = excel.Run(f"'{book.Name}'!RunSmokeTests") if run_macros else None
        return {"excel_version": excel.Version, "file_format": book.FileFormat, "worksheets": len(names),
                "table_records": sizes, "dashboard_counts": values, "vba_project_present": vba,
                "vba_smoke_test": macro_result or "not executed"}
    finally:
        if book is not None:
            book.Close(False)
        excel.Quit()

if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--input", type=Path, required=True)
    mode = parser.add_mutually_exclusive_group()
    mode.add_argument("--demo", action="store_true")
    mode.add_argument("--empty", action="store_true")
    parser.add_argument("--run-macros", action="store_true")
    parser.add_argument("--report", type=Path)
    args = parser.parse_args()
    result = json.dumps(verify(args.input, args.demo, args.run_macros, args.empty), indent=2)
    if args.report:
        args.report.write_text(result+"\n", encoding="utf-8")
    print(result)
