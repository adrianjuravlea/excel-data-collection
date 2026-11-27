"""Build a genuine FileFormat 52 workbook through desktop Excel COM."""
import argparse
from datetime import date
from pathlib import Path

from model import AUDIT_FIELDS, ENTITIES, ISSUE_FIELDS, LOOKUPS, ROOT, lookup_rows, read_csv
from generate_sample_data import generate

def rgb(red, green, blue):
    return red + 256 * green + 65536 * blue

def serial(value):
    return (date.fromisoformat(value) - date(1899, 12, 30)).days

def coerce(value, kind):
    if value == "":
        return None
    if kind == "date":
        return serial(value)
    if kind == "bool":
        return value.lower() == "true"
    if kind in {"integer", "half", "nonneg"}:
        return float(value)
    if kind == "coord":
        try:
            return float(value)
        except ValueError:
            pass
    return value

def table(sheet, columns, rows, kinds=None):
    sheet.Rows(1).RowHeight = 28
    sheet.Range("A1").Value = sheet.Name.replace("_", " ").title()
    sheet.Range("A1").Font.Size = 20
    sheet.Range("A1").Font.Bold = True
    sheet.Range("A1").Font.Color = rgb(18, 66, 78)
    sheet.Rows(2).RowHeight = 9
    count = len(columns)
    header = sheet.Range(sheet.Cells(3, 1), sheet.Cells(3, count))
    header.Value = (tuple(columns),)
    if kinds:
        for i, kind in enumerate(kinds, 1):
            if kind in {"id", "text", "memo"} or kind.startswith("ref/"):
                sheet.Columns(i).NumberFormat = "@"
            if kind == "date":
                sheet.Columns(i).NumberFormat = "yyyy-mm-dd"
    end = 3 + len(rows)
    if rows:
        sheet.Range(sheet.Cells(4, 1), sheet.Cells(end, count)).Value2 = tuple(tuple(row) for row in rows)
    obj = sheet.ListObjects.Add(1, sheet.Range(sheet.Cells(3, 1), sheet.Cells(end, count)), None, 1)
    obj.Name = "t_" + sheet.Name.lower()
    obj.TableStyle = "TableStyleMedium2"
    for i, column in enumerate(columns, 1):
        sheet.Columns(i).ColumnWidth = max(15, min(33, len(column) + 4))
    return obj

def add_named_list(book, name, formula):
    book.Names.Add(Name=name, RefersTo=formula)

def data_validation(book):
    for entity, definitions in ENTITIES.items():
        sheet = book.Worksheets(entity)
        for i, item in enumerate(definitions, 1):
            kind = item["type"]
            target = sheet.Range(sheet.Cells(4, i), sheet.Cells(5000, i))
            target.Validation.Delete()
            if kind.startswith("ref/"):
                target.Validation.Add(3, 1, 1, "=list_" + kind.split("/")[1].lower())
            elif "," in kind:
                target.Validation.Add(3, 1, 1, kind)
            elif kind in {"integer", "nonneg"}:
                target.Validation.Add(1 if kind == "integer" else 2, 1, 7, "0")
            elif kind == "half":
                address = sheet.Cells(4, i).Address.replace("$", "")
                target.Validation.Add(7, 1, 1, f'=OR({address}="",AND(ISNUMBER({address}),{address}>0,MOD({address}*2,1)=0))')
            elif kind == "date":
                target.Validation.Add(4, 1, 1, '=DATE(1900,1,1)', '=DATE(9999,12,31)')
            else:
                continue
            target.Validation.IgnoreBlank = True
            target.Validation.ShowError = True
            target.Validation.ErrorTitle = "Check the field"
            target.Validation.ErrorMessage = "Choose a listed value or enter a value in the required format."

def formula(sheet, address, value):
    try:
        sheet.Range(address).Formula = value
    except Exception as error:
        raise RuntimeError(f"{sheet.Name}!{address}: {value}") from error

def dashboard(book):
    sheet = book.Worksheets("DASHBOARD")
    sheet.Range("A1").Value = "Monitoring dashboard"
    sheet.Range("A2").Value = "Observation frequency and activity"
    metrics = [
        ("Survey sessions", '=COUNTIF(t_survey_sessions[active],TRUE)'),
        ("Field observations", '=COUNTIF(t_field_observations[active],TRUE)'),
        ("Monitored plots",
         '=IFERROR(SUMPRODUCT((t_survey_sessions[active]=TRUE)*(t_survey_sessions[plot_code]<>"")/'
         'COUNTIFS(t_survey_sessions[plot_code],t_survey_sessions[plot_code]&"",'
         't_survey_sessions[active],t_survey_sessions[active])),0)'
         '+IFERROR(SUMPRODUCT((t_camera_deployments[active]=TRUE)*(t_camera_deployments[plot_code]<>"")*'
         '(COUNTIFS(t_survey_sessions[plot_code],t_camera_deployments[plot_code]&"",t_survey_sessions[active],TRUE)=0)/'
         'COUNTIFS(t_camera_deployments[plot_code],t_camera_deployments[plot_code]&"",'
         't_camera_deployments[active],t_camera_deployments[active])),0)'),
        ("Camera deployments", '=COUNTIF(t_camera_deployments[active],TRUE)'),
        ("Camera inspections", '=COUNTIF(t_camera_inspections[active],TRUE)'),
        ("Validation errors", '=COUNTIF(t_validation_report[severity],"ERROR")'),
        ("Missing required fields", '=COUNTIF(t_validation_report[rule],"REQUIRED")'),
    ]
    for i, (label, value) in enumerate(metrics, 4):
        sheet.Cells(i, 1).Value = label
        formula(sheet, f"B{i}", value)
    sheet.Range("A12").Value = "Counts are records. Repeated detections may refer to the same animal."
    blocks = [("A", "B", "LOOKUP_SPECIES", "species_code"), ("D", "E", "LOOKUP_PRESENCE", "presence_code"),
              ("G", "H", "LOOKUP_HABITAT", "habitat_code")]
    for col, val, lookup, field in blocks:
        sheet.Range(f"{col}14").Value = lookup.replace("LOOKUP_", "").title()
        sheet.Range(f"{val}14").Value = "Records"
        for i, item in enumerate(lookup_rows(lookup), 15):
            sheet.Range(f"{col}{i}").Value = item["label_en"]
            formula(sheet, f"{val}{i}", f'=COUNTIFS(t_field_observations[{field}],"{item["code"]}",t_field_observations[active],TRUE)')
    sheet.Range("A30:C30").Value = (("Month", "Surveys", "Inspections"),)
    for i in range(31, 43):
        if i == 31:
            dates = "t_survey_sessions[survey_date],t_camera_inspections[inspection_date]"
            earliest = f"MIN({dates})"
            formula(sheet, "A31", f'=IF(COUNT({dates}),DATE(YEAR({earliest}),MONTH({earliest}),1),DATE(YEAR(TODAY()),1,1))')
        else:
            formula(sheet, f"A{i}", f"=EDATE(A{i-1},1)")
        for col, entity, field in (("B","survey_sessions","survey_date"),("C","camera_inspections","inspection_date")):
            series = f't_{entity}[{field}]'
            formula(sheet, f"{col}{i}", f'=COUNTIFS({series},">="&A{i},{series},"<"&EDATE(A{i},1),t_{entity}[active],TRUE)')
    sheet.Range("A31:A42").NumberFormat = "mmm yyyy"
    for address in ("A14:B14", "D14:E14", "G14:H14", "A30:C30"):
        sheet.Range(address).Interior.Color = rgb(18, 66, 78)
        sheet.Range(address).Font.Color = rgb(255, 255, 255)
    sheet.Range("B9:B10").FormatConditions.Add(1, 5, "0").Interior.Color = rgb(255, 220, 199)
    # Native chart linked to formulas and refreshed when dates or records change.
    chart = sheet.ChartObjects().Add(470, 525, 540, 235).Chart
    chart.ChartType = 51
    chart.SetSourceData(sheet.Range("A30:C42"))
    chart.HasTitle = True
    chart.ChartTitle.Text = "Monitoring activity by month"
    sheet.Columns("A").ColumnWidth = 31
    for column in ("D", "G"):
        sheet.Columns(column).ColumnWidth = 32

def survey_summary(book, sample):
    sheet = book.Worksheets("SURVEY_SUMMARY")
    sheet.Range("A1").Value = "Printable survey summary"
    sheet.Range("A3").Value = "Survey ID"
    sheet.Range("B3").Value = "SYN-S-01" if sample else ""
    sheet.Range("B3").Validation.Add(3, 1, 1, "=list_survey_sessions")
    for i, (title, field) in enumerate([("Plot", "plot_code"), ("Date", "survey_date"), ("Specialist", "specialist"),
                                       ("General observations", "notes"), ("Other assessed species", "assessed_other")], 4):
        sheet.Cells(i, 1).Value = title
        formula(sheet, f"B{i}", f'=IFERROR(INDEX(t_survey_sessions[{field}],MATCH(B$3,t_survey_sessions[session_id],0))&"","")' if field != "survey_date" else
                '=IFERROR(TEXT(INDEX(t_survey_sessions[survey_date],MATCH(B$3,t_survey_sessions[session_id],0)),"yyyy-mm-dd"),"")')
    sheet.Range("A10:D10").Value = (("Species", "Observation records", "Individuals reported", "Manual assessment"),)
    for i, item in enumerate((x for x in lookup_rows("LOOKUP_SPECIES") if x["scope"] != "camera"), 11):
        code = item["code"]
        sheet.Cells(i, 1).Value = item["label_en"]
        filters = f't_field_observations[session_id],$B$3,t_field_observations[species_code],"{code}",t_field_observations[active],TRUE'
        formula(sheet, f"B{i}", f"=COUNTIFS({filters})")
        formula(sheet, f"C{i}", f"=SUMIFS(t_field_observations[individual_count],{filters})")
        if code not in {"OTHER", "CMU"}:
            expr = f'INDEX(t_survey_sessions[assessed_{code.lower()}],MATCH(B$3,t_survey_sessions[session_id],0))'
            formula(sheet, f"D{i}", f'=IFERROR(IF(ISBLANK({expr}),"",{expr}),"")')
    sheet.Range("A21").Value = "Reported counts may include repeat sightings or signs."
    formula(sheet, "A22", '=IF(B3="","",IF(COUNT(D11:D17)=7,"Manual assessment complete","Manual assessment has unfilled species totals"))')
    sheet.Range("A23").Value = "Other observed species descriptions are in Field Observations."
    sheet.Columns("A:D").ColumnWidth = 25
    sheet.Range("A10:D10").Interior.Color = rgb(18, 66, 78)
    sheet.Range("A10:D10").Font.Color = rgb(255, 255, 255)
    sheet.PageSetup.PrintArea = "$A$1:$D$23"
    sheet.PageSetup.Zoom = False
    sheet.PageSetup.FitToPagesWide = 1
    sheet.PageSetup.FitToPagesTall = 1

def build(output: Path, sample: bool, install: bool):
    import win32com.client
    if output.suffix.lower() != ".xlsm":
        raise ValueError("The output path must end in .xlsm")
    if output.exists():
        raise FileExistsError(output)
    excel = win32com.client.DispatchEx("Excel.Application")
    excel.DisplayAlerts = False
    excel.ScreenUpdating = False
    book = None
    try:
        book = excel.Workbooks.Add(-4167)
        home = book.Worksheets(1)
        home.Name = "HOME"
        names = ["SURVEY_SUMMARY","DASHBOARD",*ENTITIES,"VALIDATION_REPORT",*LOOKUPS,"CONFIG","AUDIT_LOG","DATA_DICTIONARY"]
        for name in names:
            sheet = book.Worksheets.Add(After=book.Worksheets(book.Worksheets.Count))
            sheet.Name = name
        for entity, definitions in ENTITIES.items():
            columns = [item["field"] for item in definitions]
            kinds = [item["type"] for item in definitions]
            data = read_csv(ROOT / "sample_data" / "clean" / (entity.lower()+".csv")) if sample else []
            table(book.Worksheets(entity), columns,
                  [[coerce(row.get(col, ""), kind) for col, kind in zip(columns, kinds)] for row in data], kinds)
            add_named_list(book, "list_"+entity.lower(), f"=t_{entity.lower()}[{columns[0]}]")
        for name in LOOKUPS:
            data = lookup_rows(name)
            table(book.Worksheets(name), list(data[0]), [list(row.values()) for row in data])
            add_named_list(book, "list_"+name.lower(), f"=t_{name.lower()}[code]")
        species = lookup_rows("LOOKUP_SPECIES")
        config = book.Worksheets("CONFIG")
        table(config, ["setting","value"], [("demo_mode", "synthetic" if sample else "empty"),
                                               ("date_format", "YYYY-MM-DD"), ("schema_version","1.0")])
        for col, label, scope in (("D","field_species","field"),("E","camera_species_codes","camera")):
            codes = [r["code"] for r in species if r["scope"] in ("both", scope)]
            config.Range(f"{col}3").Value = label
            config.Range(f"{col}4:{col}{len(codes)+3}").Value2 = tuple((code,) for code in codes)
            add_named_list(book, "list_"+label, f"=CONFIG!${col}$4:${col}${len(codes)+3}")
        dictionary = [(entity, item["field"], item["label"], item["type"], item["required"])
                      for entity, items in ENTITIES.items() for item in items]
        table(book.Worksheets("DATA_DICTIONARY"), ["record_type","field","label","field_type","requirement"], dictionary)
        table(book.Worksheets("VALIDATION_REPORT"), ISSUE_FIELDS, [])
        table(book.Worksheets("AUDIT_LOG"), AUDIT_FIELDS, [])
        data_validation(book)
        dashboard(book)
        survey_summary(book, sample)
        home.Range("A1").Value = "Wildlife field data collection"
        home.Range("A2").Value = "Synthetic demonstration workbook" if sample else "Field data entry workbook"
        home.Range("A4").Value = "Open a data table or a report"
        home.Range("A5").Value = ("Use the Application menu below for form entry." if install else
                                   "VBA installation pending. Tables and formulas are available for review.")
        for i, name in enumerate(["DASHBOARD","SURVEY_SUMMARY",*ENTITIES,"VALIDATION_REPORT","DATA_DICTIONARY"], 7):
            home.Hyperlinks.Add(home.Cells(i, 1), "", "'" + name + "'!A1", "", name.replace("_"," ").title())
        home.Columns("A").ColumnWidth = 77
        for sheet in book.Worksheets:
            sheet.Range("A1").Font.Size = 21
            sheet.Range("A1").Font.Bold = True
            sheet.Range("A1").Font.Color = rgb(18, 66, 78)
            sheet.Tab.Color = rgb(18, 66, 78) if sheet.Name in {"HOME","DASHBOARD","SURVEY_SUMMARY"} else rgb(74, 121, 137)
            sheet.Activate()
            excel.ActiveWindow.DisplayGridlines = False
            if sheet.ListObjects.Count:
                excel.ActiveWindow.SplitRow = 3
                excel.ActiveWindow.FreezePanes = True
        if install:
            from install_vba import install_into
            install_into(book)
            button = home.Shapes.AddShape(5, 470, 100, 165, 33)
            button.TextFrame.Characters().Text = "Application menu"
            button.OnAction = "ShowMainMenu"
        home.Activate()
        excel.CalculateFull()
        output.parent.mkdir(parents=True, exist_ok=True)
        book.SaveAs(str(output.resolve()), 52)
    finally:
        if book is not None:
            book.Close(False)
        excel.ScreenUpdating = True
        excel.Quit()

if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--output", type=Path, required=True)
    parser.add_argument("--sample", action="store_true")
    parser.add_argument("--install-vba", action="store_true")
    args = parser.parse_args()
    if args.sample:
        generate()
    build(args.output, args.sample, args.install_vba)
