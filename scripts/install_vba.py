"""Install real VBA UserForms and modules when Excel permits VBProject access."""
import argparse
from pathlib import Path

from model import ENTITIES, FORMS, ROOT

def control(designer, kind, name, left, top, width, height, caption=None):
    item = designer.Controls.Add("Forms." + kind + ".1", name, True)
    item.Left, item.Top, item.Width, item.Height = left, top, width, height
    item.Font.Name = "Calibri"
    item.Font.Size = 10
    if caption is not None:
        item.Caption = caption
    return item

def buttons(designer, items, left, top, width=92, columns=5):
    for index, (name, caption) in enumerate(items):
        control(designer, "CommandButton", name, left + (index % columns)*(width+8),
                top + (index//columns)*27, width, 22, caption)

def field(designer, name, caption, kind, left, top, width=225):
    control(designer, "Label", name+"_label", left, top, width, 15, caption)
    return control(designer, kind, name, left, top+16, width, 20)

def size(component, width, height, title):
    designer = component.Designer
    designer.Caption = title
    # Width and Height are VBComponent design properties for VBA UserForms.
    component.Properties("Width").Value = width
    component.Properties("Height").Value = height
    return designer

def editor(component, entity):
    definitions = ENTITIES[entity]
    rows = (len(definitions)+2)//3
    height = rows*44 + (126 if entity == "CAMERA_INSPECTIONS" else 100)
    designer = size(component, 732, height, entity.replace("_", " ").title())
    control(designer, "Label", "instructions", 14, 9, 692, 15,
            "* Required. Enter dates as YYYY-MM-DD. Add a record or open it through Search to update.")
    for index, item in enumerate(definitions):
        col, row = index//rows, index%rows
        x, y = 14+col*235, 30+row*44
        name, title, kind = "f_"+item["field"], item["label"], item["type"]
        if item["required"]:
            title += " *"
        if kind == "bool":
            control(designer, "CheckBox", name, x, y+14, 220, 20, title)
            continue
        form_kind = "ComboBox" if kind.startswith("ref/") or "," in kind else "TextBox"
        entry = field(designer, name, title, form_kind, x, y, 222)
        if kind == "id":
            entry.Locked = True
        if kind == "memo":
            entry.MultiLine = True
            entry.EnterKeyBehavior = True
            entry.ScrollBars = 2
    options = [("cmdSave","Add record"),("cmdUpdate","Update record"),("cmdSearch","Search"),
               ("cmdValidate","Validate"),("cmdClear","Clear"),("cmdClose","Close")]
    y = rows*44+36
    buttons(designer, options, 14, y, 108, 6)
    if entity == "CAMERA_INSPECTIONS":
        buttons(designer, [("cmdSpecies","Add species"),("cmdDisturbances","Add disturbance"),
                          ("cmdSummary","Species summary")], 14, y+28, 125)

def menu(component):
    designer = size(component, 432, 205, "Wildlife field data collection")
    control(designer, "Label", "menu_title", 18, 12, 390, 20, "Field data collection and reporting").Font.Size = 13
    buttons(designer, [("cmdSurvey","New Survey"),("cmdField","Field Observations"),
        ("cmdDeployment","Camera Deployment"),("cmdInspection","Camera Inspection"),
        ("cmdSearch","Search Records"),("cmdValidation","Validate Data"),("cmdDashboard","Dashboard"),
        ("cmdExport","Export Data"),("cmdHelp","Help"),("cmdClose","Close")],18,45,125,3)

def search(component):
    designer = size(component, 655, 350, "Search and edit records")
    entries = [("recordType","Record type (blank for all)","ComboBox"),("filter_session","Survey ID","TextBox"),
        ("filter_plot","Plot code","TextBox"),("filter_camera","Camera code","TextBox"),
        ("filter_species","Species code","TextBox"),("filter_from","From YYYY-MM-DD","TextBox"),
        ("filter_to","To YYYY-MM-DD","TextBox")]
    for i, (name, title, kind) in enumerate(entries):
        field(designer, name, title, kind, 14+(i%4)*155, 12+(i//4)*43, 145)
    control(designer, "Label", "results_label", 14, 105, 615, 16, "Record type | Record ID | Plot | Date | Status")
    results = control(designer, "ListBox","results",14,122,615,150)
    results.ColumnCount, results.ColumnWidths = 5, "145 pt;175 pt;90 pt;90 pt;80 pt"
    buttons(designer, [("cmdSearch","Search"),("cmdEdit","Open record"),("cmdClose","Close")],14,284)

def validation(component):
    designer = size(component, 820, 355, "Workbook validation report")
    control(designer,"Label","title",14,10,783,17,"Record type | Record ID | Rule | Severity | Field | Message")
    results = control(designer,"ListBox","results",14,30,780,240)
    results.ColumnCount, results.ColumnWidths = 7, "114 pt;117 pt;75 pt;52 pt;102 pt;290 pt;0 pt"
    buttons(designer,[("cmdOpen","Open record"),("cmdClose","Close")],14,283)

def export_form(component):
    designer = size(component, 520, 245, "Export relational CSV files")
    field(designer,"directory","Export folder","TextBox",14,12,375)
    buttons(designer,[("cmdBrowse","Browse")],401,28,83)
    field(designer,"recordType","Record type (blank for all)","ComboBox",14,55,220)
    control(designer,"CheckBox","filtered",255,70,220,21,"Filter by date range")
    field(designer,"filter_from","From YYYY-MM-DD","TextBox",14,102,220)
    field(designer,"filter_to","To YYYY-MM-DD","TextBox",255,102,229)
    buttons(designer,[("cmdExport","Export CSV"),("cmdClose","Close")],14,156,105)

def code(path):
    return path.read_text(encoding="utf-8")

def install_into(book, export_dir=None):
    project = book.VBProject  # Trust Center exceptions are reported without changing settings.
    components = project.VBComponents
    module_files = sorted((ROOT/"vba"/"modules").glob("*.bas"))
    form_designs = {**{name: lambda component, entity=entity: editor(component, entity)
                      for name, entity in FORMS.items()},
                    "frmMainMenu": menu, "frmSearchRecords": search,
                    "frmValidationReport": validation, "frmExport": export_form}
    existing = {components.Item(i).Name.casefold() for i in range(1, components.Count+1)}
    generated = {p.stem.casefold() for p in module_files} | {name.casefold() for name in form_designs}
    if existing & generated:
        raise ValueError("The workbook already contains portfolio components. Use a fresh template.")
    for source in module_files:
        component = components.Add(1)
        component.Name = source.stem
        source_body = "\n".join(line for line in code(source).splitlines() if not line.startswith("Attribute "))
        component.CodeModule.AddFromString(source_body)
    for name, design in form_designs.items():
        component = components.Add(3)
        component.Name = name
        design(component)
        component.CodeModule.AddFromString(code(ROOT/"vba"/"forms"/(name+".vba")))
    workbook_module = components.Item(book.CodeName).CodeModule
    if workbook_module.CountOfLines:
        raise ValueError("Expected an empty ThisWorkbook code module")
    workbook_module.AddFromString(code(ROOT/"vba"/"workbook"/"ThisWorkbook.vba"))
    if export_dir:
        export_dir.mkdir(parents=True, exist_ok=False)
        for index in range(1, components.Count + 1):
            component = components.Item(index)
            extension = {1: ".bas", 2: ".cls", 3: ".frm", 100: ".cls"}.get(component.Type)
            if extension and (component.Type != 100 or component.Name == book.CodeName):
                component.Export(str((export_dir/(component.Name+extension)).resolve()))

def install(template, output, export_dir):
    import win32com.client
    if output.exists():
        raise FileExistsError(output)
    if output.suffix.lower() != ".xlsm":
        raise ValueError("Choose an .xlsm output path")
    excel = win32com.client.DispatchEx("Excel.Application")
    excel.DisplayAlerts = False
    excel.AutomationSecurity = 3
    workbook = None
    try:
        workbook = excel.Workbooks.Open(str(template.resolve()), 0, True)
        install_into(workbook, export_dir)
        home = workbook.Worksheets("HOME")
        home.Range("A5").Value = "Open the Application menu to enter, validate and export records."
        button = home.Shapes.AddShape(5, 470, 100, 165, 33)
        button.TextFrame.Characters().Text = "Application menu"
        button.OnAction = "ShowMainMenu"
        output.parent.mkdir(parents=True, exist_ok=True)
        workbook.SaveAs(str(output.resolve()), 52)
    finally:
        if workbook is not None:
            workbook.Close(False)
        excel.Quit()

if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--template", type=Path, required=True)
    parser.add_argument("--output", type=Path, required=True)
    parser.add_argument("--export-vba", type=Path)
    args = parser.parse_args()
    install(args.template, args.output, args.export_vba)
