"""Check synthetic fixture exports independently of VBA or the Excel installation."""
import json
from datetime import date
from decimal import Decimal, InvalidOperation

from model import ENTITIES, ISSUE_FIELDS, ROOT, fields, lookup_rows, read_csv, write_csv

def reference_sets(clean):
    from model import LOOKUPS
    refs = {key: {item["code"] for item in lookup_rows(key)} for key in LOOKUPS}
    for name, scope in (("FIELD_SPECIES", "field"), ("CAMERA_SPECIES_CODES", "camera")):
        refs[name] = {item["code"] for item in lookup_rows("LOOKUP_SPECIES") if item["scope"] in ("both",scope)}
    for entity, rows in clean.items():
        refs[entity] = {row[fields(entity)[0]] for row in rows if row["active"] == "true"}
    return refs

def checks(entity, row, refs, sheet_row):
    result = []
    def add(rule, field, message):
        result.append(dict(record_type=entity, record_id=row[fields(entity)[0]], rule=rule, severity="ERROR",
                           field=field, message=message, sheet_row=sheet_row))
    for definition in ENTITIES[entity]:
        key, kind = definition["field"], definition["type"]
        value = row[key]
        if not value:
            if definition["required"] or kind == "id":
                add("REQUIRED", key, "Required value is missing")
            continue
        if kind.startswith("ref/") and value not in refs[kind[4:]]:
            add("REFERENCE", key, "Unknown code or parent ID")
        elif kind == "bool" and value not in {"true","false"}:
            add("BOOLEAN", key, "Invalid Boolean value")
        elif kind == "date":
            try:
                if date.fromisoformat(value).isoformat() != value:
                    raise ValueError
            except ValueError:
                add("DATE", key, "Expected YYYY-MM-DD")
        elif "," in kind and value not in kind.split(","):
            add("OPTION", key, "Unknown option")
        elif kind in {"integer","nonneg","half"}:
            try:
                number = Decimal(value)
                if not number.is_finite() or number < 0:
                    add("NUMBER", key, "Expected a nonnegative number")
                elif kind == "integer" and number != int(number):
                    add("INTEGER", key, "Expected a whole number")
                elif kind == "half" and (number == 0 or number * 2 != int(number * 2)):
                    add("MEASUREMENT", key, "Expected a positive multiple of 0.5 cm")
            except InvalidOperation:
                add("NUMBER", key, "Expected a number")
    coordinate_format = row.get("coordinate_format")
    if coordinate_format in {"Decimal degrees", "Projected"}:
        try:
            n, e = (Decimal(row[field]) for field in ("coordinate_n", "coordinate_e"))
            if not (n.is_finite() and e.is_finite()) or coordinate_format == "Decimal degrees" and (abs(n)>90 or abs(e)>180):
                add("COORDINATE","coordinate_n / coordinate_e","Coordinate pair is outside the selected format")
        except InvalidOperation:
            add("COORDINATE","coordinate_n / coordinate_e","Expected numeric coordinates")
        if coordinate_format == "Projected" and not row.get("coordinate_crs"):
            add("COORDINATE","coordinate_crs","Projected coordinates require a CRS")
    return result

def verify():
    clean = {entity: read_csv(ROOT/"sample_data"/"clean"/(entity.lower()+".csv")) for entity in ENTITIES}
    refs = reference_sets(clean)
    clean_issues = []
    for entity, rows in clean.items():
        id_field = fields(entity)[0]
        assert len({row[id_field] for row in rows}) == len(rows)
        assert all(row[id_field].startswith("SYN-") for row in rows)
        assert rows == read_csv(ROOT/"output"/(entity.lower()+".csv"))
        for index, row in enumerate(rows, 4):
            assert list(row) == fields(entity)
            clean_issues.extend(checks(entity,row,refs,index))
    invalid = read_csv(ROOT/"sample_data"/"invalid"/"field_observations.csv")
    expected = {"REQUIRED","REFERENCE","NUMBER","MEASUREMENT","COORDINATE"}
    invalid_issues = [issue for index, row in enumerate(invalid, 4) for issue in checks("FIELD_OBSERVATIONS",row,refs,index)]
    assert {issue["rule"] for issue in invalid_issues} == expected
    assert not clean_issues
    write_csv(ROOT/"output"/"validation_report.csv", ISSUE_FIELDS, clean_issues)
    write_csv(ROOT/"sample_data"/"invalid"/"expected_validation_report.csv", ISSUE_FIELDS, invalid_issues)
    result = {"clean_records": sum(map(len, clean.values())), "clean_issues": len(clean_issues),
              "invalid_records": len(invalid), "invalid_issues": len(invalid_issues),
              "scope": "Python synthetic fixture checks. VBA validation and exports require the installed project."}
    payload = json.dumps(result,indent=2) + "\n"
    (ROOT/"output"/"sample_verification.json").write_text(payload,encoding="utf-8")
    print(payload, end="")

if __name__ == "__main__":
    verify()
