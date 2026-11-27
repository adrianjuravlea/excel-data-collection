"""Shared questionnaire schema and portable CSV contract."""
import csv
import json
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
ENTITIES = json.loads((ROOT / "reference_data" / "entities.json").read_text(encoding="utf-8"))
LOOKUPS = {
    "LOOKUP_SPECIES": "species", "LOOKUP_PRESENCE": "presence_indicators",
    "LOOKUP_HABITAT": "habitats", "LOOKUP_SUBSTRATE": "substrates",
    "LOOKUP_SEX_AGE": "sex_age", "LOOKUP_TRACK_AGE": "track_age",
    "LOOKUP_WEATHER": "weather", "LOOKUP_CAMERAS": "cameras",
    "LOOKUP_DISTURBANCES": "disturbances",
}
ISSUE_FIELDS = ["record_type", "record_id", "rule", "severity", "field", "message", "sheet_row"]
AUDIT_FIELDS = ["audit_id", "timestamp", "user_id", "entity_type", "record_id", "action", "field_name",
                "previous_value", "new_value", "notes"]
FORMS = {
    "frmSurveySession": "SURVEY_SESSIONS", "frmFieldObservation": "FIELD_OBSERVATIONS",
    "frmCameraDeployment": "CAMERA_DEPLOYMENTS", "frmCameraInspection": "CAMERA_INSPECTIONS",
    "frmCameraSpecies": "CAMERA_SPECIES", "frmCameraDisturbance": "CAMERA_DISTURBANCES",
}
def read_csv(path: Path):
    with path.open(encoding="utf-8-sig", newline="") as stream:
        return list(csv.DictReader(stream))

def write_csv(path: Path, fields: list[str], rows: list[dict]):
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8", newline="") as stream:
        writer = csv.DictWriter(stream, fields, lineterminator="\r\n")
        writer.writeheader()
        writer.writerows(rows)

def fields(entity):
    return [field["field"] for field in ENTITIES[entity]]

def lookup_rows(sheet):
    return read_csv(ROOT / "reference_data" / (LOOKUPS[sheet] + ".csv"))
