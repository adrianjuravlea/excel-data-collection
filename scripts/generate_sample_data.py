"""Create deterministic demonstration data with fictional coordinates and observer roles."""
from model import ENTITIES, ISSUE_FIELDS, ROOT, fields, write_csv

def generate():
    rows = {entity: [] for entity in ENTITIES}
    for i, (species, habitat, presence, substrate) in enumerate(
        [("UA", "MM", "U", "No"), ("CL", "DP", "OD", "Pa"), ("LL", "CM", "U", "Za"),
         ("CE", "PG", "OD", "Pa"), ("CC", "AB", "E", "Pa"), ("SS", "R", "U", "Ni")], 1
    ):
        session = (i - 1) // 2 + 1
        if i % 2:
            rows["SURVEY_SESSIONS"].append(dict(session_id=f"SYN-S-{session:02d}", plot_code=f"DEMO-{session:02d}",
                general_area="Fictional survey area", survey_date=f"2026-0{session + 3}-12", gps_device_code="DEMO-GPS",
                observers="Observer A and Observer B", specialist="Demo specialist", weather_clear="true",
                weather_cloudy="true" if session == 2 else "false", weather_wind="false", weather_rain="false",
                weather_snow="true" if session == 2 else "false", snow_depth_cm=4 if session == 2 else "",
                notes="Synthetic field exercise", assessed_ua=1 if session == 1 else "", active="true"))
        rows["FIELD_OBSERVATIONS"].append(dict(observation_id=f"SYN-O-{i:02d}", session_id=f"SYN-S-{session:02d}",
            species_code=species, presence_code=presence, gps_point_code=f"DEMO-WP-{i:02d}", coordinate_format="Projected",
            coordinate_crs="Fictional local grid", coordinate_n=10000+i*15, coordinate_e=20000+i*20,
            habitat_code=habitat, individual_count=1+i%2, substrate_code=substrate,
            front_length_cm=7.5 if presence=="U" else "", front_width_cm=4.5 if presence=="U" else "",
            notes="Synthetic observation", active="true"))
    for i in range(1, 3):
        rows["CAMERA_DEPLOYMENTS"].append(dict(deployment_id=f"SYN-D-{i:02d}", camera_code=f"PNA{i:02d}",
            camera_number=i, plot_code=f"DEMO-{i:02d}", location="Fictional camera location",
            coordinate_format="Projected", coordinate_crs="Fictional local grid", coordinate_n=10000+i*30,
            coordinate_e=20000+i*30, installation_date="2026-04-01", monitoring_start="2026-04-01",
            monitoring_end="2026-07-01", monitoring_team="Demo camera team", active="true"))
    for i in range(1, 5):
        dep = (i - 1) % 2 + 1
        rows["CAMERA_INSPECTIONS"].append(dict(inspection_id=f"SYN-I-{i:02d}", deployment_id=f"SYN-D-{dep:02d}",
            camera_code=f"PNA{dep:02d}", inspection_date=f"2026-0{4+(i-1)//2}-20", monitoring_team="Demo camera team",
            monitoring_results="Synthetic detections recorded in child rows", active="true"))
        for j, sp in enumerate(("UA", "CC" if i % 2 else "VV"), 1):
            rows["CAMERA_SPECIES"].append(dict(camera_species_id=f"SYN-C-{i:02d}-{j}", inspection_id=f"SYN-I-{i:02d}",
                species_code=sp, individual_count=j, active="true"))
        for j, kind in enumerate(("DOGS", "ATV") if i % 2 else ("TOURISTS",), 1):
            rows["CAMERA_DISTURBANCES"].append(dict(disturbance_id=f"SYN-T-{i:02d}-{j}", inspection_id=f"SYN-I-{i:02d}",
                disturbance_code=kind, notes="Synthetic disturbance", active="true"))
    for entity, values in rows.items():
        write_csv(ROOT / "sample_data" / "clean" / (entity.lower() + ".csv"), fields(entity), values)
        write_csv(ROOT / "output" / (entity.lower() + ".csv"), fields(entity), values)
    invalid = rows["FIELD_OBSERVATIONS"][0] | {"observation_id": "SYN-BAD-01", "session_id": "MISSING",
        "coordinate_format": "Decimal degrees", "individual_count": -1, "front_length_cm": 7.3, "gps_point_code": ""}
    write_csv(ROOT / "sample_data" / "invalid" / "field_observations.csv", fields("FIELD_OBSERVATIONS"), [invalid])

if __name__ == "__main__":
    generate()
