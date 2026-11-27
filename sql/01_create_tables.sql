BEGIN;
CREATE SCHEMA IF NOT EXISTS wildlife_demo;
CREATE TABLE IF NOT EXISTS wildlife_demo.survey_sessions (
    session_id text PRIMARY KEY,
    plot_code text NOT NULL,
    general_area text NOT NULL,
    survey_date date NOT NULL,
    gps_device_code text NOT NULL,
    observers text NOT NULL,
    specialist text NOT NULL,
    weather_clear boolean,
    weather_cloudy boolean,
    weather_wind boolean,
    weather_rain boolean,
    weather_snow boolean,
    weather_duration numeric CHECK (weather_duration >= 0),
    weather_duration_unit text,
    snow_depth_cm numeric CHECK (snow_depth_cm >= 0),
    notes text,
    assessed_ua bigint CHECK (assessed_ua >= 0),
    assessed_cl bigint CHECK (assessed_cl >= 0),
    assessed_ll bigint CHECK (assessed_ll >= 0),
    assessed_rr bigint CHECK (assessed_rr >= 0),
    assessed_ce bigint CHECK (assessed_ce >= 0),
    assessed_cc bigint CHECK (assessed_cc >= 0),
    assessed_ss bigint CHECK (assessed_ss >= 0),
    assessed_other text,
    active boolean NOT NULL
);
CREATE TABLE IF NOT EXISTS wildlife_demo.field_observations (
    observation_id text PRIMARY KEY,
    session_id text NOT NULL REFERENCES wildlife_demo.survey_sessions,
    species_code text NOT NULL,
    species_other text,
    presence_code text NOT NULL,
    presence_other text,
    gps_point_code text NOT NULL,
    coordinate_format text NOT NULL,
    coordinate_crs text,
    coordinate_n text NOT NULL,
    coordinate_e text NOT NULL,
    habitat_code text NOT NULL,
    individual_count bigint NOT NULL CHECK (individual_count >= 0),
    sex_age_code text,
    sex_age_count bigint CHECK (sex_age_count >= 0),
    track_age_code text,
    front_length_cm numeric CHECK (front_length_cm > 0 AND mod(front_length_cm * 2, 1) = 0),
    front_width_cm numeric CHECK (front_width_cm > 0 AND mod(front_width_cm * 2, 1) = 0),
    hind_length_cm numeric CHECK (hind_length_cm > 0 AND mod(hind_length_cm * 2, 1) = 0),
    hind_width_cm numeric CHECK (hind_width_cm > 0 AND mod(hind_width_cm * 2, 1) = 0),
    substrate_code text NOT NULL,
    notes text,
    active boolean NOT NULL
);
CREATE TABLE IF NOT EXISTS wildlife_demo.camera_deployments (
    deployment_id text PRIMARY KEY,
    camera_code text NOT NULL,
    camera_number text,
    plot_code text NOT NULL,
    location text,
    coordinate_format text,
    coordinate_crs text,
    coordinate_n text,
    coordinate_e text,
    installation_date date NOT NULL,
    monitoring_period text,
    monitoring_start date,
    monitoring_end date,
    monitoring_team text,
    notes text,
    active boolean NOT NULL
);
CREATE TABLE IF NOT EXISTS wildlife_demo.camera_inspections (
    inspection_id text PRIMARY KEY,
    deployment_id text NOT NULL REFERENCES wildlife_demo.camera_deployments,
    camera_code text NOT NULL,
    inspection_date date NOT NULL,
    monitoring_team text,
    monitoring_results text,
    notes text,
    active boolean NOT NULL
);
CREATE TABLE IF NOT EXISTS wildlife_demo.camera_species (
    camera_species_id text PRIMARY KEY,
    inspection_id text NOT NULL REFERENCES wildlife_demo.camera_inspections,
    species_code text NOT NULL,
    species_other text,
    individual_count bigint NOT NULL CHECK (individual_count >= 0),
    active boolean NOT NULL
);
CREATE TABLE IF NOT EXISTS wildlife_demo.camera_disturbances (
    disturbance_id text PRIMARY KEY,
    inspection_id text NOT NULL REFERENCES wildlife_demo.camera_inspections,
    disturbance_code text NOT NULL,
    disturbance_other text,
    notes text,
    active boolean NOT NULL
);
CREATE TABLE IF NOT EXISTS wildlife_demo.validation_report (
    record_type text NOT NULL,
    record_id text,
    rule text NOT NULL,
    severity text NOT NULL CHECK (severity IN ('ERROR','WARNING')),
    field text NOT NULL,
    message text NOT NULL,
    sheet_row integer NOT NULL CHECK (sheet_row > 3)
);
CREATE INDEX IF NOT EXISTS observations_session ON wildlife_demo.field_observations (session_id);
CREATE INDEX IF NOT EXISTS inspections_deployment ON wildlife_demo.camera_inspections (deployment_id);
CREATE INDEX IF NOT EXISTS species_inspection ON wildlife_demo.camera_species (inspection_id);
CREATE INDEX IF NOT EXISTS disturbances_inspection ON wildlife_demo.camera_disturbances (inspection_id);
COMMIT;
