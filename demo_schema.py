"""Explicit, synthetic demo schema for the materials characterization viewer.

The example channel grid and report fields are illustrative, not a specification
for a particular instrument or a manufacturer's production database.
"""
import numpy as np

DIAMETERS_UM = np.geomspace(0.25, 250.0, 100)
CHANNEL_COLUMNS = tuple(f"channel_{i:03d}" for i in range(1, 101))
PASS_COLUMNS = tuple(f"pass_{i:03d}" for i in range(1, 101))
PERCENTILES = (5, 10, 20, 30, 50, 60, 70, 80, 90, 95)
PERCENTILE_COLUMNS = tuple(f"D{p} (µm)" for p in PERCENTILES)
PROPERTY_COLUMNS = [f"D{p} (µm)" for p in (5, 10, 50, 90, 95)]
PSD_COLUMNS = [
    "filename", "test_id", "mat_id_1", "mat_id_2", "sample_label", "measurement_date",
    "mean_diameter_um", "median_diameter_um", "mode_diameter_um", "span", "channel_sum_pct",
    "run_number", "sample_mass_g", "dispersant", "operator",
    *PERCENTILE_COLUMNS, *CHANNEL_COLUMNS, *PASS_COLUMNS,
]
BET_MEAN = "BET SSA (m²/g)"
BET_STD = "BET fit SD (m²/g)"
BET_COLUMNS = [
    "filename", "material_id_1", BET_MEAN, BET_STD,
    "illustrative_metric_2", "illustrative_metric_2_sd",
    "illustrative_metric_3", "illustrative_metric_3_sd",
    *(f"report_value_{i:02d}" for i in range(1, 25)),
]
BET_PAIRED_CELLS = ((27, 17), (28, 17), (29, 17)) # zero-based
BET_SINGLE_CELLS = (
    (30, 17), (32, 17),
    *((r, c) for c in (21, 22) for r in range(30, 35)),
    *((r, c) for c in (23, 24) for r in range(30, 36)),
)
DESCRIPTION_COLUMNS = [
    "Sample Description", "Sample Details", "Notes", "Material State", "Testing Status"
]
TAP_COLUMN = "Tap Density (g/cm³)"
METADATA_COLUMNS = ["material_id", *DESCRIPTION_COLUMNS, TAP_COLUMN]
PSD_MASTER = "psd_database.xlsx"
BET_MASTER = "bet_database.xlsx"
METADATA_MASTER = "sample_metadata.xlsx"
PSD_RAW = "raw_psd"
BET_RAW = "raw_bet"
