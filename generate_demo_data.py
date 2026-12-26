"""Generate deterministic fictional PSD, BET, and sample metadata.

No real experimental measurements are used. The reports mimic the block
structure expected by the original parsers; their values and labels are invented.
"""
import argparse
import csv
from pathlib import Path
from statistics import NormalDist

import numpy as np
import pandas as pd
from openpyxl import Workbook

from demo_schema import (
    DIAMETERS_UM, PERCENTILES, PSD_COLUMNS, BET_COLUMNS, BET_PAIRED_CELLS,
    BET_SINGLE_CELLS, METADATA_COLUMNS, PSD_MASTER, BET_MASTER, METADATA_MASTER,
    PSD_RAW, BET_RAW,
)
from psd_helpers import read_psd_report, read_bet_report, safe_write_excel

MATERIALS = [
    ("MAT-101", "DEMO-FINE", "Fine synthetic powder", 7.1, 0.42, 5.60, 0.78),
    ("MAT-102", "DEMO-MID", "Medium synthetic powder", 13.2, 0.46, 3.80, 0.94),
    ("MAT-103", "DEMO-COARSE", "Coarse synthetic powder", 24.0, 0.49, 2.25, 1.08),
]


def write_psd_report(path, mat_id, alias, description, median, spread, replicate):
    # Sample the volume fraction of an idealized lognormal distribution at
    # logarithmically spaced bin edges. These distributions are teaching data.
    grid = DIAMETERS_UM
    step = grid[1] / grid[0]
    edges = np.r_[grid / np.sqrt(step), grid[-1] * np.sqrt(step)]
    normal = NormalDist(mu=np.log(median), sigma=spread)
    cumulative = np.array([normal.cdf(np.log(x)) for x in edges])
    channel = np.diff(cumulative)
    channel *= 100 / channel.sum()
    channel = np.round(channel, 8)
    passing = np.cumsum(channel)
    passing[-1] = 100.0
    def percentile(p):
        return np.exp(normal.inv_cdf(p / 100))

    rows = [[f"row_{i:03d}", "", ""] for i in range(170)]
    ids = [mat_id, alias, description, "2025-01-01"]
    for i, value in enumerate(ids, start=1):
        rows[i] = [("material ID", "alias", "sample label", "fictional date")[i-1], value, ""]
    summary = [median*np.exp(spread**2/2), median, median*np.exp(-spread**2),
               (percentile(90)-percentile(10))/median, channel.sum()]
    for i, value in enumerate(summary, start=8):
        rows[i] = [f"summary_{i-7}", "", f"{value:.8f}"]
    for i, value in enumerate([replicate, 0.1, "simulated", "demo"], start=14):
        rows[i] = [f"run_info_{i-13}", "", str(value)]
    for i, p in enumerate(PERCENTILES, start=25):
        rows[i] = [f"D{p}", "", f"{percentile(p):.8f}"]
    for i, (diameter, percent, cumulative_pct) in enumerate(zip(grid, channel, passing), start=70):
        rows[i] = [f"{diameter:.8f}", f"{percent:.8f}", f"{np.clip(cumulative_pct, 0, 100):.8f}"]
    with path.open("w", newline="", encoding="utf-8") as file:
        writer = csv.writer(file)
        writer.writerow(["field_or_diameter_um", "value_or_channel_pct", "measurement_or_pass_pct"])
        writer.writerows(rows)


def write_bet_report(path, mat_id, surface_area, replicate):
    wb = Workbook()
    ws = wb.active
    ws.title = "Synthetic report"
    ws.cell(1, 1, "Synthetic BET report — not instrument output")
    ws.cell(1, 6, mat_id)
    # First pair is surface area; other values exist solely to demonstrate
    # extraction of additional generic fields in a multi-cell report.
    pairs = [(surface_area, 0.04), (1.4 + 0.1*replicate, 0.03), (0.5 + 0.02*replicate, 0.01)]
    for (r, c), (mean, sd) in zip(BET_PAIRED_CELLS, pairs):
        ws.cell(r+1, c+1, f"{mean:.4f} ± {sd:.4f}")
    for i, (r, c) in enumerate(BET_SINGLE_CELLS, start=1):
        ws.cell(r+1, c+1, round(0.05*i + 0.01*replicate, 4))
    wb.save(path)


def generate_demo_data(output_dir):
    output_dir = Path(output_dir)
    if output_dir.exists() and any(output_dir.iterdir()):
        raise FileExistsError(f"{output_dir} is not empty. Choose a new output directory to avoid overwriting files.")
    output_dir.mkdir(parents=True, exist_ok=True)
    psd_dir, bet_dir = output_dir / PSD_RAW, output_dir / BET_RAW
    psd_dir.mkdir()
    bet_dir.mkdir()
    psd_records, bet_records, metadata = [], [], []
    for mat_id, alias, description, median, spread, surface_area, tap in MATERIALS:
        metadata.append([mat_id, description, "Simulated lognormal size distribution",
                         "Illustrative dataset", "Dry powder (simulated)", "Demo complete", tap])
        for replicate, shift in enumerate((-0.035, 0.015, 0.045), start=1):
            raw_id = mat_id if replicate == 1 else mat_id.lower().replace("-", "_")
            path = psd_dir / f"{mat_id}_T{replicate:02d}.csv"
            write_psd_report(path, raw_id, alias, description, median*(1+shift), spread, replicate)
            # Leave the final coarse-powder replicate unprocessed for update demonstration.
            if not (mat_id == "MAT-103" and replicate == 3):
                psd_records.append(read_psd_report(path))
        for replicate, shift in enumerate((-0.055, 0.055, 0.015), start=1):
            path = bet_dir / f"{mat_id} BET_{replicate:02d}.xlsx"
            raw_id = mat_id if replicate == 1 else mat_id.replace("-", "")
            write_bet_report(path, raw_id, surface_area+shift, replicate)
            if not (mat_id == "MAT-103" and replicate == 3):
                bet_records.append(read_bet_report(path))
    safe_write_excel(pd.DataFrame.from_records(psd_records, columns=PSD_COLUMNS), output_dir / PSD_MASTER)
    safe_write_excel(pd.DataFrame.from_records(bet_records, columns=BET_COLUMNS), output_dir / BET_MASTER)
    safe_write_excel(pd.DataFrame(metadata, columns=METADATA_COLUMNS), output_dir / METADATA_MASTER)
    return output_dir


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--output", type=Path, default=Path(__file__).resolve().parent / "demo_data")
    args = parser.parse_args()
    print(f"Generated synthetic demonstration at {generate_demo_data(args.output)}")
