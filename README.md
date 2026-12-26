# Materials Characterization Data Viewer

**Sumner Cushman · Python scientific analysis application**

Desktop application for organizing, analyzing, and comparing powder characterization measurements. Instead of manually opening instrument reports and copying values between spreadsheets, the viewer consolidates particle size distribution (PSD), Brunauer–Emmett–Teller (BET) specific surface area, tap density, and sample metadata into an interactive material-comparison workflow.

The original application was developed by Sumner Cushman for materials research workflows. This standalone portfolio adaptation uses only fictional examples; it is not a production system or a representation of any employer's actual datasets.

![Comparison of three synthetic particle size distributions in the application](screenshots/psd-plot.png)

## Features

- Import structured PSD CSV files and BET Excel reports (`.xlsx` and legacy `.xls`).
- Append previously unseen reports to local Excel databases, skipping files already recorded.
- Normalize material IDs and join measurements across PSD, BET, and metadata sources.
- Compare PSD channel distributions, percentile diameters, specific surface area, and tap density for multiple materials.
- Calculate summary statistics across replicate measurements.
- Export plots as PNG files and copy comparison tables as tab-separated text; on Windows, images can also be copied directly to the clipboard.
- Process database updates in a background thread and report progress in the interface.

## Quick start

Install Python 3.10 or newer (3.12 was used for validation) with Tkinter support. The standard Windows Python installer normally includes Tcl/Tk. A Linux installation may require the distribution's Python Tk package. A desktop display is required for the application.

Open PowerShell or a terminal **in the extracted repository folder**, where `psd_gui.py` is located.

### Windows

```powershell
py -m venv .venv
.venv\Scripts\python.exe -m pip install -r requirements.txt
.venv\Scripts\python.exe psd_gui.py
```

### macOS / Linux

```bash
python3 -m venv .venv
.venv/bin/python -m pip install -r requirements.txt
.venv/bin/python psd_gui.py
```

The included `demo_data/` folder contains all files the application needs. No external data service, account, or original instrument is required.

### Explore the demonstration

1. The viewer opens with three fictional powders selected: MAT-101, MAT-102, and MAT-103. The **Data Tables** tab shows sample information, averages, and sample standard deviations.
2. Click **Clear Window**, then search for a sample and select it in the dropdown. Add additional materials to compare them side by side.
3. Open **Plot** to view the average PSD curves on a logarithmic size axis, adjust the title, and save a PNG.
4. Open **Update Databases** and run the PSD and BET updates. The initial databases each contain eight reports; the respective raw folders each contain nine. Each first update adds one previously unprocessed MAT-103 report, and a second update adds zero.
5. Use **Copy Data** to paste tables into spreadsheet software. **Save Image** (macOS/Linux) or **Copy Image** (Windows with pywin32) produces a formatted table image. On Windows, if pywin32 is unavailable, the app offers a PNG save instead.

![Sample information, mean properties, and sample standard deviations](screenshots/data-tables.png)

![Example of completed incremental database updates](screenshots/update-databases.png)

## Data and analysis methodology

All measurements in this repository are **deterministic synthetic data** created by `generate_demo_data.py`. No actual measurement records or product formulations are included.

| Data source | Demonstration structure |
| --- | --- |
| PSD CSV | 170 data rows plus a header; extracts metadata, summary fields, percentile diameters, 100 channel fractions, and cumulative fractions |
| PSD database | One row per filename, including primary/secondary material IDs and test ID; 225 columns |
| BET Excel report | Fictional mean ± fit-SD and auxiliary values at fixed example cells, using the same type of block-extraction approach |
| BET database | One row per report; 32 columns including filename, sample ID, reported SSA, reported fit SD, and auxiliary fields |
| Sample metadata | Sample identity, descriptions, testing status, and an illustrative reported tap density |

The PSD generator integrates lognormal distributions across logarithmically spaced particle-size channels from 0.25 to 250 µm and normalizes them to 100% by volume. Independent fictional replicates have slightly different median sizes. The BET and tap-density values are invented teaching examples and are not calculated from the PSD or measured experimentally. The generic channel grid, raw-file layouts and auxiliary report fields are defined in `demo_schema.py` and the generator. They are **not** validated specifications for a particular instrument.

The analysis follows the original workflow:

- Normalize identifiers by case, spaces, hyphens, and underscores; compare primary IDs and alternate PSD aliases.
- Exclude previously averaged PSD records (test IDs containing `avg`) to avoid double-counting.
- For each material, compute the arithmetic mean across independent PSD replicates for each channel and selected percentile diameter.
- Calculate sample standard deviations (ddof = 1) across independent replicate measurements. A single replicate cannot establish a sample SD.
- Average independent BET report means, and calculate the sample SD across those means. The within-report BET fit SD is preserved in the database but is a separate quantity.
- Display metadata tap density as a reported property; no replicate SD is inferred.

Distributions are averaged channel by channel, while the D5/D10/D50/D90/D95 table entries are averages of the respective replicate-level percentile diameters, not percentiles recalculated from the mean distribution. Missing measurements are shown as unavailable rather than silently replaced with zero.

The importer validates key report fields, checks the expected database schema, skips malformed input files without recording them as successfully imported, and writes databases via temporary sibling files before replacement. Duplicate detection is filename-based; renamed files are treated as new measurements.

## Repository structure

```text
materials-characterization-viewer/
├── psd_gui.py                 # Tkinter UI and background update orchestration
├── psd_helpers.py             # Report parsing, analysis, visualizations, exports
├── demo_schema.py             # Explicit demo schema and synthetic channel grid
├── generate_demo_data.py      # Reproducible example-data generator
├── requirements.txt           # Third-party dependencies
├── demo_data/
│   ├── raw_psd/               # Nine fictional CSV reports
│   ├── raw_bet/               # Nine fictional Excel reports
│   ├── psd_database.xlsx      # Initial eight PSD records
│   ├── bet_database.xlsx      # Initial eight BET records
│   └── sample_metadata.xlsx
├── examples/                  # Exported PSD plot and comparison tables
├── screenshots/               # Captured from the running application
└── tests/                     # Data and interactive GUI smoke tests
```

The main analytical entry points are `read_psd_report()`, `extract_bet_data()`, `filter_replicates()`, `build_table()`, and `make_psd_figure()` in `psd_helpers.py`. For example, these functions can be used independently of the graphical interface:

```python
from pathlib import Path

import psd_helpers as helpers
from demo_schema import DIAMETERS_UM

psd, bet, metadata = helpers.load_databases(Path("demo_data"))
fig = helpers.make_psd_figure(
    psd, DIAMETERS_UM, ["MAT-101", "MAT-102", "MAT-103"],
    "Synthetic PSD comparison",
)
fig.savefig("comparison.png", dpi=180)
```

### Regenerate the example dataset

The generator deliberately refuses to overwrite a nonempty folder. For a fresh demonstration and to restore the initial update state, generate a new folder:

```bash
python generate_demo_data.py --output fresh_demo_data
python psd_gui.py --data-dir fresh_demo_data
```

## Tests

Run the test suite from the repository root:

```bash
python -m unittest discover -s tests -v
```

The tests independently generate synthetic data in temporary folders, verify report extraction and schema, ID/alias matching, exclusion of pre-averaged records, mean and sample SD calculations, missing values, image export, malformed input handling, and duplicate prevention. A Tkinter smoke test verifies sample selection, the plot and title, text clipboard export, and both background update buttons; it skips if no graphical display is available.

Validation performed with Python 3.12 on Linux with a virtual desktop display. The legacy `.xls` reader and Windows-only image clipboard functionality are supported in the code but were not exercised in that environment. The demonstration does not claim compatibility with arbitrary instrument output formats or suitability for production use without further validation.

## Development history and scope

The original work consisted of a Tkinter viewer module and a companion helper module implementing instrument-file parsing, incremental database updates, cross-source sample matching, replicate statistics, and plot/table generation.

For this demonstration, the original functional design and numerical workflow were adapted with AI assistance: neutral paths and schemas, fictional reports, dependency documentation, explicit GUI state and thread-safe update handling, more robust input validation, revised BET replicate statistics, screenshots, and automated tests were added or revised. Thus this is a portfolio adaptation of the author's prior work rather than a verbatim historical snapshot.

No license has been applied. Any public distribution is subject to the author's authorization to share the underlying work.
