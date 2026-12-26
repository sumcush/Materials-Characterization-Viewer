"""Material characterization data ingestion, statistics, plotting, and GUI helpers.

Adapted from the author's original two-module laboratory data viewer.
The bundled demonstration uses synthetic reports and a neutral schema.
"""
from pathlib import Path
from io import BytesIO
import os
import re
import tempfile
import textwrap
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

import pandas as pd
import numpy as np
import xlrd
import openpyxl
from PIL import Image
from matplotlib.figure import Figure
from matplotlib.backends.backend_agg import FigureCanvasAgg
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg

from demo_schema import (
    PSD_COLUMNS, BET_COLUMNS, BET_PAIRED_CELLS, BET_SINGLE_CELLS,
    CHANNEL_COLUMNS, PROPERTY_COLUMNS,
    BET_MEAN, METADATA_COLUMNS, DESCRIPTION_COLUMNS, TAP_COLUMN,
)

# --- File ingestion ---
def clean_id(val):
    """Match IDs despite differences in case, spaces, hyphens and underscores."""
    if pd.isna(val):
        return ""
    return str(val).strip().lower().replace("-", "").replace("_", "").replace(" ", "")


def safe_write_excel(df, target_path):
    """Write a temporary workbook beside the target, then replace it atomically."""
    target = Path(target_path)
    target.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.NamedTemporaryFile(dir=target.parent, suffix=".xlsx", delete=False) as tmp:
        temp_path = Path(tmp.name)
    try:
        df.to_excel(temp_path, index=False, engine="openpyxl")
        os.replace(temp_path, target)
    finally:
        temp_path.unlink(missing_ok=True)


def read_master(path, columns):
    """Load an existing database and validate the expected schema."""
    path = Path(path)
    if not path.exists():
        return pd.DataFrame(columns=columns)
    df = pd.read_excel(path, engine="openpyxl")
    if list(df.columns) != list(columns):
        raise ValueError(f"{path.name}: unexpected database columns; see README for demo schema.")
    return df


def read_psd_report(file_path):
    """Extract blocks from a structured CSV instrument-style report.

    Row positions follow the original parser's block extraction approach.
    The demo generator writes a compatible, wholly synthetic report.
    """
    new_data = pd.read_csv(file_path, engine="python", usecols=[0, 1, 2])
    if len(new_data) < 170:
        raise ValueError("PSD report requires at least 170 data rows")
    id_data = new_data.iloc[1:5, 1].tolist()
    if not clean_id(id_data[0]):
        raise ValueError("Missing material ID")
    summary_data = pd.to_numeric(new_data.iloc[8:13, 2], errors="raise").tolist()
    summary2_data = new_data.iloc[14:18, 2].tolist()
    percentile_data = pd.to_numeric(new_data.iloc[25:35, 2], errors="raise").tolist()
    chan_data = pd.to_numeric(new_data.iloc[70:170, 1], errors="raise").tolist()
    pass_data = pd.to_numeric(new_data.iloc[70:170, 2], errors="raise").tolist()
    if not np.isfinite([*summary_data, *percentile_data, *chan_data, *pass_data]).all():
        raise ValueError("PSD report has missing or non-finite measurement values")
    if np.any(np.asarray(chan_data) < 0) or not np.isclose(sum(chan_data), 100, atol=0.5):
        raise ValueError("PSD channel percentages must be nonnegative and sum to approximately 100")
    if np.any(np.asarray(pass_data) < -0.001) or np.any(np.asarray(pass_data) > 100.001):
        raise ValueError("PSD cumulative percentages must lie between 0 and 100")
    filename = Path(file_path).name
    test_id = Path(filename).stem.split("_T")[-1] if "_T" in filename else Path(filename).stem
    full_row = [filename, test_id, *id_data, *summary_data, *summary2_data,
                *percentile_data, *chan_data, *pass_data]
    return dict(zip(PSD_COLUMNS, full_row, strict=True))


def _report_cells(file_path):
    """Return a cell accessor and close callback for both legacy and OOXML reports."""
    if Path(file_path).suffix.lower() == ".xls":
        wb = xlrd.open_workbook(file_path)
        sheet = wb.sheet_by_index(0)
        return sheet.cell_value, wb.release_resources
    wb = openpyxl.load_workbook(file_path, read_only=True, data_only=True)
    sheet = wb.worksheets[0]
    return lambda row, col: sheet.cell(row=row+1, column=col+1).value, wb.close


def extract_bet_data(file_path):
    """Extract report-level mean/SD pairs and additional numeric fields."""
    cell_value, close = _report_cells(file_path)
    results = []
    try:
        number = r"[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[Ee][+-]?\d+)?"
        for row, col in BET_PAIRED_CELLS:
            match = re.fullmatch(rf"\s*({number})\s*±\s*({number})\s*", str(cell_value(row, col)))
            results.extend(map(float, match.groups()) if match else (np.nan, np.nan))
        for row, col in BET_SINGLE_CELLS:
            try:
                results.append(float(cell_value(row, col)))
            except (ValueError, TypeError):
                results.append(np.nan)
        if len(results) != 30 or not np.isfinite(results[0]) or results[0] < 0:
            raise ValueError("Missing or invalid reported BET specific surface area")
        return results
    finally:
        close()


def read_bet_report(file_path):
    cell_value, close = _report_cells(file_path)
    try:
        raw_id = cell_value(0, 5)
    finally:
        close()
    material_id = str(raw_id).strip() if pd.notna(raw_id) and str(raw_id).strip() else Path(file_path).stem.split(" ")[0]
    new_row = [Path(file_path).name, material_id, *extract_bet_data(file_path)]
    return dict(zip(BET_COLUMNS, new_row, strict=True))


def _process_existing_files(master_file, folder, columns, reader, extensions, log=print):
    """Append each previously unseen report, in deterministic filename order.

    The batch is written once so malformed inputs never become permanent
    placeholder records and a skipped report may be retried later.
    """
    master = read_master(master_file, columns)
    existing = set(master["filename"].astype(str))
    records, skipped, errors = [], 0, 0
    for path in sorted(Path(folder).iterdir()):
        if not path.is_file() or path.name.startswith("~$") or path.suffix.lower() not in extensions:
            continue
        if path.name in existing:
            skipped += 1
            continue
        try:
            records.append(reader(path))
            existing.add(path.name)
            log(f"Parsed: {path.name}")
        except Exception as exc:
            errors += 1
            log(f"Skipped malformed report {path.name}: {exc}")
    if records:
        rows = pd.DataFrame.from_records(records, columns=columns)
        master = rows if master.empty else pd.concat([master, rows], ignore_index=True)
        safe_write_excel(master, master_file)
    elif not Path(master_file).exists():
        safe_write_excel(master, master_file)
    log(f"Update complete: {len(records)} added, {skipped} already present, {errors} invalid.")
    return {"added": len(records), "existing": skipped, "invalid": errors}


def process_existing_psd_files(master_file, folder, log=print):
    return _process_existing_files(master_file, folder, PSD_COLUMNS, read_psd_report, {".csv"}, log)


def process_existing_bet_files(master_file, folder, log=print):
    return _process_existing_files(master_file, folder, BET_COLUMNS, read_bet_report, {".xls", ".xlsx"}, log)


def load_databases(data_dir):
    from demo_schema import PSD_MASTER, BET_MASTER, METADATA_MASTER
    data_dir = Path(data_dir)
    metadata = pd.read_excel(data_dir / METADATA_MASTER, engine="openpyxl")
    if list(metadata.columns) != METADATA_COLUMNS:
        raise ValueError("Unexpected sample metadata columns; see README.")
    return (read_master(data_dir / PSD_MASTER, PSD_COLUMNS),
            read_master(data_dir / BET_MASTER, BET_COLUMNS), metadata)


# --- Scientific analysis ---
def filter_replicates(df, material_id):
    """Include either alias, excluding previously averaged instrument records."""
    key = clean_id(material_id)
    if not key:
        return df.iloc[0:0]
    matches = (df["mat_id_1"].map(clean_id) == key) | (df["mat_id_2"].map(clean_id) == key)
    raw_tests = ~df["test_id"].astype(str).str.contains("avg", case=False, na=False)
    return df.loc[matches & raw_tests]


def build_table(df, property_columns, normalized_id_map, bet_df, que_df, calc_type="average"):
    """Build the original side-by-side table of means or sample SDs."""
    if calc_type not in {"average", "stdev"}:
        raise ValueError("Invalid calc_type: use 'average' or 'stdev'")
    result_df = pd.DataFrame(index=[*property_columns, BET_MEAN, TAP_COLUMN], dtype=float)
    for key, original_id in normalized_id_map.items():
        filtered = filter_replicates(df, key)
        values = filtered[property_columns].apply(pd.to_numeric, errors="coerce")
        if calc_type == "average":
            result_df[original_id] = values.mean().round(2)
        else:
            result_df[original_id] = values.std(ddof=1).round(2)

        # Calculate variability across independent report means, not an average
        # of the within-report fit SDs (which are a distinct quantity).
        bet_match = bet_df[bet_df["material_id_1"].map(clean_id) == key]
        bet_values = pd.to_numeric(bet_match[BET_MEAN], errors="coerce")
        statistic = bet_values.mean() if calc_type == "average" else bet_values.std(ddof=1)
        result_df.at[BET_MEAN, original_id] = round(statistic, 3)

        # A metadata tap density is a reported value, not a replicate series.
        # Do not infer a standard deviation from it.
        if calc_type == "average":
            tap_match = que_df[que_df["material_id"].map(clean_id) == key]
            tap_values = pd.to_numeric(tap_match[TAP_COLUMN], errors="coerce")
            result_df.at[TAP_COLUMN, original_id] = round(tap_values.mean(), 3)
    return result_df


def material_descriptions(material_ids, que_df):
    table_df = pd.DataFrame(index=DESCRIPTION_COLUMNS)
    for mat_id in material_ids:
        match = que_df[que_df["material_id"].map(clean_id) == clean_id(mat_id)]
        table_df[mat_id] = match.iloc[0][DESCRIPTION_COLUMNS].fillna("—").tolist() if not match.empty else ["—"] * len(DESCRIPTION_COLUMNS)
    return table_df


def make_psd_figure(df, x_values, material_ids, plot_title):
    """Plot mean percent in each size channel for selected materials."""
    fig = Figure(figsize=(8.6, 5.0), dpi=120, layout="constrained")
    ax = fig.add_subplot()
    ax.set_xscale("log")
    ax.set_xlim(float(min(x_values)) * 0.9, float(max(x_values)) * 1.1)
    ax.set_xlabel("Particle diameter (µm)")
    ax.set_ylabel("Volume in size channel (%)")
    ax.set_title(plot_title)
    ax.grid(True, which="both", linestyle="--", linewidth=0.5, alpha=0.48)
    plotted_ids = set()
    for mat_id in material_ids:
        key = clean_id(mat_id)
        if key in plotted_ids:
            continue
        plotted_ids.add(key)
        filtered = filter_replicates(df, mat_id)
        if not filtered.empty:
            avg_row = filtered[list(CHANNEL_COLUMNS)].apply(pd.to_numeric, errors="coerce").mean()
            ax.plot(x_values, avg_row.values, linewidth=2, label=f"{mat_id} (n={len(filtered)})")
    if ax.lines:
        ax.legend(loc="upper right", frameon=True)
    else:
        ax.text(0.5, 0.5, "No PSD replicates for selected materials", ha="center", va="center", transform=ax.transAxes)
    return fig


def _material_alias(df, mat_id):
    first = df[df["mat_id_1"].map(clean_id) == clean_id(mat_id)]
    second = df[df["mat_id_2"].map(clean_id) == clean_id(mat_id)]
    if not first.empty:
        return str(first.iloc[0]["mat_id_2"])
    if not second.empty:
        return str(second.iloc[0]["mat_id_1"])
    return "—"


# --- GUI helpers ---
def attach_treeview_tooltip(treeview, allowed_row_ids=None):
    root = treeview.winfo_toplevel()
    tooltip = tk.Label(root, text="", background="#eef3ff", relief="solid", borderwidth=1,
                       font=("TkDefaultFont", 9), wraplength=280, justify="left")
    tooltip.place_forget()

    def on_motion(event):
        if treeview.identify("region", event.x, event.y) != "cell":
            tooltip.place_forget()
            return
        row_id, col_id = treeview.identify_row(event.y), treeview.identify_column(event.x)
        if not row_id or not col_id or (allowed_row_ids is not None and row_id not in allowed_row_ids):
            tooltip.place_forget()
            return
        values = treeview.item(row_id).get("values", [])
        col_index = int(col_id.replace("#", "")) - 1
        if col_index >= len(values):
            tooltip.place_forget()
            return
        text = str(values[col_index])
        if len(text) < 24:
            tooltip.place_forget()
            return
        tooltip.config(text=textwrap.fill(text, width=35))
        tooltip.lift()
        tooltip.place(x=max(0, min(event.x_root-root.winfo_rootx()+10, root.winfo_width()-300)),
                      y=max(0, min(event.y_root-root.winfo_rooty()+12, root.winfo_height()-100)))

    treeview.bind("<Motion>", on_motion)
    treeview.bind("<Leave>", lambda event: tooltip.place_forget())
    treeview.bind("<Destroy>", lambda event: tooltip.destroy(), add="+")


def _display_value(value):
    return "—" if pd.isna(value) else str(value)


def display_table(frame, table_df):
    for widget in frame.winfo_children():
        widget.destroy()
    columns = ["Property", *table_df.columns.tolist()]
    tree = ttk.Treeview(frame, style="DataTree.Treeview", columns=columns, show="headings",
                        height=max(1, len(table_df)))
    tree.pack(fill="both", expand=True, padx=10, pady=(3, 4))
    property_width = 205
    col_width = 220
    for col in columns:
        tree.heading(col, text=col, anchor="w" if col == "Property" else "center")
        tree.column(col, width=property_width if col == "Property" else col_width,
                    anchor="w" if col == "Property" else "center", stretch=True)
    for index, (prop, record) in enumerate(table_df.iterrows()):
        tag = "alias" if prop == "Material ID 2" else "property" if prop in (BET_MEAN, TAP_COLUMN) else ("alternate" if index % 2 else "")
        tree.insert("", "end", values=[prop, *(_display_value(val) for val in record)], tags=(tag,) if tag else ())
    tree.tag_configure("alias", background="#e4eaf3", font=("TkDefaultFont", 9, "italic"))
    tree.tag_configure("property", font=("TkDefaultFont", 9, "bold"))
    tree.tag_configure("alternate", background="#f3f6fa")
    attach_treeview_tooltip(tree)
    return tree


def display_descriptions_table(descriptions_table_frame, material_ids, que_df):
    table_df = material_descriptions(material_ids, que_df)
    display_table(descriptions_table_frame, table_df)
    return table_df


def plot_selected_material_ids(df, x_values, material_ids, plot_title, bet_df, que_df,
                               plot_frame, averages_table_frame, stdev_table_frame, viewer_canvas):
    """Retain the original orchestration: plot + averages + standard deviations."""
    for widget in plot_frame.winfo_children():
        widget.destroy()
    fig = make_psd_figure(df, x_values, material_ids, plot_title)
    plot_canvas = FigureCanvasTkAgg(fig, master=plot_frame)
    plot_canvas.draw()
    plot_canvas.get_tk_widget().pack(fill="both", expand=True, pady=5)

    normalized_id_map = {clean_id(mat_id): mat_id for mat_id in material_ids}
    aliases = pd.DataFrame([{mat_id: _material_alias(df, mat_id) for mat_id in normalized_id_map.values()}],
                           index=["Material ID 2"])
    averages = build_table(df, PROPERTY_COLUMNS, normalized_id_map, bet_df, que_df, "average")
    stdevs = build_table(df, PROPERTY_COLUMNS, normalized_id_map, bet_df, que_df, "stdev")
    table_df = pd.concat([aliases, averages])
    stdev_df = pd.concat([aliases, stdevs])
    display_table(averages_table_frame, table_df)
    display_table(stdev_table_frame, stdev_df)
    viewer_canvas.update_idletasks()
    viewer_canvas.configure(scrollregion=viewer_canvas.bbox("all"))
    return fig, table_df, stdev_df


def export_plot(fig):
    if fig is None:
        return
    filepath = filedialog.asksaveasfilename(defaultextension=".png", filetypes=[("PNG files", "*.png")])
    if filepath:
        fig.savefig(filepath, dpi=300, bbox_inches="tight")


def copy_table_to_clipboard(current_table_df, root):
    if current_table_df is not None and not current_table_df.empty:
        root.clipboard_clear()
        root.clipboard_append(current_table_df.to_csv(sep="\t", index_label="Property", na_rep=""))
        root.update_idletasks()


def _table_figure(df, title=""):
    # Retain the original Matplotlib approach to rendering a portable table image.
    display = df.copy().astype(object).where(df.notna(), "—").astype(str)
    display.insert(0, "Property", display.index)
    widths = [max(14, min(32, max(len(str(c)), display[c].str.len().max()))) for c in display.columns]
    wrapped = display.copy()
    for col, width in zip(display.columns, widths):
        wrapped[col] = display[col].map(lambda s: "\n".join(textwrap.wrap(s, width=width)) or "—")
    lines = wrapped.apply(lambda col: col.map(lambda s: s.count("\n")+1)).max(axis=1)
    fig = Figure(figsize=(max(6, sum(widths)*0.105), max(2.6, 0.36*(lines.sum()+2))), layout="constrained")
    FigureCanvasAgg(fig)
    ax = fig.add_subplot()
    ax.axis("off")
    if title:
        ax.set_title(title, fontweight="bold", loc="left")
    table = ax.table(cellText=wrapped.values, colLabels=wrapped.columns, cellLoc="center",
                     colWidths=[w/sum(widths) for w in widths], bbox=[0, 0, 1, 0.96])
    table.auto_set_font_size(False)
    table.set_fontsize(9)
    total_lines = lines.sum() + 1.4
    for (r, c), cell in table.get_celld().items():
        cell.set_edgecolor("#d5dce8")
        cell.set_height(0.96*(1.4 if r == 0 else lines.iloc[r-1])/total_lines)
        if r == 0:
            cell.set_facecolor("#244e76")
            cell.set_text_props(weight="bold", color="white")
        elif r % 2 == 0:
            cell.set_facecolor("#f0f4fa")
        if c == 0 and r:
            cell.set_text_props(ha="left")
    return fig


def _copy_image_or_save(fig):
    if os.name == "nt":
        try:
            import win32clipboard
            import win32con
        except ImportError:
            messagebox.showinfo("Image export", "Install pywin32 to enable image clipboard export. You can save a PNG instead.")
        else:
            buffer = BytesIO()
            fig.savefig(buffer, format="png", dpi=180, bbox_inches="tight")
            buffer.seek(0)
            output = BytesIO()
            Image.open(buffer).convert("RGB").save(output, "BMP")
            win32clipboard.OpenClipboard()
            try:
                win32clipboard.EmptyClipboard()
                win32clipboard.SetClipboardData(win32con.CF_DIB, output.getvalue()[14:])
            finally:
                win32clipboard.CloseClipboard()
            return
    export_plot(fig)


def export_dataframe_as_image_to_clipboard(df, title=""):
    if df is not None and not df.empty:
        _copy_image_or_save(_table_figure(df, title))


def export_descriptions_table_to_clipboard(df):
    export_dataframe_as_image_to_clipboard(df, "Sample information")


def export_plot_to_clipboard(fig):
    if fig is not None:
        _copy_image_or_save(fig)
