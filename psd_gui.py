"""Tkinter interface for the materials characterization data viewer.

The Data Tables, Plot, and Update Databases tabs follow the original research tool.
Run this module directly, or call create_app() for an interactive smoke test.
"""
from pathlib import Path
import argparse
import os
from queue import Empty, Queue
import sys
import threading
import tkinter as tk
from tkinter import ttk, messagebox

import psd_helpers as helpers
from demo_schema import DIAMETERS_UM, PSD_MASTER, BET_MASTER, PSD_RAW, BET_RAW

BASE_DIR = Path(sys.executable).resolve().parent if getattr(sys, "frozen", False) else Path(__file__).resolve().parent
DEFAULT_DATA_DIR = BASE_DIR / "demo_data"


class DataViewer:
    """Application controller and GUI state, kept separate from analysis helpers."""
    def __init__(self, root, data_dir):
        self.root = root
        self.data_dir = Path(data_dir)
        self.selected_mat_ids = []
        self.current_fig = None
        self.current_table_df = None
        self.current_stdev_table = None
        self.descriptions_df = None
        self.dropdown_mapping = {}
        self.material_ids = {}
        self.messages = Queue()
        self.updating = False
        self.image_action = "Copy Image" if os.name == "nt" else "Save Image"
        self._build_gui()
        self.initialize_app()
        self.root.protocol("WM_DELETE_WINDOW", self.on_close)

    def initialize_app(self):
        self.df, self.bet_df, self.que_df = helpers.load_databases(self.data_dir)

        # Map normalized material IDs to the first raw ID and sample description.
        raw_ids = (self.df["mat_id_1"].dropna().tolist()
                   + self.bet_df.loc[self.bet_df.iloc[:, 2].notna(), "material_id_1"].dropna().tolist()
                   + self.que_df["material_id"].dropna().tolist())
        self.material_ids = {}
        for rid in raw_ids:
            key = helpers.clean_id(rid)
            if key:
                self.material_ids.setdefault(key, str(rid))
        self.dropdown_mapping = {}
        for key in sorted(self.material_ids):
            original_id = self.material_ids[key]
            metadata = self.que_df[self.que_df["material_id"].map(helpers.clean_id) == key]
            description = metadata.iloc[0]["Sample Description"] if not metadata.empty else "No sample description"
            self.dropdown_mapping[f"{original_id}  —  {description}"] = original_id
        self.mat_id_dropdown["values"] = list(self.dropdown_mapping)
        self.summary_var.set(f"{len(self.material_ids)} materials     {len(self.df)} PSD reports     {len(self.bet_df)} BET reports")
        self.selected_mat_ids = [m for m in self.selected_mat_ids if helpers.clean_id(m) in self.material_ids]
        if self.selected_mat_ids:
            self.refresh_selection()

    def filter_mat_ids(self, event=None):
        current_text = self.mat_id_dropdown.get().lower()
        clean_text = helpers.clean_id(current_text)
        filtered = [display for display, mat in self.dropdown_mapping.items()
                    if current_text in display.lower() or clean_text in helpers.clean_id(mat)]
        self.mat_id_dropdown["values"] = filtered

    def on_select(self, event=None):
        selected_display = self.mat_id_dropdown.get()
        original_id = self.dropdown_mapping.get(selected_display)
        if original_id is not None:
            self.select_materials([*self.selected_mat_ids, original_id])
        self.mat_id_dropdown.set("")
        self.mat_id_dropdown["values"] = list(self.dropdown_mapping)

    def select_materials(self, material_ids):
        # Deduplicate aliases without altering the user's display ID.
        seen = set()
        self.selected_mat_ids = []
        for mat_id in material_ids:
            key = helpers.clean_id(mat_id)
            if key in self.material_ids and key not in seen:
                seen.add(key)
                self.selected_mat_ids.append(self.material_ids[key])
        if self.selected_mat_ids:
            self.refresh_selection()

    def refresh_selection(self):
        try:
            self.current_fig, self.current_table_df, self.current_stdev_table = helpers.plot_selected_material_ids(
                self.df, DIAMETERS_UM, self.selected_mat_ids, self.plot_title_var.get(), self.bet_df, self.que_df,
                self.plot_frame, self.averages_table_frame, self.stdev_table_frame, self.viewer_canvas
            )
            self.descriptions_df = helpers.display_descriptions_table(
                self.descriptions_table_frame, self.selected_mat_ids, self.que_df
            )
            self.selection_var.set(f"Selected: {', '.join(self.selected_mat_ids)}")
            self.root.update_idletasks()
            self._resize_table_canvas()
        except Exception as exc:
            messagebox.showerror("Unable to display material data", str(exc))

    def update_plot_title(self):
        if self.selected_mat_ids:
            self.refresh_selection()

    def clear_all(self):
        self.selected_mat_ids.clear()
        for frame in (self.plot_frame, self.averages_table_frame,
                      self.stdev_table_frame, self.descriptions_table_frame):
            for widget in frame.winfo_children():
                widget.destroy()
        self.current_fig = self.current_table_df = self.current_stdev_table = self.descriptions_df = None
        self.mat_id_dropdown.set("")
        self.mat_id_dropdown["values"] = list(self.dropdown_mapping)
        self.selection_var.set("Select a material to compare its measurements.")
        self.root.update_idletasks()
        self._resize_table_canvas()

    # --- Database updates: I/O on a worker; all Tkinter operations on main thread ---
    def run_update(self, kind):
        if self.updating:
            return
        self.updating = True
        self.psd_update_button.state(["disabled"])
        self.bet_update_button.state(["disabled"])
        status, log_box = (self.psd_status, self.psd_log) if kind == "PSD" else (self.bet_status, self.bet_log)
        status.set("Updating…")
        log_box.configure(state="normal")
        log_box.delete("1.0", tk.END)
        log_box.configure(state="disabled")

        def worker():
            log = lambda message: self.messages.put(("log", message))
            try:
                if kind == "PSD":
                    result = helpers.process_existing_psd_files(self.data_dir / PSD_MASTER, self.data_dir / PSD_RAW, log)
                else:
                    result = helpers.process_existing_bet_files(self.data_dir / BET_MASTER, self.data_dir / BET_RAW, log)
                self.messages.put(("done", result))
            except Exception as exc:
                self.messages.put(("error", str(exc)))

        threading.Thread(target=worker, daemon=False).start()
        self.root.after(60, self._poll_update, status, log_box)

    def _poll_update(self, status, log_box):
        finished = False
        log_box.configure(state="normal")
        try:
            while True:
                event, value = self.messages.get_nowait()
                if event == "log":
                    log_box.insert(tk.END, value + "\n")
                elif event == "done":
                    finished = True
                    try:
                        self.initialize_app()
                        status.set("Review invalid files" if value["invalid"] else "Done")
                    except Exception as exc:
                        log_box.insert(tk.END, f"Reload failed: {exc}\n")
                        status.set("Reload error")
                elif event == "error":
                    finished = True
                    status.set("Error")
                    log_box.insert(tk.END, f"Update failed: {value}\n")
        except Empty:
            pass
        log_box.see(tk.END)
        log_box.configure(state="disabled")
        if finished:
            self.updating = False
            self.psd_update_button.state(["!disabled"])
            self.bet_update_button.state(["!disabled"])
        else:
            self.root.after(60, self._poll_update, status, log_box)

    def on_close(self):
        if self.updating:
            messagebox.showinfo("Database update", "Please wait for the current database update to finish.")
        else:
            self.root.destroy()

    # --- Original three-tab GUI ---
    def _configure_styles(self):
        self.root.configure(bg="#edf2f8")
        style = ttk.Style(self.root)
        style.theme_use("clam")
        style.configure(".", font=("TkDefaultFont", 10))
        style.configure("TFrame", background="#edf2f8")
        style.configure("LightFrame.TFrame", background="#ffffff")
        style.configure("TLabel", background="#edf2f8", foreground="#1b2b3c")
        style.configure("Header.TLabel", background="#edf2f8", foreground="#172c45", font=("TkDefaultFont", 19, "bold"))
        style.configure("Section.TLabel", background="#ffffff", foreground="#1b2b3c",
                        font=("TkDefaultFont", 11, "bold"))
        style.configure("Subtle.TLabel", background="#edf2f8", foreground="#4a627b", font=("TkDefaultFont", 9))
        style.configure("TButton", padding=(9, 5), background="#e1ebf8", foreground="#17385a")
        style.map("TButton", background=[("active", "#c2d7ef")])
        style.configure("Compact.TButton", padding=(8, 2), font=("TkDefaultFont", 9), background="#e1ebf8")
        style.configure("DataTree.Treeview", font=("TkDefaultFont", 9), rowheight=20,
                        background="#ffffff", fieldbackground="#ffffff", bordercolor="#c5d2e1", borderwidth=1)
        style.configure("DataTree.Treeview.Heading", background="#244e76", foreground="white",
                        font=("TkDefaultFont", 9, "bold"))
        style.map("DataTree.Treeview.Heading", background=[("active", "#32638f")])
        style.configure("TNotebook", background="#edf2f8", borderwidth=0)
        style.configure("TNotebook.Tab", padding=(16, 8), background="#dce6f3", foreground="#24415f",
                        font=("TkDefaultFont", 10, "bold"))
        style.map("TNotebook.Tab", background=[("selected", "#ffffff")])

    def _build_gui(self):
        root = self.root
        root.title("Materials Characterization Data Viewer")
        root.geometry(f"{min(root.winfo_screenwidth()-40, 1200)}x{min(root.winfo_screenheight()-80, 880)}")
        root.minsize(700, 460)
        self._configure_styles()

        heading = ttk.Frame(root)
        heading.pack(fill="x", padx=18, pady=(12, 9))
        ttk.Label(heading, text="Materials Characterization Data Viewer", style="Header.TLabel").pack(anchor="w")
        self.summary_var = tk.StringVar(value="")
        ttk.Label(heading, textvariable=self.summary_var, style="Subtle.TLabel").pack(anchor="w", pady=(3, 0))
        ttk.Label(heading, text=f"Data folder: {self.data_dir.name}"
                  + ("  •  Synthetic demonstration data" if self.data_dir.resolve() == DEFAULT_DATA_DIR.resolve() else ""),
                  style="Subtle.TLabel").pack(anchor="w")
        self.tabs = ttk.Notebook(root)
        self.tabs.pack(fill="both", expand=True, padx=12, pady=(0, 12))

        # Tab 1: Data tables
        self.viewer_tab = ttk.Frame(self.tabs, style="LightFrame.TFrame")
        self.tabs.add(self.viewer_tab, text="Data Tables")

        toolbar = ttk.Frame(self.viewer_tab, style="LightFrame.TFrame")
        toolbar.pack(fill="x", padx=12, pady=(10, 5))
        ttk.Label(toolbar, text="Search Material", style="Section.TLabel").pack(side="left", padx=(0, 9))
        self.mat_id_dropdown = ttk.Combobox(toolbar, values=[], width=56)
        self.mat_id_dropdown.pack(side="left", fill="x", expand=True, padx=(0, 12))
        self.mat_id_dropdown.bind("<<ComboboxSelected>>", self.on_select)
        self.mat_id_dropdown.bind("<KeyRelease>", self.filter_mat_ids)
        ttk.Button(toolbar, text="Clear Window", command=self.clear_all).pack(side="left")

        self.selection_var = tk.StringVar(value="Select a material to compare its measurements.")
        ttk.Label(self.viewer_tab, textvariable=self.selection_var, background="#ffffff", foreground="#4a627b").pack(
            fill="x", padx=12, pady=(0, 6))

        viewer_canvas_frame = ttk.Frame(self.viewer_tab, style="LightFrame.TFrame")
        viewer_canvas_frame.pack(fill="both", expand=True, padx=8, pady=(0, 2))
        self.viewer_canvas = tk.Canvas(viewer_canvas_frame, highlightthickness=0, background="#ffffff")
        self.viewer_canvas.pack(side="left", fill="both", expand=True)
        viewer_scrollbar_y = ttk.Scrollbar(viewer_canvas_frame, orient="vertical", command=self.viewer_canvas.yview)
        viewer_scrollbar_y.pack(side="right", fill="y")
        self.viewer_canvas.configure(yscrollcommand=viewer_scrollbar_y.set)
        content_frame = ttk.Frame(self.viewer_canvas, style="LightFrame.TFrame")
        content_window = self.viewer_canvas.create_window((0, 0), window=content_frame, anchor="nw")
        content_frame.bind("<Configure>", lambda event: self.viewer_canvas.configure(scrollregion=self.viewer_canvas.bbox("all")))
        self.viewer_canvas.bind("<Configure>", lambda event: self.viewer_canvas.itemconfig(content_window, width=event.width))
        root.bind_all("<MouseWheel>", self._on_mousewheel)
        root.bind_all("<Button-4>", self._on_mousewheel)
        root.bind_all("<Button-5>", self._on_mousewheel)

        # The inner table canvas retains horizontal scrolling for many selected samples.
        self.table_canvas = tk.Canvas(content_frame, highlightthickness=0, height=120, background="#ffffff")
        self.table_canvas.pack(fill="both", expand=True)
        table_scroll_x = ttk.Scrollbar(self.viewer_tab, orient="horizontal", command=self.table_canvas.xview)
        table_scroll_x.pack(fill="x", padx=10, pady=(2, 6))
        self.table_canvas.configure(xscrollcommand=table_scroll_x.set)
        self.table_frame = ttk.Frame(self.table_canvas, style="LightFrame.TFrame")
        self.table_window = self.table_canvas.create_window((0, 0), window=self.table_frame, anchor="nw")
        self.table_frame.bind("<Configure>", self._resize_table_canvas)
        self.table_canvas.bind("<Configure>", self._resize_table_canvas)

        self.descriptions_table_frame = self._add_table("Sample information", "descriptions_df")
        self.averages_table_frame = self._add_table("Averages", "current_table_df")
        self.stdev_table_frame = self._add_table("Standard deviations (sample SD)", "current_stdev_table")
        ttk.Label(self.table_frame, text="—  =  unavailable or fewer than two replicates for SD.",
                  background="#ffffff", foreground="#526879").pack(anchor="w", padx=12, pady=(2, 8))

        # Tab 2: Plot
        self.plot_tab = ttk.Frame(self.tabs, style="LightFrame.TFrame")
        self.tabs.add(self.plot_tab, text="Plot")
        plot_header_frame = ttk.Frame(self.plot_tab, style="LightFrame.TFrame")
        plot_header_frame.pack(fill="x", padx=12, pady=10)
        ttk.Label(plot_header_frame, text="Plot title", style="Section.TLabel").pack(side="left", padx=(0, 8))
        self.plot_title_var = tk.StringVar(value="Particle size distribution by material")
        ttk.Entry(plot_header_frame, textvariable=self.plot_title_var, width=44).pack(side="left", fill="x", expand=True)
        ttk.Button(plot_header_frame, text="Update Title", command=self.update_plot_title).pack(side="left", padx=5)
        if os.name == "nt":
            ttk.Button(plot_header_frame, text="Copy Plot", command=lambda: helpers.export_plot_to_clipboard(self.current_fig)).pack(side="right", padx=4)
        ttk.Button(plot_header_frame, text="Save Plot", command=lambda: helpers.export_plot(self.current_fig)).pack(side="right", padx=4)
        self.plot_frame = ttk.Frame(self.plot_tab, style="LightFrame.TFrame")
        self.plot_frame.pack(fill="both", expand=True, padx=12, pady=(0, 12))

        # Tab 3: Update databases
        self.update_tab = ttk.Frame(self.tabs, style="LightFrame.TFrame")
        self.tabs.add(self.update_tab, text="Update Databases")
        ttk.Label(self.update_tab, text="Import new reports from the data folder. Existing filenames are skipped.",
                  background="#ffffff", foreground="#4a627b").pack(anchor="w", padx=14, pady=(14, 4))
        self.psd_update_button, self.psd_status, self.psd_log = self._add_update_panel("PSD")
        self.bet_update_button, self.bet_status, self.bet_log = self._add_update_panel("BET")

    def _resize_table_canvas(self, event=None):
        width = max(self.table_canvas.winfo_width(), self.table_frame.winfo_reqwidth())
        height = max(120, self.table_frame.winfo_reqheight())
        self.table_canvas.itemconfigure(self.table_window, width=width)
        if int(float(self.table_canvas.cget("height"))) != height:
            self.table_canvas.configure(height=height)
        self.table_canvas.configure(scrollregion=self.table_canvas.bbox("all"))

    def _on_mousewheel(self, event):
        if self.tabs.select() == str(self.viewer_tab):
            direction = -1 if getattr(event, "num", None) == 4 or getattr(event, "delta", 0) > 0 else 1
            self.viewer_canvas.yview_scroll(direction, "units")

    def _add_table(self, title, attr):
        outer = ttk.Frame(self.table_frame, style="LightFrame.TFrame")
        outer.pack(fill="x", pady=(2, 4))
        header = ttk.Frame(outer, style="LightFrame.TFrame")
        header.pack(fill="x", padx=10, pady=(3, 1))
        ttk.Label(header, text=title, style="Section.TLabel").pack(side="left")
        ttk.Button(header, text="Copy Data", style="Compact.TButton", command=lambda: helpers.copy_table_to_clipboard(getattr(self, attr), self.root)).pack(side="right")
        ttk.Button(header, text=self.image_action, style="Compact.TButton", command=lambda: helpers.export_dataframe_as_image_to_clipboard(getattr(self, attr), title)).pack(side="right", padx=6)
        table = ttk.Frame(outer, style="LightFrame.TFrame")
        table.pack(fill="x")
        return table

    def _add_update_panel(self, kind):
        outer = ttk.Frame(self.update_tab, style="LightFrame.TFrame")
        outer.pack(fill="both", expand=True, padx=14, pady=9)
        header = ttk.Frame(outer, style="LightFrame.TFrame")
        header.pack(fill="x", pady=4)
        button = ttk.Button(header, text=f"Update {kind} Database", command=lambda: self.run_update(kind))
        button.pack(side="left")
        status = tk.StringVar(value="Waiting")
        ttk.Label(header, textvariable=status, background="#ffffff", foreground="#244e76").pack(side="left", padx=12)
        log = tk.Text(outer, height=8, padx=8, pady=8, background="#f4f7fa", foreground="#23384e", state="disabled")
        log.pack(fill="both", expand=True)
        return button, status, log


def create_app(data_dir=DEFAULT_DATA_DIR, preselect=True):
    root = tk.Tk()
    try:
        app = DataViewer(root, data_dir)
        if preselect:
            # A useful initial comparison of the bundled synthetic materials.
            app.select_materials(list(app.material_ids.values())[:3])
        return root, app
    except Exception:
        root.destroy()
        raise


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--data-dir", type=Path, default=DEFAULT_DATA_DIR, help="Directory containing demo-format databases and raw reports")
    args = parser.parse_args()
    try:
        root, _ = create_app(args.data_dir)
    except Exception as exc:
        parser.exit(1, f"Unable to start the viewer: {exc}\nRun python generate_demo_data.py to prepare the demonstration files.\n")
    root.mainloop()


if __name__ == "__main__":
    main()
