"""GUI smoke test. Skipped only if a Tk display is unavailable."""
from pathlib import Path
import tempfile
import time
import tkinter as tk
import unittest
from unittest.mock import patch

from psd_gui import create_app
from generate_demo_data import generate_demo_data
import psd_helpers as helpers


class GuiTests(unittest.TestCase):
    def test_selection_plot_clipboard_and_database_updates(self):
        try:
            probe = tk.Tk()
            probe.destroy()
        except tk.TclError as exc:
            self.skipTest(f"Tk display unavailable: {exc}")

        with tempfile.TemporaryDirectory() as tmp:
            dest = Path(tmp) / "data"
            generate_demo_data(dest)
            # Ensure an expected error cannot hang an automated run in a dialog.
            with patch("psd_gui.messagebox.showerror", side_effect=lambda title, msg: self.fail(f"{title}: {msg}")):
                root, app = create_app(dest)
                try:
                    root.update()
                    self.assertEqual(len(app.current_fig.axes[0].lines), 3)
                    self.assertEqual(len(app.current_table_df.columns), 3)
                    app.clear_all()
                    self.assertIsNone(app.current_fig)
                    display = next(s for s,v in app.dropdown_mapping.items() if v == "MAT-102")
                    app.mat_id_dropdown.set(display)
                    app.on_select()
                    self.assertEqual(app.selected_mat_ids, ["MAT-102"])
                    self.assertEqual(len(app.current_fig.axes[0].lines), 1)
                    app.plot_title_var.set("Test plot")
                    app.update_plot_title()
                    self.assertEqual(app.current_fig.axes[0].get_title(),"Test plot")
                    helpers.copy_table_to_clipboard(app.current_table_df,root)
                    self.assertIn("MAT-102", root.clipboard_get())
                    for kind in ("PSD","BET"):
                        app.tabs.select(app.update_tab)
                        app.run_update(kind)
                        deadline = time.monotonic()+20
                        while app.updating and time.monotonic()<deadline:
                            root.update()
                            time.sleep(.025)
                        self.assertFalse(app.updating, f"{kind} update timed out")
                    self.assertEqual(len(app.df),9)
                    self.assertEqual(len(app.bet_df),9)
                    self.assertEqual(app.psd_status.get(),"Done")
                    self.assertEqual(app.bet_status.get(),"Done")
                    self.assertIn("1 added", app.psd_log.get("1.0","end"))
                    self.assertIn("1 added", app.bet_log.get("1.0","end"))
                finally:
                    root.destroy()


if __name__ == "__main__":
    unittest.main()
