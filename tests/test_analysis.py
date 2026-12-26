"""Reproducible tests using only generated reports and a temporary database."""
from pathlib import Path
import shutil
import tempfile
import unittest
from unittest.mock import patch

import numpy as np
import pandas as pd
from PIL import Image

import psd_helpers as helpers
from demo_schema import (
    PSD_MASTER, BET_MASTER, PSD_RAW, BET_RAW, DIAMETERS_UM, CHANNEL_COLUMNS,
    PROPERTY_COLUMNS, BET_MEAN, TAP_COLUMN, BET_COLUMNS, PSD_COLUMNS,
)

MAP = {"mat101": "MAT-101", "mat102": "MAT-102", "mat103": "MAT-103"}


class AnalysisTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.temp = tempfile.TemporaryDirectory()
        cls.data_dir = Path(cls.temp.name) / "demo_data"
        # Rebuild the independent synthetic inputs rather than rely solely on
        # copies of the checked-in workbooks.
        from generate_demo_data import generate_demo_data
        generate_demo_data(cls.data_dir)
        cls.psd, cls.bet, cls.meta = helpers.load_databases(cls.data_dir)

    @classmethod
    def tearDownClass(cls):
        cls.temp.cleanup()

    def setUp(self):
        self.df = self.psd.copy(deep=True)

    def test_normalize_identifiers(self):
        self.assertEqual(helpers.clean_id("  MAT-101  "), "mat101")
        self.assertEqual(helpers.clean_id("mat_101"), "mat101")
        self.assertEqual(helpers.clean_id(np.nan), "")

    def test_psd_report_structure(self):
        record = helpers.read_psd_report(self.data_dir / PSD_RAW / "MAT-101_T01.csv")
        self.assertEqual(list(record), PSD_COLUMNS)
        self.assertEqual(record["mat_id_1"], "MAT-101")
        self.assertAlmostEqual(sum(record[c] for c in CHANNEL_COLUMNS), 100, places=5)

    def test_bet_report_structure(self):
        record = helpers.read_bet_report(self.data_dir / BET_RAW / "MAT-101 BET_01.xlsx")
        self.assertEqual(list(record), BET_COLUMNS)
        self.assertAlmostEqual(record[BET_MEAN], 5.545, places=5)

    def test_seed_shapes(self):
        self.assertEqual(self.psd.shape, (8, 225))
        self.assertEqual(self.bet.shape, (8, 32))
        self.assertEqual(self.meta.shape, (3, 7))

    def test_duplicate_alias_matching_and_average_filter(self):
        subset = helpers.filter_replicates(self.df, "MAT_101")
        self.assertEqual(len(subset), 3)
        self.assertEqual(len(helpers.filter_replicates(self.df, "DEMO-FINE")), 3)
        avg = subset.iloc[[0]].copy()
        avg["test_id"] = "instrument_AVG"
        augmented = pd.concat([self.df, avg], ignore_index=True)
        self.assertEqual(len(helpers.filter_replicates(augmented, "MAT-101")), 3)

    def test_means_sample_sd_and_tap_density(self):
        average = helpers.build_table(self.df, PROPERTY_COLUMNS, MAP, self.bet, self.meta, "average")
        stdev = helpers.build_table(self.df, PROPERTY_COLUMNS, MAP, self.bet, self.meta, "stdev")
        d50_values = [7.1*(1+shift) for shift in (-0.035, 0.015, 0.045)]
        self.assertAlmostEqual(average.loc["D50 (µm)", "MAT-101"], round(np.mean(d50_values), 2))
        self.assertAlmostEqual(stdev.loc["D50 (µm)", "MAT-101"], round(np.std(d50_values, ddof=1), 2))
        self.assertAlmostEqual(average.loc[BET_MEAN, "MAT-101"], 5.605)
        self.assertAlmostEqual(stdev.loc[BET_MEAN, "MAT-101"], round(np.std([5.545,5.655,5.615],ddof=1),3))
        self.assertEqual(average.loc[TAP_COLUMN,"MAT-102"], 0.94)
        self.assertTrue(pd.isna(stdev.loc[TAP_COLUMN,"MAT-102"]))
        pd.testing.assert_frame_equal(self.df,self.psd) # no temporary ID columns left behind

    def test_single_measurement_sd_unavailable(self):
        stdev = helpers.build_table(self.df.iloc[[0]], PROPERTY_COLUMNS, {"mat101":"MAT-101"},
                                    self.bet.iloc[[0]], self.meta, "stdev")
        self.assertTrue(stdev["MAT-101"].isna().all())

    def test_missing_material(self):
        result = helpers.build_table(self.df, PROPERTY_COLUMNS, {"missing":"MISSING"},
                                     self.bet, self.meta)
        self.assertTrue(result["MISSING"].isna().all())

    def test_plot_and_exports(self):
        fig = helpers.make_psd_figure(self.df, DIAMETERS_UM, list(MAP.values()), "Synthetic comparison")
        self.assertEqual(len(fig.axes[0].lines), 3)
        self.assertEqual(fig.axes[0].get_xscale(), "log")
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "plot.png"
            with patch("psd_helpers.filedialog.asksaveasfilename", return_value=str(path)):
                helpers.export_plot(fig)
            self.assertTrue(path.is_file())
            with Image.open(path) as img:
                self.assertGreater(img.width, 800)
            stats = helpers.build_table(self.df, PROPERTY_COLUMNS, MAP, self.bet, self.meta)
            table = helpers._table_figure(stats, "Averages")
            table.savefig(Path(tmp) / "table.png")
            self.assertTrue((Path(tmp) / "table.png").stat().st_size > 1000)

    def test_psd_and_bet_updates_are_idempotent(self):
        with tempfile.TemporaryDirectory() as tmp:
            dest = Path(tmp) / "data"
            shutil.copytree(self.data_dir, dest)
            for raw, master, process, load_cols in (
                (PSD_RAW, PSD_MASTER, helpers.process_existing_psd_files, PSD_COLUMNS),
                (BET_RAW, BET_MASTER, helpers.process_existing_bet_files, BET_COLUMNS),
            ):
                first = process(dest/master, dest/raw, lambda message: None)
                second = process(dest/master, dest/raw, lambda message: None)
                self.assertEqual(first, {"added":1, "existing":8, "invalid":0})
                self.assertEqual(second, {"added":0, "existing":9, "invalid":0})
                updated = helpers.read_master(dest/master, load_cols)
                self.assertEqual(len(updated),9)
                self.assertTrue(updated["filename"].is_unique)

    def test_invalid_bet_report_skipped(self):
        with tempfile.TemporaryDirectory() as tmp:
            folder = Path(tmp) / "raw"
            folder.mkdir()
            invalid = folder / "invalid.xlsx"
            from openpyxl import Workbook
            workbook = Workbook()
            workbook.save(invalid)
            master = Path(tmp) / "bet.xlsx"
            result = helpers.process_existing_bet_files(master, folder, lambda message: None)
            self.assertEqual(result["invalid"], 1)
            self.assertTrue(helpers.read_master(master, BET_COLUMNS).empty)

    def test_malformed_report_does_not_get_permanently_recorded(self):
        with tempfile.TemporaryDirectory() as tmp:
            folder = Path(tmp) / "raw"
            folder.mkdir()
            malformed = folder/"fake_T01.csv"
            malformed.write_text("a,b,c\n1,2,3\n")
            master = Path(tmp)/"psd.xlsx"
            result = helpers.process_existing_psd_files(master, folder, lambda message: None)
            self.assertEqual(result["invalid"],1)
            self.assertTrue(helpers.read_master(master, PSD_COLUMNS).empty)
            shutil.copyfile(self.data_dir/PSD_RAW/"MAT-101_T01.csv", malformed)
            retry = helpers.process_existing_psd_files(master, folder, lambda message: None)
            self.assertEqual(retry["added"],1)


if __name__ == "__main__":
    unittest.main()
