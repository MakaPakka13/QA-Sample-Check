import os
import tempfile
import unittest

from qa_scanner.storage import ScanRepository


class ScanRepositoryTests(unittest.TestCase):
    def setUp(self) -> None:
        self.temp_dir = tempfile.TemporaryDirectory()
        self.repo = ScanRepository(os.path.join(self.temp_dir.name, "scans.xlsx"))

    def tearDown(self) -> None:
        self.temp_dir.cleanup()

    def test_occurrence_counts_are_process_specific(self):
        self.repo.add_scan("XA12345ZC9")
        self.repo.add_scan("XA12345ZR9")

        coating_rows = self.repo.get_scans("Anoda", "Coating")
        roll_press_rows = self.repo.get_scans("Anoda", "Roll Press")

        self.assertEqual(len(coating_rows), 1)
        self.assertEqual(len(roll_press_rows), 1)
        self.assertEqual(coating_rows[0]["occurrence"], 1)
        self.assertEqual(roll_press_rows[0]["occurrence"], 1)

    def test_count_large_lot_can_filter_by_polarity_and_process(self):
        self.repo.add_scan("XA12345ZC9")
        self.repo.add_scan("XA12345ZR9")

        self.assertEqual(self.repo.count_large_lot("XA12345"), 2)
        self.assertEqual(self.repo.count_large_lot("XA12345", polarity="Anoda"), 2)
        self.assertEqual(self.repo.count_large_lot("XA12345", polarity="Anoda", process="Coating"), 1)
        self.assertEqual(self.repo.count_large_lot("XA12345", polarity="Anoda", process="Roll Press"), 1)

    def test_missing_workbook_does_not_crash(self):
        missing_repo = ScanRepository(os.path.join(self.temp_dir.name, "missing.xlsx"))

        self.assertEqual(missing_repo.get_scan_group_colors([1]), {})
        self.assertIsNone(missing_repo.get_group_color_by_value("ABC"))
        self.assertEqual(missing_repo.get_groups(), [])


if __name__ == "__main__":
    unittest.main()
