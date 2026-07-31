import unittest

from qa_scanner.rules import parse_scan_code


class ParseScanCodeTests(unittest.TestCase):
    def test_katoda_coating(self):
        parsed = parse_scan_code("XC12345ZC9")
        self.assertEqual(parsed.polarity, "Katoda")
        self.assertEqual(parsed.process, "Coating")
        self.assertEqual(parsed.large_lot, "XC12345")

    def test_anoda_roll_press(self):
        parsed = parse_scan_code("XA12345ZR9")
        self.assertEqual(parsed.polarity, "Anoda")
        self.assertEqual(parsed.process, "Roll Press")

    def test_other_process_maps_to_slitting(self):
        parsed = parse_scan_code("XA12345ZX9")
        self.assertEqual(parsed.process, "Slitting")

    def test_short_code_raises_error(self):
        with self.assertRaises(ValueError):
            parse_scan_code("XA123")

    def test_invalid_polarity_raises_error(self):
        with self.assertRaises(ValueError):
            parse_scan_code("XB12345ZR9")


if __name__ == "__main__":
    unittest.main()
