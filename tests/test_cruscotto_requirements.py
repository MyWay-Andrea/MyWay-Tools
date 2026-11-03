import sys
import tempfile
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from cruscotto_requirements import check_cruscotto_inputs


class CruscottoRequirementsTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.raw = Path(self.temp.name)
        for kind, count in (("PEZZI", 5), ("PUNTI", 4)):
            for index in range(count):
                (self.raw / f"AVANZAMENTI_{index}_{kind}.xlsx").touch()
        (self.raw / "commissionali.xlsx").touch()

    def test_new_set_and_unrelated_files(self):
        (self.raw / "~$AVANZAMENTI_PUNTI.xlsx").touch()
        (self.raw / "altro.xlsx").touch()
        (self.raw / "AVANZAMENTI_PUNTI.xls.bak").touch()
        self.assertTrue(check_cruscotto_inputs(self.raw)[0])

    def test_old_ten_reports_do_not_replace_commissionali(self):
        (self.raw / "commissionali.xlsx").unlink()
        (self.raw / "AVANZAMENTI_COMMISSIONALI_PUNTI.xlsx").touch()
        ready, message = check_cruscotto_inputs(self.raw)
        self.assertFalse(ready)
        self.assertIn("PUNTI: 5/4", message)
        self.assertIn("commissionali.xlsx: 0/1", message)

    def test_same_total_wrong_groups(self):
        (self.raw / "AVANZAMENTI_0_PEZZI.xlsx").rename(self.raw / "AVANZAMENTI_extra_PUNTI.xlsx")
        ready, message = check_cruscotto_inputs(self.raw)
        self.assertFalse(ready)
        self.assertIn("PEZZI: 4/5", message)
        self.assertIn("PUNTI: 5/4", message)

    def test_case_insensitive_and_supported_extensions(self):
        (self.raw / "commissionali.xlsx").rename(self.raw / "COMMISSIONALI.XLSX")
        (self.raw / "AVANZAMENTI_0_PEZZI.xlsx").rename(self.raw / "avanzamenti_0_pezzi.XLSM")
        self.assertTrue(check_cruscotto_inputs(self.raw)[0])

    def test_invalid_markers_and_missing_folder(self):
        for name in ("AVANZAMENTI.xlsx", "AVANZAMENTI_PEZZI_PUNTI.xlsx"):
            with self.subTest(name=name):
                file = self.raw / name
                file.touch()
                self.assertFalse(check_cruscotto_inputs(self.raw)[0])
                file.unlink()
        self.assertFalse(check_cruscotto_inputs(self.raw / "missing")[0])
