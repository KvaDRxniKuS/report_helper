"""Static release contract checks; these do not execute VBA or replace Excel tests."""
import re
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]


class UpdateContract(unittest.TestCase):
    def test_modules_are_cp1251_and_versions_match(self):
        versions = []
        for filename, module in (("UniversalReport.bas", "ReportModule"), ("Updater.bas", "Updater")):
            raw = (ROOT / filename).read_bytes()
            self.assertFalse(raw.startswith(b"\xef\xbb\xbf"))
            text = raw.decode("cp1251")
            self.assertTrue(text.startswith(f'Attribute VB_Name = "{module}"'))
            versions.append(re.search(r'Const VERSION As String = "([0-9]+(?:\.[0-9]+){1,2})"', text).group(1))
            self.assertIn('releases/latest', text)
            self.assertIn('raw.githubusercontent.com/KvaDRxniKuS/report_helper/', text)
        self.assertEqual(*versions)

    def test_notification_contract(self):
        report = (ROOT / "UniversalReport.bas").read_bytes().decode("cp1251")
        updater = (ROOT / "Updater.bas").read_bytes().decode("cp1251")
        self.assertIn('ShowUpdateNotice', report)
        self.assertIn('InstalledUpdaterVersion', report)
        self.assertIn('Public Function InstalledUpdaterVersion()', updater)
        self.assertIn('"Pending", VERSION', updater)
        self.assertIn('"Pending", ""', report)
        self.assertIn('StrComp(updaterVersion, target', report)

    def test_automatic_resume_contract(self):
        report = (ROOT / "UniversalReport.bas").read_bytes().decode("cp1251")
        updater = (ROOT / "Updater.bas").read_bytes().decode("cp1251")
        self.assertIn('Private Function ResumeUpdatedReport() As Boolean', report)
        self.assertIn('Option Private Module', updater)
        self.assertIn('targetBook.Worksheets(sheetName)', report)
        self.assertIn('"ContextFor", Mid$(tag, 2)', report)
        self.assertIn('"ContextFor", "") <> VERSION', updater)
        self.assertIn('.UniversalReport', updater)
        self.assertIn('"ResumePending", "1"', updater)
        self.assertIn('Application.OnTime', updater)

    def test_hours_header_compatibility_contract(self):
        report = (ROOT / "UniversalReport.bas").read_bytes().decode("cp1251")
        self.assertIn('InStr(h, "суммарное") > 0 And InStr(h, "системе") > 0 Then colTotal = c', report)
        self.assertIn('h = "суммарное время работы" And colTotal = 0 Then colTotal = c', report)
        self.assertIn('InStr(h, "перерыв") > 0 Then colBreak = c', report)
        self.assertIn('"=RC3-RC2"', report)

    def test_hours_and_uk_sort_contract(self):
        report = (ROOT / "UniversalReport.bas").read_bytes().decode("cp1251")
        self.assertEqual(report.count("Private_SortResultsDescending wsNew, dataLastRow, 5"), 1)
        self.assertEqual(report.count("Private_SortResultsDescending wsNew, dataLastRow, newCol"), 1)
        self.assertIn("If lastDataRow < 3 Then Exit Sub", report)
        self.assertIn("dataRange.Calculate", report)
        self.assertIn("Order1:=xlDescending, Header:=xlNo", report)

    def test_entry_points_and_deferred_update(self):
        report = (ROOT / "UniversalReport.bas").read_bytes().decode("cp1251")
        updater = (ROOT / "Updater.bas").read_bytes().decode("cp1251")
        self.assertIn('If CheckAndUpdate() Then Exit Sub', report)
        self.assertIn('Application.OnTime', report)
        self.assertIn('Public Sub DoUpdate(Optional ByVal unused As Variant)', updater)
        self.assertIn('oldModule.Export backup', report)
        self.assertIn('oldModule.Export backup', updater)


if __name__ == '__main__':
    unittest.main()
