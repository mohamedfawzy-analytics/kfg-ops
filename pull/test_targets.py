"""Optional dashboard target-tab contract, independent of the network."""
import contextlib
import io
import unittest

from openpyxl import Workbook
from targets import read


class TargetsTest(unittest.TestCase):
    def available(self, title=' تارجت '):
        workbook = Workbook()
        tab = workbook.create_sheet(title)
        tab.append([' Metric ', 'Target'])
        tab.append(['AHT (Sec)', 150])
        tab.append(['GCA', 1]); tab['B3'].number_format = '0%'
        tab.append(['FTE', '99%'])
        tab.append(['Hold %', 3])
        tab.append(['Adherence', 95])
        tab.append(['Conformance', .99]); tab['B7'].number_format = '0.00%'
        tab.append(['Absenteeism', 5])
        tab.append(['Avg Responded Per Reply (Sec)', '100s'])
        tab.append(['Avg First Respond', 30])
        return workbook, tab

    def quiet_read(self, workbook):
        with contextlib.redirect_stdout(io.StringIO()):
            return read(workbook)

    def test_absent_and_known_aliases_keep_existing_behavior(self):
        self.assertIsNone(read(Workbook()))
        for title in ('Targets', ' Target ', ' تارجت '):
            result = self.quiet_read(self.available(title)[0])
            got = {k: v for k, v in result.items() if not str(k).startswith('_')}
            self.assertEqual(got, dict(aht=150.0, gca=100.0, fte=99.0, hold=3.0,
                                       adherence=95.0, conformance=99.0, absenteeism=5.0,
                                       wa_reply=100.0, wa_first=30.0))

    def test_new_metric_names_are_kept_without_rejecting_large_values(self):
        workbook, tab = self.available()
        tab.append(['QA NC Attribute IB', 9])
        tab.append(['Order OB', 3550])
        tab.append(['Amount OB', 24050])
        result = self.quiet_read(workbook)
        # the attribute rows are rules now and live in KFG-Rules.xlsx, not here
        self.assertEqual(result['Order OB'], 3550)
        self.assertEqual(result['Amount OB'], 24050)
        self.assertEqual(result['aht'], 150)

    def test_invalid_values_still_fail_the_gate(self):
        for value in (None, 'x', True, -1, 'infinity'):
            workbook, tab = self.available()
            tab['B2'] = value
            with self.assertRaisesRegex(ValueError, 'row 2'):
                read(workbook)

    def test_missing_known_metrics_keep_the_approved_defaults(self):
        workbook, tab = self.available()
        tab.delete_rows(10)
        result = self.quiet_read(workbook)
        self.assertIn('wa_first', result.get('_missing') or [])
        self.assertNotIn('wa_first', result)

    def test_duplicate_known_or_custom_metrics_still_fail(self):
        workbook, tab = self.available()
        tab.append(['AHT', 120])
        with self.assertRaisesRegex(ValueError, 'duplicate'):
            read(workbook)
        workbook, tab = self.available()
        tab.append(['New metric', 8])
        tab.append([' new METRIC ', 9])
        with self.assertRaisesRegex(ValueError, 'duplicate'):
            read(workbook)

    def test_malformed_headers_still_fail(self):
        workbook = Workbook()
        tab = workbook.create_sheet('Targets')
        tab.append(['Name', 'Value'])
        with self.assertRaisesRegex(ValueError, 'Target header on row 1'):
            read(workbook)

    def test_multiple_target_tabs_remain_a_structural_error(self):
        workbook, _ = self.available()
        workbook.create_sheet('Targets')
        with self.assertRaisesRegex(ValueError, 'exactly one'):
            read(workbook)


if __name__ == '__main__':
    unittest.main()
