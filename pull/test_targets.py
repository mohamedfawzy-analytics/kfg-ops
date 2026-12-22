"""Optional dashboard target-tab contract, independent of the network."""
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

    def test_absent_and_name_aliases(self):
        self.assertIsNone(read(Workbook()))
        for title in ('Targets', ' Target ', ' تارجت '):
            result = read(self.available(title)[0])
            self.assertEqual(result, dict(aht=150, gca=100, fte=99, hold=3,
                                          adherence=95, conformance=99, absenteeism=5,
                                          wa_reply=100, wa_first=30))

    def test_bad_data_fail_loudly(self):
        for value in (None, 'x', True, -1, 'infinity'):
            workbook, tab = self.available()
            tab['B2'] = value
            with self.assertRaisesRegex(ValueError, 'row 2'):
                read(workbook)
        workbook, tab = self.available()
        tab.delete_rows(10)
        with self.assertRaisesRegex(ValueError, 'missing: avg first respond'):
            read(workbook)
        workbook, tab = self.available()
        tab.append(['AHT', 150])
        with self.assertRaisesRegex(ValueError, 'duplicate'):
            read(workbook)
        workbook.create_sheet('Targets')
        with self.assertRaisesRegex(ValueError, 'exactly one'):
            read(workbook)


if __name__ == '__main__':
    unittest.main()
