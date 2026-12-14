import unittest
from naming import normalize_filename, rename_plan


class NamingTests(unittest.TestCase):
    def test_custom_names(self):
        self.assertEqual(rename_plan([((0, 1), 'Sheet2.xlsx'), ((0, 2), 'Sheet3.xlsx')], ['TB Jakarta', 'TB Surabaya.XLSX']), [((0, 1), 'TB Jakarta.xlsx'), ((0, 2), 'TB Surabaya.xlsx')])
        self.assertEqual(normalize_filename('Report ZIP', '.zip'), 'Report ZIP.zip')
        self.assertEqual(normalize_filename('Report.zip', '.zip'), 'Report.zip')

    def test_duplicate_names(self):
        with self.assertRaises(ValueError):
            rename_plan([(1, 'a.xlsx'), (2, 'b.xlsx')], ['Report', 'report.xlsx'])

    def test_invalid_names(self):
        for name in ('', ' ', '.xlsx', '../secret', 'C:\\file', 'CON', 'NUL.data', 'x?', 'a.'):
            with self.subTest(name=name), self.assertRaises(ValueError):
                normalize_filename(name, '.xlsx')


if __name__ == '__main__':
    unittest.main()
