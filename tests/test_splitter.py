import unittest
from io import BytesIO
from zipfile import ZipFile

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.worksheet.table import Table
from openpyxl.chart import BarChart, Reference

from splitter import ExcelPackage, split_selected


class SplitTests(unittest.TestCase):
    def test_three_sheets(self):
        wb = Workbook()
        ws = wb.active
        ws.title = 'Summary'
        ws['A1'] = 'Header'
        ws['A2'] = 42
        ws['B2'] = '=A2*2'
        ws['A2'].font = Font(bold=True, color='FF123456')
        ws['A2'].fill = PatternFill('solid', fgColor='FFFFCC00')
        ws.column_dimensions['A'].width = 25
        ws.merge_cells('C1:D1')
        ws.freeze_panes = 'A2'
        ws.add_table(Table(displayName='ExampleTable', ref='A1:A2'))
        chart = BarChart()
        chart.add_data(Reference(ws, min_col=1, min_row=2, max_row=2))
        ws.add_chart(chart, 'F1')
        wb.create_sheet('Detail')['A1'] = 'Other'
        hidden = wb.create_sheet('Hidden')
        hidden.sheet_state = 'hidden'
        hidden['A1'] = 'Hidden value'
        source = BytesIO()
        wb.save(source)
        package = ExcelPackage(source.getvalue())
        plan = package.filenames([0, 1, 2])
        files, archive = split_selected(package, plan)
        self.assertEqual(len(files), 3)
        with ZipFile(BytesIO(archive)) as z:
            self.assertEqual(z.namelist(), ['Summary.xlsx', 'Detail.xlsx', 'Hidden.xlsx'])
        for i, (name, data) in enumerate(files):
            result = load_workbook(BytesIO(data))
            self.assertEqual(result.sheetnames, [package.sheets[i]['name']])
            self.assertEqual(result.active.sheet_state, 'visible')
            if i == 0:
                sheet = result.active
                self.assertEqual(sheet['A2'].value, 42)
                self.assertEqual(sheet['B2'].value, '=A2*2')
                self.assertEqual(sheet['A2'].font.color.rgb, 'FF123456')
                self.assertEqual(sheet['A2'].fill.fgColor.rgb, 'FFFFCC00')
                self.assertEqual(sheet.column_dimensions['A'].width, 25)
                self.assertIn('C1:D1', sheet.merged_cells)
                self.assertEqual(sheet.freeze_panes, 'A2')
                self.assertIn('ExampleTable', sheet.tables)
                self.assertEqual(len(sheet._charts), 1)
            with ZipFile(BytesIO(data)) as z:
                with ZipFile(BytesIO(source.getvalue())) as orig:
                    for part in ('xl/styles.xml', 'xl/theme/theme1.xml'):
                        self.assertEqual(z.read(part), orig.read(part))
                self.assertEqual(sum(s['part'] in z.namelist() for s in package.sheets), 1)

    def test_fixed_sheet_grouping(self):
        wb = Workbook()
        wb.active.title = 'Sheet1'
        wb.active['A1'] = 'Fixed'
        wb.active['A1'].font = Font(bold=True)
        for i in range(2, 5):
            ws = wb.create_sheet(f'Sheet{i}')
            ws['A1'] = i
            ws['B1'] = '=Sheet1!A1'
        source = BytesIO()
        wb.save(source)
        package = ExcelPackage(source.getvalue())
        plan = package.filenames([1, 2, 3], fixed=[0])
        files, archive = split_selected(package, plan)
        self.assertEqual(len(files), 3)
        for i, (name, data) in enumerate(files, 2):
            self.assertEqual(name, f'Sheet{i}.xlsx')
            result = load_workbook(BytesIO(data))
            self.assertEqual(result.sheetnames, ['Sheet1', f'Sheet{i}'])
            self.assertEqual(result['Sheet1']['A1'].value, 'Fixed')
            self.assertTrue(result['Sheet1']['A1'].font.bold)
            self.assertEqual(result[f'Sheet{i}']['B1'].value, '=Sheet1!A1')
        plan = package.filenames([2, 3], fixed=[0, 1])
        self.assertEqual(load_workbook(BytesIO(package.split_group(plan[0][0]))).sheetnames, ['Sheet1', 'Sheet2', 'Sheet3'])


if __name__ == '__main__':
    unittest.main()
