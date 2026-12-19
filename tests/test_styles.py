from io import BytesIO
import unittest
from zipfile import ZipFile

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Border, PatternFill, Side

from merger import merge
from splitter import parse


class ReportStyles(unittest.TestCase):
    def test_explicit_styles_across_files(self):
        files = []
        for color in ("FFDFEAF3", "FFAACC88"):
            book = Workbook()
            sheet = book.active
            sheet["A19"] = "Balance"
            sheet["A19"].fill = PatternFill("solid", fgColor=color)
            sheet["A19"].border = Border(left=Side(style="thin"))
            sheet["D22"] = 1250
            sheet["D22"].number_format = "#,##0.00_);(#,##0.00)"
            file = BytesIO()
            file.name = color + ".xlsx"
            book.save(file)
            files.append(file)
        data = merge(files, [(0, "Sheet", "Jan"), (1, "Sheet", "Feb")])[0]
        result = load_workbook(BytesIO(data))
        with ZipFile(BytesIO(data)) as archive:
            styles = parse(archive.read("xl/styles.xml")).find("{*}cellXfs")
            for i, ws in enumerate(result, 1):
                sheet = parse(archive.read(f"xl/worksheets/sheet{i}.xml"))
                for ref, flag in (("A19", "applyFill"), ("A19", "applyBorder"),
                                  ("D22", "applyNumberFormat")):
                    cell = sheet.find(f'.//{{*}}c[@r="{ref}"]')
                    self.assertEqual(styles[int(cell.get("s"))].get(flag), "1")
                self.assertEqual(ws["A19"].fill.fgColor.rgb, files[i-1].name[:-5])
                self.assertEqual(ws["A19"].border.left.style, "thin")
                self.assertEqual(ws["D22"].value, 1250)
