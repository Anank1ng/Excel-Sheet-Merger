from io import BytesIO
import unittest
from openpyxl import Workbook, load_workbook
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import PatternFill, Protection
from merger import merge


def example(name, color, cross=False, protected=True):
    book = Workbook()
    ws = book.active
    ws.title = "Sheet2"
    book.create_sheet("List")["A1"] = "OK"
    ws.append(["Status", "Total"])
    ws.append(["OK", 12])
    ws["A2"].protection = Protection(locked=False)
    ws.conditional_formatting.add(
        "B2:B50",
        FormulaRule(formula=["$B2>10"], fill=PatternFill("solid", fgColor=color)),
    )
    check = DataValidation(
        type="list",
        formula1="'List'!$A$1:$A$2" if cross else '"OK,No"',
        allow_blank=True,
    )
    check.add("A2:A50")
    ws.add_data_validation(check)
    if protected:
        ws.protection.set_password("example")
    f = BytesIO()
    f.name = name + ".xlsx"
    book.save(f)
    return f


class RuleTests(unittest.TestCase):
    def setUp(self):
        self.files = [example("A", "FF00FF00"), example("B", "FFFF0000")]
        self.plan = [(0, "Sheet2", "Jan"), (1, "Sheet2", "Feb")]
        self.options = dict(name="All", header=1, start=2, skip=0)

    def test_separate(self):
        result = load_workbook(BytesIO(merge(self.files, self.plan)[0]))
        for sheet, file in zip(result, self.files):
            src = load_workbook(file).active
            self.assertTrue(sheet.protection.sheet)
            self.assertEqual(sheet.protection.password, src.protection.password)
            self.assertFalse(sheet["A2"].protection.locked)
            self.assertEqual(sheet.data_validations, src.data_validations)
            self.assertEqual(
                sheet.conditional_formatting["B2:B50"][0].dxf,
                src.conditional_formatting["B2:B50"][0].dxf,
            )

    def test_single(self):
        sheet = load_workbook(
            BytesIO(merge(self.files, self.plan, self.options)[0])
        ).active
        self.assertTrue(sheet.protection.sheet)
        self.assertEqual(
            [str(v.sqref) for v in sheet.data_validations.dataValidation], ["A2", "A3"]
        )
        self.assertEqual(sheet.conditional_formatting["B3"][0].formula, ["$B3>10"])

    def test_cross_sheet(self):
        file = example("C", "FF00FF00", True)
        with self.assertRaisesRegex(ValueError, "C.xlsx / Sheet2: Validasi data"):
            merge([file], self.plan[:1])
        data = merge([file], self.plan[:1] + [(0, "List", "Choices")])[0]
        sheet = load_workbook(BytesIO(data)).active
        self.assertEqual(
            sheet.data_validations.dataValidation[0].formula1, "'Choices'!$A$1:$A$2"
        )

    def test_incompatible(self):
        self.files[1] = example("B", "FFFF0000", protected=False)
        with self.assertRaisesRegex(ValueError, "Separate Sheets"):
            merge(self.files, self.plan, self.options)
