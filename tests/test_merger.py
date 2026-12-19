import unittest
from io import BytesIO
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font
from merger import merge, suggest, check_names, inspect_files
from streamlit.testing.v1 import AppTest


def sample(i=1):
    f = BytesIO()
    f.name = f"Month {i}.xlsx"
    book = Workbook()
    ws = book.active
    ws.title = "Report"
    ws.append(["Qty", "Price", "Total"])
    ws.append([i, 10, "=A2*B2"])
    ws.column_dimensions["A"].width = 26
    ws["A2"].font = Font(bold=True)
    ws.freeze_panes = "B2"
    detail = book.create_sheet("Detail")
    detail["A1"] = "=Report!C2"
    detail.merge_cells("B1:D1")
    detail["B1"] = "Example"
    book.save(f)
    f.size = f.tell()
    return f


class MergeTests(unittest.TestCase):
    def test_tabs(self):
        files = [sample(i) for i in range(12)]
        self.assertEqual(len(inspect_files(files)), 12)
        plan = [(i, "Report", f"Jan '{i}") for i in range(12)] + [
            (0, "Detail", "Details")
        ]
        result = load_workbook(BytesIO(merge(files, plan)[0]))
        self.assertEqual(len(result.sheetnames), 13)
        self.assertEqual(result["Details"]["A1"].value, "='Jan ''0'!C2")
        self.assertIn("B1:D1", result["Details"].merged_cells)
        self.assertEqual(result.active.column_dimensions["A"].width, 26)
        self.assertTrue(result.active["A2"].font.bold)
        self.assertEqual(result.active.freeze_panes, "B2")

    def test_dependency(self):
        with self.assertRaisesRegex(ValueError, "Report"):
            merge([sample()], [(0, "Detail", "Only")])

    def test_names(self):
        names = suggest([("a" * 50 + ".xlsx", "Report")] * 12, 0)
        check_names(names)
        with self.assertRaises(ValueError):
            check_names(["ABC", "abc"])

    def test_stack(self):
        files = [sample(i) for i in range(12)]
        plan = [(i, "Report", "Sales") for i in range(12)]
        result = load_workbook(
            BytesIO(
                merge(
                    files,
                    plan,
                    dict(header=1, start=2, skip=0, name="Sales", file=True),
                )[0]
            )
        )
        self.assertEqual(result.active["C13"].value, "=A13*B13")
        self.assertEqual(result.active["D13"].value, "Month 11.xlsx")
        self.assertEqual(result.active.max_row, 13)

    def test_session(self):
        app = AppTest.from_file("../app.py", default_timeout=15).run()
        f = sample()
        app.file_uploader[0].upload(f.name, f.getvalue()).run()
        app.file_uploader[1].upload(f.name, f.getvalue()).run()
        self.assertFalse(app.exception)
        app.button(key="merge_run").click().run()
        self.assertFalse(app.error)
        self.assertIn("merge_result", app.session_state)
        app.file_uploader[0].clear().run()
        self.assertIn("merge_result", app.session_state)
        app.radio(key="merge_mode").set_value("Single Sheet").run()
        self.assertNotIn("merge_result", app.session_state)
        app.radio(key="merge_choice").set_value("Sheet pertama").run()
        app.button(key="merge_run").click().run()
        self.assertIn("merge_result", app.session_state)
        app.button(key="merge_reset").click().run()
        self.assertNotIn("merge_result", app.session_state)
        self.assertFalse(app.file_uploader[1].value)
        self.assertFalse(app.exception)

    def test_reordered(self):
        f = sample()
        w = load_workbook(f)
        s = w.active
        s["A1"] = "Price"
        s["B1"] = "Qty"
        s["A2"] = 10
        s["B2"] = 9
        s["C2"] = "=$B2*A$2"
        s.append([10, 9, "=$B2*A$2"])
        f = BytesIO()
        f.name = "B.xlsx"
        w.save(f)
        data = merge(
            [sample(), f],
            [(0, "Report", "All"), (1, "Report", "All")],
            dict(header=1, start=2, skip=0, name="All", dedup=True),
        )[0]
        out = load_workbook(BytesIO(data)).active
        self.assertEqual(out.max_row, 3)
        self.assertEqual(out["A3"].value, 9)
        self.assertEqual(out["C3"].value, "=$A3*B$3")

    def test_table(self):
        from openpyxl.worksheet.table import Table

        w = load_workbook(sample())
        w.active.add_table(Table(displayName="Data", ref="A1:C2"))
        f = BytesIO()
        f.name = "Report.xlsx"
        w.save(f)
        data = merge([f], [(0, "Report", "Jan")])[0]
        self.assertEqual(len(load_workbook(BytesIO(data)).active.tables), 1)

    def test_split_and_rename(self):
        app = AppTest.from_file("../app.py", default_timeout=15).run()
        f = sample()
        app.file_uploader[0].upload(f.name, f.getvalue()).run()
        next(b for b in app.button if b.label == "Split selected sheets").click().run()
        self.assertIn("split_result", app.session_state)
        app.file_uploader[1].upload(f.name, f.getvalue()).run()
        app.text_input(key="merge_filename_Separate Sheets").set_value("Test Report")
        next(
            t for t in app.text_input if t.label.startswith("Nama tab untuk")
        ).set_value("Januari")
        app.run()
        app.button(key="merge_run").click().run()
        sig, data, *_ = app.session_state["merge_result"]
        self.assertEqual(sig[-1], "Test Report.xlsx")
        self.assertEqual(load_workbook(BytesIO(data)).active.title, "Januari")
        app.file_uploader[1].clear().run()
        self.assertIn("split_result", app.session_state)
        self.assertNotIn("merge_result", app.session_state)
        self.assertFalse(app.exception)
