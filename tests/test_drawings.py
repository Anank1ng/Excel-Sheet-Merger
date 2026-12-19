from io import BytesIO
from zipfile import ZipFile
import unittest
from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.drawing.image import Image
from PIL import Image as Picture

from merger import inspect_files, merge
from drawing_parts import worksheet_drawings
from splitter import parse, xml


def report(color):
    book = Workbook()
    tab = book.active
    tab.title = "TB"
    tab.append(["Balance"])
    tab.append([42])
    logo = BytesIO()
    Picture.new("RGB", (6, 7), color).save(logo, "PNG")
    tab.add_image(Image(logo), "D3")
    chart = BarChart()
    chart.add_data(Reference(tab, min_col=1, min_row=2, max_row=2))
    tab.add_chart(chart, "E7")
    book.create_sheet("Plain")
    file = BytesIO()
    book.save(file)
    file.name = color + ".xlsx"
    file.size = file.tell()
    return file


class DrawingTests(unittest.TestCase):
    def test_multiple_reports(self):
        files = [report("red"), report("blue")]
        self.assertEqual(inspect_files(files), [["TB", "Plain"]] * 2)
        data = merge(files, [(1, "TB", "Feb"), (0, "TB", "Jan")])[0]
        book = load_workbook(BytesIO(data))
        for tab, color in zip(book, [(0, 0, 255), (255, 0, 0)]):
            logo = tab._images[0]
            self.assertEqual(Picture.open(logo.ref).getpixel((0, 0)), color)
            self.assertEqual(logo.anchor._from.col, 3)
            self.assertEqual(logo.anchor._from.row, 2)
            self.assertEqual(
                tab._charts[0].series[0].val.numRef.f, f"'{tab.title}'!$A$2"
            )
            self.assertEqual(tab["A2"].value, 42)

    def test_unused_sheet(self):
        data = merge([report("green")], [(0, "Plain", "Plain")])[0]
        with ZipFile(BytesIO(data)) as z:
            self.assertFalse(worksheet_drawings(z))

    def test_single_warns(self):
        data, _, notes, _ = merge(
            [report("blue")],
            [(0, "TB", "All")],
            dict(name="All", header=1, start=2, skip=0),
        )
        self.assertTrue(any("Single Sheet" in n for n in notes))
        self.assertEqual(load_workbook(BytesIO(data)).active["A2"].value, 42)

    def test_empty_drawing(self):
        source = report("red")
        file = BytesIO()
        with ZipFile(source) as z, ZipFile(file, "w") as out:
            for name in z.namelist():
                if name.startswith(("xl/charts/", "xl/media/", "xl/drawings/_rels/")):
                    continue
                payload = z.read(name)
                if name == "xl/drawings/drawing1.xml":
                    root = parse(payload)
                    root.clear()
                    payload = xml(root)
                out.writestr(name, payload)
        file.name = "empty.xlsx"
        file.size = file.tell()
        inspect_files([file])
        data = merge([file], [(0, "TB", "Report")])[0]
        self.assertEqual(load_workbook(BytesIO(data)).active["A2"].value, 42)

    def test_bulk_upload_ui(self):
        from streamlit.testing.v1 import AppTest

        app = AppTest.from_file("../app.py", default_timeout=15).run()
        for color in ("red", "blue"):
            f = report(color)
            app.file_uploader[1].upload(f.name, f.getvalue())
        app.run()
        self.assertFalse(app.error)
        app.radio(key="merge_choice").set_value("Sheet pertama").run()
        app.button(key="merge_run").click().run()
        self.assertFalse(app.exception)
        self.assertFalse(app.error)
        data = app.session_state["merge_result"][1]
        book = load_workbook(BytesIO(data))
        self.assertEqual(book.sheetnames, ["red", "blue"])
        self.assertEqual([len(s._images) for s in book], [1, 1])
