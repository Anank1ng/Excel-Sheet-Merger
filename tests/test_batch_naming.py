from io import BytesIO
import unittest
from zipfile import ZipFile

from openpyxl import Workbook
from streamlit.testing.v1 import AppTest
from batch_naming import plan_names, sequence, natural_key


def book(i):
    buf = BytesIO()
    wb = Workbook()
    wb.active["A1"] = i
    wb.active["B1"] = "=A1*2"
    wb.save(buf)
    return buf.getvalue()


class NamingTests(unittest.TestCase):
    def test_free_number_fixed(self):
        names, issues, errors = plan_names(
            ["one.xlsm", "two.xlsx"],
            [{"x": "Jan", "base": "TB"}, {"final": "Override.xlsx"}],
            {"method": "Nama asli"},
            [
                dict(method="Auto Numbering", start=1, digits=2, side="Prefix"),
                dict(method="Free Text", id="x", side="Suffix"),
                dict(method="Fixed Text", text="Final", side="Suffix"),
            ],
            "-",
        )
        self.assertEqual(names, ["01-TB-Jan-Final.xlsm", "Override.xlsx"])
        self.assertFalse(errors or any(issues))

    def test_validation(self):
        for bad in ["Jan,,Mar", "Jan\n\nMar", "Jan,Feb", "Jan,Feb,Mar,Apr"]:
            with self.assertRaises(ValueError):
                sequence(bad, 3)
        self.assertEqual(sequence("01\r\n02\r\n03\r\n", 3), ["01", "02", "03"])
        names, issues, _ = plan_names(
            ["a.xlsx"] * 4,
            [{"final": val} for val in ["TB", "tb.xlsx", "../bad", "CON"]],
            {"method": "Nama asli"},
            [],
            "_",
        )
        self.assertTrue(all(issues))
        self.assertEqual(sorted(["10", "2", "1"], key=natural_key), ["1", "2", "10"])

    def test_app(self):
        app = AppTest.from_file("../app.py", default_timeout=20).run()
        files = [book(i) for i in range(13)]
        for i, data in enumerate(files):
            app.file_uploader(key="rename_files").upload(f"Report {i}.xlsx", data)
        app.run()
        self.assertFalse(app.exception)
        app.selectbox(key="rename_base").select("Fixed Text")
        app.selectbox(key="rename_part_0").select("Sequential List").run()
        self.assertTrue(app.button(key="rename_run").disabled)
        app.text_input(key="rename_fixed").set_value("TB")
        periods = "Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec Period13".split()
        app.text_area(key="rename_part_0_list").set_value(", ".join(periods)).run()
        app.button(key="rename_run").click().run()
        self.assertFalse(app.exception)
        with ZipFile(BytesIO(app.session_state["rename_result"][1])) as z:
            self.assertEqual(len(z.namelist()), 13)
            for p, data in zip(periods, files):
                self.assertEqual(z.read(f"TB-{p}.xlsx"), data)
        app.button(key="rename_add_Suffix").click().run()
        self.assertEqual(len(app.session_state["rename_Suffix"]), 6)
        app.button(key="rename_part_0↓").click().run()
        self.assertEqual(app.session_state["rename_Suffix"][1], "0")
        app.text_input(key="rename_fixed").set_value("New").run()
        self.assertNotIn("rename_result", app.session_state)
        app.file_uploader(key="rename_files").clear().run()
        self.assertNotIn("rename_edits", app.session_state)
        self.assertFalse(app.exception)

    def test_independent_reset(self):
        app = AppTest.from_file("../app.py", default_timeout=15).run()
        data = book(3)
        app.file_uploader(key="rename_files").upload("Same.xlsx", data).upload(
            "Same.xlsx", data
        ).run()
        self.assertTrue(app.button(key="rename_run").disabled)
        app.selectbox(key="rename_part_0").select("Auto Numbering").run()
        app.button(key="rename_run").click().run()
        app.file_uploader[0].upload("Report.xlsx", data).run()
        self.assertIn("rename_result", app.session_state)
        app.button(key="rename_reset").click().run()
        self.assertNotIn("rename_result", app.session_state)
        self.assertFalse(app.file_uploader(key="rename_files").value)
        self.assertTrue(app.file_uploader[0].value)
        self.assertFalse(app.exception)

    def test_process_twenty_files(self):
        app = AppTest.from_file("../app.py", default_timeout=20).run()
        app.button(key="rename_process").click().run()
        self.assertTrue(any("belum menerima" in item.value for item in app.warning))
        batch = [
            (f"Trial Balance ({i}).xlsx", book(i), "application/octet-stream")
            for i in range(20)
        ]
        app.file_uploader(key="rename_files").set_value(batch[5:] + batch[:5]).run()
        self.assertEqual([row["source"] for row in app.session_state["rename_seed"]], [f[0] for f in batch])
        self.assertTrue(any("20 file diterima" in item.value for item in app.success))
        app.selectbox(key="rename_part_0").select("Auto Numbering").run()
        app.selectbox(key="rename_base").select("Nama asli").run()
        rev = app.session_state["rename_rev"]
        app.button(key="rename_process").click().run()
        self.assertGreater(app.session_state["rename_rev"], rev)
        app.button(key="rename_run").click().run()
        self.assertFalse(app.exception)
        with ZipFile(BytesIO(app.session_state["rename_result"][1])) as z:
            self.assertEqual(len(z.namelist()), 20)
            for i, (_, data, _) in enumerate(batch):
                self.assertEqual(z.read(f"Trial Balance ({i})-{i+1:02}.xlsx"), data)

    def test_default_excludes_report_names(self):
        app = AppTest.from_file("../app.py", default_timeout=20).run()
        batch = [
            (f"TrialBalance_Trial Balance Report{suffix}.xlsx", book(i), "application/octet-stream")
            for i, suffix in enumerate([" (1)", ""])
        ]
        app.file_uploader(key="rename_files").set_value(batch).run()
        self.assertTrue(app.button(key="rename_run").disabled)
        app.selectbox(key="rename_sep").select("Spasi")
        app.selectbox(key="rename_part_0").select("Fixed Text")
        app.selectbox(key="rename_part_1").select("Sequential List").run()
        app.text_input(key="rename_part_0_text").set_value("110 JRBML TB As Of")
        app.text_area(key="rename_part_1_list").set_value("Dec 2023, Jan 2024").run()
        app.button(key="rename_run").click().run()
        with ZipFile(BytesIO(app.session_state["rename_result"][1])) as z:
            self.assertEqual(z.namelist(), [
                "110 JRBML TB As Of Dec 2023.xlsx",
                "110 JRBML TB As Of Jan 2024.xlsx",
            ])
            for name, source in zip(z.namelist(), reversed(batch)):
                self.assertEqual(z.read(name), source[1])

    def test_natural_and_upload_order(self):
        app = AppTest.from_file("../app.py", default_timeout=20).run()
        batch = [
            (f"Report{suffix}.xlsx", book(i), "application/octet-stream")
            for i, suffix in enumerate([" (10)", " (2)", "", " (1)"])
        ]
        app.file_uploader(key="rename_files").set_value(batch).run()
        rows = app.session_state["rename_seed"]
        self.assertEqual([row["position"] for row in rows], [1, 2, 3, 4])
        self.assertEqual([row["source"] for row in rows], [batch[i][0] for i in (2, 3, 1, 0)])
        app.radio(key="rename_order").set_value("Unggahan").run()
        self.assertEqual([row["source"] for row in app.session_state["rename_seed"]], [f[0] for f in batch])

    def test_rotated_trial_balance_upload_and_stale_state(self):
        app = AppTest.from_file("../app.py", default_timeout=20).run()
        originals = [
            (f"TrialBalance_Trial Balance Report{suffix}.xlsx", book(i), "application/octet-stream")
            for i, suffix in enumerate([""] + [f" ({n})" for n in range(1, 20)])
        ]
        rotated = originals[15:] + originals[:15]
        app.file_uploader(key="rename_files").set_value(rotated).run()
        app.radio(key="rename_order").set_value("Unggahan").run()
        self.assertEqual(app.session_state["rename_seed"][0]["source"], rotated[0][0])
        app.session_state["rename_sorted_batch"] = None
        app.run()
        expected = [row[0] for row in originals]
        self.assertEqual(list(app.dataframe[0].value["source"]), expected)
        app.radio(key="rename_order").set_value("Unggahan").run()
        app.button(key="rename_sort_now").click().run()
        self.assertEqual(list(app.dataframe[0].value["source"]), expected)
        self.assertEqual(list(app.dataframe[0].value["position"]), list(range(1, 21)))
        app.selectbox(key="rename_part_0").select("Sequential List").run()
        periods = [f"Period {i}" for i in range(1, 21)]
        app.text_area(key="rename_part_0_list").set_value(", ".join(periods)).run()
        self.assertEqual(list(app.dataframe[-1].value["File asli"]), expected)
        app.button(key="rename_run").click().run()
        with ZipFile(BytesIO(app.session_state["rename_result"][1])) as z:
            for period, source in zip(periods, originals):
                self.assertEqual(z.read(period + ".xlsx"), source[1])
