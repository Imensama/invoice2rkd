"""Desktop date and workbook regressions. Run with unittest discover."""
from decimal import Decimal
import contextlib
import io
import tempfile
import tkinter as tk
import unittest
from pathlib import Path
from unittest.mock import MagicMock, patch

import xlrd

from invoice2rkd import cli, excel_writer, gui, i18n
from invoice2rkd.core import Invoice, LineItem, ProcessResult
from invoice2rkd.excel_writer import verify_workbook, write_workbook


def invoice(count=2):
    inv = Invoice("", 1, invoice_number="TEST", seller="示例", sheet_name="测试",
                  arrival_date="2024.02.28", stock_date="2024.02.29", invoice_date="2024.03.01")
    inv.items = [LineItem(i + 1, name="样品", spec="合计", unit="件", qty=1, amount=10, tax=1.3)
                 for i in range(count)]
    inv.amount_total = 10 * count
    inv.tax_total = Decimal("1.30") * count
    inv.total = Decimal("11.30") * count
    return inv


class PhaseA(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.out = Path(temp.name) / "result.xls"

    def test_date_validation_before_any_write(self):
        good = invoice()
        self.out.write_bytes(b"previous")
        for field, value in [
            ("arrival_date", ""), ("stock_date", " "), ("invoice_date", ""),
            ("stock_date", "2023.02.29"), ("arrival_date", "2024-02/27"),
            ("arrival_date", "yesterday"), ("stock_date", good.arrival_date),
            ("stock_date", good.invoice_date), ("invoice_date", "2024.02.01"),
        ]:
            with self.subTest(field=field, value=value):
                bad = invoice()
                setattr(bad, field, value)
                with self.assertRaisesRegex(ValueError, "#2"):
                    write_workbook([good, bad], self.out)
                self.assertEqual(self.out.read_bytes(), b"previous")
                self.assertEqual(list(self.out.parent.iterdir()), [self.out])

    def test_cli_bad_dates_and_success(self):
        inv = invoice()
        inv.arrival_date = inv.stock_date = ""
        args = ["-i", "sample.pdf", "-o", str(self.out)]
        with patch.object(cli, "process_inputs", return_value=ProcessResult(invoices=[inv])), \
             contextlib.redirect_stdout(io.StringIO()), contextlib.redirect_stderr(io.StringIO()) as errors:
            self.assertEqual(cli.main(args), 1)
            self.assertIn("估算未确认", errors.getvalue())
            self.assertFalse(self.out.exists())
            self.assertEqual(cli.main(args + ["--arrival-date", "2023-12-31",
                                              "--stock-date", "2024/1/1"]), 0)
        self.assertEqual(inv.invoice_date, "2024.03.01")
        self.assertEqual(xlrd.open_workbook(next(self.out.parent.glob("*/r001/*.xls"))).sheet_by_index(0).row_values(4)[10:12],
                         ["2023-12-31", "2024/1/1"])

    def test_dynamic_total_and_all_detail_columns(self):
        for count in (1, 76, 77, 120):
            with self.subTest(count=count):
                self.out = self.out.with_name(f"rows-{count}.xls")
                inv = invoice(count)
                write_workbook([inv], self.out, backup=False)
                self.assertEqual(verify_workbook(self.out, [inv]), [])
        # Change only the expected model after writing. The workbook still has correct totals.
        inv.arrival_date = "2024.02.27"
        inv.stock_date = "2024.02.28"
        inv.items[-1].name = "其他"
        inv.items[-1].qty = 2
        inv.items[-1].amount = 11
        inv.items[-1].tax = 2
        issues = verify_workbook(self.out, [inv])
        for column in ("到货时间", "入库时间"):
            self.assertEqual(sum(column in s for s in issues), 120)
        for column in ("材料名称", "数量", "金额", "税金"):
            self.assertTrue(any(f"第123行{column}" in s for s in issues))

    def test_gui_edit_batch_apply_and_clear(self):
        # Exercise the real callbacks without a display or message loop.
        app = MagicMock()
        first, second = invoice(), invoice()
        first.arrival_date = ""
        app.invoices = [first, second]
        app.current_invoice.return_value = first
        gui.App.select_invoice(app, 0)
        app.inv_arrival_var.set.assert_called_with("")
        app.inv_stock_var.set.assert_called_with("2024.02.29")
        app.arrival_var.get.return_value = "2024.02.25"
        app.stock_var.get.return_value = ""
        gui.App.apply_dates_all(app)
        self.assertEqual([(i.arrival_date, i.stock_date) for i in app.invoices],
                         [("2024.02.25", "2024.02.29")] * 2)
        for field in ("seller", "number", "alias", "total", "amount", "tax", "inv_arrival"):
            getattr(app, field + "_var").get.return_value = ""
        app.date_var.get.return_value = "2024.03.01"
        app.inv_stock_var.get.return_value = "2024.02.28"
        gui.App.apply_invoice_edits(app)
        self.assertEqual((first.arrival_date, first.stock_date, first.invoice_date),
                         ("", "2024.02.28", "2024.03.01"))
        app.worker = None
        gui.App.clear_inputs(app)
        for name in ("arrival_var", "stock_var", "date_var", "inv_arrival_var",
                     "inv_stock_var", "output_path"):
            getattr(app, name).set.assert_called_with("")
        self.assertEqual(app.invoices, [])
        self.assertEqual(app.inputs, [])

    def test_next_manual_batch_starts_empty(self):
        app = MagicMock()
        interp = tk.Tcl()
        for field in ("arrival_var", "stock_var", "date_var", "inv_arrival_var",
                      "inv_stock_var", "output_path"):
            setattr(app, field, tk.StringVar(interp, value="previous"))
        app.worker = None
        gui.App.clear_inputs(app)
        gui.App.add_manual_invoice(app)
        new, = app.invoices
        self.assertEqual((new.arrival_date, new.stock_date, new.invoice_date), ("", "", ""))
        self.assertEqual(app.output_path.get(), "")

    def test_gui_failed_readback_stops_pdf_prompt(self):
        app = MagicMock()
        app.worker = None
        app.invoices = [invoice()]
        app.batch = gui.Batch.create()
        app.batch.result.invoices = app.invoices
        app.output_path.get.return_value = str(self.out.parent)
        app.want_pdf.get.return_value = False
        with patch.object(excel_writer, "verify_workbook", return_value=["K/L mismatch"]), \
             patch.object(gui.messagebox, "showerror") as error, \
             patch.object(gui.messagebox, "askyesno") as prompt:
            gui.App.generate_excel(app)
        error.assert_called_once()
        prompt.assert_not_called()
        app.update_banner.assert_not_called()
        self.assertFalse(self.out.exists())

    def test_gui_blocks_invalid_even_with_batch_defaults(self):
        app = MagicMock()
        inv = invoice()
        inv.arrival_date = ""
        app.invoices = [inv]
        app.worker = None
        app.arrival_var.get.return_value = "2024.02.01"
        with patch.object(gui.messagebox, "showerror") as error, \
             patch.object(gui.messagebox, "askyesno") as override, \
             patch.object(app.batch, "publish") as write:
            gui.App.generate_excel(app)
        error.assert_called_once()
        override.assert_not_called()
        write.assert_not_called()
        self.assertEqual(inv.arrival_date, "")

    def test_real_readback_failure_preserves_target(self):
        inv = invoice()
        original_write = excel_writer.xlwt.Worksheet.write

        def wrong_tax(sheet, row, col, value, style):
            if row == 3 and col == 8:
                value += 0.01
            return original_write(sheet, row, col, value, style)

        for existing in (False, True):
            with self.subTest(existing=existing):
                if existing:
                    self.out.write_bytes(b"previous XLS bytes")
                with patch.object(excel_writer.xlwt.Worksheet, "write", wrong_tax), \
                     self.assertRaisesRegex(ValueError, "Excel 自检失败"):
                    write_workbook([inv], self.out)
                expected = [self.out] if existing else []
                self.assertEqual(list(self.out.parent.iterdir()), expected)
                if existing:
                    self.assertEqual(self.out.read_bytes(), b"previous XLS bytes")

    def test_successful_replace_backs_up_only_after_readback(self):
        old = b"previous XLS bytes"
        self.out.write_bytes(old)
        inv = invoice()

        def check_temp(path, invoices):
            tmp = Path(path)
            self.assertEqual(tmp.parent, self.out.parent)
            self.assertNotEqual(tmp, self.out)
            self.assertEqual(self.out.read_bytes(), old)
            self.assertEqual(set(self.out.parent.iterdir()), {tmp, self.out})
            return verify_workbook(path, invoices)

        with patch.object(excel_writer, "verify_workbook", side_effect=check_temp) as check:
            with self.assertRaises(FileExistsError):
                write_workbook([inv], self.out, backup=True)
        check.assert_called_once()
        self.assertEqual(self.out.read_bytes(), old)
        self.assertEqual(set(self.out.parent.iterdir()), {self.out})

    def test_publish_failure_cleans_temp(self):
        for existing in (False, True):
            with self.subTest(existing=existing):
                if existing:
                    self.out.write_bytes(b"old")
                with patch.object(excel_writer.os, "rename" if excel_writer.os.name == "nt" else "link", side_effect=PermissionError("locked")), \
                     self.assertRaisesRegex(PermissionError, "locked"):
                    write_workbook([invoice()], self.out, backup=False)
                self.assertEqual(list(self.out.parent.iterdir()), [self.out] if existing else [])
                if existing:
                    self.assertEqual(self.out.read_bytes(), b"old")

    def test_partial_temp_write_is_cleaned(self):
        def fail_save(workbook, stream):
            stream.write(b"incomplete")
            raise OSError("write failed")

        with patch.object(excel_writer.xlwt.Workbook, "save", fail_save), \
             self.assertRaisesRegex(OSError, "write failed"):
            write_workbook([invoice()], self.out)
        self.assertEqual(list(self.out.parent.iterdir()), [])

    def test_cli_readback_failure_stops_delivery(self):
        inv = invoice()
        self.out.write_bytes(b"old")
        with patch.object(cli, "process_inputs", return_value=ProcessResult(invoices=[inv])), \
             patch.object(excel_writer, "verify_workbook", return_value=["损坏"]), \
             contextlib.redirect_stderr(io.StringIO()) as errors:
            rc = cli.main(["-i", "sample.pdf", "-o", str(self.out),
                           "--json", str(self.out.with_suffix(".json"))])
        self.assertEqual(rc, 1)
        self.assertIn("Excel 自检失败", errors.getvalue())
        self.assertEqual(self.out.read_bytes(), b"old")
        self.assertEqual([p for p in self.out.parent.rglob("*") if p.is_file() and p.name != "job.id"], [self.out])

    def test_english_date_feedback(self):
        with patch.object(i18n, "get_language", return_value="en"):
            self.assertEqual(i18n.tr("批量留空保留原值"), "Blank keeps existing dates")
            self.assertEqual(i18n.tr_runtime("#2 TEST: 入库日期无效"), "#2 TEST: Invalid stock date")


if __name__ == "__main__":
    unittest.main()
