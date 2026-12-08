import contextlib
import io
import tempfile
import unittest
from decimal import Decimal
from pathlib import Path
from unittest.mock import MagicMock, patch

import xlrd
import numpy as np

from invoice2rkd import cli, excel_writer, gui, i18n
from invoice2rkd.core import Invoice, LineItem, ProcessResult, cross_validate_invoices, merge_discount_lines, parse_invoice
from invoice2rkd.excel_writer import write_workbook
from invoice2rkd.money import calculated_tax
from test_basic import _box


def invoice():
    return Invoice("", 1, invoice_number="INV", invoice_date="2024.03.03",
                   arrival_date="2024.03.01", stock_date="2024.03.02",
                   amount_total=100, tax_total=13, total=113,
                   items=[LineItem(1, name="材料", unit="件", qty=1, amount=100, tax=13, rate=.13)])


def page(line_tax="13.00", invoice_tax="13.00", gross="113.00", extra_boxes=(), qr_payloads=(),
         invoice_amount="￥100.00", summary_label="合计", text_layer=False,
         item_name="材料", item_spec="A1", item_unit="件", image=None):
    boxes = []
    def cell(col, y, value):
        if value is not None:
            boxes.append(_box(value, col * 100, col * 100 + 40, y, y + 8))

    for col, title in enumerate(("项目名称", "规格型号", "单位", "数量", "单价", "金额", "税率", "税额")):
        cell(col, 10, title)
    for col, value in enumerate((item_name, item_spec, item_unit, "1", "100", "100.00", "13%", line_tax)):
        cell(col, 55, value)
    cell(0, 85, summary_label)
    cell(5, 85, invoice_amount)
    cell(7, 85, invoice_tax)
    cell(0, 125, "价税合计（小写）")
    cell(7, 125, gross)
    return parse_invoice([*boxes, *extra_boxes], list(qr_payloads), 850, 160,
                         text_layer=text_layer, image=image)


class StrictMoney(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.out = Path(temp.name, "正式.xls")

    def test_capacity_and_model_move_from_wrapped_description_to_empty_spec(self):
        parts = [_box("测试气体9", 0, 110, 55, 63), _box("7.12%55升", 5, 65, 64, 72)]
        inv = page(item_name=None, item_spec=None, item_unit="瓶", extra_boxes=parts)
        self.assertEqual((inv.items[0].name, inv.items[0].spec), ("测试气体", "97.12%55升"))
        for name, expected in (("包装测试气体TESTX24升", ("包装测试气体", "TESTX24升")),
                               ("测试液体180升", ("测试液体", "180升"))):
            inv = page(item_name=name, item_spec=None)
            self.assertEqual((inv.items[0].name, inv.items[0].spec), expected)
        inv = page(item_name="测试桶25升", item_spec="B2")
        self.assertEqual((inv.items[0].name, inv.items[0].spec), ("测试桶25升", "B2"))
        self.assertEqual(page(item_name="测试管60L", item_spec=None, item_unit="根").items[0].spec, "")

    def test_unit_retry_reads_its_own_cell_and_preserves_empty_cells(self):
        image = np.full((160, 850, 3), 255, dtype=np.uint8)
        with patch("invoice2rkd.core.ocr_image") as ocr:
            self.assertEqual(page(item_unit=None, image=image).items[0].unit, "")
        ocr.assert_not_called()
        image[55:63, 213:227] = 0
        for confidence, expected in ((0.98, "张"), (0.7, "")):
            with patch("invoice2rkd.core.ocr_image", return_value=[{"t": "张", "s": confidence}]) as ocr:
                self.assertEqual(page(item_unit=None, image=image).items[0].unit, expected)
            self.assertGreater(np.count_nonzero(ocr.call_args.args[0] < 110), 50)

    def test_one_and_two_cents_each_equation(self):
        for delta in (Decimal("0.01"), Decimal("-0.01"), Decimal("0.02"), Decimal("-0.02")):
            for field, label in (("amount", "明细金额之和"), ("tax", "明细税额之和"), ("total", "发票金额加税额")):
                with self.subTest(delta=delta, field=field):
                    inv = invoice()
                    obj = inv if field == "total" else inv.items[0]
                    original = getattr(obj, field) + delta
                    setattr(obj, field, original)
                    self.out.write_bytes(b"old")
                    with self.assertRaisesRegex(ValueError, f"#2 INV: {label}"):
                        write_workbook([invoice(), inv], self.out)
                    self.assertEqual(getattr(obj, field), original)
                    self.assertEqual(self.out.read_bytes(), b"old")
                    self.assertEqual(list(self.out.parent.iterdir()), [self.out])

    def test_compensating_amount_and_tax_errors(self):
        inv = invoice()
        inv.items[0].amount, inv.items[0].tax = 99, 14
        self.assertEqual(len(inv.money_errors()), 2)
        with self.assertRaises(ValueError):
            write_workbook([inv], self.out)
        self.assertFalse(self.out.exists())

    def test_required_values_and_optional_nonfinite(self):
        for field in ("amount_total", "tax_total", "total", "amount", "tax", "unit_price", "rate", "qty"):
            for value in (None, float("nan"), Decimal("Infinity"), float("-inf")):
                if value is None and field in ("unit_price", "rate", "qty"):
                    continue
                with self.subTest(field=field, value=value):
                    inv = invoice()
                    obj = inv if field in ("amount_total", "tax_total", "total") else inv.items[0]
                    setattr(obj, field, value)
                    merge_discount_lines(inv)
                    self.assertTrue(inv.validate())
                    with self.assertRaisesRegex(ValueError, "无效"):
                        write_workbook([inv], self.out)
                    self.assertFalse(self.out.exists())
        inv = invoice()
        inv.items = []
        inv.amount_total = inv.tax_total = inv.total = 0
        with self.assertRaisesRegex(ValueError, "缺少发票明细"):
            write_workbook([inv], self.out)

    def test_half_up_round_each_cell_before_summing(self):
        inv = invoice()
        inv.items = [LineItem(i, qty=1, amount=a, tax=t) for i, (a, t) in enumerate([
            (2.675, .005), (Decimal("0.00499999999999999999"), .005), (-1.005, -.005)
        ], 1)]
        inv.amount_total, inv.tax_total, inv.total = 1.67, .01, 1.68
        write_workbook([inv], self.out)
        sheet = xlrd.open_workbook(self.out).sheet_by_index(0)
        self.assertEqual([sheet.row_values(i, 7, 10) for i in range(3, 7)],
                         [[2.68, .01, 2.69], [0, .01, .01], [-1.01, -.01, -1.02], [1.67, .01, 1.68]])

    def test_tax_rate_rounding_and_reported_tax(self):
        for amount, rate, expected in [(0.5, .13, "0.07"), (-.5, .13, "-0.07"), (100, 0, "0.00")]:
            self.assertEqual(calculated_tax(amount, rate), Decimal(expected))
        # The reported tax remains authoritative, including invoice rounding differences.
        inv = invoice()
        inv.items[0].tax = inv.tax_total = Decimal("12.99")
        inv.total = Decimal("112.99")
        write_workbook([inv], self.out)
        self.assertEqual(inv.items[0].tax, Decimal("12.99"))

    def test_discount_and_standalone_negative(self):
        for discount in (-10, -100, -101):
            with self.subTest(discount=discount):
                inv = invoice()
                inv.items.append(LineItem(2, name="材料", amount=discount, tax=-1))
                inv.amount_total, inv.tax_total, inv.total = 100 + discount, 12, 112 + discount
                merge_discount_lines(inv)
                self.assertEqual(len(inv.items), 2 if discount == -101 else 1)
                write_workbook([inv], self.out.with_name(f"{discount}.xls"), backup=False)
        inv = invoice()
        inv.items[0].amount = inv.amount_total = -100
        inv.items[0].tax = inv.tax_total = -13
        inv.total = -113
        merge_discount_lines(inv)
        write_workbook([inv], self.out, backup=False)
        self.assertEqual(inv.items[0].amount, -100)

    def test_parser_keeps_independent_header_and_tax(self):
        self.assertEqual(page().money_errors(), [])
        for args, field in (({"invoice_tax": None, "text_layer": True}, "发票税额"), ({"gross": None}, "价税合计"),
                            ({"line_tax": None}, "第1行税额"), ({"invoice_tax": "13.01"}, "明细税额之和")):
            with self.subTest(args=args):
                inv = page(**args)
                self.assertIn(field, "\n".join(inv.money_errors()))
                if args == {"line_tax": None}:
                    self.assertTrue(any("13.00" in w for w in inv.validate()))
        text = page(invoice_tax="13.02", gross=None)
        cross_validate_invoices(text, page())
        self.assertEqual(text.tax_total, Decimal("13.02"))
        self.assertTrue(text.money_errors())

    def test_scan_fills_only_missing_subtotals_using_printed_gross(self):
        for invoice_amount, invoice_tax, label, fields in (
            (None, None, None, ["amount_total", "tax_total"]),
            (None, None, "合计", ["amount_total", "tax_total"]),
            (None, "13.00", "合计", ["amount_total"]),
            ("100.00", None, "合计", ["tax_total"]),
        ):
            with self.subTest(amount=invoice_amount, tax=invoice_tax, label=label):
                inv = page(invoice_amount=invoice_amount, invoice_tax=invoice_tax, summary_label=label)
                self.assertEqual(inv.totals_from_lines, fields)
                self.assertEqual((inv.amount_total, inv.tax_total), (Decimal("100.00"), Decimal("13.00")))
                self.assertEqual(inv.money_errors(), [])
                self.assertTrue(any("由明细补齐" in warning for warning in inv.validate()))
                inv.items[0].amount -= Decimal("0.01")
                inv.items[0].tax += Decimal("0.01")
                self.assertFalse(inv.fill_missing_subtotals())
                self.assertEqual(len(inv.money_errors()), 2)

    def test_scan_does_not_fill_without_independent_agreement(self):
        cases = (
            {"gross": "113.01", "invoice_tax": None},
            {"gross": None, "invoice_tax": None,
             "qr_payloads": ["01,31,,12345678901234567890,113.00,20240320"]},
            {"line_tax": None, "invoice_tax": None},
            {"invoice_tax": "13.01"},
            {"invoice_tax": "13.00", "extra_boxes": [_box("13.01", 755, 799, 85, 93)]},
        )
        for args in cases:
            with self.subTest(args=args):
                inv = page(invoice_amount=None, **args)
                self.assertIsNone(inv.amount_total)
                self.assertEqual(inv.totals_from_lines, [])
                self.assertTrue(inv.money_errors())

    def test_printed_summary_amount_can_be_left_of_the_detail_amount_column(self):
        for amount in ("100.00", "100.01"):
            with self.subTest(amount=amount):
                shifted = _box("￥" + amount, 400, 440, 85, 93)
                inv = page(invoice_amount=None, extra_boxes=[shifted])
                self.assertEqual(inv.amount_total, Decimal(amount))
                self.assertEqual(inv.tax_total, Decimal("13.00"))
                self.assertEqual(inv.totals_from_lines, [])
                self.assertEqual(bool(inv.money_errors()), amount != "100.00")

    def test_separated_subtotal_label_and_ocr_currency_are_not_a_detail_row(self):
        parts = [_box("合", 25, 37, 85, 93), _box("计", 145, 157, 86, 94)]
        for amount in ("Y100.00", "Y100.01"):
            with self.subTest(amount=amount):
                inv = page(summary_label=None, invoice_amount=amount, invoice_tax="Y13.00", extra_boxes=parts)
                self.assertEqual(len(inv.items), 1)
                self.assertEqual(inv.amount_total, Decimal(amount[1:]))
                self.assertEqual(inv.tax_total, Decimal("13.00"))
                self.assertEqual(inv.totals_from_lines, [])
                self.assertEqual(bool(inv.money_errors()), amount != "Y100.00")

    def test_auto_mode_checks_retained_lines_before_using_ocr_derived_totals(self):
        ocr = page(invoice_amount=None, invoice_tax=None)
        text = page(invoice_amount=None, invoice_tax=None, line_tax="13.01", text_layer=True)
        cross_validate_invoices(text, ocr)
        self.assertTrue(text.money_errors())
        self.assertEqual(text.totals_from_lines, [])
        text.items[0].amount = Decimal("99.99")
        cross_validate_invoices(text, ocr)
        self.assertTrue(text.money_errors())
        self.assertEqual(text.totals_from_lines, [])
        text = page(invoice_amount=None, invoice_tax=None, text_layer=True)
        cross_validate_invoices(text, ocr)
        self.assertEqual(text.money_errors(), [])
        self.assertEqual(text.totals_from_lines, ["amount_total", "tax_total"])

    def test_gui_and_cli_block_mixed_batch(self):
        bad = invoice()
        bad.tax_total = None
        batch = [invoice(), bad]
        app = MagicMock(invoices=batch, worker=None)
        with patch.object(gui.messagebox, "showerror") as error, patch.object(gui.messagebox, "askyesno") as override, \
             patch.object(app.batch, "publish") as writer:
            gui.App.generate_excel(app)
        self.assertIn("#2 INV", error.call_args.args[1])
        override.assert_not_called()
        writer.assert_not_called()
        with patch.object(cli, "process_inputs", return_value=ProcessResult(invoices=batch)), \
             contextlib.redirect_stderr(io.StringIO()) as error:
            self.assertEqual(cli.main(["-i", "a.pdf", "-o", str(self.out), "--json", str(self.out.with_suffix(".json"))]), 1)
        self.assertIn("#2 INV", error.getvalue())
        self.assertEqual(list(self.out.parent.iterdir()), [])

    def test_gui_detail_totals_are_read_only(self):
        inv = invoice()
        inv.tax_total = None
        app = MagicMock()
        app.current_invoice.return_value = inv
        with patch.object(gui.messagebox, "showinfo") as preview:
            gui.App.recalc_invoice(app)
        self.assertIn("113.00", preview.call_args.args[1])
        self.assertIsNone(inv.tax_total)
        self.assertEqual(gui._money_or_none("2.674999999999999999"), Decimal("2.674999999999999999"))

    def test_gui_edit_preserves_missing_tax_and_printed_totals(self):
        app = MagicMock()
        inv = invoice()
        app.current_invoice.return_value = inv
        app.item_tree.selection.return_value = ["0"]
        for name, value in (("name", "材料"), ("spec", ""), ("unit", "件"), ("qty", "1"),
                            ("amount", "0.50"), ("rate", "13"), ("tax", ""), ("remark", "")):
            getattr(app, f"item_{name}_var").get.return_value = value
        gui.App.apply_item_edits(app)
        self.assertIsNone(inv.items[0].tax)
        self.assertEqual((inv.amount_total, inv.tax_total, inv.total), (100, 13, 113))
        self.assertTrue(any("0.07" in w for w in inv.validate()))
        self.assertIn("第1行税额缺失或无效", inv.money_errors())

    def test_readback_rejects_text_even_if_numerically_equal(self):
        original = excel_writer.xlwt.Worksheet.write
        def write_text(sheet, row, col, value, style):
            if row in (3, 4) and col == 7:
                value = str(value)
            return original(sheet, row, col, value, style)
        with patch.object(excel_writer.xlwt.Worksheet, "write", write_text), \
             self.assertRaisesRegex(ValueError, "Excel 自检失败"):
            write_workbook([invoice()], self.out)
        self.assertEqual(list(self.out.parent.iterdir()), [])

    def test_model_finalization_rejects_without_adjustment(self):
        inv = invoice()
        inv.finalize_totals()
        inv.items[0].amount = Decimal("99.99")
        with self.assertRaisesRegex(ValueError, "明细金额之和"):
            inv.finalize_totals()
        self.assertEqual(inv.items[0].amount, Decimal("99.99"))
        inv.items[0].amount = 100
        inv.total = None
        with self.assertRaisesRegex(ValueError, "价税合计缺失"):
            inv.finalize_totals()
        self.assertIsNone(inv.total)

    def test_english_error_identifies_invoice_and_line(self):
        with patch.object(i18n, "get_language", return_value="en"):
            self.assertEqual(i18n.tr_runtime("#2 INV: 第3行税额缺失或无效"),
                             "#2 INV: Line 3: missing or invalid tax")

    def test_low_confidence_warning_is_advisory(self):
        inv = invoice()
        inv.warnings.append("OCR 置信度低")
        inv.status = "warning"
        self.assertFalse(inv.money_errors())
        write_workbook([inv], self.out)
        self.assertTrue(self.out.is_file())
