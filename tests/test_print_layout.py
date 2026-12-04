import struct
import tempfile
import unittest
from pathlib import Path

import xlrd

from invoice2rkd import excel_writer as writer
from invoice2rkd.core import LineItem
from test_money import invoice


def make_invoice(count, *, long_text=False):
    inv = invoice()
    inv.items = [LineItem(i + 1, name="合成长名称测试材料" * 5 if long_text else "材料",
                          spec="SYNTHETIC-LONG-SPEC-" * 4 if long_text else "A1",
                          unit="件", qty=1, amount=100, tax=13)
                 for i in range(count)]
    inv.amount_total, inv.tax_total, inv.total = 100 * count, 13 * count, 113 * count
    return inv


def print_records(book, sheet_index):
    offset = book._sh_abs_posn[sheet_index]
    records = {}
    while True:
        code, length = struct.unpack_from("<HH", book.mem, offset)
        if code == 0x000A:
            return records
        records[code] = book.mem[offset + 4:offset + 4 + length]
        offset += 4 + length


class ContinuousPaperLayout(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.out = Path(folder.name) / "打印版式.xls"

    def test_saved_layout_keeps_fixed_width_and_scaling_all_the_way_to_capacity(self):
        counts = (1, 13, writer.MAX_DETAIL_ROWS)
        invoices = [make_invoice(count, long_text=count == writer.MAX_DETAIL_ROWS) for count in counts]
        writer.write_workbook(invoices, self.out)
        book = xlrd.open_workbook(self.out, formatting_info=True, on_demand=True)
        self.addCleanup(book.release_resources)

        layout_widths = []
        layout_heights = []
        for idx, (count, inv) in enumerate(zip(counts, invoices)):
            sheet = book.sheet_by_index(idx)
            layout_widths.append(tuple((sheet.colinfo_map[col].width, sheet.colinfo_map[col].hidden)
                                       for col in range(len(writer.HEADERS))))
            layout_heights.append(sum(sheet.rowinfo_map[row].height for row in range(sheet.nrows)))
            records = print_records(book, idx)
            paper, scale = struct.unpack_from("<HH", records[0x00A1])
            self.assertEqual(paper, 286)
            self.assertEqual(scale, 58)
            self.assertFalse(struct.unpack_from("<H", records[0x0081])[0] & 0x100)
            for code, expected in ((0x0026, .2), (0x0027, .2), (0x0028, .4), (0x0029, .4)):
                self.assertAlmostEqual(struct.unpack("<d", records[code])[0], expected)
            self.assertLessEqual(layout_heights[-1] * scale / 2000, (5.5 - .8) * 72)

            for col, value in ((1, inv.items[0].name), (2, inv.items[0].spec), (7, 100.0)):
                if col in writer.PRINT_TEXT_FIELDS and count == writer.MAX_DETAIL_ROWS:
                    original_col, _ = writer.PRINT_TEXT_FIELDS[col]
                    self.assertIn("…", sheet.cell_value(3, col))
                    self.assertTrue(sheet.colinfo_map[original_col].hidden)
                    self.assertEqual(sheet.cell_value(3, original_col), value)
                else:
                    self.assertEqual(sheet.cell_value(3, col), value)
                style = book.xf_list[sheet.cell_xf_index(3, col)]
                wrapped = "\n" in str(sheet.cell_value(3, col))
                self.assertEqual(bool(style.alignment.shrink_to_fit), col == 7)
                self.assertEqual(bool(style.alignment.text_wrapped), wrapped)
                for row in (2, 3, count + 3):
                    font = book.font_list[book.xf_list[sheet.cell_xf_index(row, col)].font_index]
                    self.assertEqual((font.name, font.height), ("宋体", 220))
            self.assertEqual(sheet.row_values(count + 3, 7, 10), [inv.amount_total, inv.tax_total, inv.total])
            self.assertEqual(sheet.cell_value(count + 5, 0), "检验人：")
        self.assertEqual(layout_widths[0], layout_widths[1])
        self.assertEqual(layout_widths[0], layout_widths[2])
        # Model a conservative eight-pixel digit width at 96 DPI for the
        # default workbook font, counting only visible columns.
        width_px = sum((width + 16) * 8 // 256 for width, hidden in layout_widths[0] if not hidden)
        self.assertLess(width_px * 72 / 96 * .58, (9.5 - .4) * 72)
        self.assertLess(layout_heights[0], layout_heights[1])
        self.assertLess(layout_heights[1], layout_heights[2])
        self.assertEqual(book.sheet_by_index(2).rowinfo_map[24].height, writer.COMPACT_DETAIL_HEIGHT)

    def test_roomy_page_wraps_long_text_without_omitting_letters_or_model_digits(self):
        inv = make_invoice(3)
        inv.items[1].name = "材料测试超长名称带货号识别完整文字检查"
        inv.items[1].spec = "MODEL-AB-234521-M12×100-TAIL99"
        inv.items[1].remark = "备注检查文字是否全部保留"
        writer.write_workbook([inv], self.out)
        sheet = xlrd.open_workbook(self.out, formatting_info=True).sheet_by_index(0)
        for col, expected in ((1, inv.items[1].name), (2, inv.items[1].spec), (12, inv.items[1].remark)):
            value = sheet.cell_value(4, col)
            self.assertIn("\n", value)
            self.assertEqual(value.replace("\n", ""), expected)
            original_col, _ = writer.PRINT_TEXT_FIELDS[col]
            self.assertEqual(sheet.cell_value(4, original_col), expected)
        self.assertIn("M12×100", sheet.cell_value(4, 2))
        self.assertGreater(sheet.rowinfo_map[4].height, sheet.rowinfo_map[3].height)
        self.assertEqual(sheet.rowinfo_map[3].height, sheet.rowinfo_map[5].height)

    def test_very_long_text_uses_at_most_two_lines_at_fixed_font_size(self):
        inv = make_invoice(1, long_text=True)
        writer.write_workbook([inv], self.out)
        book = xlrd.open_workbook(self.out, formatting_info=True)
        sheet = book.sheet_by_index(0)
        for col, original in ((1, inv.items[0].name), (2, inv.items[0].spec)):
            shown = sheet.cell_value(3, col)
            self.assertEqual(len(shown.splitlines()), 2)
            self.assertIn("…", shown.splitlines()[1])
            self.assertEqual(sheet.cell_value(3, writer.PRINT_TEXT_FIELDS[col][0]), original)
            style = book.xf_list[sheet.cell_xf_index(3, col)]
            self.assertFalse(style.alignment.shrink_to_fit)
            self.assertEqual(book.font_list[style.font_index].height, 220)

    def test_larger_workbook_can_continue_on_the_next_page_at_the_same_scale(self):
        count = 2 * writer.MAX_DETAIL_ROWS + 1
        inv = make_invoice(count)
        writer.write_workbook([inv], self.out)
        book = xlrd.open_workbook(self.out, formatting_info=True, on_demand=True)
        self.addCleanup(book.release_resources)
        records = print_records(book, 0)
        breaks = records[0x001B]
        self.assertEqual(struct.unpack_from("<H", breaks)[0], 2)
        self.assertEqual(list(struct.iter_unpack("<HHH", breaks[2:])),
                         [(3 + writer.MAX_DETAIL_ROWS, 0, 255),
                          (3 + 2 * writer.MAX_DETAIL_ROWS, 0, 255)])
        self.assertEqual(struct.unpack_from("<HH", records[0x00A1]), (286, 58))
        self.assertEqual(book.sheet_by_index(0).row_values(count + 3, 7, 10),
                         [inv.amount_total, inv.tax_total, inv.total])
