"""Delivery path, backup recovery and issue-date regressions."""
import contextlib
import io
import os
import tempfile
import threading
import unittest
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
from unittest.mock import MagicMock, patch

from invoice2rkd import cli, excel_writer, gui
from invoice2rkd.core import ProcessResult, cross_validate_invoices, ocr_invoice_date
from invoice2rkd.excel_writer import export_pdf_and_check, verify_workbook, write_workbook
from invoice2rkd.output_paths import layout_pdf_path, validate_output_paths
from test_basic import _box
from test_money import invoice, page


class DeliveryPaths(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)
        self.xls = self.root / "收货.xls"

    def test_cli_output_collisions_before_recognition(self):
        self.xls.write_bytes(b"existing workbook")
        pdf = Path(layout_pdf_path(self.xls))
        for other in (self.xls, self.root / "收货.XLS", self.root / "sub" / ".." / self.xls.name,
                      self.xls / "data.json", self.root / ".收货.xls.publish.lock", pdf):
            with self.subTest(other=other), patch.object(cli, "process_inputs") as parse, \
                 contextlib.redirect_stderr(io.StringIO()) as errors:
                rc = cli.main(["-i", "source.pdf", "-o", str(self.xls), "--json", str(other), "--verify-pdf"])
                self.assertEqual(rc, 1)
                parse.assert_not_called()
                self.assertTrue(errors.getvalue())
                self.assertEqual(self.xls.read_bytes(), b"existing workbook")
                self.assertEqual(list(self.root.iterdir()), [self.xls])

    def test_aliases_and_direct_writer_protect_source_bytes(self):
        source = self.root / "input.pdf"
        source.write_bytes(b"original")
        inv = invoice()
        inv.source_file = str(source)
        hard = self.root / "alias.xls"
        os.link(source, hard)
        for output in (hard, source):
            with self.subTest(output=output), self.assertRaisesRegex(ValueError, "输入冲突"):
                write_workbook([inv], output)
        with self.assertRaisesRegex(ValueError, "路径冲突"):
            validate_output_paths({"XLS": source, "JSON": hard})
        self.assertEqual(source.read_bytes(), b"original")
        self.assertEqual(hard.read_bytes(), b"original")
        self.assertEqual(set(self.root.iterdir()), {source, hard})

    def test_symlinked_parent_nonexistent_outputs(self):
        directory = self.root / "real"
        directory.mkdir()
        link = self.root / "alias"
        try:
            link.symlink_to(directory, target_is_directory=True)
        except OSError as exc:
            self.skipTest(f"Directory symlink unavailable: {exc}")
        with self.assertRaisesRegex(ValueError, "路径冲突"):
            validate_output_paths({"XLS": directory / "result.xls", "JSON": link / "result.xls"})
        self.assertEqual(list(directory.iterdir()), [])

    def test_cli_recursive_folder_input_as_json_or_optional_pdf(self):
        folder = self.root / "in" / "nested"
        folder.mkdir(parents=True)
        source = folder / "票-打印.pdf"
        source.write_bytes(b"unchanged")
        out = folder / "票.xls"
        for extra in (["--json", str(source)], ["--verify-pdf"]):
            with self.subTest(extra=extra), patch.object(cli, "process_inputs") as parse, \
                 contextlib.redirect_stderr(io.StringIO()) as errors:
                rc = cli.main(["-i", str(folder.parent), "-r", "-o", str(out), *extra])
                self.assertEqual(rc, 1)
                parse.assert_not_called()
                self.assertIn(str(source), errors.getvalue())
                self.assertEqual(list(folder.iterdir()), [source])
                self.assertEqual(source.read_bytes(), b"unchanged")

    def test_cli_protects_recognized_model_source_from_json(self):
        source = self.root / "model.pdf"
        source.write_bytes(b"unchanged")
        inv = invoice()
        inv.source_file = str(source)
        with patch.object(cli, "process_inputs", return_value=ProcessResult(invoices=[inv])), \
             contextlib.redirect_stderr(io.StringIO()):
            self.assertEqual(cli.main(["-i", "in.pdf", "-o", str(self.xls), "--json", str(source)]), 1)
        self.assertFalse(self.xls.exists())
        self.assertEqual(source.read_bytes(), b"unchanged")

    def test_gui_pdf_paths_are_isolated_from_old_monthly_path(self):
        source = Path(layout_pdf_path(self.xls))
        source.write_bytes(b"previously skipped PDF")
        for want_pdf in (False, True):
            with self.subTest(want_pdf=want_pdf):
                inv = invoice()
                inv.seller = "示例公司"
                app = MagicMock(worker=None, inputs=[], invoices=[inv])
                app.batch = gui.Batch.create()
                app.batch.result = ProcessResult(input_files=[source], invoices=[inv])
                app.want_pdf.get.return_value = want_pdf
                app.output_path.get.return_value = str(self.root)
                def export(book, pdf, **kwargs):
                    self.assertNotEqual(Path(pdf), source)
                    Path(pdf).write_bytes(b"layout")
                    return True, "ok"
                with patch.object(gui.messagebox, "askyesno", return_value=False), \
                     patch("invoice2rkd.batch.export_pdf_and_check", side_effect=export) as check:
                    gui.App.generate_excel(app)
                self.assertEqual(check.called, want_pdf)
                self.assertTrue(Path(app.last_output).exists())
                self.assertEqual(source.read_bytes(), b"previously skipped PDF")

    def test_direct_layout_check_protects_workbook(self):
        self.xls.write_bytes(b"original")
        ok, msg = export_pdf_and_check(self.xls, self.xls)
        self.assertFalse(ok)
        self.assertIn("冲突", msg)
        self.assertEqual(self.xls.read_bytes(), b"original")


class RecoverableBackup(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)
        self.out = self.root / "财务.xls"
        self.out.write_bytes(b"previous workbook")

    def backups(self):
        return list(self.root.glob("财务.bak-*.xls"))

    def test_same_second_retains_each_exact_revision(self):
        from invoice2rkd.batch import Batch
        batch = Batch.create(self.root / "drafts")
        batch.result.invoices = [invoice()]
        revisions = []
        for revision in ("A", "B", "C"):
            batch.result.invoices[0].items[0].remark = revision
            path = batch.publish(self.root)
            revisions.append((path, path.read_bytes()))
        self.assertEqual(len({data for _, data in revisions}), 3)
        for path, data in revisions:
            self.assertEqual(path.read_bytes(), data)

    def test_backup_flag_cannot_overwrite_then_retry_new_target(self):
        for flag in (True, False):
            with self.assertRaises(FileExistsError):
                write_workbook([invoice()], self.out, backup=flag)
        self.assertEqual(self.out.read_bytes(), b"previous workbook")
        self.assertEqual(list(self.root.iterdir()), [self.out])
        write_workbook([invoice()], self.root / "new.xls")

    def test_publish_failure_preserves_old_file_and_unlocks(self):
        method = "rename" if os.name == "nt" else "link"
        with patch.object(excel_writer.os, method, side_effect=PermissionError("busy")), self.assertRaises(PermissionError):
            write_workbook([invoice()], self.out)
        self.assertEqual(list(self.root.iterdir()), [self.out])
        self.assertEqual(self.out.read_bytes(), b"previous workbook")
        write_workbook([invoice()], self.root / "retry.xls")

    def test_concurrent_publish_has_one_owner_and_can_retry(self):
        out = self.root / "new.xls"
        with ThreadPoolExecutor(max_workers=2) as pool:
            attempts = [pool.submit(write_workbook, [invoice()], out) for _ in range(2)]
        self.assertEqual(sum(f.exception() is None for f in attempts), 1)
        self.assertEqual(verify_workbook(out, [invoice()]), [])
        self.assertEqual(set(self.root.iterdir()), {out, self.out})


class IssueDateSource(unittest.TestCase):
    def test_explicit_label_and_no_unlabelled_fallback(self):
        delivery = {"t": "交货日期：2024.03.15"}
        issued = {"t": "开票日期：2024年3月20日"}
        for order in ([delivery, issued], [issued, delivery]):
            self.assertEqual(ocr_invoice_date(order), "2024.03.20")
        both = {"t": "交货日期：2024年3月15日 开票日期：2024年3月20日"}
        self.assertEqual(ocr_invoice_date([both]), "2024.03.20")
        for text in (delivery["t"], "到货日期：2024.03.15", "2024.03.20", "原发票开票日期：2024.03.20",
                     "开票日期：2023年2月29日", "开票日期：2024.03.15 或 2024.03.20"):
            self.assertEqual(ocr_invoice_date([{"t": text}]), "")

    def test_split_boxes_only_when_adjacent_and_on_same_line(self):
        label = _box("开 票 日 期", 0, 50, 0, 8)
        colon = _box("：", 51, 55, 0, 8)
        self.assertEqual(ocr_invoice_date([_box("2024/2/29", 57, 100, 0, 8), label, colon]), "2024.02.29")
        for other in (_box("2024/2/29", 300, 380, 0, 8), _box("2024/2/29", 57, 100, 20, 28)):
            self.assertEqual(ocr_invoice_date([label, colon, other]), "")

    def test_qr_corroboration_and_conflict_block_workbook(self):
        qr = "01,31,,12345678901234567890,113.00,20240320,,123"
        label = _box("开票日期：2024.03.20", 0, 100, -20, -12)
        self.assertEqual(page(qr_payloads=[qr]).invoice_date, "2024.03.20")
        self.assertEqual(page(qr_payloads=[qr.replace("01,31", "XX,31")]).invoice_date, "")
        self.assertEqual(page(extra_boxes=[label], qr_payloads=[qr]).invoice_date, "2024.03.20")
        different_ticket = _box("发票号码：99999999999999999999", 0, 140, -40, -32)
        self.assertEqual(page(extra_boxes=[different_ticket], qr_payloads=[qr]).invoice_date, "")
        for labels, codes in (([label], [qr.replace("20240320", "20240321")]),
                              ([], [qr, qr.replace("20240320", "20240321")]),
                              ([label, _box("开票日期：2024.03.21", 5, 105, -37, -29)], [])):
            with self.subTest(labels=labels, codes=codes):
                inv = page(extra_boxes=labels, qr_payloads=codes)
                self.assertEqual(inv.invoice_date, "")
                self.assertTrue(any("待核对" in w for w in inv.warnings))
                inv.arrival_date, inv.stock_date = "2024.03.01", "2024.03.02"
                with tempfile.TemporaryDirectory() as folder, self.assertRaisesRegex(ValueError, "缺少开票日期"):
                    write_workbook([inv], Path(folder, "out.xls"))

    def test_cross_engine_conflict_cannot_be_filled_as_if_missing(self):
        left = invoice()
        right = invoice()
        right.invoice_date = "2024.03.04"
        merged = cross_validate_invoices(left, right)
        self.assertEqual(merged.invoice_date, "")
        self.assertEqual(cross_validate_invoices(merged, right).invoice_date, "")
        clean = invoice()
        clean.invoice_date = ""
        self.assertEqual(cross_validate_invoices(clean, right).invoice_date, right.invoice_date)
        clean = invoice()
        clean.invoice_date = ""
        right.invoice_number = "OTHER"
        self.assertEqual(cross_validate_invoices(clean, right).invoice_date, "")


class WorkbookSheetCount(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)
        self.out = self.root / "正式.xls"

    @staticmethod
    def invoices(names):
        result = []
        for name in names:
            inv = invoice()
            inv.sheet_name = name
            inv.invoice_number = name
            inv.items[0].remark = name
            result.append(inv)
        return result

    def test_matching_count_publishes_all_sheets(self):
        expected = self.invoices(["票A", "票B", "票C"])
        write_workbook(expected, self.out)
        self.assertEqual(excel_writer.workbook_summary(self.out)["sheets"], ["票A", "票B", "票C"])
        self.assertEqual(verify_workbook(self.out, expected), [])

    def assert_count_failure(self, actual_names, expected_names, error):
        # Supply a real BIFF8 file with the wrong sheet set at the save boundary.
        fixture = self.root / "fixture.xls"
        write_workbook(self.invoices(actual_names), fixture)
        expected = self.invoices(expected_names)
        self.assertEqual(verify_workbook(fixture, expected), [error])
        payload = fixture.read_bytes()
        for existing in (False, True):
            with self.subTest(existing=existing):
                if existing:
                    write_workbook(self.invoices(["旧票"]), self.out)
                    old = self.out.read_bytes()
                with patch.object(excel_writer.xlwt.Workbook, "save",
                                  side_effect=lambda stream: stream.write(payload)), \
                     self.assertRaisesRegex(ValueError, error):
                    write_workbook(expected, self.out)
                if existing:
                    self.assertEqual(self.out.read_bytes(), old)
                self.assertEqual(set(self.root.iterdir()), {fixture, self.out} if existing else {fixture})

    def test_missing_final_sheet(self):
        self.assert_count_failure(["票A"], ["票A", "票B"], "缺少 1 张发票工作表：预期 2 张，实际 1 张")

    def test_missing_middle_sheet(self):
        self.assert_count_failure(["票A", "票C"], ["票A", "票B", "票C"], "缺少 1 张发票工作表：预期 3 张，实际 2 张")

    def test_extra_sheet(self):
        self.assert_count_failure(["票A", "票B"], ["票A"], "多出 1 张发票工作表：预期 1 张，实际 2 张")
