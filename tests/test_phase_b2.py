import contextlib
import io
import json
import tempfile
import unittest
from concurrent.futures import ThreadPoolExecutor
from datetime import date
from pathlib import Path
from unittest.mock import MagicMock, Mock, patch

from invoice2rkd import cli, gui
from invoice2rkd.batch import Batch
from invoice2rkd.dates import confirm, edit_date, pending, prepare_dates, summary
from invoice2rkd.excel_writer import write_workbook
from test_money import invoice


def ticket(anchor="2024.03.01"):
    inv = invoice()
    inv.invoice_date = anchor
    inv.stock_date = inv.arrival_date = ""
    inv.date_sources = {"invoice_date": "recognized"}
    return inv


class Dates(unittest.TestCase):
    def test_independent_draws_for_every_ticket(self):
        draw = Mock(side_effect=[1, 2, 5, 1])
        one, two = ticket(), ticket()
        for inv in (one, two):
            prepare_dates(inv, draw)
            self.assertLess(inv.arrival_date, inv.stock_date)
            self.assertLess(inv.stock_date, inv.invoice_date)
        self.assertEqual([c.args for c in draw.call_args_list], [(1, 5), (1, 2)] * 2)
        self.assertEqual((one.stock_date, one.arrival_date), ("2024.02.29", "2024.02.27"))
        self.assertEqual((two.stock_date, two.arrival_date), ("2024.02.25", "2024.02.24"))

    def test_calendar_boundaries_and_offset_ranges(self):
        for anchor in ("2025.01.01", "2023.03.01", "2024.03.01"):
            for first in range(1, 6):
                for second in range(1, 3):
                    inv = ticket(anchor)
                    prepare_dates(inv, Mock(side_effect=[first, second]))
                    a, s, i = (date.fromisoformat(v.replace(".", "-")) for v in
                               (inv.arrival_date, inv.stock_date, inv.invoice_date))
                    self.assertEqual(((i - s).days, (s - a).days), (first, second))

    def test_invalid_or_unknown_anchor_and_underflow(self):
        for anchor in ("", "invalid", "2023.02.29", "0001.01.01"):
            inv = ticket(anchor)
            prepare_dates(inv)
            self.assertEqual((inv.arrival_date, inv.stock_date), ("", ""))
            self.assertTrue(inv.date_errors())
        inv = ticket()
        inv.date_sources["invoice_date"] = "generated"
        prepare_dates(inv)
        self.assertFalse(inv.stock_date)

    def test_partial_manual_and_invalid_fields(self):
        for field in ("stock_date", "arrival_date"):
            for value in ("2024.02.27", "invalid"):
                inv = ticket()
                edit_date(inv, field, value)
                draw = Mock()
                prepare_dates(inv, draw)
                draw.assert_not_called()
                self.assertEqual(getattr(inv, field), value)
                self.assertTrue(inv.date_errors())
        inv = invoice()
        old = (inv.arrival_date, inv.stock_date)
        prepare_dates(inv)
        self.assertEqual((inv.arrival_date, inv.stock_date), old)

    def test_confirmation_and_anchor_edit(self):
        inv = ticket()
        prepare_dates(inv, Mock(side_effect=[1, 1]))
        self.assertEqual(inv.date_sources["arrival_date"], "generated")
        self.assertEqual(inv.date_sources["invoice_date"], "recognized")
        self.assertTrue(inv.date_errors())
        confirm([inv])
        self.assertFalse(inv.date_errors())
        edit_date(inv, "invoice_date", "2025.01.02")
        self.assertEqual(inv.date_sources["invoice_date"], "manual")
        self.assertTrue(inv.date_errors())
        prepare_dates(inv, Mock(side_effect=[2, 1]))
        self.assertTrue(pending(inv))
        self.assertEqual(inv.stock_date, "2024.12.31")
        edit_date(inv, "arrival_date", "2024.12.28")
        edit_date(inv, "invoice_date", "2025.02.01")
        prepare_dates(inv)
        self.assertEqual((inv.arrival_date, inv.stock_date), ("2024.12.28", ""))

    def test_switch_preview_and_batch_confirmation(self):
        invoices = [ticket(), ticket()]
        for inv in invoices:
            prepare_dates(inv)
        before = summary(invoices)
        app = MagicMock(invoices=invoices)
        for idx in (0, 1, 0):
            gui.App.select_invoice(app, idx)
            prepare_dates(invoices[idx], Mock(side_effect=AssertionError))
        self.assertEqual(summary(invoices), before)
        confirm(invoices)
        self.assertFalse(summary(invoices))
        self.assertTrue(all(not i.date_errors() for i in invoices))
        invoices[0].stock_date = "2024.02.28"
        invoices[0].arrival_date = "2024.02.01"
        self.assertTrue(invoices[0].date_errors())


class Jobs(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.store = Path(temp.name) / "drafts"
        self.root = Path(temp.name) / "output"

    def create(self):
        batch = Batch.create(self.store)
        batch.result.invoices = [ticket()]
        prepare_dates(batch.result.invoices[0])
        return batch

    def test_two_batches_reload_and_rename(self):
        a, b = self.create(), self.create()
        self.assertNotEqual(a.job_id, b.job_id)
        identifier = a.job_id
        a.name = "采购部"
        a.save()
        saved = Batch.load(identifier, self.store)
        self.assertEqual((saved.name, saved.job_id), ("采购部", identifier))
        self.assertEqual(summary(a.result.invoices), summary(saved.result.invoices))
        confirm(saved.result.invoices)
        a_file = saved.publish(self.root)
        self.assertTrue(pending(b.result.invoices[0]))
        confirm(b.result.invoices)
        b_file = b.publish(self.root)
        self.assertNotEqual(a_file, b_file)
        self.assertEqual(a_file.name, b_file.name)
        self.assertEqual(Batch.load(identifier, self.store).revisions(), [a_file.parent])

    def test_clear_and_reimport(self):
        app = MagicMock(worker=None, inputs=["a"], invoices=[ticket()])
        prepare_dates(app.invoices[0])
        a = self.create()
        app.batch = a
        gui.App.clear_inputs(app)
        self.assertIsNone(app.batch)
        self.assertFalse(app.invoices)
        with patch.object(gui.Batch, "create", return_value=Batch.create(self.store)):
            gui.App._start_batch(app)
        self.assertNotEqual(app.batch.job_id, a.job_id)
        self.assertFalse(app.batch.result.invoices)

    def test_retry_a_transient_windows_directory_rename(self):
        batch = self.create()
        confirm(batch.result.invoices)
        real_rename = Path.rename
        temporarily_locked = PermissionError("temporary Windows sharing error")
        temporarily_locked.winerror = 32

        def rename(path, target):
            if path.parent.name.startswith(".pending-") and not paused.called:
                raise temporarily_locked
            return real_rename(path, target)

        with patch.object(Path, "rename", rename), patch("invoice2rkd.batch.time.sleep") as paused:
            output = batch.publish(self.root)
        paused.assert_called_once()
        self.assertTrue(output.is_file())
        self.assertEqual(batch.revisions(), [output.parent])

    def test_revisions_preserve_bytes_and_reject_existing_directory(self):
        a = self.create()
        confirm(a.result.invoices)
        first = a.publish(self.root, json_data={"items": []})
        old = first.read_bytes()
        self.assertTrue(first.with_suffix(".json").exists())
        a.result.invoices[0].items[0].remark = "修订"
        second = a.publish(self.root)
        self.assertEqual(second.parent.name, "r002")
        self.assertEqual(first.read_bytes(), old)
        collision = second.parent.parent / "r003"
        collision.mkdir()
        existing = collision / "Invoice2RKD_r003.xls"
        existing.write_bytes(b"keep")
        with self.assertRaises(FileExistsError):
            a.publish(self.root)
        self.assertEqual(existing.read_bytes(), b"keep")
        self.assertEqual(len(a.revisions()), 2)

    def test_failed_write_and_resume(self):
        a = self.create()
        confirm(a.result.invoices)
        inv = a.result.invoices[0]
        dates = (inv.stock_date, inv.arrival_date)
        with patch("invoice2rkd.batch.export_pdf_and_check", return_value=(False, "layout failed")), self.assertRaises(ValueError):
            a.publish(self.root, check_pdf=True)
        self.assertEqual([p.name for p in Path(a.output_dir).iterdir()], ["job.id"])
        retry = Batch.load(a.job_id, self.store)
        inv = retry.result.invoices[0]
        prepare_dates(inv, Mock(side_effect=AssertionError))
        self.assertEqual((inv.stock_date, inv.arrival_date), dates)
        self.assertFalse(inv.date_errors())
        self.assertEqual(retry.publish(self.root).parent.name, "r001")

    def test_direct_writer_refuses_existing_and_unconfirmed(self):
        inv = ticket()
        prepare_dates(inv)
        with self.assertRaisesRegex(ValueError, "待确认"):
            write_workbook([inv], self.root)
        self.root.write_bytes(b"old")
        confirm([inv])
        with self.assertRaises(FileExistsError):
            write_workbook([inv], self.root)
        self.assertEqual(self.root.read_bytes(), b"old")

    def test_job_directory_collision(self):
        a = self.create()
        existing = self.root / a.job_id
        existing.mkdir(parents=True)
        with self.assertRaises(FileExistsError):
            a.publish(self.root)
        self.assertFalse(a.output_dir)
        self.assertEqual(list(existing.iterdir()), [])

    def test_concurrent_export_same_revision(self):
        a = self.create()
        confirm(a.result.invoices)
        a.save()
        other = Batch.load(a.job_id, self.store)
        with ThreadPoolExecutor(2) as pool:
            tasks = [pool.submit(job.publish, self.root) for job in (a, other)]
        self.assertEqual(sum(f.exception() is None for f in tasks), 1)
        self.assertEqual(len(Batch.load(a.job_id, self.store).revisions()), 1)

    def test_cli_noninteractive_then_resume_accept(self):
        result = cli.ProcessResult(invoices=[ticket()])
        with patch("invoice2rkd.batch.USER_DIR", self.store), patch.object(cli, "process_inputs", return_value=result), \
             patch("sys.stdin.isatty", return_value=False), contextlib.redirect_stdout(io.StringIO()), \
             contextlib.redirect_stderr(io.StringIO()):
            rc = cli.main(["-i", "sample.pdf", "--output-root", str(self.root)])
            self.assertEqual(rc, 1)
            self.assertFalse(self.root.exists())
            job, = (self.store / "jobs").iterdir()
            before = Batch.load(job.name).result.invoices[0]
            self.assertEqual(cli.main(["--resume-job", job.name, "--accept-generated-estimates", "--json"]), 0)
            book, = self.root.rglob("*.xls")
            trace = json.loads((book.parent / "revision.json").read_text())
            self.assertEqual(trace["dates"][0]["arrival_date"], before.arrival_date)
            self.assertTrue(trace["dates"][0]["confirmed"])

    def test_cli_interactive_confirmation(self):
        result = cli.ProcessResult(invoices=[ticket()])
        with patch("invoice2rkd.batch.USER_DIR", self.store), patch.object(cli, "process_inputs", return_value=result), \
             patch("sys.stdin.isatty", return_value=True), patch("builtins.input", return_value="y") as accept, \
             contextlib.redirect_stdout(io.StringIO()) as output:
            self.assertEqual(cli.main(["-i", "sample.pdf", "--output-root", str(self.root)]), 0)
        accept.assert_called_once()
        self.assertIn(result.invoices[0].arrival_date, output.getvalue())
        self.assertEqual(len(list(self.root.rglob("*.xls"))), 1)

    def test_gui_decline_edit_confirm_export_and_reopen(self):
        inv = ticket()
        inv.seller = "示例公司"
        app = MagicMock(worker=None, invoices=[inv])
        app.batch = self.create()
        app.batch.result.invoices = app.invoices
        app.want_pdf.get.return_value = False
        app.output_path.get.return_value = str(self.root)
        app._confirm_estimates.side_effect = [False, True]
        with patch.object(gui.messagebox, "askyesno", return_value=False), patch.object(gui.os, "startfile", create=True) as opened:
            gui.App.generate_excel(app)
            self.assertTrue(pending(inv))
            self.assertFalse(self.root.exists())
            edit_date(inv, "arrival_date", "2024.01.05")
            gui.App.generate_excel(app)
            self.assertEqual(inv.date_sources["arrival_date"], "manual")
            self.assertTrue(inv.estimates_confirmed)
            gui.App.open_output(app)
            opened.assert_called_once_with(app.last_output)
        self.assertEqual(len(app.batch.revisions()), 1)

    def test_xls_write_failure_reloads_same_confirmed_values(self):
        job = self.create()
        confirm(job.result.invoices)
        first = job.publish(self.root)
        original = first.read_bytes()
        inv = job.result.invoices[0]
        previous = (inv.arrival_date, inv.stock_date)
        with patch("invoice2rkd.excel_writer.xlwt.Workbook.save", side_effect=OSError("disk full")), \
             self.assertRaisesRegex(OSError, "disk full"):
            job.publish(self.root)
        self.assertEqual({p.name for p in first.parent.parent.iterdir()}, {"job.id", "r001"})
        retry = Batch.load(job.job_id, self.store)
        inv = retry.result.invoices[0]
        prepare_dates(inv, Mock(side_effect=AssertionError))
        self.assertEqual((inv.arrival_date, inv.stock_date), previous)
        self.assertTrue(inv.estimates_confirmed)
        self.assertEqual(retry.publish(self.root).parent.name, "r002")
        self.assertEqual(first.read_bytes(), original)

    def test_two_import_actions_create_different_batches(self):
        app = MagicMock(worker=None, _polling=False, inputs=[], invoices=[], batch=None)
        app.result = cli.ProcessResult()
        app.output_path.get.return_value = str(self.root)
        app._start_batch.side_effect = lambda: gui.App._start_batch(app)
        app.clear_inputs.side_effect = lambda: gui.App.clear_inputs(app)
        app._save_batch.side_effect = lambda: gui.App._save_batch(app)
        app.batch_name.get.return_value = "测试"
        source = self.root.with_suffix(".pdf")
        source.write_bytes(b"synthetic")
        with patch("invoice2rkd.batch.USER_DIR", self.store):
            self.assertEqual(gui.App._add_paths(app, [source]), 1)
            original = app.batch.job_id
            app.invoices = [ticket()]
            prepare_dates(app.invoices[0])
            self.assertEqual(gui.App._add_paths(app, [source]), 1)
            self.assertNotEqual(app.batch.job_id, original)
            self.assertEqual(app.invoices, [])
            self.assertTrue(pending(Batch.load(original).result.invoices[0]))
