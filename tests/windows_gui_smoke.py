"""Run the real Windows Tk GUI and OCR on a generated three-page scan."""
import os
import sys
import tempfile
import time
import traceback
from pathlib import Path
from tkinter import Toplevel
from unittest.mock import patch

import xlrd
from PIL import Image, ImageDraw, ImageFont

SELLERS = ("青杉测试设备有限公司", "云峰实验器材有限公司", "白桦样例贸易有限公司")
BUYER = "蓝湖合成采购有限公司"
VALUES = ((84.60, 11.00, 95.60), (65.20, 8.48, 73.68), (92.50, 12.03, 104.53))


def make_scan(path):
    pages = []
    font_path = Path("C:/Windows/Fonts/msyh.ttc")
    font = ImageFont.truetype(str(font_path), 30)
    title = ImageFont.truetype(str(font_path), 45)
    for i, (seller, (amount, tax, gross)) in enumerate(zip(SELLERS, VALUES)):
        page = Image.new("RGB", (1560, 850), "white")
        draw = ImageDraw.Draw(page)
        draw.text((535, 30), "电子发票（增值税专用发票）", fill="black", font=title)

        def write(x, y, text):
            draw.text((x, y), text, fill="black", font=font)

        write(1050, 115, f"发票号码：8877000000000000000{i + 1}")
        write(1050, 166, "开票日期：2025年04月18日")
        write(75, 232, "名称：" + BUYER)
        if i == 0:
            write(810, 232, "名称：")
            write(1035, 232, seller)
        elif i == 1:
            write(810, 232, "名称：" + seller)
        else:
            write(1025, 232, seller)
        write(80, 292, "统一社会信用代码：")
        write(815, 292, "统一社会信用代码：")

        columns = (80, 355, 550, 675, 805, 980, 1170, 1340)
        for x, header, value in zip(columns, ("项目名称", "规格型号", "单位", "数量", "单价", "金额", "税率", "税额"),
                                    ("测试器材", "A5", "件", "1", f"{amount:.2f}", f"{amount:.2f}", "13%", f"{tax:.2f}")):
            write(x, 385, header)
            write(x, 470, value)
        if i != 2:
            write(80, 590, "合计")
        if i == 1:
            write(805, 590, f"￥{amount:.2f}")
            write(1340, 590, f"￥{tax:.2f}")
        write(80, 695, "价税合计")
        write(1110, 695, f"（小写）￥{gross:.2f}")
        pages.append(page)
    pages[0].save(path, save_all=True, append_images=pages[1:], resolution=200)


def widgets(parent):
    for child in parent.winfo_children():
        yield child
        yield from widgets(child)


def button(parent, label):
    return next(widget for widget in widgets(parent)
                if widget.winfo_class() in ("Button", "TButton") and widget.cget("text") == label)


def run(folder):
    os.environ["INVOICE2RKD_USER_DIR"] = str(folder / "profile")
    from invoice2rkd import core, gui
    from invoice2rkd.batch import Batch

    path = folder / "synthetic-scans.pdf"
    make_scan(path)
    core.save_company("合成数据入库单", BUYER)
    app = gui.App()
    failures = []
    prompts = []
    errors = []
    deadline = time.monotonic() + 300

    def fail(*exc):
        failures.append("".join(traceback.format_exception(*exc)))
        app.destroy()

    app.report_callback_exception = fail

    def respond(title, detail, **kwargs):
        prompts.append((title, detail))
        return title == "核对提醒"

    def error(title, detail, **kwargs):
        errors.append((title, detail))

    def accept_estimates():
        dialog = next(w for w in app.winfo_children()
                      if isinstance(w, Toplevel) and w.title() == "确认本批系统估算日期")
        button(dialog, "确认以上估算").invoke()

    def enter_receipt_labels():
        dialog = next(w for w in app.winfo_children()
                      if isinstance(w, Toplevel) and w.title() == "入库简称")
        name, spec = [w for w in widgets(dialog) if w.winfo_class() == "TEntry"]
        name.delete(0, "end")
        name.insert(0, "器材简称")
        spec.delete(0, "end")
        next(w for w in widgets(dialog) if w.winfo_class() == "TCheckbutton").invoke()
        button(dialog, "保存").invoke()

    def verify():
        if app._polling or (app.worker and app.worker.is_alive()):
            assert time.monotonic() < deadline, "OCR timed out"
            app.after(150, verify)
            return
        assert app.winfo_viewable(), "Tk window is not mapped"
        assert len(app.invoices) == 3, (app.result.skipped, app.result.logs)
        assert not app.result.skipped, app.result.skipped
        for index, (inv, seller, expected) in enumerate(zip(app.invoices, SELLERS, VALUES)):
            assert inv.engine == "ocr"
            assert not inv.money_errors(), inv.money_errors()
            assert inv.seller == seller, (index, inv.seller)
            assert app.invoice_tree.item(str(index), "values")[1] == seller
            app.select_invoice(index)
            assert app.seller_var.get() == seller
            shown = tuple(float(control.get()) for control in (app.amount_var, app.tax_var, app.total_var))
            assert shown == expected, (shown, expected)
            assert bool(app.subtotal_note.get()) == (index != 1), app.subtotal_note.get()
            print(f"OCR GUI page {index + 1}: {seller} {shown} {inv.totals_from_lines}", flush=True)
        app.select_invoice(0)
        app.update()
        app.item_tree.selection_set("0")
        original_item = app.invoices[0].items[0]
        original_labels = original_item.name, original_item.spec
        app.after(100, enter_receipt_labels)
        button(app, "入库简称").invoke()
        assert (original_item.name, original_item.spec) == original_labels
        assert original_item.receipt_pair(SELLERS[0]) == ("器材简称", "")
        assert core.ResourceStore().receipt_pair(SELLERS[0], *original_labels) == ("器材简称", "")
        app.after(100, accept_estimates)
        button(app, "生成 Excel").invoke()
        first = Path(app.last_output)
        assert first.is_file() and first.suffix == ".xls", errors
        original = first.read_bytes()
        assert all(inv.estimates_confirmed for inv in app.invoices)
        draft = Batch.load(app.batch.job_id)
        assert draft.result.invoices[0].totals_from_lines == ["amount_total", "tax_total"]
        assert draft.result.invoices[0].items[0].receipt_pair(SELLERS[0]) == ("器材简称", "")
        assert any(title == "核对提醒" and "由明细补齐" in detail for title, detail in prompts)
        button(app, "生成 Excel").invoke()
        second = Path(app.last_output)
        assert first != second and first.read_bytes() == original
        for book_path in (first, second):
            book = xlrd.open_workbook(str(book_path))
            assert book.nsheets == len(VALUES)
            assert book.sheet_by_index(0).row_values(3, 1, 3) == ["器材简称", ""]
            assert tuple(book.sheet_by_index(0).row_values(3, 13, 15)) == original_labels
            for sheet, expected in zip(book.sheets(), VALUES):
                assert tuple(sheet.row_values(4, 7, 10)) == expected
        assert not errors, errors

        app.select_invoice(0)
        app.update()
        app.item_tree.selection_set("0")
        app.on_item_select()
        app.item_amount_var.set("84.61")
        button(app, "应用行修改").invoke()
        assert app.amount_var.get() == "84.60"
        button(app, "生成 Excel").invoke()
        assert len(errors) == 1 and errors[0][0] == "金额校验失败", errors
        assert "明细金额之和" in errors[0][1], errors
        assert len(app.batch.revisions()) == 2 and first.read_bytes() == original
        print("Windows GUI blocked a 0.01 edited line mismatch; both revisions were retained.", flush=True)
        print(f"Windows GUI verified: {first} and {second}", flush=True)
        app.on_close()

    def start():
        app.mode_var.set("仅OCR（扫描件）")
        app._add_paths([str(path)], "添加文件")
        app.output_path.set(str(folder / "output"))
        app.recognize_button.invoke()
        app.after(150, verify)

    with patch.object(gui.messagebox, "askyesno", side_effect=respond), \
         patch.object(gui.messagebox, "showerror", side_effect=error), \
         patch.object(gui.messagebox, "showwarning", side_effect=error), \
         patch.object(gui.messagebox, "showinfo", side_effect=error):
        app.after(100, start)
        app.mainloop()
    if failures:
        raise AssertionError(failures[0])


if __name__ == "__main__":
    if len(sys.argv) != 2:
        raise SystemExit("Usage: python -m tests.windows_gui_smoke <verification directory>")
    root = Path(sys.argv[1]).resolve()
    root.mkdir(parents=True, exist_ok=True)
    run(Path(tempfile.mkdtemp(prefix="gui-", dir=root)))
