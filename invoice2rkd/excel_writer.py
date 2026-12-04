from __future__ import annotations

import math
import os
import tempfile
import unicodedata
from decimal import Decimal
from pathlib import Path
from typing import Iterable, Optional

import xlrd
import xlwt

from .output_paths import publication_lock_path, validate_output_paths
from .money import cents, reconcile_amounts
from .core import Invoice, amount_to_text, batch_date_errors, batch_money_errors, get_company


def _company_title() -> str:
    return str(get_company().get("title") or "入库单")
HEADERS = [
    "序号",
    "材料名称",
    "规格型号",
    "单位",
    "数量",
    "单价",
    "单价含税",
    "金额",
    "税金",
    "含税价",
    "到货时间",
    "入库时间",
    "备注",
]
# Match the supplied original's measured point widths. The generated XLS uses
# Arial 10 as its Normal font, so its column units differ from Song 12.
PRINT_WIDTHS = (1840, 6992, 7152, 2160, 2624, 2880, 2080, 2752, 2592, 2624, 3920, 3824, 4736)
PRINT_SCALE = 58
PAPER_HEIGHT_IN = 5.5
VERTICAL_MARGIN_IN = 0.4
TITLE_HEIGHTS = (679, 679, 319)
TOTAL_HEIGHT = 360
SIGNATURE_HEIGHT = 585
DETAIL_HEIGHT = 360
COMPACT_DETAIL_HEIGHT = 300
DETAIL_LINE_HEIGHT = 270
TABLE_FONT_SIZE = 11
# Row heights are stored in twips. Leave eight printed points of clearance
# inside the paper margins for printer and Excel rounding.
PRINT_HEIGHT_BUDGET = int((72 * (PAPER_HEIGHT_IN - 2 * VERTICAL_MARGIN_IN) - 8)
                          * 20 * 100 / PRINT_SCALE)
DETAIL_HEIGHT_BUDGET = PRINT_HEIGHT_BUDGET - sum(TITLE_HEIGHTS) - TOTAL_HEIGHT - 2 * SIGNATURE_HEIGHT
MAX_DETAIL_ROWS = 22
# Hidden source column and line capacity at 11 pt. Full-width characters use two units.
PRINT_TEXT_FIELDS = {1: (13, 22), 2: (14, 24), 12: (15, 16)}
FMT_NUM2 = "0.00_ "
FMT_NUM2_RED = r"0.00_);[Red]\(0.00\)"
FMT_PRICE = "0.0000_ "


def _align(horz: str, wrap: bool, shrink: bool) -> xlwt.Alignment:
    al = xlwt.Alignment()
    al.horz = xlwt.Alignment.HORZ_CENTER if horz == "center" else xlwt.Alignment.HORZ_LEFT
    al.vert = xlwt.Alignment.VERT_CENTER
    al.wrap = 1 if wrap else 0
    al.shri = 1 if shrink else 0
    return al


def _border() -> xlwt.Borders:
    b = xlwt.Borders()
    b.left = xlwt.Borders.THIN
    b.right = xlwt.Borders.THIN
    b.top = xlwt.Borders.THIN
    b.bottom = xlwt.Borders.THIN
    return b


def _style(height: int, horz: str = "center", wrap: bool = False, border: bool = True,
           num_format: str = "General", bold: bool = False, *, shrink: bool = False):
    st = xlwt.XFStyle()
    font = xlwt.Font()
    font.name = "宋体"
    font.height = height * 20
    font.bold = bold
    st.font = font
    st.alignment = _align(horz, wrap, shrink)
    if border:
        st.borders = _border()
    st.num_format_str = num_format
    return st


TITLE_STYLE = _style(24, "center", False, False)
A2_STYLE = _style(14, "left", True, False)
HEADER_STYLE = _style(TABLE_FONT_SIZE, shrink=True)
DETAIL_TEXT = _style(TABLE_FONT_SIZE)
DETAIL_WRAPPED = _style(TABLE_FONT_SIZE, wrap=True)
DETAIL_VALUE = _style(TABLE_FONT_SIZE, shrink=True)
DETAIL_MONEY = _style(TABLE_FONT_SIZE, num_format=FMT_NUM2, shrink=True)
TOTAL_MONEY = _style(TABLE_FONT_SIZE, num_format=FMT_NUM2_RED, shrink=True)
DETAIL_STYLES = {
    col: DETAIL_MONEY if 5 <= col <= 9 else DETAIL_VALUE
    for col in range(len(HEADERS))
}
TOTAL_STYLES = {
    **DETAIL_STYLES, 7: TOTAL_MONEY, 8: TOTAL_MONEY,
}
FOOTER_STYLE = _style(14, "left", False, False)
BLANK_STYLE = _style(12, "center", False, False)


def _write_blank_row(ws, row: int, style, ncols: int = 13):
    for c in range(ncols):
        ws.write(row, c, "", style)


def _char_width(char: str) -> int:
    return 2 if unicodedata.east_asian_width(char) in "WF" else 1


def _abbreviate(text: str, capacity: int) -> str:
    sizes = [_char_width(char) for char in text]
    if sum(sizes) <= capacity:
        return text

    def edge_limit(widths, limit):
        for index, width in enumerate(widths):
            limit -= width
            if limit < 0:
                return index
        return len(widths)

    tail_budget = capacity // 4
    start = edge_limit(sizes, capacity - tail_budget - 2)
    end = edge_limit(reversed(sizes), tail_budget)
    return text[:start] + "…" + text[len(text) - end:]


def _wrap_text(text: str, capacity: int) -> list[str]:
    lines = []
    start = width = 0
    for end, char in enumerate(text):
        size = _char_width(char)
        if width + size > capacity:
            # Prefer an existing separator so dimensions such as M12×100
            # stay together when the whole segment fits on the next line.
            split = max(text.rfind(separator, start, end) + 1 for separator in (" ", "-", "/", "，", "、"))
            if split <= start + (end - start) // 2:
                split = end
            lines.append(text[start:split])
            start = split
            width = sum(_char_width(previous) for previous in text[start:end])
        width += size
    lines.append(text[start:])
    return lines


def _detail_layout(invoice: Invoice) -> list[tuple[int, dict[int, str]]]:
    fields = []
    for item in invoice.items:
        name, spec = item.receipt_pair(invoice.seller)
        fields.append({col: _wrap_text(" ".join(value.splitlines()), PRINT_TEXT_FIELDS[col][1])
                       for col, value in ((1, name), (2, spec), (12, item.remark or ""))})

    layout = []
    for start in range(0, len(fields), MAX_DETAIL_ROWS):
        page = fields[start:start + MAX_DETAIL_ROWS]
        require_second_line = [any(len(lines) > 1 for lines in row.values()) for row in page]
        preferred_height = len(page) * DETAIL_HEIGHT + sum(require_second_line) * DETAIL_LINE_HEIGHT
        base = DETAIL_HEIGHT if preferred_height <= DETAIL_HEIGHT_BUDGET else COMPACT_DETAIL_HEIGHT
        spare = (DETAIL_HEIGHT_BUDGET - len(page) * base) // DETAIL_LINE_HEIGHT
        for needs_two, row in zip(require_second_line, page):
            two_lines = needs_two and spare > 0
            spare -= int(two_lines)
            text = {}
            for col, lines in row.items():
                capacity = PRINT_TEXT_FIELDS[col][1]
                if two_lines and len(lines) > 1:
                    text[col] = lines[0] + "\n" + _abbreviate("".join(lines[1:]), capacity)
                else:
                    text[col] = _abbreviate("".join(lines), capacity)
            layout.append((base + int(two_lines) * DETAIL_LINE_HEIGHT, text))
    return layout


def _write_print_text(ws, row, col, text, original):
    original_col, _ = PRINT_TEXT_FIELDS[col]
    ws.write(row, col, text, DETAIL_WRAPPED if "\n" in text else DETAIL_TEXT)
    if text != original:
        ws.write(row, original_col, original)


def write_workbook(invoices: list[Invoice], out_path: str, backup: Optional[bool] = None) -> dict:
    errors = batch_date_errors(invoices) + batch_money_errors(invoices)
    if errors:
        raise ValueError("\n".join(errors))
    validate_output_paths({"XLS": out_path}, (inv.source_file for inv in invoices))
    out = Path(out_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    wb = xlwt.Workbook(encoding="utf-8")
    used_sheets = set()
    for inv in invoices:
        sheet_name = inv.sheet_name or (inv.seller_alias + amount_to_text(inv.total or 0))
        base = sheet_name[:31] or "Sheet"
        candidate = base
        n = 2
        while candidate in used_sheets:
            suffix = f"-{n}"
            candidate = base[: 31 - len(suffix)] + suffix
            n += 1
        used_sheets.add(candidate)
        ws = wb.add_sheet(candidate)

        for i, width in enumerate(PRINT_WIDTHS):
            ws.col(i).width = width
        ws.col(6).hidden = 1
        for original_col, _ in PRINT_TEXT_FIELDS.values():
            ws.col(original_col).hidden = 1

        detail_rows = max(1, len(inv.items))
        layout = _detail_layout(inv)
        total_row = 3 + detail_rows
        blank_row = total_row + 1
        footer_row = total_row + 2

        ws.write_merge(0, 0, 0, 12, _company_title(), TITLE_STYLE)
        ws.write_merge(1, 1, 0, 12, "收到：" + (inv.seller or ""), A2_STYLE)
        for r, height in enumerate(TITLE_HEIGHTS):
            ws.row(r).height = height
            ws.row(r).height_mismatch = 1

        for c, label in enumerate(HEADERS):
            ws.write(2, c, label, HEADER_STYLE)

        for i in range(detail_rows):
            r = 3 + i
            serial = i + 1
            if i < len(inv.items):
                item = inv.items[i]
                detail_height, display = layout[i]
                ws.write(r, 0, serial, DETAIL_STYLES[0])
                _write_print_text(ws, r, 1, display[1], item.name or "")
                _write_print_text(ws, r, 2, display[2], item.spec or "")
                ws.write(r, 3, item.unit or "", DETAIL_STYLES[3])
                if item.qty is not None:
                    ws.write(r, 4, float(item.qty), DETAIL_STYLES[4])
                else:
                    ws.write(r, 4, "", DETAIL_STYLES[4])
                if item.price is not None:
                    ws.write(r, 5, float(item.price), DETAIL_STYLES[5])
                else:
                    ws.write(r, 5, "", DETAIL_STYLES[5])
                if item.price_with_tax is not None:
                    ws.write(r, 6, float(item.price_with_tax), DETAIL_STYLES[6])
                else:
                    ws.write(r, 6, "", DETAIL_STYLES[6])
                if item.amount is not None:
                    ws.write(r, 7, float(cents(item.amount)), DETAIL_STYLES[7])
                else:
                    ws.write(r, 7, "", DETAIL_STYLES[7])
                if item.tax is not None:
                    ws.write(r, 8, float(cents(item.tax)), DETAIL_STYLES[8])
                else:
                    ws.write(r, 8, "", DETAIL_STYLES[8])
                if item.total is not None:
                    ws.write(r, 9, float(cents(item.total)), DETAIL_STYLES[9])
                else:
                    ws.write(r, 9, "", DETAIL_STYLES[9])
                ws.write(r, 10, inv.arrival_date, DETAIL_STYLES[10])
                ws.write(r, 11, inv.stock_date, DETAIL_STYLES[11])
                _write_print_text(ws, r, 12, display[12], item.remark or "")
            else:
                detail_height = DETAIL_HEIGHT
                for c in range(13):
                    ws.write(r, c, serial if c == 0 else "", DETAIL_STYLES[c])
            ws.row(r).height = detail_height
            ws.row(r).height_mismatch = 1

        ws.write(total_row, 0, len(inv.items) + 1, TOTAL_STYLES[0])
        ws.write(total_row, 1, "", TOTAL_STYLES[1])
        ws.write(total_row, 2, "合计", TOTAL_STYLES[2])
        ws.write(total_row, 3, "", TOTAL_STYLES[3])
        ws.write(total_row, 4, "", TOTAL_STYLES[4])
        ws.write(total_row, 5, "", TOTAL_STYLES[5])
        ws.write(total_row, 6, "", TOTAL_STYLES[6])
        if inv.amount_total is not None:
            ws.write(total_row, 7, float(cents(inv.amount_total)), TOTAL_STYLES[7])
        else:
            ws.write(total_row, 7, "", TOTAL_STYLES[7])
        if inv.tax_total is not None:
            ws.write(total_row, 8, float(cents(inv.tax_total)), TOTAL_STYLES[8])
        else:
            ws.write(total_row, 8, "", TOTAL_STYLES[8])
        if inv.total is not None:
            ws.write(total_row, 9, float(cents(inv.total)), TOTAL_STYLES[9])
        else:
            ws.write(total_row, 9, "", TOTAL_STYLES[9])
        ws.write(total_row, 10, "", TOTAL_STYLES[10])
        ws.write(total_row, 11, "", TOTAL_STYLES[11])
        ws.write(total_row, 12, "", TOTAL_STYLES[12])
        ws.row(total_row).height = TOTAL_HEIGHT
        ws.row(total_row).height_mismatch = 1

        _write_blank_row(ws, blank_row, BLANK_STYLE)
        ws.row(blank_row).height = SIGNATURE_HEIGHT
        ws.row(blank_row).height_mismatch = 1

        ws.write(footer_row, 0, "检验人：", FOOTER_STYLE)
        ws.write_merge(footer_row, footer_row, 3, 4, "仓库负责人：", FOOTER_STYLE)
        ws.write_merge(footer_row, footer_row, 11, 12, "入库经手人：", FOOTER_STYLE)
        ws.row(footer_row).height = SIGNATURE_HEIGHT
        ws.row(footer_row).height_mismatch = 1

        ws.paper_size_code = 286
        ws.portrait = 1
        ws.fit_num_pages = 0
        ws.horz_page_breaks = [(3 + row, 0, 255) for row in range(MAX_DETAIL_ROWS, detail_rows, MAX_DETAIL_ROWS)]
        ws.left_margin = 0.2
        ws.right_margin = 0.2
        ws.top_margin = VERTICAL_MARGIN_IN
        ws.bottom_margin = VERTICAL_MARGIN_IN
        ws.header_str = b""
        ws.footer_str = b""
        ws.print_centered_horz = True
        ws.print_centered_vert = False
        ws.print_headers = False
        ws.print_grid = False
        ws.print_scaling = PRINT_SCALE

    # Close the temporary handle before xlrd and Windows reopen the file.
    temp = tempfile.NamedTemporaryFile(dir=out.parent, prefix=".invoice2rkd-", suffix=".tmp", delete=False)
    temp_path = Path(temp.name)
    try:
        with temp:
            wb.save(temp)
        issues = verify_workbook(str(temp_path), invoices)
        if issues:
            raise ValueError("Excel 自检失败:\n" + "\n".join(issues))
        _publish_workbook(temp_path, out)
    finally:
        temp_path.unlink(missing_ok=True)
    return {"path": str(out), "sheets": len(invoices)}


def _publish_workbook(temp_path, out):
    # Serialize publication across cooperating GUI/CLI processes.
    lock = publication_lock_path(out)
    try:
        handle = lock.open("xb")
    except FileExistsError as exc:
        raise OSError(f"目标正在发布或遗留了发布锁，请核对：{lock}") from exc
    try:
        with handle:
            # Keep the legacy backup argument on write_workbook for caller compatibility.
            # All formal publications, including direct calls, use exclusive creation.
            if os.name == "nt":
                os.rename(temp_path, out)
            else:
                os.link(temp_path, out)

    finally:
        lock.unlink()


def verify_workbook(path: str, invoices: list[Invoice]) -> list[str]:
    issues = []
    try:
        book = xlrd.open_workbook(path, formatting_info=False)
    except Exception as e:
        return [f"无法读回文件: {e}"]
    names = book.sheet_names()
    expected_count = len(invoices)
    actual_count = len(names)
    if actual_count != expected_count:
        direction = "缺少" if actual_count < expected_count else "多出"
        return [f"{direction} {abs(actual_count - expected_count)} 张发票工作表：预期 {expected_count} 张，实际 {actual_count} 张"]
    for idx, inv in enumerate(invoices):
        sheet = book.sheet_by_index(idx)
        total_row = 3 + max(1, len(inv.items))
        if not len(HEADERS) <= sheet.ncols <= len(HEADERS) + len(PRINT_TEXT_FIELDS) or sheet.nrows != total_row + 3:
            issues.append(f"{names[idx]}: 行列数与发票明细不符")
            continue
        if sheet.row_values(2, 0, len(HEADERS)) != HEADERS or sheet.cell_value(total_row, 2) != "合计":
            issues.append(f"{names[idx]}: 表头或合计行位置错误")
            continue
        for row, (item, (_, display)) in enumerate(zip(inv.items, _detail_layout(inv)), 3):
            expected = (
                row - 2, display[1], display[2], item.unit or "",
                item.qty, item.price, item.price_with_tax,
                item.amount, item.tax,
                item.total, inv.arrival_date, inv.stock_date, display[12],
            )
            source_text = {1: item.name or "", 2: item.spec or "", 12: item.remark or ""}
            for col, value in enumerate(expected):
                actual = sheet.cell_value(row, col)
                if col in (7, 8, 9):
                    try:
                        matches = sheet.cell_type(row, col) == xlrd.XL_CELL_NUMBER and cents(actual) == cents(value)
                    except ValueError:
                        matches = False
                elif isinstance(value, (Decimal, float, int)) and isinstance(actual, (float, int)):
                    stored, source = Decimal(str(actual)), Decimal(str(value))
                    tolerance = max(Decimal("1e-12"), abs(source) * Decimal("1e-15"))
                    matches = abs(stored - source) <= tolerance
                elif col in PRINT_TEXT_FIELDS:
                    original_col, _ = PRINT_TEXT_FIELDS[col]
                    original = source_text[col]
                    matches = actual == value and (value == original or (
                        original_col < sheet.ncols and sheet.cell_value(row, original_col) == original
                    ))
                else:
                    matches = actual == ("" if value is None else value)
                if not matches:
                    issues.append(f"{names[idx]}: 第{row + 1}行{HEADERS[col]}与发票不符")
        totals = sheet.row_values(total_row, 7, 10)
        lines = [sheet.row_values(row, 7, 9) for row in range(3, 3 + len(inv.items))]
        issues.extend(f"{names[idx]}: {error}" for error in reconcile_amounts(lines, *totals))
        for col, expected in enumerate((inv.amount_total, inv.tax_total, inv.total), 7):
            actual = sheet.cell_value(total_row, col)
            try:
                matches = sheet.cell_type(total_row, col) == xlrd.XL_CELL_NUMBER and cents(actual) == cents(expected)
            except ValueError:
                matches = False
            if not matches:
                issues.append(f"{names[idx]}: 合计行{HEADERS[col]}与发票不符")
    return issues


def export_pdf_and_check(xls_path: str, pdf_path: str, *, protected_inputs=()) -> tuple[bool, str]:
    try:
        validate_output_paths({"PDF": pdf_path}, [xls_path, *protected_inputs])
    except (ValueError, OSError) as exc:
        return False, str(exc)
    try:
        import win32com.client as win32
    except Exception as e:
        return False, f"未安装 pywin32，跳过 PDF 检查 ({e})"
    xls_abs = os.path.abspath(xls_path)
    pdf_abs = os.path.abspath(pdf_path)
    app = None
    wb = None
    try:
        app = win32.DispatchEx("Excel.Application")
        app.Visible = False
        app.DisplayAlerts = False
        wb = app.Workbooks.Open(xls_abs, ReadOnly=True)
        wb.ExportAsFixedFormat(0, pdf_abs)
        wb.Close(False)
        wb = None
        app.Quit()
        app = None
    except Exception as e:
        try:
            if wb is not None:
                wb.Close(False)
            if app is not None:
                app.Quit()
        except Exception:
            pass
        return False, f"Excel 导出 PDF 失败: {e}"
    try:
        import pypdfium2 as pdfium

        doc = pdfium.PdfDocument(pdf_abs)
        pages = len(doc)
        sizes = []
        bad_page = None
        for i in range(pages):
            page = doc[i]
            try:
                w, h = page.get_size()
                sizes.append((w, h))
                textpage = page.get_textpage()
                try:
                    text = textpage.get_text_range() or ""
                finally:
                    textpage.close()
                if "##" in text:
                    bad_page = i + 1
                    break
            finally:
                page.close()
        doc.close()
        if bad_page is not None:
            return False, (
                f"第{bad_page}页出现 ##/####。通常是当前默认打印机不支持 286 纸型；"
                "请把默认打印机切换为 EPSON LQ-730K 后再检查（xls 已生成，不影响打印设置）"
            )
    except Exception as e:
        return False, f"PDF 检查失败: {e}"
    try:
        book = xlrd.open_workbook(xls_path)
        expected_pages = sum(max(1, math.ceil((sheet.nrows - 6) / MAX_DETAIL_ROWS)) for sheet in book.sheets())
    except Exception:
        expected_pages = None
    if expected_pages is not None and pages != expected_pages:
        return False, f"PDF 页数 {pages} 与预期打印页数 {expected_pages} 不一致"
    for i, (w, h) in enumerate(sizes):
        if not (670 <= w <= 695 and 388 <= h <= 405):
            return False, f"第{i + 1}页尺寸异常: {w:.1f}×{h:.1f} pt"
    return True, f"PDF {pages} 页，页面 {sizes[0][0]:.1f}×{sizes[0][1]:.1f} pt"


def workbook_summary(path: str) -> dict:
    book = xlrd.open_workbook(path, formatting_info=False)
    return {"path": path, "sheets": book.sheet_names()}
