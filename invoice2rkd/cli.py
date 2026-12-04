from __future__ import annotations

import argparse
import json
import sys
import time
from pathlib import Path

from . import __version__
from .core import (
    Invoice,
    ProcessResult,
    batch_date_errors,
    batch_money_errors,
    collect_input_files,
    learn_from_folder,
    process_inputs,
)
from .output_paths import layout_pdf_path, validate_output_paths
from .batch import Batch
from .dates import confirm, edit_date, prepare_dates, summary
from .money import cents


def default_root(inputs: list[str]) -> str:
    if not inputs:
        base = Path.cwd()
    else:
        p = Path(inputs[0])
        base = p if p.is_dir() else p.parent
    return str(base / "output")


def apply_dates(invoices: list[Invoice], arrival: str, stock: str):
    for inv in invoices:
        if arrival.strip():
            edit_date(inv, "arrival_date", arrival.strip())
        if stock.strip():
            edit_date(inv, "stock_date", stock.strip())


def invoice_to_dict(inv: Invoice) -> dict:
    return {
        "source_file": inv.source_file,
        "page": inv.page,
        "seller": inv.seller,
        "seller_alias": inv.seller_alias,
        "invoice_number": inv.invoice_number,
        "invoice_date": inv.invoice_date,
        "amount_total": inv.amount_total,
        "tax_total": inv.tax_total,
        "total": inv.total,
        "sheet_name": inv.sheet_name,
        "arrival_date": inv.arrival_date,
        "stock_date": inv.stock_date,
        "date_sources": inv.date_sources,
        "estimate_anchor": inv.estimate_anchor,
        "estimates_confirmed": inv.estimates_confirmed,
        "warnings": inv.validate(),
        "items": [
            {
                "index": it.index,
                "name": it.name,
                "spec": it.spec,
                "unit": it.unit,
                "qty": it.qty,
                "price": it.price,
                "price_with_tax": it.price_with_tax,
                "amount": it.amount,
                "tax": it.tax,
                "total": it.total,
                "rate": it.rate,
            }
            for it in inv.items
        ],
    }


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="invoice2rkd",
        description="扫描发票 PDF/图片 -> 入库单 Excel",
    )
    p.add_argument("--input", "-i", nargs="*", default=[], help="PDF/图片文件或文件夹")
    p.add_argument("--output-root", help="批次输出根目录")
    p.add_argument("--resume-job", help="按批次 ID 恢复本地草稿")
    p.add_argument("--batch-name", help="批次显示名称")
    p.add_argument("--accept-generated-estimates", action="store_true", help="确认本批系统估算日期")
    p.add_argument("--out", "-o", default="", help="兼容参数，使用此路径的父目录作为批次根目录")
    p.add_argument("--year", type=int, default=time.localtime().tm_year)
    p.add_argument("--month", type=int, default=time.localtime().tm_mon)
    p.add_argument("--arrival-date", default="", help="到货时间 YYYY.MM.DD，正式导出必填")
    p.add_argument("--stock-date", default="", help="入库时间 YYYY.MM.DD，正式导出必填")
    p.add_argument("--recursive", "-r", action="store_true", help="递归扫描子目录")
    p.add_argument("--dpi", type=int, default=300)
    p.add_argument(
        "--mode",
        choices=("auto", "text", "ocr"),
        default="auto",
        help="识别模式：auto=电子票优先文字层、失败回退OCR（默认）；text=强制文字层；ocr=强制OCR",
    )
    p.add_argument("--json", nargs="?", const=True, default="", help="在版本目录生成 JSON；可省略旧版路径参数")
    p.add_argument("--learn", default="", help="从历史入库单文件夹学习供应商/项目/单位")
    p.add_argument("--verify-pdf", action="store_true", help="用 Excel 导出 PDF 并检查版式")
    p.add_argument("--quiet", "-q", action="store_true")
    p.add_argument("--gui", action="store_true", help="启动图形界面")
    p.add_argument("--version", action="version", version=f"invoice2rkd {__version__}")
    return p


def main(argv=None) -> int:
    args = build_parser().parse_args(argv)
    if args.learn:
        rows, aliases, logs = learn_from_folder(args.learn)
        for line in logs:
            print(line)
        print(f"已学习 {rows} 条项目记录、{aliases} 个供应商别名")
        return 0
    if args.gui or (not args.input and not args.resume_job):
        from .gui import launch

        launch(initial_inputs=args.input)
        return 0

    try:
        if args.resume_job and args.input:
            raise ValueError("恢复已有批次时不能同时导入新文件")
        out = args.out
        root = args.output_root or (str(Path(out).parent) if args.out else default_root(args.input))
        legacy = {"XLS": out, "JSON": args.json if isinstance(args.json, str) else "",
                  "PDF": layout_pdf_path(out) if args.verify_pdf and out else None}
        files = collect_input_files(args.input, args.recursive)
        validate_output_paths(legacy, [*args.input, *files])
        batch = Batch.load(args.resume_job) if args.resume_job else Batch.create()
        print(f"批次 ID {batch.job_id}")
        if args.batch_name:
            batch.name = args.batch_name
        if args.resume_job:
            if not args.output_root and not args.out:
                root = Path(batch.output_dir).parent if batch.output_dir else batch.preferred_root or root
        else:
            batch.result = process_inputs(files, dpi=args.dpi, mode=args.mode,
                progress=None if args.quiet else (lambda msg, cur, total: print(f"[{cur}/{total}] {msg}")))
        batch.preferred_root = str(Path(root).resolve())
        result = batch.result
        validate_output_paths(legacy, [*result.input_files, *(i.source_file for i in result.invoices)])
        apply_dates(result.invoices, args.arrival_date, args.stock_date)
        for inv in result.invoices:
            prepare_dates(inv)
        batch.save()
    except (OSError, ValueError) as exc:
        print(f"批次失败: {exc}", file=sys.stderr)
        return 1
    if not result.invoices:
        print("没有识别到可用发票")
        for s in result.skipped:
            print(f"  跳过 {Path(s['file']).name} 第{s['page']}页: {s['reason']}")
        return 1

    errors = batch_date_errors(result.invoices, require_confirmation=False)
    if errors:
        print("\n".join(errors), file=sys.stderr)
        return 1
    estimates = summary(result.invoices)
    if estimates:
        print(estimates)
        accepted = args.accept_generated_estimates
        if not accepted and sys.stdin.isatty():
            try:
                accepted = input("确认以上系统估算日期？[y/N] ").strip().lower() in ("y", "yes")
            except EOFError:
                accepted = False
        if not accepted:
            print("估算未确认。请用 --resume-job 恢复，核对后指定 --accept-generated-estimates。", file=sys.stderr)
            return 1
        try:
            confirm(result.invoices)
            batch.save()
        except (ValueError, OSError) as exc:
            print(str(exc), file=sys.stderr)
            return 1
    errors = batch_date_errors(result.invoices) + batch_money_errors(result.invoices)
    if errors:
        print("\n".join(errors), file=sys.stderr)
        return 1
    try:
        data = {"invoices": [invoice_to_dict(i) for i in result.invoices],
                "skipped": result.skipped, "logs": result.logs} if args.json else None
        out = batch.publish(root, json_data=data, check_pdf=args.verify_pdf)
    except (OSError, ValueError) as exc:
        print(f"生成失败: {exc}", file=sys.stderr)
        return 1

    print(f"输出文件: {out}")
    print(f"工作表: {len(result.invoices)} 张")
    for inv in result.invoices:
        print(
            f"  {inv.sheet_name} | {inv.seller} | {inv.invoice_number} | "
            f"{cents(inv.total):.2f} | {len(inv.items)} 项"
        )
        for w in inv.validate():
            print(f"    警告: {w}")
    for s in result.skipped:
        print(f"  跳过 {Path(s['file']).name} 第{s['page']}页: {s['reason']}")
    print("自检: 金额/税金/价税合计核对通过")

    return 0 if not result.skipped else 1
