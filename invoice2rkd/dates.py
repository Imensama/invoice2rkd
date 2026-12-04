"""Invoice date editing and the D-015 confirmation gate."""
import random
import re
from datetime import date, timedelta


def calendar_date(text):
    match = re.fullmatch(r"([0-9]{4})([./-])([0-9]{1,2})\2([0-9]{1,2})", text)
    if match:
        try:
            return date(int(match[1]), int(match[3]), int(match[4]))
        except ValueError:
            pass
    return None


def edit_date(inv, field, value):
    if getattr(inv, field) == value:
        return
    setattr(inv, field, value)
    if value:
        inv.date_sources[field] = "manual"
    else:
        inv.date_sources.pop(field, None)
    inv.estimates_confirmed = False


def prepare_dates(inv, randint=None):
    anchor = calendar_date(inv.invoice_date)
    if inv.estimate_anchor != inv.invoice_date:
        for field in ("arrival_date", "stock_date"):
            if inv.date_sources.get(field) == "generated":
                setattr(inv, field, "")
                inv.date_sources.pop(field)
        inv.estimate_anchor = ""
        inv.estimates_confirmed = False
    if (not anchor or inv.date_sources.get("invoice_date") not in ("manual", "recognized")
            or inv.arrival_date or inv.stock_date):
        return
    draw = randint or random.randint
    try:
        stock = anchor - timedelta(days=draw(1, 5))
        arrival = stock - timedelta(days=draw(1, 2))
    except OverflowError:
        return
    inv.arrival_date = arrival.isoformat().replace("-", ".")
    inv.stock_date = stock.isoformat().replace("-", ".")
    inv.date_sources.update(arrival_date="generated", stock_date="generated")
    inv.estimate_anchor = inv.invoice_date
    inv.estimates_confirmed = False


def pending(inv):
    return "generated" in inv.date_sources.values() and (
        not inv.estimates_confirmed or tuple(inv.confirmed_values) != (inv.invoice_date, inv.stock_date, inv.arrival_date))


def summary(invoices):
    return "\n".join(f"{i}. {v.invoice_number or v.seller}  开票 {v.invoice_date}  "
                     f"入库 {v.stock_date} ({v.date_sources.get('stock_date', 'manual')})  "
                     f"到货 {v.arrival_date} ({v.date_sources.get('arrival_date', 'manual')})"
                     for i, v in enumerate(invoices, 1) if pending(v))


def confirm(invoices):
    for inv in invoices:
        if pending(inv):
            if inv.estimate_anchor != inv.invoice_date or inv.date_errors(require_confirmation=False):
                raise ValueError("估算日期无效，请核对原票")
    for inv in invoices:
        if pending(inv):
            inv.confirmed_values = (inv.invoice_date, inv.stock_date, inv.arrival_date)
            inv.estimates_confirmed = True
