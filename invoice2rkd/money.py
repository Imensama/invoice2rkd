"""RMB amounts on the finance form. Round each monetary cell before summing."""
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP


def cents(value):
    try:
        number = Decimal(str(value))
        if number.is_finite():
            return number.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    except InvalidOperation:
        pass
    raise ValueError("缺失或无效的金额")


def calculated_tax(amount, rate):
    try:
        return cents(Decimal(str(amount)) * Decimal(str(rate)))
    except InvalidOperation as exc:
        raise ValueError("无效的金额或税率") from exc


def reconcile_amounts(lines, amount_total, tax_total, total):
    errors = []

    def required(value, label):
        try:
            return cents(value)
        except ValueError:
            errors.append(f"{label}缺失或无效")
            return None

    amount = required(amount_total, "发票金额")
    tax = required(tax_total, "发票税额")
    gross = required(total, "价税合计")
    line_amount = Decimal(0)
    line_tax = Decimal(0)
    if not lines:
        errors.append("缺少发票明细")
    for index, (a, t) in enumerate(lines, 1):
        a = required(a, f"第{index}行金额")
        t = required(t, f"第{index}行税额")
        if a is not None:
            line_amount += a
        if t is not None:
            line_tax += t
    if errors:
        return errors
    if line_amount != amount:
        errors.append(f"明细金额之和 {line_amount:.2f} ≠ 发票金额 {amount:.2f}")
    if line_tax != tax:
        errors.append(f"明细税额之和 {line_tax:.2f} ≠ 发票税额 {tax:.2f}")
    if amount + tax != gross:
        errors.append(f"发票金额加税额 {amount + tax:.2f} ≠ 价税合计 {gross:.2f}")
    return errors
