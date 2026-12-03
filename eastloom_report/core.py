"""东织AI / Eastloommind — https://eastloommind.com/.

Fixed business rules and deterministic Decimal aggregation.
"""

from collections import Counter
from datetime import date, timedelta
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP, localcontext
from pathlib import Path
import re

from . import BRAND, __version__
from .xlsx import Cell, InputError, read_workbook


RULES = [
    "数据为固定xlsx子集；订单号、状态及渠道必须是非空文本。空白行忽略；有任一内容的行均校验。",
    "业务日期接受YYYY-MM-DD文本或Excel整数日期序号（含合法科学计数写法），按工作簿1900/1904日期系统换算且不晚于9999-12-31；不接受时间小数或1900-02-29。",
    "金额单位为元；仅接受非负、有限的数值单元格，最多两位小数，零有效、空白或金额文本无效。单笔金额上限999999999999.99元。",
    "订单号为全表唯一键；文本与数值原值去除首尾空白后做保守冲突检查，重复的所有行均排除；数值订单号仍无效，文本前导零保留，不推断不同数值写法相等。",
    "所有行先校验；任一必需字段、日期、金额或状态无效时整行排除，并保留Excel行号。",
    "状态只接受已完成、已取消；校验通过后，先将非目标日期计入其他日期，其余已取消行单独计数，均不计入业绩。",
    "仅汇总目标日校验通过且已完成的订单；毛利=销售额-成本，毛利率=毛利/销售额；销售额为零时不可计算。",
    "金额采用Decimal精确计算并输出两位小数；毛利率为比例小数、保留六位且四舍五入；渠道按首次出现顺序排列。",
    "存在任一异常时仅展示校验通过行小计，非完整经营结果。全部报告默认待人工复核，不自动发送。",
]
MAX_AMOUNT = Decimal("999999999999.99")


def parse_target_date(value: str) -> date:
    if not isinstance(value, str) or not re.fullmatch(r"\d{4}-\d{2}-\d{2}", value):
        raise InputError("目标日期必须为有效的YYYY-MM-DD")
    try:
        return date.fromisoformat(value)
    except ValueError:
        raise InputError("目标日期必须为有效的YYYY-MM-DD") from None


def _text(cell: Cell) -> str | None:
    value = cell.value.strip()
    return value if cell.kind == "text" and value else None


def _conflict_key(cell: Cell) -> str | None:
    value = cell.value.strip()
    return value if cell.kind in {"text", "number"} and value else None


def _numeric(cell: Cell) -> Decimal | None:
    if cell.kind != "number" or not cell.value or len(cell.value) > 100:
        return None
    if not re.fullmatch(r"[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?", cell.value.strip()):
        return None
    try:
        value = Decimal(cell.value)
        return value if value.is_finite() else None
    except InvalidOperation:
        return None


def _business_date(cell: Cell, date1904: bool) -> date | None:
    if cell.kind == "text":
        try:
            return parse_target_date(cell.value.strip())
        except InputError:
            return None
    value = _numeric(cell)
    if value is None:
        return None
    try:
        # Bound the Decimal before int conversion, including large exponents.
        if value < (0 if date1904 else 1) or value > (2957003 if date1904 else 2958465):
            return None
        if value != value.to_integral_value():
            return None
        serial = int(value)
        if serial == 60 and not date1904:
            return None
        base = date(1904, 1, 1) if date1904 else date(1899, 12, 31) if serial < 60 else date(1899, 12, 30)
        return base + timedelta(days=serial)
    except (ValueError, OverflowError, InvalidOperation):
        return None


def _amount(cell: Cell) -> Decimal | None:
    amount = _numeric(cell)
    if amount is None:
        return None
    try:
        if amount < 0 or amount > MAX_AMOUNT:
            return None
        if amount != amount.quantize(Decimal("0.01")):
            return None
        return amount
    except InvalidOperation:
        return None


def _metrics(sales: Decimal, cost: Decimal) -> dict:
    profit = sales - cost
    margin = None if sales == 0 else format((profit / sales).quantize(Decimal("0.000001"), rounding=ROUND_HALF_UP), ".6f")
    return {"sales": format(sales, ".2f"), "cost": format(cost, ".2f"), "gross_profit": format(profit, ".2f"), "gross_margin": margin}


def build_summary(input_path: Path, target_date: str) -> dict:
    """Calculate a reproducible summary, including issues for every excluded row."""
    target = parse_target_date(target_date)
    book = read_workbook(input_path)
    identifiers = Counter(value for row in book.rows if (value := _conflict_key(row.cells[0])) is not None)
    issues = []
    completed = cancelled = other = valid = 0
    groups = {}
    with localcontext() as context:
        context.prec = 40
        sales = cost = Decimal("0.00")
        for row in book.rows:
            ident, day, status, sale, expense, channel = row.cells
            order_id = _text(ident)
            business_date = _business_date(day, book.date1904)
            state = _text(status)
            channel_name = _text(channel)
            amount = _amount(sale)
            cost_amount = _amount(expense)
            reasons = []
            if order_id is None:
                reasons.append("订单号必须为非空文本")
            conflict_key = _conflict_key(ident)
            if conflict_key is not None and identifiers[conflict_key] > 1:
                reasons.append("订单号重复：所有同号行均排除")
            if business_date is None:
                reasons.append("业务日期缺失或无效")
            if state not in {"已完成", "已取消"}:
                reasons.append("状态仅支持已完成或已取消")
            if amount is None:
                reasons.append("销售额必须为非负有限数值，最多两位小数且不超过单笔上限；空白及金额文本无效")
            if cost_amount is None:
                reasons.append("成本必须为非负有限数值，最多两位小数且不超过单笔上限；空白及金额文本无效")
            if channel_name is None:
                reasons.append("渠道必须为非空文本")
            if reasons:
                issues.append({"excel_row": row.excel_row, "order_id": ident.value, "reasons": reasons})
                continue
            valid += 1
            if business_date != target:
                other += 1
            elif state == "已取消":
                cancelled += 1
            else:
                completed += 1
                sales += amount
                cost += cost_amount
                group = groups.setdefault(channel_name, [0, Decimal("0.00"), Decimal("0.00")])
                group[0] += 1
                group[1] += amount
                group[2] += cost_amount
        channels = [{"channel": name, "completed_orders": values[0], **_metrics(values[1], values[2])} for name, values in groups.items()]
        totals = _metrics(sales, cost)
    return {
        "schema_version": 1,
        "brand": dict(BRAND),
        "generator_version": __version__,
        "source": {"filename": book.filename, "sha256": book.sha256},
        "target_date": target.isoformat(),
        "currency": "CNY",
        "review_status": "pending",
        "result_status": "needs_attention" if issues else "clean",
        "result_label": "校验通过行小计，非完整经营结果" if issues else "目标日校验通过的已完成订单汇总",
        "rules": list(RULES),
        "counts": {"input_rows": len(book.rows), "valid_rows": valid, "invalid_rows": len(issues), "completed_orders": completed, "cancelled_rows": cancelled, "other_date_rows": other},
        "totals": totals,
        "channels": channels,
        "issues": issues,
    }
