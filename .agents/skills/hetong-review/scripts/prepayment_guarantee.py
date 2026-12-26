"""Decimal-only, read-only prepayment and guarantee balance checks.

The input is deliberately an event ledger rather than a contract interpreter.
Every amount and relationship used in the calculation must be supplied by the
caller.  In particular, a guarantee is never allocated to a prepayment unless
an explicit ``coverage`` row says so.
"""
from __future__ import annotations

import re
from decimal import Decimal, DecimalException, Inexact, InvalidOperation, ROUND_HALF_UP, localcontext
from typing import Any


PREPAYMENT_EVENT_TYPES = {"payment", "offset", "refund", "compensation"}
GUARANTEE_EVENT_TYPES = {"issued", "actual_reduction", "claim_payout", "expired"}
PREPAYMENT_REDUCTION_TYPES = {"offset", "refund", "compensation"}
GUARANTEE_REDUCTION_TYPES = {"actual_reduction", "claim_payout", "expired"}


def decimal_amount(raw: Any, label: str) -> Decimal:
    """Parse a finite, non-negative Decimal amount with a useful error."""
    if isinstance(raw, bool) or raw is None:
        raise ValueError(f"{label} 缺少或不是合法有限金额")
    text = str(raw).strip()
    plain = r"[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?"
    grouped = r"[+-]?\d{1,3}(?:,\d{3})+(?:\.\d+)?"
    if not (re.fullmatch(plain, text) or re.fullmatch(grouped, text)):
        raise ValueError(f"{label} 不是合法有限金额：{raw}")
    try:
        value = Decimal(text.replace(",", ""))
    except (InvalidOperation, ValueError) as exc:
        raise ValueError(f"{label} 不是合法有限金额：{raw}") from exc
    if not value.is_finite():
        raise ValueError(f"{label} 必须是有限金额：{raw}")
    if value.adjusted() > 40 or value.as_tuple().exponent < -18:
        raise ValueError(f"{label} 金额超出支持精度，请核实单位及小数位")
    if value < 0:
        raise ValueError(f"{label} 不得为负数：{raw}")
    return value


def _object(value: Any, label: str) -> dict[str, Any]:
    if not isinstance(value, dict):
        raise ValueError(f"{label} 必须是对象")
    return value


def _non_empty_id(value: Any, label: str) -> str:
    if not isinstance(value, str) or not value.strip():
        raise ValueError(f"{label} 缺少非空字符串 ID")
    return value.strip()


def _list(value: Any, label: str, *, allow_empty: bool = False) -> list[Any]:
    if not isinstance(value, list) or (not allow_empty and not value):
        suffix = "（可为空）" if allow_empty else "且不得为空"
        raise ValueError(f"{label} 必须是数组{suffix}")
    return value


def _scope_ids(scope: dict[str, Any], key: str) -> list[str]:
    raw = _list(scope.get(key), f"scope.{key}", allow_empty=(key == "guarantee_ids"))
    ids = [_non_empty_id(value, f"scope.{key}[{index}]") for index, value in enumerate(raw, 1)]
    if len(ids) != len(set(ids)):
        raise ValueError(f"scope.{key} 含重复 ID")
    return ids


def _event(event: Any, label: str, allowed: set[str]) -> tuple[str, str, Decimal]:
    obj = _object(event, label)
    event_id = _non_empty_id(obj.get("id"), f"{label}.id")
    event_type = obj.get("type")
    if not isinstance(event_type, str) or event_type not in allowed:
        choices = ", ".join(sorted(allowed))
        raise ValueError(f"{label}.type 必须为 {choices}")
    if "amount" not in obj:
        raise ValueError(f"{label}.amount 缺失")
    return event_id, event_type, decimal_amount(obj["amount"], f"{label}.amount")


def _format(value: Decimal, places: int) -> str:
    if not 0 <= places <= 6:
        raise ValueError("小数位数须在 0–6 之间")
    quantum = Decimal(1).scaleb(-places)
    try:
        rounded = value.quantize(quantum, rounding=ROUND_HALF_UP)
    except (InvalidOperation, ValueError, OverflowError) as exc:
        raise ValueError("金额超出可格式化的 Decimal 精度范围") from exc
    # Do not display a non-zero balance/gap as zero merely because the chosen
    # display precision is coarser. Ordinary values retain ROUND_HALF_UP.
    if rounded == 0 and value != 0:
        return str(value)
    return str(rounded)


def _format_row(row: dict[str, Any], places: int) -> dict[str, Any]:
    result: dict[str, Any] = {}
    for key, value in row.items():
        if isinstance(value, Decimal):
            result[key] = _format(value, places)
        elif isinstance(value, list):
            result[key] = [_format_row(x, places) if isinstance(x, dict) else x for x in value]
        elif isinstance(value, dict):
            result[key] = _format_row(value, places)
        else:
            result[key] = value
    return result


def check_ledger(data: dict[str, Any], places: int = 2) -> dict[str, Any]:
    """Validate and calculate one explicitly scoped ledger.

    ``principal`` is the declared paid principal for one batch.  Its payment
    events must add exactly to it.  ``coverage`` is an explicit allocation,
    not an inferred relationship; no guarantee balance is allocated by the
    tool on the caller's behalf.
    """
    with localcontext() as ctx:
        ctx.prec = 72
        ctx.traps[Inexact] = True
        try:
            result = _calculate(data)
        except DecimalException as exc:
            raise ValueError("台账运算超出支持精度") from exc
        ctx.traps[Inexact] = False
        return _format_row(result, places)


def _calculate(data: dict[str, Any]) -> dict[str, Any]:
    _object(data, "台账")
    scope = _object(data.get("scope"), "scope")
    prepayment_ids = _scope_ids(scope, "prepayment_ids")
    guarantee_ids = _scope_ids(scope, "guarantee_ids")
    currency = _non_empty_id(scope.get("currency"), "scope.currency")
    unit = _non_empty_id(scope.get("unit"), "scope.unit")

    prepayments = _list(data.get("prepayments"), "prepayments")
    guarantees = _list(data.get("guarantees"), "guarantees", allow_empty=True)
    if "coverage" not in data:
        raise ValueError("coverage 缺失；须明确给出覆盖映射（无覆盖时传空数组）")
    coverage_rows = _list(data["coverage"], "coverage", allow_empty=True)

    prepayment_calculated = {}
    guarantee_calculated = {}
    record_ids: set[str] = set()
    event_ids: set[str] = set()

    def check_unit(row, label):
        for key, expected in (("currency", currency), ("unit", unit)):
            if key in row and row[key] != expected:
                raise ValueError(f"{label} 的 {key} 与 scope 不一致")

    def register_record(record, label):
        obj = _object(record, label)
        record_id = _non_empty_id(obj.get("id"), f"{label}.id")
        if record_id in record_ids or record_id in event_ids:
            raise ValueError(f"重复记录 ID：{record_id}")
        record_ids.add(record_id)
        return record_id, obj

    def parse_events(record, label, allowed):
        check_unit(record, label)
        events = _list(record.get("events"), f"{label}.events")
        parsed = []
        for index, event in enumerate(events, 1):
            location = f"{label}.events[{index}]"
            event_id, event_type, amount = _event(event, location, allowed)
            check_unit(event, location)
            if event_id in event_ids or event_id in record_ids:
                raise ValueError(f"重复事件 ID：{event_id}")
            event_ids.add(event_id)
            parsed.append((event_id, event_type, amount))
        return parsed

    for index, item in enumerate(prepayments, 1):
        record_id, obj = register_record(item, f"prepayments[{index}]")
        if record_id not in prepayment_ids:
            continue
        principal = decimal_amount(obj.get("principal"), f"预付款 {record_id}.principal")
        parsed = parse_events(obj, f"预付款 {record_id}", PREPAYMENT_EVENT_TYPES)
        payment_total = sum((amount for _, event_type, amount in parsed if event_type == "payment"), Decimal(0))
        if payment_total != principal:
            raise ValueError(f"预付款 {record_id} 的 payment 合计须等于 principal（{payment_total} != {principal}）")
        running = Decimal(0)
        totals = {event_type: Decimal(0) for event_type in PREPAYMENT_REDUCTION_TYPES}
        event_rows = []
        for event_id, event_type, amount in parsed:
            if event_type == "payment":
                running += amount
            else:
                if amount > running:
                    raise ValueError(f"预付款 {record_id} 的 {event_type} 超过未冲本金")
                running -= amount
                totals[event_type] += amount
            event_rows.append({"id": event_id, "type": event_type, "amount": amount, "remaining_after": running})
        prepayment_calculated[record_id] = {
            "id": record_id,
            "principal": principal,
            "payment_total": payment_total,
            "offset_total": totals["offset"],
            "refund_total": totals["refund"],
            "compensation_total": totals["compensation"],
            "total_reduced": principal - running,
            "unoffset_principal": running,
            "events": event_rows,
        }

    for index, item in enumerate(guarantees, 1):
        record_id, obj = register_record(item, f"guarantees[{index}]")
        if record_id not in guarantee_ids:
            continue
        parsed = parse_events(obj, f"保函 {record_id}", GUARANTEE_EVENT_TYPES)
        issued_events = [item for item in parsed if item[1] == "issued"]
        if len(issued_events) != 1:
            raise ValueError(f"保函 {record_id} 必须有且仅有一个 issued 事件")
        expired_events = [item for item in parsed if item[1] == "expired"]
        if len(expired_events) > 1:
            raise ValueError(f"保函 {record_id} 的 expired 事件不得重复")
        if expired_events and parsed[-1][1] != "expired":
            raise ValueError(f"保函 {record_id} 到期后不得再有其他事件")
        issued = issued_events[0][2]
        if parsed[0][1] != "issued":
            raise ValueError(f"保函 {record_id} 必须先开立再减额")
        running = issued
        totals = {event_type: Decimal(0) for event_type in GUARANTEE_REDUCTION_TYPES}
        event_rows = []
        for event_id, event_type, amount in parsed:
            if event_type in GUARANTEE_REDUCTION_TYPES:
                if event_type == "expired" and amount != running:
                    raise ValueError(f"保函 {record_id} 的 expired 必须一次性核销全部剩余余额")
                if amount > running:
                    raise ValueError(f"保函 {record_id} 的 {event_type} 超过可用余额")
                running -= amount
                totals[event_type] += amount
            event_rows.append({"id": event_id, "type": event_type, "amount": amount, "balance_after": running})
        guarantee_calculated[record_id] = {
            "id": record_id,
            "issued": issued,
            "actual_reduction": totals["actual_reduction"],
            "claim_payout": totals["claim_payout"],
            "expired_reduction": totals["expired"],
            "total_reduced": issued - running,
            "balance": running,
            "status": "expired" if expired_events else "issued",
            "events": event_rows,
        }

    missing_prepayments = [item_id for item_id in prepayment_ids if item_id not in prepayment_calculated]
    missing_guarantees = [item_id for item_id in guarantee_ids if item_id not in guarantee_calculated]
    if missing_prepayments:
        raise ValueError(f"scope.prepayment_ids 找不到记录：{', '.join(missing_prepayments)}")
    if missing_guarantees:
        raise ValueError(f"scope.guarantee_ids 找不到记录：{', '.join(missing_guarantees)}")

    coverage_by_pre: dict[str, Decimal] = {item_id: Decimal(0) for item_id in prepayment_ids}
    coverage_by_guarantee: dict[str, Decimal] = {item_id: Decimal(0) for item_id in guarantee_ids}
    coverage_result = []
    coverage_pairs: set[tuple[str, str]] = set()
    coverage_ids: set[str] = set()
    for index, item in enumerate(coverage_rows, 1):
        obj = _object(item, f"coverage[{index}]")
        coverage_id = _non_empty_id(obj.get("id"), f"coverage[{index}].id")
        if coverage_id in record_ids or coverage_id in event_ids or coverage_id in coverage_ids:
            raise ValueError(f"重复 coverage ID：{coverage_id}")
        coverage_ids.add(coverage_id)
        prepayment_id = _non_empty_id(obj.get("prepayment_id"), f"coverage {coverage_id}.prepayment_id")
        guarantee_id = _non_empty_id(obj.get("guarantee_id"), f"coverage {coverage_id}.guarantee_id")
        if prepayment_id not in prepayment_ids:
            raise ValueError(f"coverage {coverage_id} 的 prepayment_id 不在明确范围内：{prepayment_id}")
        if guarantee_id not in guarantee_ids:
            raise ValueError(f"coverage {coverage_id} 的 guarantee_id 不在明确范围内：{guarantee_id}")
        pair = (prepayment_id, guarantee_id)
        if pair in coverage_pairs:
            raise ValueError(f"重复跨函覆盖映射：{prepayment_id} ↔ {guarantee_id}")
        coverage_pairs.add(pair)
        check_unit(obj, f"coverage {coverage_id}")
        if "amount" not in obj:
            raise ValueError(f"coverage {coverage_id}.amount 缺失")
        amount = decimal_amount(obj["amount"], f"coverage {coverage_id}.amount")
        coverage_by_pre[prepayment_id] += amount
        coverage_by_guarantee[guarantee_id] += amount
        coverage_result.append({"id": coverage_id, "prepayment_id": prepayment_id, "guarantee_id": guarantee_id, "amount": amount})

    for item_id in prepayment_ids:
        unoffset = prepayment_calculated[item_id]["unoffset_principal"]
        if coverage_by_pre[item_id] > unoffset:
            raise ValueError(f"预付款 {item_id} 的明确覆盖额超过未冲本金")
    for item_id in guarantee_ids:
        balance = guarantee_calculated[item_id]["balance"]
        if coverage_by_guarantee[item_id] > balance:
            raise ValueError(f"保函 {item_id} 的明确分配覆盖额超过余额")

    prepayment_result = []
    for item_id in prepayment_ids:
        row = dict(prepayment_calculated[item_id])
        row["coverage"] = coverage_by_pre[item_id]
        row["gap"] = row["unoffset_principal"] - row["coverage"]
        prepayment_result.append(row)
    guarantee_result = []
    for item_id in guarantee_ids:
        row = dict(guarantee_calculated[item_id])
        row["allocated_coverage"] = coverage_by_guarantee[item_id]
        row["unallocated_balance"] = row["balance"] - row["allocated_coverage"]
        guarantee_result.append(row)

    total_unoffset = sum((row["unoffset_principal"] for row in prepayment_result), Decimal(0))
    total_coverage = sum(coverage_by_pre.values(), Decimal(0))
    total_gap = sum((row["gap"] for row in prepayment_result), Decimal(0))
    total_guarantee_balance = sum((row["balance"] for row in guarantee_result), Decimal(0))
    result = {
        "schema_version": 1,
        "scope": {
            "prepayment_ids": prepayment_ids,
            "guarantee_ids": guarantee_ids,
            "currency": currency,
            "unit": unit,
        },
        "prepayments": prepayment_result,
        "guarantees": guarantee_result,
        "coverage": coverage_result,
        "totals": {
            "unoffset_principal": total_unoffset,
            "coverage": total_coverage,
            "gap": total_gap,
            "guarantee_balance": total_guarantee_balance,
        },
        "note": "仅按明确输入的事件和 coverage 映射复算；payment 不等于 offset，验收不等于 offset，claim_payout 不自动生成 compensation，expired 必须作为最后事件一次性核销全部剩余余额，不推定跨函通用或银行承诺。",
    }
    return result
