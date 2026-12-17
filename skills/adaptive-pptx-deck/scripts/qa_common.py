#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""统一四态 QA 检查结果与交付汇总工具。

供 ``inspect_deck.py``、``morph_audit.py`` 与 ``render_qa.py`` 共用，确保
``PASS / FAIL / INCOMPLETE / EXEMPT`` 语义、``requiredMissing`` 与 ``deliverable``
判定口径完全一致。
"""
from __future__ import annotations

PASS = "PASS"
FAIL = "FAIL"
INCOMPLETE = "INCOMPLETE"
EXEMPT = "EXEMPT"
VALID_STATUSES = (PASS, FAIL, INCOMPLETE, EXEMPT)
REPORT_SCHEMA = "adaptive-pptx.qa/v1"


def make_check(
    name: str,
    status: str,
    detail: str,
    *,
    required: bool = True,
    exempt_reason: str | None = None,
) -> dict:
    if status not in VALID_STATUSES:
        raise ValueError(f"非法检查状态：{status!r}")
    if status == EXEMPT and not (exempt_reason and str(exempt_reason).strip()):
        raise ValueError(f"检查项 {name} 记 EXEMPT 必须填写 exempt_reason")
    return {
        "name": name,
        "status": status,
        "ok": status in (PASS, EXEMPT),
        "required": bool(required),
        "detail": str(detail),
        "exemptReason": str(exempt_reason).strip() if exempt_reason else None,
    }


def add_bool_check(
    checks: list[dict],
    name: str,
    ok: bool,
    detail: str,
    *,
    required: bool = True,
) -> dict:
    item = make_check(name, PASS if ok else FAIL, detail, required=required)
    checks.append(item)
    return item


def add_status_check(
    checks: list[dict],
    name: str,
    status: str,
    detail: str,
    *,
    required: bool = True,
    exempt_reason: str | None = None,
) -> dict:
    item = make_check(name, status, detail, required=required, exempt_reason=exempt_reason)
    checks.append(item)
    return item


def summarize_checks(checks: list[dict]) -> dict:
    """按统一四态口径汇总检查列表。"""
    passed = sum(1 for c in checks if c.get("status") == PASS)
    failed = sum(1 for c in checks if c.get("status") == FAIL)
    incomplete = sum(1 for c in checks if c.get("status") == INCOMPLETE)
    exempt = sum(1 for c in checks if c.get("status") == EXEMPT)
    required_missing = [
        c["name"] for c in checks
        if c.get("required", True) and c.get("status") == INCOMPLETE
    ]
    deliverable = (failed == 0) and (len(required_missing) == 0)
    if failed > 0:
        overall = FAIL
    elif required_missing or incomplete > 0:
        overall = INCOMPLETE
    else:
        overall = PASS
    return {
        "schema": REPORT_SCHEMA,
        "status": overall,
        "passed": passed,
        "failed": failed,
        "incomplete": incomplete,
        "exempt": exempt,
        "requiredMissing": required_missing,
        "deliverable": deliverable,
    }
