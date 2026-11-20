
"""IN06: preliminary inventory accounting support; provision review pending."""
from pathlib import Path
from decimal import Decimal
from collections import defaultdict
import re

from core.in_common import (
    cutoff_from, companies_from, _in_billing__render,
)

CONTROL_ID = "IN_006"

MAPPING = {
    "1106010002": "Materials and equipment",
    "1106010005": "Materials and equipment",
    "1106010004": "Goods in transit / unregistered",
    "1106010013": "Goods in transit / unregistered",
    "1106010199": "Cutoff adjustment",
    "1106010009": "Spare parts provision",
    "1106030001": "Inventory provision",
    "1106030002": "Scrap provision",
}

def parse_balance(content, cutoff):
    periods = set(re.findall(
        r"Carryforward\s+Periods\s+(\d+)\s*-\s*(\d+)\s+(\d{4})"
        r"\s+Reporting\s+Periods\s+(\d+)\s*-\s*(\d+)\s+(\d{4})",
        content, re.I,
    ))
    expected = (0, 0, cutoff.year, 1, cutoff.month, cutoff.year)
    if not periods or any(tuple(map(int, p)) != expected for p in periods):
        raise ValueError("IN06: source periods differ from configured cutoff")

    ledgers = set(re.findall(r"\bLedger\s+([A-Za-z0-9]+)", content))
    if ledgers != {"0L"}:
        raise ValueError(f"IN06: expected ledger 0L; observed {ledgers}")

    amount = r"[+-]?(?:\d{1,3}(?:\.\d{3})+|\d+),\d{2}-?"
    trailing = re.compile(
        r"(?<!\S)" + r"\s+".join(
            "(" + amount + ")" for _ in range(5)
        ) + r"\s*$"
    )

    def number(value):
        negative = value.endswith("-")
        value = value.rstrip("-").replace(".", "").replace(",", ".")
        result = Decimal(value)
        return -result if negative else result

    records, totals = {}, []
    for line_number, original in enumerate(content.splitlines(), 1):
        line = original.replace("\u00a0", " ").strip().strip("|").strip()
        detail = re.match(r"^(\d{4})\s+(\d{10})\s+", line)
        subtotal = re.match(r"^\*\s+0030\s+BRL\b", line)
        if not detail and not subtotal:
            continue

        match = trailing.search(line)
        if not match:
            raise ValueError(f"IN06 line {line_number}: invalid amounts")
        values = tuple(number(value) for value in match.groups())
        carry, previous, debit, credit, balance = values
        if carry + previous + debit - credit != balance:
            raise ValueError(f"IN06 line {line_number}: balance formula mismatch")

        if subtotal:
            totals.append(values)
            continue

        company, account = detail.groups()
        if company != "0030" or account not in MAPPING:
            raise ValueError(f"IN06 line {line_number}: account/company outside mapping")
        prefix = line[detail.end():match.start()]
        if not re.search(r"\bBRL\b", prefix):
            raise ValueError(f"IN06 line {line_number}: currency not identified")
        if account in records:
            raise ValueError(f"IN06: repeated account {account}; check source granularity")
        records[account] = (values, line_number)

    if set(records) != set(MAPPING):
        raise ValueError(
            f"IN06: missing accounts {sorted(set(MAPPING) - set(records))}"
        )
    calculated = tuple(
        sum((values[i] for values, line in records.values()), Decimal(0))
        for i in range(5)
    )
    if not totals or any(total != calculated for total in totals):
        raise ValueError("IN06: account totals do not reconcile to SAP subtotal")
    return records, calculated


def run_in_006(context):
    cutoff = cutoff_from(context["module"])
    scope = companies_from(context["module"].get("companies"))
    summaries, details = [], []

    if scope is not None and "0030" not in scope:
        companies = sorted(scope)
    else:
        companies = ["0030"]
        filename = f"LBR IN_GL_BALANCES_0030_{cutoff:%Y%m%d}.txt"
        paths = [
            path for path in Path(context["input_folder"]).rglob("*")
            if path.is_file() and path.name.lower() == filename.lower()
        ]
        if len(paths) != 1:
            raise ValueError(f"IN06: expected one {filename}; found {len(paths)}")
        path = paths[0]
        raw = path.read_bytes()
        if raw.startswith((b"\xff\xfe", b"\xfe\xff")):
            content = raw.decode("utf-16")
        elif b"\x00" in raw:
            raise ValueError("IN06: unsupported text encoding")
        else:
            try:
                content = raw.decode("utf-8-sig")
            except UnicodeDecodeError:
                content = raw.decode("cp1252")

        records, total = parse_balance(content, cutoff)
        components = defaultdict(Decimal)
        for account in sorted(records):
            values, line = records[account]
            components[MAPPING[account]] += values[4]
            details.append([
                "ACCOUNTING SOURCE VALIDATED - REVIEW PENDING",
                "0030", account, MAPPING[account], "BRL",
                *values, cutoff.isoformat(), "0L",
                str(path.relative_to(Path(context["input_folder"]))), line,
            ])
        for component, balance in components.items():
            summaries.append([
                "0030", component, balance, "BRL",
                "PENDING CLIENT SUPPORT / PROVISION RECALCULATION",
                cutoff.isoformat(), "0L",
            ])
        summaries.append([
            "0030", "NET ACCOUNTING INVENTORY", total[4], "BRL",
            "PENDING CLIENT SUPPORT / PROVISION RECALCULATION",
            cutoff.isoformat(), "0L",
        ])
        print("IN06 input:", path, flush=True)
        print("IN06 accounting net:", total[4], "BRL", flush=True)
        print("IN06 source formulas and SAP subtotal: OK", flush=True)
        if scope is not None:
            companies = sorted(scope)

    for company in companies:
        if company != "0030":
            summaries.append([
                company, "ACCOUNT MAPPING / SOURCE REQUIRED", None, "",
                "PENDING - COMPANY NOT IMPLEMENTED",
                cutoff.isoformat(), "",
            ])

    if scope is None:
        summaries.append([
            "ALL", "COVERAGE OUTSIDE 0030", None, "",
            "PENDING - ONLY 0030 ACCOUNT MAPPING IMPLEMENTED",
            cutoff.isoformat(), "",
        ])

    if not details:
        details = [[
            "No accounting detail: configured companies have no implemented mapping."
        ]]

    print(
        "IN06 REPORT NOTE: preliminary accounting support only. "
        "Mapping, calendar fiscal year, BRL and ledger 0L confirmed for 0030. "
        "Client reconciliation and material provision recalculation remain pending.",
        flush=True,
    )
    headers = [
        "Company", "Component", "Accounting Balance", "Currency",
        "Review Status", "Cutoff", "Ledger",
    ]
    detail_headers = [
        "Status", "Company", "G/L Account", "Component", "Currency",
        "Balance Carryforward", "Previous Periods Balance",
        "Reporting Debit", "Reporting Credit", "Accumulated Balance",
        "Cutoff", "Ledger", "Source File", "Source Line",
    ]
    output = _in_billing__render(context, cutoff, [
        ("IN06", headers, iter(summaries), len(headers), lambda: []),
        ("IN06_Detail", detail_headers, iter(details), 11, lambda: []),
    ])
    print("IN06 output:", output, flush=True)
    print(
        "IN06 execution completed; audit evaluation remains PENDING. "
        "Runner OK indicates execution, not validation of provision adequacy.",
        flush=True,
    )
    return output
