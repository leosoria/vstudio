from collections import Counter, defaultdict
from datetime import datetime, time
from pathlib import Path
from tempfile import NamedTemporaryFile
import re

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

from core.ap_common import sap_date, text


INVOICE = {
    0: "CoCd", 1: "Doc. No.", 2: "Year", 3: "InvItem",
    7: "Pstng Date", 16: "Purch.Doc.", 17: "Item",
}
IV = {
    0: "CoCd", 1: "Purch.Doc.", 2: "Item", 4: "Tr./ev.type", 5: "HCt",
    6: "Mat. Doc.", 7: "MatYr", 8: "Item", 9: "Pstng Date",
    18: "Ref. Doc.", 19: "FYrRef", 20: "RfIt", 21: "Entry Dte",
    22: "Time", 25: "GR-IV",
}
SES = {i: IV[i] for i in (0, 1, 2, 4, 5, 6, 9, 18, 19, 21, 22)}
GR = {
    0: "Purch.Doc.", 1: "Item", 2: "Mat. Doc.", 3: "MatYr", 4: "Item",
    5: "Pstng Date", 6: "Tr./ev.type", 7: "HCt", 8: "MvT",
    9: "Quantity", 10: "OUn", 11: "D/C", 22: "Entry Dte",
    23: "Time", 24: "CoCd",
}

AT_CUTOFF = "Entry before invoice; posting date at or before invoice"
POSTED_LATER = "Entry before invoice; posting date after invoice"
ENTERED_LATER = "Entry after invoice"
SAME_TIME = "Same entry timestamp"
MISSING_TIME = "Missing date or entry time"

DETAIL_HEADERS = (
    "Company", "PO", "PO Item", "MM Invoice", "MM Year", "MM Item",
    "Documentary Result", "Evidence Type", "Reference Document",
    "Reference Year", "Invoice Reference Item", "Invoice Posting Date",
    "Invoice Entry Time", "Evidence Posting Date", "Evidence Entry Time",
    "GR Movement", "GR Quantity", "GR Unit", "IV Source", "SES Source",
    "GR Source",
)


def identifier(value, width):
    value = re.sub(r"(?<=\d)\.0$", "", text(value))
    if re.fullmatch(r"[0-9]+", value) and int(value):
        return value.zfill(width)
    return ""


def scope(context):
    module = context["module"]
    start = sap_date(module["from"])
    end = sap_date(module["to"])
    if not start or not end or start > end:
        raise ValueError("AP15: invalid posting date range in CONFIG.")

    raw = module.get("companies")
    if isinstance(raw, (list, tuple, set)):
        values = list(raw)
    elif text(raw).upper() in {"ALL", "*", "TODAS", "TODOS"}:
        book = load_workbook(context["config_path"], read_only=True)
        try:
            rows = book["companies"].iter_rows(values_only=True)
            header = next(rows, ())
            positions = [i for i, value in enumerate(header) if text(value).upper() == "INPUT"]
            if len(positions) != 1:
                raise ValueError("AP15: expected one companies/Input column.")
            index = positions[0]
            values = [row[index] for row in rows if text(row[index])]
        finally:
            book.close()
    else:
        values = [value for value in re.split(r"[,;|\s]+", text(raw)) if value]

    companies = {identifier(value, 4) for value in values}
    if not companies or "" in companies or any(len(co) != 4 for co in companies):
        raise ValueError("AP15: invalid companies in CONFIG.")
    return start, end, sorted(companies)


def find_source(files, stem):
    matches = files.get(stem.casefold(), [])
    if len(matches) != 1:
        raise ValueError(f"AP15: expected one {stem}.xlsx, found {len(matches)}.")
    return matches[0]


def source_rows(path, layout):
    print("AP15 - Reading:", path.name, flush=True)
    book = load_workbook(path, read_only=True, data_only=False)
    try:
        rows = book["Sheet1"].iter_rows(values_only=True)
        header = next(rows, ())
        for index, name in layout.items():
            if index >= len(header) or text(header[index]) != name:
                raise ValueError(f"{path.name}: expected {name!r} in column {index + 1}.")
        for number, values in enumerate(rows, 2):
            if number % 200_000 == 0:
                print(f"AP15 - {path.name}: {number:,} rows", flush=True)
            yield number, values, book.epoch
    finally:
        book.close()


def timestamp(day_value, clock, epoch):
    day = sap_date(day_value, epoch)
    if isinstance(clock, datetime):
        clock = clock.time()
    if day is not None and isinstance(clock, time):
        return datetime.combine(day, clock)
    return None


def sequence(invoice_post, invoice_entry, evidence_post, evidence_entry):
    if None in (invoice_post, invoice_entry, evidence_post, evidence_entry):
        return MISSING_TIME
    if evidence_entry == invoice_entry:
        return SAME_TIME
    if evidence_entry > invoice_entry:
        return ENTERED_LATER
    if evidence_post > invoice_post:
        return POSTED_LATER
    return AT_CUTOFF


def trace(path, variants):
    numbers = sorted(number for group in variants.values() for number in group)
    if not numbers:
        return ""
    return f"{path}#rows=" + ",".join(map(str, numbers))


def compare_company(co, paths, targets):
    iv_path, ses_path, gr_path = paths
    invoices = defaultdict(lambda: defaultdict(list))
    for number, row, epoch in source_rows(iv_path, IV):
        if text(row[4]) != "2" or text(row[25]).upper() != "X":
            continue
        key = (
            identifier(row[0], 4), identifier(row[1], 10), identifier(row[2], 5),
            identifier(row[6], 10), identifier(row[7], 4), identifier(row[8], 5),
        )
        if key[0] == co and key in targets:
            signature = (
                identifier(row[18], 10), identifier(row[19], 4),
                identifier(row[20], 5), sap_date(row[9], epoch),
                timestamp(row[21], row[22], epoch),
            )
            invoices[key][signature].append(number)

    wanted_ses = set()
    wanted_gr = set()
    for key, variants in invoices.items():
        for doc, year, item, _, _ in variants:
            if doc and year:
                wanted_ses.add((*key[:3], doc, year))
                if item:
                    wanted_gr.add((*key[:3], doc, year, item))

    ses = defaultdict(lambda: defaultdict(list))
    for number, row, epoch in source_rows(ses_path, SES):
        doc = identifier(row[6], 10)
        if text(row[4]) != "9" or text(row[5]).upper() != "D":
            continue
        if doc != identifier(row[18], 10):
            continue
        key = (
            identifier(row[0], 4), identifier(row[1], 10), identifier(row[2], 5),
            doc, identifier(row[19], 4),
        )
        if key in wanted_ses:
            signature = (sap_date(row[9], epoch), timestamp(row[21], row[22], epoch))
            ses[key][signature].append(number)

    gr = defaultdict(lambda: defaultdict(list))
    for number, row, epoch in source_rows(gr_path, GR):
        if text(row[6]) != "1" or text(row[7]).upper() != "E":
            continue
        key = (
            identifier(row[24], 4), identifier(row[0], 10), identifier(row[1], 5),
            identifier(row[2], 10), identifier(row[3], 4), identifier(row[4], 5),
        )
        if key in wanted_gr:
            signature = (
                sap_date(row[5], epoch), timestamp(row[22], row[23], epoch),
                text(row[8]), text(row[11]).upper(), row[9], text(row[10]).upper(),
            )
            gr[key][signature].append(number)

    for key, variants in sorted(invoices.items()):
        doc = year = item = source = movement = unit = ""
        iv_post = iv_entry = evidence_post = evidence_entry = quantity = None
        ses_hits = {}
        gr_hits = {}
        if len(variants) != 1:
            status = "Conflicting invoice references or timestamps"
        else:
            doc, year, item, iv_post, iv_entry = next(iter(variants))
            ses_hits = ses.get((*key[:3], doc, year), {})
            gr_hits = gr.get((*key[:3], doc, year, item), {})
            if not doc or not year:
                status = "Incomplete invoice reference"
            elif ses_hits and gr_hits:
                status = "Reference matches both histories"
            elif ses_hits:
                source = "SES"
                if len(ses_hits) != 1:
                    status = "Conflicting SES dates or timestamps"
                else:
                    evidence_post, evidence_entry = next(iter(ses_hits))
                    status = sequence(iv_post, iv_entry, evidence_post, evidence_entry)
            elif not item:
                status = "No SES match and missing GR reference item"
            elif not gr_hits:
                status = "No exact reference match"
            elif len(gr_hits) != 1:
                status = "Conflicting GR records"
            else:
                source = "GR"
                evidence_post, evidence_entry, movement, dc, quantity, unit = next(iter(gr_hits))
                if (movement, dc) == ("101", "S"):
                    status = sequence(iv_post, iv_entry, evidence_post, evidence_entry)
                else:
                    status = f"GR movement or sign requires review ({movement}/{dc})"

        yield (
            *key, status, source, doc, year, item, iv_post, iv_entry,
            evidence_post, evidence_entry, movement, quantity, unit,
            trace(iv_path, variants), trace(ses_path, ses_hits), trace(gr_path, gr_hits),
        )


def build_cases(detail):
    grouped = defaultdict(list)
    gaps = []
    for row in detail:
        status = row[6]
        if status in (POSTED_LATER, ENTERED_LATER):
            source, document, year, item = row[7:11]
            # The SES link uses service entry document/year at PO item level.
            evidence_item = item if source == "GR" else ""
            key = (*row[:3], source, document, year, evidence_item)
            grouped[key].append(row)
        elif status != AT_CUTOFF:
            gaps.append(row)

    cases = []
    for key, rows in grouped.items():
        invoices = sorted({f"{row[3]}/{row[4]}" for row in rows})
        invoice_dates = sorted({row[11] for row in rows})
        evidence_dates = sorted({row[13] for row in rows})
        max_days = max((row[13] - row[11]).days for row in rows)
        results = {row[6] for row in rows}
        if results == {POSTED_LATER}:
            finding = "Evidence posting date after invoice"
        elif results == {ENTERED_LATER}:
            finding = "Evidence entered after invoice"
        else:
            finding = "Accounting and entry sequence differences"

        co, po, po_item, source, document, year, evidence_item = key
        cases.append((
            co, po, po_item, source, document, year, evidence_item,
            finding, len(invoices), len(rows), max_days,
            ", ".join(invoices),
            ", ".join(f"{value:%d/%m/%Y}" for value in invoice_dates),
            ", ".join(f"{value:%d/%m/%Y}" for value in evidence_dates),
        ))
    cases.sort(key=lambda row: (-row[8], -row[10], row[:7]))
    return cases, gaps


def write_table(book, name, headers, records, notes=(), technical_from=None, widths=None):
    if name in book.sheetnames:
        position = book.index(book[name])
        del book[name]
        sheet = book.create_sheet(name, position)
    else:
        sheet = book.create_sheet(name)

    sheet.append(headers)
    for values in records:
        if any(isinstance(value, str) and len(value) > 32767 for value in values):
            raise ValueError(f"AP15: cell text exceeds the Excel limit in {name}.")
        sheet.append(values)
        for cell in sheet[sheet.max_row]:
            if isinstance(cell.value, str):
                cell.data_type = "s"
            elif isinstance(cell.value, datetime):
                cell.number_format = "dd/mm/yyyy hh:mm:ss"
            elif cell.is_date:
                cell.number_format = "dd/mm/yyyy"

    for cell in sheet[1]:
        cell.fill = PatternFill("solid", fgColor="D9EAF7")
        cell.font = Font(bold=True, color="000000")

    sheet.freeze_panes = "A2"
    last_col = get_column_letter(len(headers))
    sheet.auto_filter.ref = f"A1:{last_col}{len(records) + 1}"

    for index, header in enumerate(headers, 1):
        sheet.column_dimensions[get_column_letter(index)].width = (widths or {}).get(header, 22)

    if technical_from:
        first = get_column_letter(technical_from)
        sheet.column_dimensions.group(first, last_col, outline_level=1, hidden=True)
        sheet.column_dimensions[get_column_letter(len(headers) + 1)].collapsed = True

    for number, note in enumerate(notes, len(records) + 3):
        sheet.cell(number, 1, note)
    return sheet


AP15_TWO_SHEET_REPORT = True


def save_report(target, detail, cases, gaps, metrics, counts, start, end):
    target.parent.mkdir(parents=True, exist_ok=True)
    existing = target.is_file()
    book = load_workbook(target) if existing else Workbook()
    temporary = None

    review_rows = [
        (
            "Sequence difference",
            *row,
        )
        for row in detail
        if row[6] in (POSTED_LATER, ENTERED_LATER)
    ]
    review_rows.extend(("Evidence gap or ambiguity", *row) for row in gaps)
    review_rows.sort(key=lambda row: (row[0] != "Sequence difference", row[1:7]))

    if len(review_rows) != metrics["Positions with sequence differences"] + len(gaps):
        book.close()
        raise ValueError("AP15: review detail does not reconcile.")

    notes = (
        f"Invoice posting period: {start:%d/%m/%Y} to {end:%d/%m/%Y}.",
        "Scope: event 2 invoice positions with GR-IV marked in the extraction.",
        "One case per company, PO item and referenced SES or GR.",
        "Objective: identify differences between invoice and referenced SES or GR posting and entry dates.",
        "AP15 Detail lists invoice positions with sequence differences or evidence gaps.",
        "Execution: OK. Quantity, comparable amount and historical PO approval remain open.",
    )
    case_headers = (
        "Company", "PO", "PO Item", "Evidence Type", "Evidence Document",
        "Evidence Year", "GR Item", "Observation", "Distinct Invoices",
        "Invoice Positions", "Max Posting Date Gap (Days)",
        "MM Invoice / Year", "Invoice Posting Dates", "Evidence Posting Dates",
    )

    owned_sheets = {"AP15", "AP15 Detail", "AP15 Summary", "AP15 Data Gaps"}
    other_sheets = [name for name in book.sheetnames if name not in owned_sheets]

    try:
        if not existing:
            book.remove(book.active)
            other_sheets = []

        for name in ("AP15 Summary", "AP15 Data Gaps"):
            if name in book.sheetnames:
                del book[name]

        main = write_table(
            book, "AP15", case_headers, cases,
            widths={
                "Observation": 43,
                "MM Invoice / Year": 44,
                "Invoice Posting Dates": 27,
                "Evidence Posting Dates": 27,
                "Max Posting Date Gap (Days)": 31,
            },
        )

        main.cell(len(cases) + 3, 1, "AP15 Coverage")
        main.cell(len(cases) + 3, 1).font = Font(bold=True, color="000000")
        for number, (label, count) in enumerate(metrics.items(), len(cases) + 4):
            main.cell(number, 1, label)
            main.cell(number, 4, count)

        for number, note in enumerate(notes, len(cases) + len(metrics) + 5):
            main.cell(number, 1, note)

        write_table(
            book, "AP15 Detail", ("Review Category", *DETAIL_HEADERS), review_rows,
            notes=("Evidence gaps reflect incomplete or ambiguous links in the supplied SAP extracts.",),
            technical_from=20,
            widths={
                "Review Category": 32,
                "Documentary Result": 60,
                "IV Source": 75,
            },
        )

        with NamedTemporaryFile(
            prefix="LBR_AP15_", suffix=".xlsx", dir=target.parent, delete=False
        ) as handle:
            temporary = Path(handle.name)
        book.save(temporary)

        check = load_workbook(temporary, read_only=True)
        try:
            if set(check.sheetnames) != {*other_sheets, "AP15", "AP15 Detail"}:
                raise ValueError("AP15: the saved workbook has unexpected sheets.")
            if check["AP15 Detail"].max_row != len(review_rows) + 3:
                raise ValueError("AP15: the saved detail row count does not reconcile.")
            expected_filter = f"A1:{get_column_letter(len(case_headers))}{len(cases) + 1}"
            if main.auto_filter.ref != expected_filter:
                raise ValueError("AP15: the case filter does not match the case table.")
        finally:
            check.close()

        book.close()
        try:
            temporary.replace(target)
        except PermissionError as exc:
            raise PermissionError(
                f"AP15: close {target.name} in Excel and run the control again."
            ) from exc
    finally:
        book.close()
        if temporary is not None:
            temporary.unlink(missing_ok=True)

def run_ap_015(context):
    start, end, companies = scope(context)
    cut = f"{end:%Y%m%d}"
    files = defaultdict(list)
    for path in Path(context["input_folder"]).rglob("*"):
        if path.is_file() and path.suffix.lower() == ".xlsx" and not path.name.startswith("~$"):
            files[path.stem.casefold()].append(path)

    invoice_path = find_source(files, f"LBR AP_INVOICES_{cut}")
    paths = {
        co: tuple(
            find_source(files, f"LBR {family}_{co}_{cut}")
            for family in ("AP_IV_HIST", "AP_SES_HISTORY", "AP_3WM_RECEIPTS")
        )
        for co in companies
    }

    targets = set()
    for _, row, epoch in source_rows(invoice_path, INVOICE):
        key = (
            identifier(row[0], 4), identifier(row[16], 10), identifier(row[17], 5),
            identifier(row[1], 10), identifier(row[2], 4), identifier(row[3], 5),
        )
        if not all(key) or key[0] not in paths:
            continue
        posted = sap_date(row[7], epoch)
        if posted and start <= posted <= end:
            targets.add(key)

    detail = [
        row for co, company_paths in paths.items()
        for row in compare_company(co, company_paths, targets)
    ]
    cases, gaps = build_cases(detail)
    counts = Counter((row[0], row[7], row[6]) for row in detail)
    sequence_positions = sum(row[9] for row in cases)
    at_cutoff = sum(row[6] == AT_CUTOFF for row in detail)
    if len({row[:6] for row in detail}) != len(detail):
        raise ValueError("AP15: duplicate invoice position in detail.")
    if at_cutoff + sequence_positions + len(gaps) != len(detail):
        raise ValueError("AP15: documentary results do not reconcile.")

    metrics = {
        "MM invoice positions in scope": len(targets),
        "Positions evaluated": len(detail),
        "Positions outside documentary evaluation": len(targets) - len(detail),
        "Evidence entered before and posted by invoice date": at_cutoff,
        "Positions with sequence differences": sequence_positions,
        "Grouped cases for Audit": len(cases),
        "Positions with evidence gaps or ambiguities": len(gaps),
    }
    target = Path(context["output_folder"]) / f"LBR_Results_AP_{cut}.xlsx"
    save_report(target, detail, cases, gaps, metrics, counts, start, end)

    for label, value in metrics.items():
        print(f"AP15 - {label}: {value}")
    print("AP15 - Status: OK")
    print("AP15 - Output:", target)
    return {
        "status": "OK", "output_file": str(target), "sheet_name": "AP15",
        "rows": len(cases), "summary": metrics,
    }
