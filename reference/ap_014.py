from collections import Counter, defaultdict
from datetime import datetime
from pathlib import Path
from tempfile import NamedTemporaryFile
import re

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

from core.ap_common import sap_date, text


HDR = {
    0: "Change doc. object", 1: "Object value", 2: "Document number",
    3: "User", 4: "Date", 5: "Time", 6: "Transaction Code",
}
POS = {
    0: "Change doc. object", 1: "Object value", 2: "Document number",
    3: "Table Name", 4: "Table Key", 5: "Field Name", 6: "Change ID",
    12: "New value", 13: "Old value",
}
CLEARED = {
    0: "CoCd", 1: "DocumentNo", 2: "Year", 3: "Doc. Type",
    7: "Ref. Tran.", 8: "Ref. Key", 9: "Vendor", 10: "Clearing",
    11: "Clrng doc.", 31: "Itm", 33: "Rev. with", 34: "Year",
}
OPEN = {
    0: "CoCd", 1: "Vendor", 2: "DocumentNo", 3: "Year", 4: "Itm",
}
MM = {
    0: "CoCd", 1: "Doc. No.", 2: "Year", 3: "InvItem",
    16: "Purch.Doc.", 17: "Item",
}

DETAIL_COLUMNS = (
    "Company", "FI Document", "FI Year", "FI Item", "Vendor Code",
    "Withdrawal Date", "Withdrawal Time", "Change User", "Change TCode",
    "Old Block", "New Block", "FI Source Status", "FI Document Type",
    "FI Origin", "MM Invoice", "MM Year", "Clearing Date", "Clearing Document",
    "Sequence", "Days to Clearing", "FI Reversal Reference Present",
    "Change Number", "Object ID", "CDHDR Source", "CDPOS Source",
    "FI Source", "MM Source",
)

BEFORE = "Withdrawal before clearing date"
SAME = "Same date; sequence unresolved"
AFTER = "Withdrawal after clearing date"


def digits(value, width):
    raw = text(value)
    if re.fullmatch(r"[0-9]+\.0", raw):
        raw = raw[:-2]
    if re.fullmatch(r"[0-9]+", raw) and 0 < len(raw) <= width and int(raw):
        return raw.zfill(width)
    return ""


def exists_value(value):
    return bool(text(value).strip("0"))


def scope(context):
    module = context["module"]
    start = sap_date(module["from"])
    end = sap_date(module["to"])
    if not start or not end or start > end:
        raise ValueError("AP14: invalid AP posting period in CONFIG.")

    raw = module.get("companies")
    if isinstance(raw, (list, tuple, set)):
        values = list(raw)
    elif text(raw).upper() in {"ALL", "*", "TODAS", "TODOS"}:
        book = load_workbook(context["config_path"], read_only=True)
        try:
            rows = book["companies"].iter_rows(values_only=True)
            headers = [text(value).upper() for value in next(rows, ())]
            if headers.count("INPUT") != 1:
                raise ValueError("AP14: expected one companies/Input column.")
            index = headers.index("INPUT")
            values = [row[index] for row in rows if text(row[index])]
        finally:
            book.close()
    else:
        values = [value for value in re.split(r"[,;|\s]+", text(raw)) if value]

    companies = {digits(value, 4) for value in values}
    if not companies or "" in companies:
        raise ValueError("AP14: invalid companies in CONFIG.")
    return start, end, companies


def find_sources(folder, end):
    cut = f"{end:%Y%m%d}"
    required = {
        label: f"LBR {family}_{cut}".casefold()
        for label, family in {
            "hdr": "AP14_CDHDR", "pos": "AP14_CDPOS",
            "cleared": "AP_CLEARED", "open": "AP_OPEN", "mm": "AP_INVOICES",
        }.items()
    }
    found = defaultdict(list)
    for path in Path(folder).rglob("*"):
        if path.is_file() and path.suffix.lower() == ".xlsx" and not path.name.startswith("~$"):
            found[path.stem.casefold()].append(path)

    sources = {}
    for label, stem in required.items():
        matches = found[stem]
        if len(matches) != 1:
            raise ValueError(f"AP14: expected one {stem}.xlsx, found {len(matches)}.")
        sources[label] = matches[0]
    return sources


def source_rows(path, layout):
    print("AP14 - Reading:", path.name, flush=True)
    book = load_workbook(path, read_only=True, data_only=False)
    try:
        rows = book["Sheet1"].iter_rows(values_only=True)
        header = next(rows, ())
        for index, name in layout.items():
            if index >= len(header) or text(header[index]) != name:
                raise ValueError(f"{path.name}: expected {name!r} in column {index + 1}.")
        for number, row in enumerate(rows, 2):
            if number % 100_000 == 0:
                print(f"AP14 - {path.name}: {number:,} rows", flush=True)
            yield number, row, book.epoch
    finally:
        book.close()


def trace(path, numbers):
    return f"{path}#rows=" + ",".join(map(str, sorted(numbers))) if numbers else ""


def change_key(row):
    return text(row[0]).upper(), text(row[1]), digits(row[2], 10)


def load_events(paths, start, end, companies, counts):
    headers = {}
    for rn, row, epoch in source_rows(paths["hdr"], HDR):
        key = change_key(row)
        if key[0] != "BELEG" or text(row[6]).upper() != "FBWF":
            continue
        object_id = key[1]
        if not re.fullmatch(r"[0-9]{21}", object_id) or not key[2]:
            counts["FBWF headers with invalid key"] += 1
            continue
        if object_id[3:7] not in companies:
            continue
        changed = sap_date(row[4], epoch)
        if not changed or not start <= changed <= end:
            continue
        data = (changed, row[5], text(row[3]))
        if key in headers and headers[key][0] != data:
            raise ValueError(f"AP14: conflicting CDHDR records for {key}.")
        headers.setdefault(key, (data, []))[1].append(rn)

    events = {}
    for rn, row, _ in source_rows(paths["pos"], POS):
        if (
            text(row[3]).upper() != "BSEG" or text(row[5]).upper() != "ZLSPR"
            or text(row[6]).upper() != "U" or text(row[13]).upper() != "A"
            or text(row[12])
        ):
            continue
        key = change_key(row)
        if key not in headers:
            continue
        table_key = text(row[4])
        if (
            not re.fullmatch(r"[0-9]{24}", table_key)
            or table_key[:21] != key[1] or table_key[-3:] == "000"
        ):
            counts["Linked CDPOS rows with invalid FI item key"] += 1
            continue

        fi_key = (table_key[3:7], table_key[7:17], table_key[17:21], table_key[21:])
        events.setdefault((key, fi_key), []).append(rn)

    return headers, events


def load_fi(paths, wanted):
    cleared = defaultdict(lambda: defaultdict(list))
    opened = defaultdict(lambda: defaultdict(list))

    for rn, row, epoch in source_rows(paths["cleared"], CLEARED):
        key = (digits(row[0], 4), digits(row[1], 10), digits(row[2], 4), digits(row[31], 3))
        if key not in wanted or not text(row[9]):
            continue
        data = (
            text(row[9]).upper(), text(row[3]), text(row[7]).upper(), text(row[8]),
            sap_date(row[10], epoch), digits(row[11], 10),
            exists_value(row[33]) or exists_value(row[34]),
        )
        cleared[key][data].append(rn)

    for rn, row, _ in source_rows(paths["open"], OPEN):
        key = (digits(row[0], 4), digits(row[2], 10), digits(row[3], 4), digits(row[4], 3))
        if key in wanted and text(row[1]):
            opened[key][text(row[1]).upper()].append(rn)

    return cleared, opened


def vendor_code(value):
    return digits(value, 10) or value


def mm_key(co, origin, ref):
    if origin == "RMRP" and re.fullmatch(r"[0-9]{14}", ref):
        return co, ref[:10], ref[10:]
    return None


def load_mm(path, wanted):
    invoices = defaultdict(lambda: {"rows": [], "po": set()})
    for rn, row, _ in source_rows(path, MM):
        key = digits(row[0], 4), digits(row[1], 10), digits(row[2], 4)
        if key not in wanted or not digits(row[3], 5):
            continue
        record = invoices[key]
        record["rows"].append(rn)
        po, item = digits(row[16], 10), digits(row[17], 5)
        if po and item:
            record["po"].add(f"{po}/{item}")
    return invoices


def build_report(paths, headers, events, cleared, opened, mm, counts):
    detail = []
    groups = defaultdict(list)

    for (change, fi_key), pos_rows in events.items():
        (changed, clock, user), hdr_rows = headers[change]
        co, document, year, item = fi_key
        fi_hits = cleared.get(fi_key, {})
        open_hits = opened.get(fi_key, {})
        vendor = kind = origin = clearing_doc = fi_source = mm_source = ""
        clearing = gap = None
        reversed_fi = False
        linked_mm = None
        sequence = "Clearing date unavailable"

        if len(fi_hits) > 1 or len(open_hits) > 1:
            fi_status = "Ambiguous vendor position"
            fi_source = " | ".join(filter(None, (
                trace(paths["cleared"], [rn for group in fi_hits.values() for rn in group]),
                trace(paths["open"], [rn for group in open_hits.values() for rn in group]),
            )))
        elif fi_hits:
            (vendor, kind, origin, ref, clearing, clearing_doc, reversed_fi), hit_rows = next(iter(fi_hits.items()))
            vendor = vendor_code(vendor)
            fi_source = trace(paths["cleared"], hit_rows)
            if open_hits and vendor_code(next(iter(open_hits))) != vendor:
                fi_status = "Conflicting OPEN/CLEARED vendor"
                fi_source += " | " + trace(paths["open"], next(iter(open_hits.values())))
            else:
                fi_status = "Vendor linked in CLEARED"
                candidate = mm_key(co, origin, ref)
                if candidate in mm:
                    linked_mm = candidate
                    mm_source = trace(paths["mm"], mm[candidate]["rows"])
                if clearing:
                    gap = (clearing - changed).days
                    sequence = BEFORE if gap > 0 else AFTER if gap < 0 else SAME
        elif open_hits:
            open_vendor, hit_rows = next(iter(open_hits.items()))
            vendor = vendor_code(open_vendor)
            fi_status = "Vendor linked in OPEN"
            fi_source = trace(paths["open"], hit_rows)
        else:
            fi_status = "No vendor position in supplied OPEN/CLEARED"

        counts[fi_status] += 1
        if fi_status == "Vendor linked in CLEARED":
            counts[sequence] += 1
        if linked_mm:
            counts["Events linked to MM invoice"] += 1

        record = (
            co, document, year, item, vendor, changed, clock, user, "FBWF", "A", "",
            fi_status, kind, origin, linked_mm[1] if linked_mm else "",
            linked_mm[2] if linked_mm else "", clearing, clearing_doc, sequence,
            gap, "Y" if reversed_fi else "", change[2], change[1],
            trace(paths["hdr"], hdr_rows), trace(paths["pos"], pos_rows),
            fi_source, mm_source,
        )
        detail.append(record)

        if linked_mm and mm[linked_mm]["po"] and clearing and clearing_doc and not reversed_fi:
            groups[linked_mm].append(record)

    detail.sort(key=lambda row: (row[5], row[:4], row[21]))
    report = []
    for key, records in groups.items():
        # Report all sequences for an invoice once at least one event precedes clearing.
        sequences = Counter(row[18] for row in records)
        if not sequences[BEFORE]:
            continue
        vendors = {row[4] for row in records}
        if len(vendors) != 1:
            counts["MM groups with conflicting FI vendors"] += 1
            continue

        clearing_dates = sorted({row[16] for row in records})
        report.append((
            *key, next(iter(vendors)),
            ", ".join(sorted({f"{row[1]}/{row[2]}" for row in records})),
            len(records), min(row[5] for row in records if row[18] == BEFORE),
            max(row[5] for row in records if row[18] == BEFORE),
            ", ".join(f"{value:%d/%m/%Y}" for value in clearing_dates),
            clearing_dates[0], min(row[19] for row in records if row[18] == BEFORE),
            sequences[BEFORE], sequences[SAME], sequences[AFTER],
            ", ".join(sorted(mm[key]["po"])),
            ", ".join(sorted({row[17] for row in records})),
        ))

    report.sort(key=lambda row: (-row[11], row[10], row[:3]))
    return report, detail


def table(book, name, columns, records, notes, technical=None, widths=None):
    index = book.index(book[name]) if name in book.sheetnames else len(book.sheetnames)
    if name in book.sheetnames:
        del book[name]
    sheet = book.create_sheet(name, index)
    sheet.append(columns)

    for values in records:
        if any(isinstance(value, str) and len(value) > 32767 for value in values):
            raise ValueError(f"AP14: text exceeds the Excel cell limit in {name}.")
        sheet.append(values)
        for cell in sheet[sheet.max_row]:
            if isinstance(cell.value, str):
                cell.data_type = "s"
            elif cell.is_date:
                header = columns[cell.column - 1]
                cell.number_format = "hh:mm:ss" if header == "Withdrawal Time" else "dd/mm/yyyy"

    for cell in sheet[1]:
        cell.fill = PatternFill("solid", fgColor="D9EAF7")
        cell.font = Font(bold=True, color="000000")
    last = get_column_letter(len(columns))
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = f"A1:{last}{len(records) + 1}"
    for position, column in enumerate(columns, 1):
        sheet.column_dimensions[get_column_letter(position)].width = (widths or {}).get(column, 23)
    if technical:
        sheet.column_dimensions.group(get_column_letter(technical), last, outline_level=1, hidden=True)
        sheet.column_dimensions[get_column_letter(len(columns) + 1)].collapsed = True
    for number, note in enumerate(notes, len(records) + 3):
        sheet.cell(number, 1, note)



def summarize_vendors(report):
    groups = defaultdict(list)
    for row in report:
        groups[(row[0], row[3])].append(row)

    result = []
    for (company, vendor), invoices in groups.items():
        result.append((
            company,
            vendor,
            len(invoices),
            sum(row[11] for row in invoices),
            min(row[6] for row in invoices),
            max(row[7] for row in invoices),
            min(row[10] for row in invoices),
        ))
    result.sort(key=lambda row: (-row[2], -row[3], row[:2]))

    if sum(row[2] for row in result) != len(report):
        raise ValueError("AP14: vendor summary does not reconcile to invoice cases.")
    if sum(row[3] for row in result) != sum(row[11] for row in report):
        raise ValueError("AP14: vendor summary does not reconcile to withdrawal events.")
    return result


def save_report(target, report, detail, counts, start, end):
    vendors = summarize_vendors(report)
    target.parent.mkdir(parents=True, exist_ok=True)
    existing = target.is_file()
    book = load_workbook(target) if existing else Workbook()
    temporary = None
    try:
        if not existing:
            book.remove(book.active)
        notes = (
            "Objective: identify documented payment-block withdrawals associated with cleared MM invoices.",
            f"Change period: {start:%d/%m/%Y} to {end:%d/%m/%Y}.",
            "One row per company and vendor with linked PO invoices and withdrawals before FI clearing.",
            "Filter AP14 Detail by company and vendor to see invoice and event evidence.",
            "Main table excludes FI positions with an indicated reversal reference.",
            "Counts and minimum days use withdrawals strictly before the clearing date. "
            "First and last dates cover qualifying withdrawals for the vendor.",
            "FBWF identifies the recorded transaction code. Manual release, bank payment and three-way-match status were not verified.",
            f"FBWF A-to-blank withdrawal events: {len(detail):,}. MM invoice cases: {len(report):,}.",
            f"Events without a supplier item in the supplied OPEN/CLEARED extracts: "
            f"{counts['No vendor position in supplied OPEN/CLEARED']:,}.",
            "Execution: OK.",
        )
        table(
            book, "AP14", (
                "Company", "Vendor Code", "Distinct MM Invoices",
                "Withdrawals Before Clearing", "First Withdrawal Date",
                "Last Withdrawal Date", "Min Days to Clearing",
            ), vendors, notes,
            widths={"Withdrawals Before Clearing": 32, "First Withdrawal Date": 25,
                    "Last Withdrawal Date": 25},
        )
        table(
            book, "AP14 Detail", DETAIL_COLUMNS, detail,
            (
                "One row per unique CDHDR change and FI line item for FBWF A-to-blank withdrawals.",
                "Same-day withdrawal and clearing dates leave the sequence unresolved.",
            ),
            technical=22,
            widths={"FI Source Status": 50, "Sequence": 40},
        )

        with NamedTemporaryFile(
            prefix="LBR_AP14_", suffix=".xlsx", dir=target.parent, delete=False
        ) as handle:
            temporary = Path(handle.name)
        book.save(temporary)
        check = load_workbook(temporary, read_only=True)
        try:
            if (
                check.sheetnames != book.sheetnames
                or check["AP14"].max_row != len(vendors) + 2 + len(notes)
                or check["AP14 Detail"].max_row != len(detail) + 4
            ):
                raise ValueError("AP14: saved workbook verification failed.")
        finally:
            check.close()

        book.close()
        try:
            temporary.replace(target)
        except PermissionError as exc:
            raise PermissionError(f"AP14: close {target.name} in Excel and rerun the control.") from exc
    finally:
        book.close()
        if temporary is not None:
            temporary.unlink(missing_ok=True)


def run_ap_014(context):
    start, end, companies = scope(context)
    paths = find_sources(context["input_folder"], end)
    counts = Counter()
    headers, events = load_events(paths, start, end, companies, counts)
    wanted = {fi_key for _, fi_key in events}
    cleared, opened = load_fi(paths, wanted)
    candidates = set()
    for fi_key, hits in cleared.items():
        for _, _, origin, reference, _, _, _ in hits:
            key = mm_key(fi_key[0], origin, reference)
            if key:
                candidates.add(key)

    mm = load_mm(paths["mm"], candidates)
    report, detail = build_report(paths, headers, events, cleared, opened, mm, counts)
    if len(detail) != len(events):
        raise ValueError("AP14: withdrawal event count does not reconcile.")
    target = Path(context["output_folder"]) / f"LBR_Results_AP_{end:%Y%m%d}.xlsx"
    save_report(target, report, detail, counts, start, end)

    counts["FBWF A-to-blank withdrawal events"] = len(events)
    counts["Grouped MM invoice cases"] = len(report)
    counts["Company/vendor rows shown in AP14"] = len({(row[0], row[3]) for row in report})
    for name, number in sorted(counts.items()):
        print(f"AP14 - {name}: {number}")
    print("AP14 - Status: OK")
    print("AP14 - Output:", target)
    return {
        "status": "OK", "output_file": str(target), "sheet_name": "AP14",
        "rows": counts["Company/vendor rows shown in AP14"], "summary": dict(counts),
    }
