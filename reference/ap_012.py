
"""AP12 V1: preliminary review of vendors paid through PO/non-PO channels."""
import json
import re
import tempfile
from collections import Counter, defaultdict
from decimal import Decimal
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter
from core.ap_common import text, ident, money, sap_date, label


PAY_HEADER = (
    'Run On|ID|REGUH-XVORL|Paying CC|Vendor|Customer|Pmnt recipient|'
    'Payment|Pstng Date|Crcy|Amount paid (FC)|Crcy|Amnt paid in LC|'
    'Crcy|P|CoCd|DocumentNo|Year|Pstng Date|Doc. Type|Rev. with|'
    'Year|Reason|Reversal'
).split('|')

CLEARED_HEADER = (
    'CoCd|DocumentNo|Year|Doc. Type|Doc. Date|Pstng Date|Reference|'
    'Ref. Tran.|Ref. Key|Vendor|Clearing|Clrng doc.|Year|DocumentNo|'
    'Pstng Date|Doc. Date|Crcy|Reference|D/C|Amount in LC|Crcy|'
    'Amount|Crcy|G/L Acct|G/L|PayT|Inv. ref.|User name|Profit Ctr|'
    'Entry Dte|TCode|Itm|PK|Rev. with|Year'
).split('|')

JOURNAL_HEADER = (
    'CoCd|DocumentNo|Year|Itm|AccTy|PK|G/L|Vendor|Customer|D/C|'
    'Amount|Crcy|Amount in LC|Crcy|Text|Purch.Doc.|Item'
).split('|')


def require(ok, message):
    if not ok:
        raise ValueError(message)


def useful(value):
    return bool(text(value)) and set(text(value)) != {'0'}


def csv_set(value):
    require(isinstance(value, str), 'AP12: expected comma-separated text.')
    return {
        item.upper()
        for item in re.split(r'[,;|\s]+', value)
        if item
    }


def settings(context):
    module = context['module']
    start = sap_date(module.get('from'))
    end = sap_date(module.get('to'))
    require(start and end and start <= end, 'AP12 invalid period.')

    raw = module.get('companies')
    if isinstance(raw, (list, tuple, set)):
        companies = {ident(v, 4) for v in raw if text(v)}
    elif text(raw).upper() in {'ALL', '*', 'TODAS', 'TODOS'}:
        book = load_workbook(
            context['config_path'], read_only=True, data_only=False
        )
        try:
            sheet = book['companies']
            columns = [
                c.column for c in sheet[1]
                if text(c.value).upper() == 'INPUT'
            ]
            require(len(columns) == 1, 'companies/Input missing or ambiguous.')
            companies = set()
            for row in sheet.iter_rows(min_row=2):
                cell = row[columns[0] - 1]
                if text(cell.value):
                    require(cell.data_type != 'f', 'companies/Input formula.')
                    companies.add(ident(cell.value, 4))
        finally:
            book.close()
    else:
        companies = {
            ident(v, 4)
            for v in re.split(r'[,;|\s]+', text(raw))
            if v
        }
    require(companies, 'AP12 configured companies are empty.')

    raw = text(context['control'].get('param1'))
    options = json.loads(raw) if raw else {}
    require(
        isinstance(options, dict)
        and not set(options) - {
            'reversals', 'balance_tolerance',
            'non_po_origins', 'exclude_types'
        },
        'AP12 PARAM1: reversals, balance_tolerance, non_po_origins, exclude_types.'
    )
    reversals = options.get('reversals', 'EXCLUDE_LINKED')
    require(reversals in {'KEEP', 'EXCLUDE_LINKED'}, 'AP12 invalid reversals.')
    tolerance = money(options.get('balance_tolerance', '0.01'))
    require(tolerance >= 0, 'AP12 negative balance tolerance.')
    origins = csv_set(
        options.get('non_po_origins', 'BKPF,BKPFF,CTE,CAJO')
    )
    require(origins and 'RMRP' not in origins, 'AP12 invalid non_po_origins.')
    excluded = csv_set(options.get('exclude_types', ''))

    return dict(
        start=start, end=end, companies=companies,
        reversals=reversals, tolerance=tolerance,
        origins=origins, excluded=excluded
    )


def locate(context, family, end, required=True):
    expected = label(f'LBR {family}_{end:%Y%m%d}')
    paths = [
        p for p in Path(context['input_folder']).rglob('*')
        if p.is_file()
        and p.suffix.lower() == '.xlsx'
        and not p.name.startswith('~$')
        and label(p.stem) == expected
    ]
    require(len(paths) <= 1, 'AP12 duplicate source: ' + family)
    require(paths or not required, 'AP12 missing source: ' + family)
    return paths[0] if paths else None


def source_rows(path, expected):
    print('AP12 - Reading:', path.name, flush=True)
    book = load_workbook(path, read_only=True, data_only=False)
    try:
        require('Sheet1' in book.sheetnames, path.name + ': missing Sheet1.')
        iterator = book['Sheet1'].iter_rows()
        header = [text(c.value) for c in next(iterator, ())]
        while header and not header[-1]:
            header.pop()
        require(header == expected, path.name + ': unexpected layout.')
        for number, cells in enumerate(iterator, 2):
            if not any(text(c.value) for c in cells):
                continue
            require(
                not any(c.data_type == 'f' for c in cells),
                path.name + ': formula in source.'
            )
            values = [c.value for c in cells]
            require(
                not any(text(v) for v in values[len(expected):]),
                path.name + ': data outside layout.'
            )
            values = (
                values + [None] * len(expected)
            )[:len(expected)]
            yield number, values, book.epoch
    finally:
        book.close()


def write_output(context, config, records, note):
    visible = [
        'Company', 'Vendor Code', 'Review Group', 'Channel',
        'Invoice Document', 'Fiscal Year', 'Document Date',
        'Posting Date', 'Vendor Amount Linked', 'Document Currency',
        'Payment Document', 'Payment Fiscal Year', 'Payment Date',
        'Document Type', 'Reference', 'PO References'
    ]
    technical = [
        'Origin', 'Transaction Code', 'Invoice Key', 'Payment Key',
        'CLEARED Source', 'JOURNAL Source', 'Review Status',
        'Vendor PO Document Count', 'Vendor Non-PO Document Count'
    ]
    columns = visible + technical
    folder = Path(context['output_folder'])
    folder.mkdir(parents=True, exist_ok=True)
    target = folder / f'LBR_Results_AP_{config["end"]:%Y%m%d}.xlsx'
    book = load_workbook(target) if target.exists() else Workbook()
    temporary = None
    try:
        if not target.exists():
            book.remove(book.active)
        if 'AP12' in book.sheetnames:
            book.remove(book['AP12'])
        sheet = book.create_sheet('AP12')
        sheet.append(columns)

        for record in records:
            require(
                all(len(str(v)) <= 32767 for v in record.values()),
                'AP12 text/trace exceeds Excel cell limit.'
            )
            sheet.append([
                float(record[name])
                if isinstance(record[name], Decimal)
                else record[name]
                for name in columns
            ])
            for cell in sheet[sheet.max_row]:
                if isinstance(cell.value, str):
                    cell.data_type = 's'

        for cell in sheet[1]:
            cell.fill = PatternFill('solid', fgColor='D9EAF7')
            cell.font = Font(bold=True, color='000000')
        sheet.freeze_panes = 'A2'
        sheet.auto_filter.ref = (
            f'A1:{get_column_letter(len(columns))}{len(records)+1}'
        )

        for index, name in enumerate(columns, 1):
            sheet.column_dimensions[get_column_letter(index)].width = (
                40 if name in {'PO References', 'Reference'} else 22
            )
            if name in {'Document Date', 'Posting Date', 'Payment Date'}:
                for row in sheet.iter_rows(
                    min_row=2, max_row=len(records)+1,
                    min_col=index, max_col=index
                ):
                    row[0].number_format = 'dd/mm/yyyy'
            elif name == 'Vendor Amount Linked':
                for row in sheet.iter_rows(
                    min_row=2, max_row=len(records)+1,
                    min_col=index, max_col=index
                ):
                    row[0].number_format = '#,##0.00'

        sheet.column_dimensions.group(
            get_column_letter(len(visible)+1),
            get_column_letter(len(columns)),
            outline_level=1, hidden=True
        )
        sheet.column_dimensions[
            get_column_letter(len(columns)+1)
        ].collapsed = True

        sheet.cell(len(records)+3, 1, note)
        handle = tempfile.NamedTemporaryFile(
            prefix='LBR_AP12_', suffix='.xlsx',
            dir=folder, delete=False
        )
        temporary = Path(handle.name)
        handle.close()
        book.save(temporary)
        book.close()
        temporary.replace(target)
        temporary = None
        return str(target)
    finally:
        book.close()
        if temporary and temporary.exists():
            temporary.unlink()


def run_ap_012(context):
    config = settings(context)
    stats = Counter()
    payments = {}
    linked = set()
    present_companies = set()

    for company in sorted(config['companies']):
        path = locate(
            context, 'AP_PAY_' + company, config['end'], False
        )
        if path is None:
            continue
        present_companies.add(company)
        for rn, v, epoch in source_rows(path, PAY_HEADER):
            stats['PAY rows read'] += 1
            if all(not text(v[i]) for i in (0, 1, 3, 4)):
                require(
                    all(
                        not text(x) for i, x in enumerate(v)
                        if i not in {9, 10, 11, 12, 13}
                    ),
                    'AP12 unclassified PAY row without key.'
                )
                stats['PAY export totals'] += 1
                continue
            require(ident(v[3], 4) == company, 'AP12 PAY company mismatch.')
            flag = text(v[2]).upper()
            require(flag in {'', 'X'}, 'AP12 unknown proposal indicator.')
            if flag == 'X':
                stats['Proposal rows excluded'] += 1
                continue
            posting = sap_date(v[8], epoch)
            require(posting is not None, 'AP12 missing payment date.')
            if not config['start'] <= posting <= config['end']:
                continue

            amount = money(v[10])
            currency = text(v[9]).upper()
            if (
                not all(useful(v[i]) for i in (4, 7, 15, 16, 17))
                or not re.fullmatch(r'[A-Z]{3}', currency)
                or useful(v[5])
                or amount > 0
                or (text(v[11]) and text(v[11]).upper() != currency)
            ):
                stats['PAY rows pending evidence'] += 1
                continue
            if amount == 0:
                stats['Zero payment rows excluded'] += 1
                continue

            pk = (ident(v[15], 4), ident(v[17], 4), ident(v[16], 10))
            require(
                pk[0] == company
                and pk[2] == ident(v[7], 10)
                and sap_date(v[18], epoch) == posting,
                'AP12 inconsistent PAY/BKPF join.'
            )
            rev = ident(v[20], 10) if useful(v[20]) else ''
            revyear = ident(v[21], 4) if useful(v[21]) else ''
            require(bool(rev) == bool(revyear), 'AP12 partial reversal link.')
            record = (
                ident(v[4], 10), posting, currency,
                amount, rev, revyear, text(v[23])
            )
            require(
                pk not in payments or payments[pk] == record,
                'AP12 conflicting PAY document.'
            )
            payments[pk] = record
            if rev:
                linked.update({pk, (company, revyear, rev)})
            if useful(v[23]):
                linked.add(pk)

    declared = set()
    evidence = Path(context['input_folder']) / (
        f'LBR AP_PAY_COVERAGE_{config["end"]:%Y%m%d}.json'
    )
    if evidence.is_file():
        data = json.loads(evidence.read_text(encoding='utf-8-sig'))
        require(
            data.get('from') == str(config['start'])
            and data.get('to') == str(config['end']),
            'AP12 SAP-no-data declaration period mismatch.'
        )
        values = data.get('sap_no_data_reported', [])
        require(
            isinstance(values, list)
            and all(isinstance(v, str) for v in values),
            'AP12 invalid SAP-no-data declaration.'
        )
        declared = {ident(v, 4) for v in values} & config['companies']
    require(
        not declared & present_companies,
        'AP12 company has both PAY file and no-data declaration.'
    )
    missing = config['companies'] - present_companies - declared
    stats['Companies with SAP-no-data declaration'] = len(declared)
    stats['Companies without PAY source/evidence'] = len(missing)
    for company in sorted(declared):
        print('AP12 - SAP no data reported:', company)
    for company in sorted(missing):
        print('AP12 - PAY source/evidence missing:', company)

    before = len(payments)
    payments = {
        pk: r for pk, r in payments.items()
        if config['reversals'] == 'KEEP' or pk not in linked
    }
    stats['Payments excluded by reversal links'] = before - len(payments)
    stats['Comparable FI payments'] = len(payments)
    index = defaultdict(set)
    for pk, record in payments.items():
        index[(pk[0], pk[2], record[1])].add(pk)

    cleared = locate(context, 'AP_CLEARED', config['end'])
    positions = {}
    for rn, v, epoch in source_rows(cleared, CLEARED_HEADER):
        if all(not text(v[i]) for i in (0, 1, 2, 31)):
            require(
                all(
                    not text(x) for i, x in enumerate(v)
                    if i not in {16, 19, 20, 21, 22}
                ),
                'AP12 unclassified CLEARED total.'
            )
            continue
        if not all(useful(v[i]) for i in (0, 1, 2, 9, 31)):
            stats['CLEARED rows with incomplete keys'] += 1
            continue
        ik = (
            ident(v[0], 4), ident(v[2], 4),
            ident(v[1], 10), ident(v[31], 3)
        )
        if ik[0] not in config['companies']:
            continue
        signature = tuple(text(value) for value in v)
        require(
            ik not in positions or positions[ik][0] == signature,
            'AP12 conflicting CLEARED position.'
        )
        positions[ik] = (signature, rn, v, epoch)

    groups = {}
    metadata = defaultdict(set)
    used_payments = set()
    for ik, (_, rn, v, epoch) in positions.items():
        clearing = sap_date(v[10], epoch)
        if not clearing or not config['start'] <= clearing <= config['end']:
            continue
        candidates = index.get(
            (ik[0], ident(v[11], 10), clearing), set()
        )
        if len(candidates) != 1:
            stats['CLEARED positions without unique PAY link'] += 1
            continue
        pk = next(iter(candidates))
        vendor = ident(v[9], 10)
        if pk == ik[:3]:
            continue
        if payments[pk][0] != vendor:
            stats['CLEARED/PAY vendor mismatch'] += 1
            continue
        if config['reversals'] == 'EXCLUDE_LINKED' and (
            useful(v[33]) or useful(v[34])
        ):
            stats['CLEARED positions excluded by reversal links'] += 1
            continue
        if text(v[3]).upper() in config['excluded']:
            stats['Positions excluded by configured document types'] += 1
            continue

        dc = text(v[18]).upper()
        require(dc in {'S', 'H'}, 'AP12 unknown CLEARED D/C.')
        amount = money(v[21])
        require(amount >= 0, 'AP12 negative raw amount needs sign review.')
        signed = amount if dc == 'H' else -amount
        currency = text(v[16]).upper()
        require(re.fullmatch(r'[A-Z]{3}', currency), 'AP12 invalid FI currency.')

        header = (
            currency, text(v[7]).upper(), text(v[3]),
            text(v[30]), text(v[6]),
            sap_date(v[4], epoch), sap_date(v[5], epoch)
        )
        gk = (ik[:3], vendor, pk)
        if gk not in groups:
            groups[gk] = {
                'net': Decimal(0), 'items': {}, 'rows': set()
            }
        groups[gk]['net'] += signed
        groups[gk]['items'][ik[3]] = (signed, dc)
        groups[gk]['rows'].add(rn)
        metadata[ik[:3]].add(header)
        used_payments.add(pk)

    stats['Payments linked to supplied items'] = len(used_payments)
    stats['Payments without linked supplied items'] = (
        len(payments) - len(used_payments)
    )

    journal = locate(context, 'AP12_JOURNAL', config['end'])
    targets = {gk[0] for gk in groups}
    documents = {}
    seen = {}
    for rn, v, epoch in source_rows(journal, JOURNAL_HEADER):
        stats['JOURNAL rows scanned'] += 1
        if rn % 100000 == 0:
            print('AP12 - JOURNAL rows scanned:', rn, flush=True)
        dk = (ident(v[0], 4), ident(v[2], 4), ident(v[1], 10))
        if dk not in targets:
            continue
        require(useful(v[3]), 'AP12 incomplete JOURNAL item.')
        item = ident(v[3], 3)
        dc = text(v[9]).upper()
        require(dc in {'S', 'H'}, 'AP12 unknown JOURNAL D/C.')
        amount = money(v[10])
        local = money(v[12])
        require(
            amount >= 0 and local >= 0,
            'AP12 negative JOURNAL amount needs sign review.'
        )
        po = ident(v[15], 10) if useful(v[15]) else ''
        po_item = ident(v[16], 5) if useful(v[16]) else ''
        signature = (
            text(v[4]).upper(), ident(v[6], 10),
            ident(v[7], 10), dc, amount, local,
            text(v[11]).upper(), text(v[13]).upper(),
            po, po_item, text(v[14])
        )
        position_key = (dk, item)
        if position_key in seen:
            require(
                seen[position_key] == signature,
                'AP12 conflicting JOURNAL position.'
            )
            continue
        seen[position_key] = signature
        if dk not in documents:
            documents[dk] = {
                'dc': Decimal(0), 'lc': Decimal(0),
                'po': set(), 'partial': False,
                'vendors': set(), 'invalid_vendor': False,
                'currency': set(), 'items': {}, 'rows': set()
            }
        doc = documents[dk]
        sign = Decimal(1) if dc == 'S' else Decimal(-1)
        doc['dc'] += sign * amount
        doc['lc'] += sign * local
        doc['rows'].add(rn)
        if text(v[11]):
            doc['currency'].add(text(v[11]).upper())
        if po and po_item:
            doc['po'].add((po, po_item))
        elif po or po_item:
            doc['partial'] = True
        if text(v[4]).upper() == 'K':
            vendor = ident(v[7], 10)
            if useful(v[7]):
                doc['vendors'].add(vendor)
            else:
                doc['invalid_vendor'] = True
            doc['items'][(item, vendor)] = (
                amount if dc == 'H' else -amount, dc
            )

    channels = defaultdict(lambda: defaultdict(set))
    evaluated = []
    pending = Counter()
    for (dk, vendor, pk), group in groups.items():
        if group['net'] <= 0:
            stats['Zero/credit net components excluded'] += 1
            continue
        doc = documents.get(dk)
        if doc is None:
            pending['Missing supplied JOURNAL'] += 1
            continue
        if len(metadata[dk]) != 1:
            pending['Conflicting FI header metadata'] += 1
            continue
        currency, origin, kind, tcode, reference, docdate, posting = (
            next(iter(metadata[dk]))
        )
        if doc['currency'] - {currency}:
            pending['JOURNAL currency mismatch'] += 1
            continue
        if (
            abs(doc['dc']) > config['tolerance']
            or abs(doc['lc']) > config['tolerance']
        ):
            pending['Supplied journal not balanced'] += 1
            continue
        if doc['invalid_vendor'] or doc['vendors'] != {vendor}:
            pending['Multiple/inconsistent journal vendors'] += 1
            continue
        if any(
            doc['items'].get((item, vendor)) != expected
            for item, expected in group['items'].items()
        ):
            pending['CLEARED/JOURNAL item mismatch'] += 1
            continue
        if doc['partial']:
            pending['Partial PO reference'] += 1
            continue

        if doc['po']:
            channel = 'PO reference observed'
        elif origin == 'RMRP':
            pending['MM origin without supplied PO reference'] += 1
            continue
        elif origin not in config['origins']:
            pending['Non-PO origin outside configured mapping'] += 1
            continue
        else:
            channel = 'No PO reference observed'

        channels[(dk[0], vendor)][channel].add(dk)
        evaluated.append({
            'Company': dk[0], 'Vendor Code': vendor,
            'Channel': channel, 'Invoice Document': dk[2],
            'Fiscal Year': dk[1], 'Document Date': docdate,
            'Posting Date': posting,
            'Vendor Amount Linked': group['net'],
            'Document Currency': currency,
            'Payment Document': pk[2],
            'Payment Fiscal Year': pk[1],
            'Payment Date': payments[pk][1],
            'Document Type': kind, 'Reference': reference,
            'PO References': ' ; '.join(
                po + '/' + item for po, item in sorted(doc['po'])
            ),
            'Origin': origin, 'Transaction Code': tcode,
            'Invoice Key': '|'.join(dk),
            'Payment Key': '|'.join(pk),
            'CLEARED Source': (
                str(cleared.resolve()) + '#rows='
                + ','.join(str(n) for n in sorted(group['rows']))
            ),
            'JOURNAL Source': (
                str(journal.resolve()) + '#rows='
                + ','.join(str(n) for n in sorted(doc['rows']))
            ),
            'Review Status': 'PENDING'
        })

    both = {
        vendor: values for vendor, values in channels.items()
        if values['PO reference observed']
        and values['No PO reference observed']
    }
    group_ids = {
        vendor: f'AP12-{n:06d}'
        for n, vendor in enumerate(sorted(both), 1)
    }
    output = []
    for record in evaluated:
        vendor = (record['Company'], record['Vendor Code'])
        if vendor not in both:
            continue
        record['Review Group'] = group_ids[vendor]
        record['Vendor PO Document Count'] = len(
            both[vendor]['PO reference observed']
        )
        record['Vendor Non-PO Document Count'] = len(
            both[vendor]['No PO reference observed']
        )
        output.append(record)
    output.sort(key=lambda r: (
        r['Company'], r['Vendor Code'],
        0 if r['Channel'] == 'PO reference observed' else 1,
        r['Fiscal Year'], r['Invoice Document'],
        r['Payment Date'], r['Payment Key']
    ))

    note = (
        'Preliminary PO/non-PO channel review. Coverage is partial; '
        'absence of a PO reference does not confirm sundry classification.'
    )
    if not output:
        note = (
            'No vendors with both channels were identified in the '
            'comparable supplied data. Coverage and classification remain pending.'
        )
    path = write_output(context, config, output, note)

    stats['Vendors with both channels'] = len(both)
    stats['Output document/payment components'] = len(output)
    stats['Components pending classification'] = sum(pending.values())
    for name, number in stats.items():
        print(f'AP12 - {name}: {number}')
    for reason, number in sorted(pending.items()):
        print(f'AP12 - Pending: {reason}: {number}')
    distribution = Counter(company for company, vendor in both)
    print('AP12 - Vendors by company:', dict(sorted(distribution.items())))
    print('AP12 - Status: PENDING')
    print('AP12 - Scope: supplied automatic payments; manual payments not fully covered.')
    print('AP12 - CLEARED may omit older invoices paid in the period.')
    print('AP12 - Non-PO is an observed technical channel, not confirmed sundry.')
    print('AP12 - Legitimate fiscal, payroll and other obligations may appear.')
    print('AP12 - One row is one positive vendor/document/payment component, not a full FI journal.')
    print('AP12 - No allocation of the payment-header amount to invoices; no FX conversion.')
    print('AP12 - Output:', path)
    return dict(
        status='PENDING', output_file=path,
        sheet_name='AP12', rows=len(output),
        summary=dict(stats)
    )
