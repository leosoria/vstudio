"""AP08: weekend clearing dates linked to supplied automatic FI payments."""
import json
import re
import tempfile
from pathlib import Path
from collections import Counter, defaultdict
from decimal import Decimal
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

def locate(folder, family, end, required=True):
    wanted = label(f'LBR {family}_{end:%Y%m%d}')
    paths = [
        p for p in Path(folder).rglob('*')
        if p.is_file() and p.suffix.lower() == '.xlsx'
        and not p.name.startswith('~$') and label(p.stem) == wanted
    ]
    require(len(paths) <= 1, 'AP08 duplicate source: ' + family)
    require(paths or not required, 'AP08 missing source: ' + family)
    return paths[0].resolve() if paths else None

def source_rows(path, expected):
    print('AP08 - Reading:', path.name, flush=True)
    book = load_workbook(path, read_only=True, data_only=False)
    try:
        require('Sheet1' in book.sheetnames, path.name + ': missing Sheet1.')
        iterator = book['Sheet1'].iter_rows()
        header = [text(c.value) for c in next(iterator, ())]
        while header and not header[-1]:
            header.pop()
        require(header == expected, path.name + ': unexpected layout.')
        for rn, cells in enumerate(iterator, 2):
            values = [c.value for c in cells]
            if not any(text(v) for v in values):
                continue
            require(not any(c.data_type == 'f' for c in cells),
                    path.name + ': formula in source.')
            require(not any(text(v) for v in values[len(expected):]),
                    path.name + ': data outside layout.')
            yield rn, (values + [None] * len(expected))[:len(expected)], book.epoch
    finally:
        book.close()

def settings(context):
    start = sap_date(context['module'].get('from'))
    end = sap_date(context['module'].get('to'))
    require(start and end and start <= end, 'AP08 invalid period.')
    raw = context['module'].get('companies')
    if isinstance(raw, (list, tuple, set)):
        companies = {ident(v, 4) for v in raw if text(v)}
    elif text(raw).upper() in {'ALL', '*', 'TODAS', 'TODOS'}:
        book = load_workbook(context['config_path'], read_only=True, data_only=False)
        try:
            iterator = book['companies'].iter_rows()
            header = [text(c.value).upper() for c in next(iterator)]
            require(header.count('INPUT') == 1, 'AP08 companies/Input ambiguous.')
            index = header.index('INPUT')
            companies = set()
            for row in iterator:
                cell = row[index]
                if text(cell.value):
                    require(cell.data_type != 'f', 'AP08 companies/Input formula.')
                    companies.add(ident(cell.value, 4))
        finally:
            book.close()
    else:
        companies = {
            ident(v, 4) for v in re.split(r'[,;|\s]+', text(raw)) if v
        }
    require(companies, 'AP08 companies empty.')
    raw = text(context['control'].get('param1'))
    options = json.loads(raw) if raw else {}
    require(isinstance(options, dict) and not set(options) - {
        'reversals', 'balance_tolerance'
    }, 'AP08 PARAM1 accepts reversals and balance_tolerance.')
    reversals = options.get('reversals', 'EXCLUDE_LINKED')
    require(reversals in {'KEEP', 'EXCLUDE_LINKED'}, 'AP08 invalid reversals.')
    tolerance = money(options.get('balance_tolerance', '0.01'))
    require(tolerance >= 0, 'AP08 negative tolerance.')
    return start, end, companies, reversals, tolerance

def trace(path, numbers):
    return str(path) + '#rows=' + ','.join(str(n) for n in sorted(numbers))

def write_output(context, end, records):
    visible = [
        'Company', 'Vendor Code', 'Payment Document', 'Payment Fiscal Year',
        'Clearing Date', 'Weekday', 'Payment Posting Date',
        'Amount Paid (FC)', 'Payment Currency', 'Payment Method',
        'Payment Document Type', 'Linked Document Count'
    ]
    technical = [
        'Payment Key', 'PAY Source', 'CLEARED Source', 'Linked Invoice Keys',
        'JOURNAL Source', 'Journal Validation', 'Review Status'
    ]
    columns = visible + technical
    folder = Path(context['output_folder'])
    folder.mkdir(parents=True, exist_ok=True)
    target = folder / f'LBR_Results_AP_{end:%Y%m%d}.xlsx'
    book = load_workbook(target) if target.exists() else Workbook()
    temporary = None
    try:
        if not target.exists():
            book.remove(book.active)
        if 'AP08' in book.sheetnames:
            book.remove(book['AP08'])
        sheet = book.create_sheet('AP08')
        sheet.append(columns)
        for record in records:
            require(all(len(str(v)) <= 32767 for v in record.values()),
                    'AP08 cell text/trace exceeds Excel limit.')
            sheet.append([
                float(record[name]) if isinstance(record[name], Decimal)
                else record[name] for name in columns
            ])
            for cell in sheet[sheet.max_row]:
                if isinstance(cell.value, str):
                    cell.data_type = 's'
        for cell in sheet[1]:
            cell.fill = PatternFill('solid', fgColor='D9EAF7')
            cell.font = Font(bold=True, color='000000')
        sheet.freeze_panes = 'A2'
        sheet.auto_filter.ref = f'A1:S{len(records)+1}'
        for index, name in enumerate(columns, 1):
            sheet.column_dimensions[get_column_letter(index)].width = 24
            fmt = (
                'dd/mm/yyyy' if name in {'Clearing Date', 'Payment Posting Date'}
                else '#,##0.00' if name == 'Amount Paid (FC)' else None
            )
            if fmt and records:
                for row in sheet.iter_rows(min_row=2, max_row=len(records)+1,
                                           min_col=index, max_col=index):
                    row[0].number_format = fmt
        sheet.column_dimensions.group('M', 'S', outline_level=1, hidden=True)
        sheet.column_dimensions['T'].collapsed = True
        note = (
            'Weekend clearing dates linked to supplied automatic FI payments. '
            'One row per payment; FC amount comes from PAY and is not allocated '
            'to invoices. Manual-payment coverage is incomplete. '
            'Weekend date does not establish execution time, bank settlement '
            'or missing authorization. Review status: PENDING.'
        )
        if not records:
            note = 'No matching weekend payments in comparable supplied data. ' + note
        sheet.cell(len(records)+3, 1, note)
        handle = tempfile.NamedTemporaryFile(
            prefix='LBR_AP08_', suffix='.xlsx', dir=folder, delete=False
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

def run_ap_008(context):
    start, end, companies, reversals, tolerance = settings(context)
    folder = context['input_folder']
    stats = Counter()
    payments, pay_rows, pay_paths = {}, defaultdict(set), {}
    linked_reversals, present = set(), set()
    for company in sorted(companies):
        path = locate(folder, 'AP_PAY_' + company, end, False)
        if path is None:
            continue
        present.add(company)
        for rn, v, epoch in source_rows(path, PAY_HEADER):
            stats['PAY rows read'] += 1
            if all(not text(v[i]) for i in (0, 1, 3, 4)):
                require(all(not text(x) for i, x in enumerate(v)
                            if i not in {9, 10, 11, 12, 13}),
                        'AP08 unclassified PAY total.')
                stats['PAY export totals'] += 1
                continue
            require(ident(v[3], 4) == company, 'AP08 PAY company mismatch.')
            flag = text(v[2]).upper()
            require(flag in {'', 'X'}, 'AP08 unknown proposal indicator.')
            if flag == 'X':
                stats['Proposal rows excluded'] += 1
                continue
            posting = sap_date(v[8], epoch)
            require(posting is not None, 'AP08 PAY date missing.')
            if not start <= posting <= end:
                continue
            amount, currency = money(v[10]), text(v[9]).upper()
            if (
                not all(useful(v[i]) for i in (4, 7, 15, 16, 17))
                or not re.fullmatch(r'[A-Z]{3}', currency)
                or useful(v[5]) or amount > 0
                or (text(v[11]) and text(v[11]).upper() != currency)
            ):
                stats['PAY rows pending evidence'] += 1
                continue
            if amount == 0:
                stats['Zero payment rows excluded'] += 1
                continue
            pk = (ident(v[15], 4), ident(v[17], 4), ident(v[16], 10))
            require(pk[0] == company and pk[2] == ident(v[7], 10)
                    and sap_date(v[18], epoch) == posting,
                    'AP08 PAY/BKPF join inconsistent.')
            rev = ident(v[20], 10) if useful(v[20]) else ''
            revyear = ident(v[21], 4) if useful(v[21]) else ''
            require(bool(rev) == bool(revyear), 'AP08 partial reversal link.')
            record = (
                ident(v[4], 10), posting, amount, currency,
                text(v[14]), text(v[19]), rev, revyear, text(v[23])
            )
            require(pk not in payments or payments[pk] == record,
                    'AP08 conflicting PAY document.')
            payments[pk] = record
            pay_rows[pk].add(rn)
            pay_paths[pk] = path
            if rev:
                linked_reversals.update({pk, (company, revyear, rev)})
            if useful(v[23]):
                linked_reversals.add(pk)

    declared = set()
    evidence = Path(folder) / f'LBR AP_PAY_COVERAGE_{end:%Y%m%d}.json'
    if evidence.exists():
        data = json.loads(evidence.read_text(encoding='utf-8-sig'))
        require(data.get('from') == str(start) and data.get('to') == str(end),
                'AP08 no-data declaration period mismatch.')
        values = data.get('sap_no_data_reported', [])
        require(isinstance(values, list) and all(isinstance(v, str) for v in values),
                'AP08 invalid no-data declaration.')
        declared = {ident(v, 4) for v in values} & companies
    require(not declared & present, 'AP08 PAY file/no-data conflict.')
    missing = companies - present - declared
    stats['Companies with SAP-no-data declaration'] = len(declared)
    stats['Companies without PAY source/evidence'] = len(missing)
    for company in sorted(declared):
        print('AP08 - SAP no data reported:', company)
    for company in sorted(missing):
        print('AP08 - Missing PAY source/evidence:', company)
    before = len(payments)
    payments = {
        pk: r for pk, r in payments.items()
        if reversals == 'KEEP' or pk not in linked_reversals
    }
    stats['Payments excluded by reversal links'] = before - len(payments)
    stats['Comparable FI payments'] = len(payments)
    weekends = {pk: r for pk, r in payments.items() if r[1].weekday() >= 5}
    stats['PAY payments with weekend posting date'] = len(weekends)
    payment_index = defaultdict(set)
    for pk, r in weekends.items():
        payment_index[(pk[0], pk[2], r[1])].add(pk)

    cleared = locate(folder, 'AP_CLEARED', end)
    seen = {}
    links = defaultdict(lambda: {'rows': set(), 'documents': set()})
    for rn, v, epoch in source_rows(cleared, CLEARED_HEADER):
        stats['CLEARED rows read'] += 1
        if all(not text(v[i]) for i in (0, 1, 2, 31)):
            require(all(not text(x) for i, x in enumerate(v)
                        if i not in {16, 19, 20, 21, 22}),
                    'AP08 unclassified CLEARED total.')
            continue
        if not all(useful(v[i]) for i in (0, 1, 2, 9, 31)):
            stats['CLEARED incomplete keys'] += 1
            continue
        ik = (ident(v[0], 4), ident(v[2], 4),
              ident(v[1], 10), ident(v[31], 3))
        if ik[0] not in companies:
            continue
        signature = tuple(text(x) for x in v)
        require(ik not in seen or seen[ik] == signature,
                'AP08 conflicting CLEARED position.')
        if ik in seen:
            stats['Identical CLEARED duplicates excluded'] += 1
            continue
        seen[ik] = signature
        clearing_date = sap_date(v[10], epoch)
        if not clearing_date or not start <= clearing_date <= end:
            continue
        if clearing_date.weekday() < 5:
            continue
        stats['Weekend CLEARED positions'] += 1
        candidates = payment_index.get(
            (ik[0], ident(v[11], 10), clearing_date), set()
        )
        if len(candidates) != 1:
            stats['Weekend positions without unique comparable PAY'] += 1
            continue
        pk = next(iter(candidates))
        if pk == ik[:3]:
            stats['Payment self-links excluded'] += 1
            continue
        if weekends[pk][0] != ident(v[9], 10):
            stats['Weekend CLEARED/PAY vendor mismatch'] += 1
            continue
        if reversals == 'EXCLUDE_LINKED' and (useful(v[33]) or useful(v[34])):
            stats['Weekend positions excluded by reversal links'] += 1
            continue
        links[pk]['rows'].add(rn)
        links[pk]['documents'].add(ik[:3])
    stats['Weekend PAY without qualifying supplied CLEARED link'] = (
        len(weekends) - len(links)
    )

    journal_path = locate(folder, 'AP12_JOURNAL', end, False)
    journals, journal_seen = {}, {}
    if links and journal_path:
        for rn, v, epoch in source_rows(journal_path, JOURNAL_HEADER):
            pk = (ident(v[0], 4), ident(v[2], 4), ident(v[1], 10))
            if pk not in links:
                continue
            require(useful(v[3]), 'AP08 JOURNAL item missing.')
            item = ident(v[3], 3)
            signature = tuple(text(x) for x in v)
            key = (pk, item)
            require(key not in journal_seen or journal_seen[key] == signature,
                    'AP08 conflicting JOURNAL position.')
            if key in journal_seen:
                continue
            journal_seen[key] = signature
            dc = text(v[9]).upper()
            amount, local = money(v[10]), money(v[12])
            require(dc in {'S', 'H'} and amount >= 0 and local >= 0,
                    'AP08 invalid JOURNAL sign/amount.')
            j = journals.setdefault(pk, {
                'dc': Decimal(0), 'lc': Decimal(0), 'rows': set(),
                'currencies': set(), 'vendors': set()
            })
            sign = 1 if dc == 'S' else -1
            j['dc'] += sign * amount
            j['lc'] += sign * local
            j['rows'].add(rn)
            if text(v[11]):
                j['currencies'].add(text(v[11]).upper())
            if text(v[4]).upper() == 'K':
                j['vendors'].add(ident(v[7], 10) if useful(v[7]) else '')

    output = []
    for pk in sorted(links, key=lambda k: (k[0], weekends[k][1], k[1], k[2])):
        r, linked = weekends[pk], links[pk]
        j = journals.get(pk)
        if j is None:
            validation = 'PENDING: payment journal not supplied'
        elif abs(j['dc']) > tolerance or abs(j['lc']) > tolerance:
            validation = 'PENDING: supplied payment journal not balanced'
        elif j['currencies'] - {r[3]}:
            validation = 'PENDING: payment journal currency mismatch'
        elif j['vendors'] != {r[0]}:
            validation = 'PENDING: payment journal vendor mismatch'
        else:
            validation = 'OK: supplied payment journal balanced'
        stats['Journal validation - ' + validation] += 1
        output.append({
            'Company': pk[0], 'Vendor Code': r[0],
            'Payment Document': pk[2], 'Payment Fiscal Year': pk[1],
            'Clearing Date': r[1],
            'Weekday': 'Saturday' if r[1].weekday() == 5 else 'Sunday',
            'Payment Posting Date': r[1],
            'Amount Paid (FC)': -r[2], 'Payment Currency': r[3],
            'Payment Method': r[4], 'Payment Document Type': r[5],
            'Linked Document Count': len(linked['documents']),
            'Payment Key': '|'.join(pk),
            'PAY Source': trace(pay_paths[pk], pay_rows[pk]),
            'CLEARED Source': trace(cleared, linked['rows']),
            'Linked Invoice Keys': ' ; '.join(
                '|'.join(dk) for dk in sorted(linked['documents'])
            ),
            'JOURNAL Source': trace(journal_path, j['rows']) if j else '',
            'Journal Validation': validation, 'Review Status': 'PENDING'
        })
    path = write_output(context, end, output)
    stats['Output unique weekend payments'] = len(output)
    for name, value in stats.items():
        print(f'AP08 - {name}: {value}')
    print('AP08 - Status: PENDING')
    print('AP08 - Scope: weekend clearing dates linked to supplied automatic payments.')
    print('AP08 - Manual payments and older invoices may not be fully covered.')
    print('AP08 - Date is not bank settlement or payment-run execution timestamp.')
    print('AP08 - Weekend payment does not establish missing authorization.')
    print('AP08 - Output:', path)
    return dict(status='PENDING', output_file=path, sheet_name='AP08',
                rows=len(output), summary=dict(stats))
