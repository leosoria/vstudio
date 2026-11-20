
"""AP13 V1: period net invoicing versus current PO value; preliminary scope."""
import json
import os
import re
import tempfile
from collections import Counter, defaultdict
from decimal import Decimal
from pathlib import Path
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter
from core.ap_common import text, ident, money, settings, discover

ORDER38 = (
    'CoCd|Purch.Doc.|Item|Vendor|Doc. Date|Created by|Material|PO Quantity|'
    'OUn|OUn|Net Price|Crcy|Per|Crcy|Net Value|Crcy|Short Text|Type|'
    'POrg|PGr|Plnt|D|DCI|FIn|Purch.Req.|Item|Crcy|A|Name 1|Grp|Strat|'
    'Rel|Rel.stat|Purch.Doc.|Purch.Doc.|Item|SAA|G/L Acct'
).split('|')
ORDER37 = (
    'CoCd|Purch.Doc.|Item|Vendor|Doc. Date|Created by|Material|PO Quantity|'
    'OUn|OUn|Net Price|Crcy|Per|Crcy|Net Value|Crcy|Short Text|Type|'
    'POrg|PGr|D|DCI|FIn|Purch.Req.|Item|Crcy|A|Name 1|Grp|Strat|'
    'Rel|Rel.stat|D|Plnt|Vendor|Name 2|Name 3'
).split('|')
INVOICES = (
    'CoCd|Doc. No.|Year|InvItem|Inv. Pty|Doc. Type|Doc. Date|Pstng Date|'
    'Entry Dte|User name|Crcy|Reference|I|St|Rvrsd by|Year|Purch.Doc.|'
    'Item|D/C|Amount|Crcy|Quantity|OUn|Ref. Doc.|Year|RfIt'
).split('|')

def require(condition, message):
    if not condition:
        raise ValueError(message)

def _options(context):
    raw = text(context['control'].get('param1'))
    options = json.loads(raw) if raw else {}
    allowed = {'statuses', 'invoice_indicators', 'reversals', 'amount_tolerance'}
    require(isinstance(options, dict) and not set(options) - allowed,
            'AP13 PARAM1: statuses, invoice_indicators, reversals, amount_tolerance')
    selected = {}
    for name, default in (
        ('statuses', '5'), ('invoice_indicators', 'X,<BLANK>')
    ):
        value = options.get(name, default)
        require(isinstance(value, str), name + ' must be text')
        parts = {part.strip().upper() for part in value.split(',') if part.strip()}
        require(parts, name + ' cannot be empty')
        selected[name] = {'' if part == '<BLANK>' else part for part in parts}
    base = {'reversals': options.get('reversals', 'EXCLUDE_LINKED')}
    config = settings(dict(
        context, control=dict(context['control'], param1=json.dumps(base))
    ))
    tolerance = money(options.get('amount_tolerance', '0'))
    require(tolerance >= 0, 'AP13 amount_tolerance must be >=0')
    config.update(selected)
    config['amount_tolerance'] = tolerance
    return config

def _rows(path, family):
    book = load_workbook(path, read_only=True, data_only=False)
    try:
        require('Sheet1' in book.sheetnames, path.name + ': missing Sheet1')
        iterator = book['Sheet1'].iter_rows()
        first = next(iterator, None)
        require(first is not None, path.name + ': empty workbook')
        headers = [text(cell.value) for cell in first]
        while headers and not headers[-1]:
            headers.pop()
        accepted = [INVOICES] if family == 'INVOICES' else [ORDER38, ORDER37]
        require(headers in accepted, path.name + ': unexpected layout')
        for rn, cells in enumerate(iterator, 2):
            if not any(text(cell.value) for cell in cells):
                continue
            require(not any(cell.data_type == 'f' for cell in cells),
                    f'{path.name}, row {rn}: formula')
            values = [cell.value for cell in cells]
            require(not any(text(value) for value in values[len(headers):]),
                    f'{path.name}, row {rn}: data outside layout')
            values = values[:len(headers)]
            values += [None] * (len(headers) - len(values))
            yield headers, values, rn, book.epoch
    finally:
        book.close()

def _date(value, epoch, location):
    from core.ap_common import sap_date
    result = sap_date(value, epoch)
    require(result is not None, location + ': missing date')
    return result

def _source(path, rn):
    return str(Path(path).resolve()) + '#row=' + str(rn)

def _load(context, config):
    paths = {
        family: discover(context, family, config['end'])
        for family in ('ORDERS', 'INVOICES')
    }
    metrics = Counter()
    orders = {}
    for path in paths['ORDERS']:
        print('AP13 - Reading:', path.name, flush=True)
        for headers, v, rn, epoch in _rows(path, 'ORDERS'):
            location = f'{path.name}, row {rn}'
            metrics['ORDERS rows read'] += 1
            total_columns = set(range(7, 16)) | {
                i for i, heading in enumerate(headers) if heading == 'Crcy'
            }
            blanks = [not text(v[i]) for i in (0, 1, 2)]
            if all(blanks) and all(
                not text(value) for i, value in enumerate(v)
                if i not in total_columns
            ):
                metrics['ORDERS export totals'] += 1
                continue
            require(not any(blanks), location + ': incomplete PO key')
            key = (ident(v[0], 4), ident(v[1], 10), ident(v[2], 5))
            if config['companies'] is not None and key[0] not in config['companies']:
                continue
            record = dict(
                amount=money(v[14]),
                currency=text(v[13]).upper(),
                amount_currency=text(v[15]).upper(),
                vendor=ident(v[3], 10),
                date=_date(v[4], epoch, location),
                material=text(v[6]),
                description=text(v[16]),
            )
            signature = tuple(record.items())
            if key in orders:
                require(orders[key]['signature'] == signature,
                        'AP13 contradictory PO analysis fields: ' + repr(key))
                orders[key]['sources'].append(_source(path, rn))
                metrics['Repeated PO rows collapsed'] += 1
            else:
                record.update(signature=signature, sources=[_source(path, rn)])
                orders[key] = record

    invoices = {}
    headers_by_doc = {}
    linked = set()
    for path in paths['INVOICES']:
        print('AP13 - Reading:', path.name, flush=True)
        for headers, v, rn, epoch in _rows(path, 'INVOICES'):
            location = f'{path.name}, row {rn}'
            metrics['INVOICES rows read'] += 1
            blanks = [not text(v[i]) for i in (0, 1, 2, 3)]
            if all(blanks) and all(
                not text(value) for i, value in enumerate(v)
                if i not in {10, 19, 20, 21, 22}
            ):
                metrics['INVOICES export totals'] += 1
                continue
            require(not any(blanks), location + ': incomplete invoice key')
            key = (
                ident(v[0], 4), ident(v[2], 4),
                ident(v[1], 10), ident(v[3], 6)
            )
            if config['companies'] is not None and key[0] not in config['companies']:
                continue
            raw = tuple((type(value).__name__, text(value)) for value in v)
            if key in invoices:
                require(invoices[key]['raw'] == raw,
                        'AP13 contradictory invoice position: ' + repr(key))
                invoices[key]['sources'].append(_source(path, rn))
                metrics['Identical invoice duplicates'] += 1
                continue
            record = dict(
                vendor=ident(v[4], 10), dtype=text(v[5]).upper(),
                docdate=_date(v[6], epoch, location),
                posting=_date(v[7], epoch, location),
                currency=text(v[10]).upper(), reference=text(v[11]),
                indicator=text(v[12]).upper(), status=text(v[13]).upper(),
                reversal=ident(v[14], 10), reversalyear=ident(v[15], 4),
                po=ident(v[16], 10), poitem=ident(v[17], 5),
                dc=text(v[18]).upper(), amount=money(v[19]),
                other_currency=text(v[20]).upper(),
                raw=raw, sources=[_source(path, rn)],
            )
            require(record['vendor'] and record['dtype']
                    and record['dc'] in {'S', 'H'},
                    location + ': missing vendor/type or invalid D/C')
            header = tuple(record[name] for name in (
                'vendor', 'dtype', 'docdate', 'posting', 'currency',
                'reference', 'indicator', 'status', 'reversal', 'reversalyear'
            ))
            require(key[:3] not in headers_by_doc
                    or headers_by_doc[key[:3]] == header,
                    'AP13 contradictory invoice header: ' + repr(key[:3]))
            headers_by_doc[key[:3]] = header
            invoices[key] = record
            if record['reversal']:
                linked.add(key[:3])
                if record['reversalyear']:
                    linked.add((key[0], record['reversalyear'], record['reversal']))
    require(invoices, 'AP13 no invoice population for configured companies')
    return orders, invoices, linked, metrics

def _select(orders, invoices, linked, config, metrics):
    groups = defaultdict(list)
    signed = {}
    for key, r in invoices.items():
        if not config['start'] <= r['posting'] <= config['end']:
            metrics['Invoice positions outside period'] += 1
            continue
        metrics['Scoped invoice positions'] += 1
        if (r['status'] not in config['statuses']
                or r['indicator'] not in config['invoice_indicators']):
            metrics['Positions excluded by indicator/status'] += 1
            continue
        if config['reversals'] == 'EXCLUDE_LINKED' and key[:3] in linked:
            metrics['Positions excluded by reversal links'] += 1
            continue
        metrics['Eligible invoice/credit positions'] += 1
        if not r['po'] or not r['poitem']:
            metrics['Eligible positions without PO reference'] += 1
            continue
        po_key = (key[0], r['po'], r['poitem'])
        groups[po_key].append(key)
        signed[key] = r['amount'] if r['dc'] == 'S' else -r['amount']

    reasons = Counter()
    comparable = {}
    candidates = {}
    for po_key, keys in sorted(groups.items()):
        # Each currency is netted separately from the start.
        amounts = defaultdict(lambda: Decimal(0))
        invalid_currency = False
        for key in keys:
            r = invoices[key]
            currency = r['currency']
            if (not re.fullmatch(r'[A-Z]{3}', currency)
                    or (r['other_currency'] and r['other_currency'] != currency)):
                invalid_currency = True
            amounts[currency] += signed[key]

        reason = None
        po = orders.get(po_key)
        if po is None:
            reason = 'PO not supplied'
        elif not re.fullmatch(r'[A-Z]{3}', po['currency']):
            reason = 'PO document currency missing/invalid'
        elif po['amount_currency'] and po['amount_currency'] != po['currency']:
            reason = 'PO value currency inconsistent'
        elif invalid_currency or len(amounts) != 1:
            reason = 'Invoice currencies invalid or multiple'
        elif next(iter(amounts)) != po['currency']:
            reason = 'Invoice and PO currencies differ'
        elif po['amount'] <= 0:
            reason = 'PO value zero or negative'

        if reason:
            reasons[reason] += 1
            metrics['Positions with comparison pending'] += len(keys)
            continue

        net = amounts[po['currency']]
        comparable[po_key] = (keys, net)
        if net < 0:
            metrics['Comparable PO positions with negative period net'] += 1
        if net - po['amount'] > config['amount_tolerance']:
            candidates[po_key] = (keys, net)

    metrics['Referenced PO positions'] = len(groups)
    metrics['Comparable PO positions'] = len(comparable)
    metrics['PO positions with comparison pending'] = sum(reasons.values())
    metrics['Potential excess PO positions'] = len(candidates)
    metrics['Comparison pending positions total'] = (
        metrics['Positions with comparison pending']
        + metrics['Eligible positions without PO reference']
    )
    require(
        metrics['Eligible invoice/credit positions']
        == metrics['Comparison pending positions total']
        + sum(len(keys) for keys, net in comparable.values()),
        'AP13 population reconciliation failed'
    )
    output = []
    for po_key, (keys, net) in sorted(candidates.items()):
        po = orders[po_key]
        for key in sorted(keys):
            r = invoices[key]
            output.append({
                'Company': key[0],
                'PO Number': po_key[1],
                'PO Item': po_key[2],
                'PO Vendor Code': po['vendor'],
                'Current PO Value': po['amount'],
                'Period Net Invoiced': net,
                'Excess Amount': net - po['amount'],
                'Document Currency': po['currency'],
                'Document Number': key[2],
                'Fiscal Year': key[1],
                'Invoice Item': key[3],
                'Trigger': 'YES',
                'Vendor Code': r['vendor'],
                'Document Date': r['docdate'],
                'Posting Date': r['posting'],
                'Reference': r['reference'],
                'Document Type': r['dtype'],
                'Signed Invoice Item Amount': signed[key],
                'Material': po['material'],
                'PO Description': po['description'],
                'PO Position Key': '|'.join(po_key),
                'Invoice Position Key': '|'.join(key),
                'Debit Credit': r['dc'],
                'Invoice Indicator': r['indicator'],
                'Invoice Status': r['status'],
                'PO Date': po['date'],
                'PO Value Currency Field': po['amount_currency'],
                'Reversal Link Status': (
                    'REFERENCE_PRESENT' if r['reversal'] else
                    'REFERENCED_BY_ANOTHER_DOCUMENT' if key[:3] in linked else
                    'NO_LINK_OBSERVED'
                ),
                'Reversal Document': r['reversal'],
                'Reversal Year': r['reversalyear'],
                'INVOICES Sources': ' ; '.join(sorted(set(r['sources']))),
                'ORDERS Sources': ' ; '.join(sorted(set(po['sources']))),
            })
    metrics['Exception MM invoice documents'] = len({
        (r['Company'], r['Fiscal Year'], r['Document Number']) for r in output
    })
    metrics['Output invoice/credit positions'] = len(output)
    return output, reasons

def _write(context, output, config, pending):
    visible = [
        'Company', 'PO Number', 'PO Item', 'PO Vendor Code',
        'Current PO Value', 'Period Net Invoiced', 'Excess Amount',
        'Document Currency', 'Document Number', 'Fiscal Year', 'Invoice Item',
        'Trigger', 'Vendor Code', 'Document Date', 'Posting Date', 'Reference',
        'Document Type', 'Signed Invoice Item Amount', 'Material', 'PO Description'
    ]
    technical = [
        'PO Position Key', 'Invoice Position Key', 'Debit Credit',
        'Invoice Indicator', 'Invoice Status', 'PO Date', 'PO Value Currency Field',
        'Reversal Link Status', 'Reversal Document', 'Reversal Year',
        'INVOICES Sources', 'ORDERS Sources'
    ]
    columns = visible + technical
    folder = Path(context['output_folder'])
    folder.mkdir(parents=True, exist_ok=True)
    path = folder / f'LBR_Results_AP_{config["end"]:%Y%m%d}.xlsx'
    book = load_workbook(path) if path.exists() else Workbook()
    temporary = None
    try:
        if not path.exists():
            book.remove(book.active)
        if 'AP13' in book.sheetnames:
            book.remove(book['AP13'])
        ws = book.create_sheet('AP13')
        require(len(output) < 1048576, 'AP13 exceeds Excel row limit')
        ws.append(columns)
        for r in output:
            require(all(len(str(value)) <= 32767 for value in r.values()),
                    'AP13 text/trace exceeds Excel cell limit')
            ws.append([
                float(r[name]) if isinstance(r[name], Decimal) else r[name]
                for name in columns
            ])
        amount_names = {
            'Current PO Value', 'Period Net Invoiced', 'Excess Amount',
            'Signed Invoice Item Amount'
        }
        for row in ws.iter_rows(min_row=2):
            for index, cell in enumerate(row):
                if isinstance(cell.value, str):
                    cell.data_type = 's'
                if columns[index] in amount_names:
                    cell.number_format = '#,##0.00'
                elif columns[index] in {'Document Date', 'Posting Date', 'PO Date'}:
                    cell.number_format = 'dd/mm/yyyy'
        for cell in ws[1]:
            cell.fill = PatternFill('solid', fgColor='D9EAF7')
            cell.font = Font(bold=True, color='000000')
        ws.freeze_panes = 'A2'
        ws.auto_filter.ref = f'A1:{get_column_letter(len(columns))}{len(output)+1}'
        for index, name in enumerate(columns, 1):
            ws.column_dimensions[get_column_letter(index)].width = (
                40 if name == 'PO Description' else 22
            )
        ws.column_dimensions.group(
            get_column_letter(len(visible) + 1),
            get_column_letter(len(columns)), hidden=True, outline_level=1
        )
        ws.column_dimensions[get_column_letter(len(columns) + 1)].collapsed = True
        if not output:
            note = (
                'Analysis pending for positions without comparable evidence. '
                'No excess was identified among the comparable positions supplied.'
                if pending else
                'No excess was identified in the supplied period net invoicing '
                'against current PO values. Historical approved values were not assessed.'
            )
            ws.cell(3, 1, note)
        with tempfile.NamedTemporaryFile(dir=folder, suffix='.xlsx', delete=False) as f:
            temporary = Path(f.name)
        book.save(temporary)
        os.replace(temporary, path)
        temporary = None
    finally:
        book.close()
        if temporary is not None and temporary.exists():
            temporary.unlink()
    return path

def run_ap_013(context):
    config = _options(context)
    orders, invoices, linked, metrics = _load(context, config)
    output, reasons = _select(orders, invoices, linked, config, metrics)
    pending = metrics['Comparison pending positions total'] > 0
    status = 'PENDING' if pending else 'OK'
    path = _write(context, output, config, pending)
    for name, value in metrics.items():
        print(f'AP13 - {name}: {value}')
    for name, value in reasons.items():
        print(f'AP13 - Pending PO positions - {name}: {value}')
    print('AP13 - Status:', status)
    print('AP13 - Preliminary scope: period net invoicing versus current PO value.')
    print('AP13 - Historical approved PO amounts are not assessed.')
    print('AP13 - No full-lifetime invoicing claim; only supplied posting period.')
    print('AP13 - Currencies are separated before netting; no FX conversion.')
    print('AP13 - Amount tolerance:', config['amount_tolerance'])
    print('AP13 - Reversals:', config['reversals'])
    print('AP13 - PO value/net/excess repeat on component rows: do not sum repeated totals.')
    print('AP13 - Trigger YES identifies every supplied component of an excess PO group, including credits.')
    print('AP13 - MM invoice numbers; no FI journal balance required.')
    print('AP13 - Taxes, ancillary costs and subsequent adjustments not independently reconciled.')
    print('AP13 - Source completeness and historical PO values not certified.')
    print('AP13 - Output:', path)
    return dict(
        status=status, output_file=path, sheet_name='AP13',
        rows=len(output), summary=dict(metrics)
    )
