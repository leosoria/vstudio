
"""AP11: PO document date after invoice date. PARAM1 JSON overrides."""
import json
from collections import Counter
from pathlib import Path
from openpyxl import load_workbook
from core.ap_common import (
    text, ident, sap_date, money, settings, discover, write_report,
)

INVOICES = (
    'CoCd|Doc. No.|Year|InvItem|Inv. Pty|Doc. Type|Doc. Date|'
    'Pstng Date|Entry Dte|User name|Crcy|Reference|I|St|Rvrsd by|'
    'Year|Purch.Doc.|Item|D/C|Amount|Crcy|Quantity|OUn|Ref. Doc.|Year|RfIt'
).split('|')

ORDERS = (
    'CoCd|Purch.Doc.|Item|Vendor|Doc. Date|Created by|Material|'
    'PO Quantity|OUn|OUn|Net Price|Crcy|Per|Crcy|Net Value|Crcy|'
    'Short Text|Type|POrg|PGr|Plnt|D|DCI|FIn|Purch.Req.|Item|'
    'Crcy|A|Name 1|Grp|Strat|Rel|Rel.stat|Purch.Doc.|Purch.Doc.|'
    'Item|SAA|G/L Acct'
).split('|')

def require(condition, message):
    if not condition:
        raise ValueError(message)

def _options(context):
    raw = text(context['control'].get('param1'))
    options = json.loads(raw) if raw else {}
    allowed = {'invoice_indicators', 'statuses', 'min_days', 'reversals'}
    require(isinstance(options, dict) and not set(options) - allowed,
            'AP11 PARAM1: invoice_indicators, statuses, min_days, reversals')
    selected = {}
    for name, default in (('invoice_indicators', 'X'), ('statuses', '5')):
        value = options.get(name, default)
        require(isinstance(value, str), 'AP11 ' + name + ' must be text')
        selected[name] = {
            part.strip().upper() for part in value.split(',')
            if part.strip()
        }
        require(bool(selected[name]), 'AP11 ' + name + ' cannot be empty')
    base = {
        name: options[name] for name in ('min_days', 'reversals')
        if name in options
    }
    base.setdefault('reversals', 'EXCLUDE_LINKED')
    config = settings(dict(
        context, control=dict(context['control'], param1=json.dumps(base))
    ))
    config.update(selected)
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
        require(headers == (INVOICES if family == 'INVOICES' else ORDERS),
                path.name + ': unexpected layout')
        for rn, cells in enumerate(iterator, 2):
            if not any(text(cell.value) for cell in cells):
                continue
            require(not any(cell.data_type == 'f' for cell in cells),
                    f'{path.name}, row {rn}: formula')
            yield [cell.value for cell in cells], rn, book.epoch
    finally:
        book.close()

def _trace(path, rn):
    return str(Path(path).resolve()) + '#row=' + str(rn)

def _date(value, epoch, location):
    result = sap_date(value, epoch)
    require(result is not None, location + ': missing date')
    return result

def run_ap_011(context):
    config = _options(context)
    metrics = Counter()
    paths = {
        family: discover(context, family, config['end'])
        for family in ('INVOICES', 'ORDERS')
    }
    orders = {}
    for path in paths['ORDERS']:
        print('AP11 - Reading:', path.name, flush=True)
        for v, rn, epoch in _rows(path, 'ORDERS'):
            location = f'{path.name}, row {rn}'
            metrics['ORDERS rows read'] += 1
            blanks = [not text(v[i]) for i in (0, 1, 2)]
            if all(blanks) and all(
                not text(value) for i, value in enumerate(v)
                if i not in {7, 8, 9, 10, 11, 12, 13, 14, 15, 26}
            ):
                metrics['ORDERS export totals'] += 1
                continue
            require(not any(blanks), location + ': incomplete PO key')
            key = (ident(v[0], 4), ident(v[1], 10), ident(v[2], 5))
            if config['companies'] is not None and key[0] not in config['companies']:
                continue
            record = dict(
                date=_date(v[4], epoch, location),
                vendor=ident(v[3], 10),
                material=text(v[6]),
                description=text(v[16]),
                dtype=text(v[17]),
                creator=text(v[5]),
            )
            require(record['vendor'], location + ': missing PO vendor')
            # The fields used by this analysis must agree across repeated PO lines.
            signature = tuple(record.items())
            source = _trace(path, rn)
            if key in orders:
                require(orders[key]['signature'] == signature,
                        'AP11 contradictory PO date/vendor/display fields: ' + repr(key))
                orders[key]['sources'].append(source)
                metrics['Repeated PO keys with consistent analysis fields'] += 1
            else:
                record.update(signature=signature, sources=[source])
                orders[key] = record

    invoices = {}
    headers = {}
    linked = set()
    for path in paths['INVOICES']:
        print('AP11 - Reading:', path.name, flush=True)
        for v, rn, epoch in _rows(path, 'INVOICES'):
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
            source = _trace(path, rn)
            if key in invoices:
                require(invoices[key]['raw'] == raw,
                        'AP11 contradictory invoice position: ' + repr(key))
                invoices[key]['sources'].append(source)
                metrics['Identical invoice duplicates'] += 1
                continue
            record = dict(
                vendor=ident(v[4], 10),
                dtype=text(v[5]).upper(),
                docdate=_date(v[6], epoch, location),
                posting=_date(v[7], epoch, location),
                entry=_date(v[8], epoch, location),
                user=text(v[9]),
                currency=text(v[10]).upper(),
                reference=text(v[11]),
                indicator=text(v[12]).upper(),
                status=text(v[13]).upper(),
                reversal=ident(v[14], 10),
                reversalyear=ident(v[15], 4),
                po=ident(v[16], 10),
                poitem=ident(v[17], 5),
                dc=text(v[18]).upper(),
                amount=money(v[19]),
                quantity=money(v[21]),
                unit=text(v[22]),
                raw=raw,
                sources=[source],
            )
            require(record['vendor'] and record['dtype'] and record['user']
                    and record['dc'] in {'S', 'H'} and record['currency'],
                    location + ': missing/invalid invoice attributes')
            other_currency = text(v[20]).upper()
            require(not other_currency or other_currency == record['currency'],
                    location + ': inconsistent invoice currencies')
            header = tuple(record[name] for name in (
                'vendor', 'dtype', 'docdate', 'posting', 'entry', 'user',
                'currency', 'reference', 'indicator', 'status',
                'reversal', 'reversalyear'
            ))
            require(key[:3] not in headers or headers[key[:3]] == header,
                    'AP11 contradictory invoice header: ' + repr(key[:3]))
            headers[key[:3]] = header
            invoices[key] = record
            if record['reversal']:
                linked.add(key[:3])
                if record['reversalyear']:
                    linked.add((key[0], record['reversalyear'], record['reversal']))

    require(invoices, 'AP11 no invoice population for configured companies')
    output = []
    missing_documents = set()
    eligible_documents = set()
    comparable_documents = set()

    for key, r in sorted(invoices.items()):
        if not config['start'] <= r['posting'] <= config['end']:
            metrics['Invoice positions outside posting period'] += 1
            continue
        metrics['Scoped invoice positions'] += 1
        if (r['indicator'] not in config['invoice_indicators']
                or r['status'] not in config['statuses']):
            metrics['Positions excluded by invoice indicator/status'] += 1
            continue
        if config['reversals'] == 'EXCLUDE_LINKED' and key[:3] in linked:
            metrics['Positions excluded by reversal links'] += 1
            continue
        metrics['Eligible invoice positions'] += 1
        eligible_documents.add(key[:3])
        po_key = (key[0], r['po'], r['poitem'])
        if not r['po'] or not r['poitem']:
            metrics['Eligible positions without PO reference'] += 1
            missing_documents.add(key[:3])
            continue
        if po_key not in orders:
            metrics['Eligible positions with PO not supplied'] += 1
            missing_documents.add(key[:3])
            continue
        po = orders[po_key]
        comparable_documents.add(key[:3])
        metrics['Comparable invoice positions'] += 1
        if r['vendor'] != po['vendor']:
            metrics['Comparable positions with different invoice/PO vendors'] += 1
        delta = (po['date'] - r['docdate']).days
        if delta < config['min_days']:
            continue
        output.append({
            'Company': key[0],
            'Document Number': key[2],
            'Fiscal Year': key[1],
            'Invoice Item': key[3],
            'Trigger': 'YES',
            'Vendor Code': r['vendor'],
            'PO Number': r['po'],
            'PO Item': r['poitem'],
            'PO Vendor Code': po['vendor'],
            'Document Date': r['docdate'],
            'PO Date': po['date'],
            'Days PO After Invoice': delta,
            'Posting Date': r['posting'],
            'Reference': r['reference'],
            'Document Type': r['dtype'],
            'Invoice Item Amount': r['amount'],
            'Document Currency': r['currency'],
            'Invoice Quantity': r['quantity'],
            'Invoice Unit': r['unit'],
            'Material': po['material'],
            'PO Description': po['description'],
            'Invoice Key': '|'.join(key[:3]),
            'Invoice Position Key': '|'.join(key),
            'PO Position Key': '|'.join(po_key),
            'Debit Credit': r['dc'],
            'Invoice Indicator': r['indicator'],
            'Invoice Status': r['status'],
            'Entry Date': r['entry'],
            'Entered By': r['user'],
            'PO Created By': po['creator'],
            'PO Document Type': po['dtype'],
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

    missing = (
        metrics['Eligible positions without PO reference']
        + metrics['Eligible positions with PO not supplied']
    )
    metrics['Eligible invoice documents'] = len(eligible_documents)
    metrics['Documents with comparable positions'] = len(comparable_documents)
    metrics['Documents with coverage pending'] = len(missing_documents)
    metrics['Exception documents'] = len({
        row['Invoice Key'] for row in output
    })
    metrics['Trigger positions'] = len(output)
    metrics['Output positions'] = len(output)
    status = 'PENDING' if missing else 'OK'

    visible = [
        'Company', 'Document Number', 'Fiscal Year', 'Invoice Item', 'Trigger',
        'Vendor Code', 'PO Number', 'PO Item', 'PO Vendor Code',
        'Document Date', 'PO Date', 'Days PO After Invoice', 'Posting Date',
        'Reference', 'Document Type', 'Invoice Item Amount', 'Document Currency',
        'Invoice Quantity', 'Invoice Unit', 'Material', 'PO Description'
    ]
    technical = [
        'Invoice Key', 'Invoice Position Key', 'PO Position Key', 'Debit Credit',
        'Invoice Indicator', 'Invoice Status', 'Entry Date', 'Entered By',
        'PO Created By', 'PO Document Type', 'Reversal Link Status',
        'Reversal Document', 'Reversal Year', 'INVOICES Sources', 'ORDERS Sources'
    ]
    note = (
        'Analysis pending: purchase order evidence is missing for part of '
        'the eligible population. No exceptions were identified among '
        'the comparable positions supplied.'
        if missing else
        'No exceptions were identified in the supplied comparable data '
        'for the analysis period. PO document date does not establish '
        'the actual creation date.'
    )
    path = write_report(
        context, output, config, metrics, sheet_name='AP11',
        visible=visible, technical=technical, empty_note=note
    )
    for name, value in metrics.items():
        print(f'AP11 - {name}: {value}')
    print('AP11 - Status:', status)
    print('AP11 - Invoice indicators:', ','.join(sorted(config['invoice_indicators'])))
    print('AP11 - Invoice statuses:', ','.join(sorted(config['statuses'])))
    print('AP11 - Minimum days:', config['min_days'])
    print('AP11 - Reversals:', config['reversals'])
    print('AP11 - Comparison: EKKO-BEDAT > RBKP-BLDAT; scope RBKP-BUDAT.')
    print('AP11 - Date comparison does not establish actual PO creation/approval.')
    print('AP11 - Missing PO evidence is pending coverage, not zero exceptions.')
    print('AP11 - MM invoice positions; no FI journal balance is required.')
    print('AP11 - Amounts/quantities are invoice-position values, not header totals.')
    print('AP11 - Current PO extract does not certify historical field values.')
    print('AP11 - Output:', path)
    return dict(
        status=status, output_file=path, sheet_name='AP11',
        rows=len(output), summary=dict(metrics)
    )
