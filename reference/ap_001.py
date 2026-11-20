
"""AP01: candidate duplicate automatic payment documents."""
import json
import re
from collections import Counter, defaultdict
from pathlib import Path
from openpyxl import load_workbook
from core.ap_common import (
    text, ident, money, sap_date, settings, label, write_report
)

PAY_HEADERS = (
    'Run On|ID|REGUH-XVORL|Paying CC|Vendor|Customer|Pmnt recipient|'
    'Payment|Pstng Date|Crcy|Amount paid (FC)|Crcy|Amnt paid in LC|'
    'Crcy|P|CoCd|DocumentNo|Year|Pstng Date|Doc. Type|Rev. with|'
    'Year|Reason|Reversal'
).split('|')


def require(ok, message):
    if not ok:
        raise ValueError(message)


def _options(context):
    raw = text(context['control'].get('param1'))
    options = json.loads(raw) if raw else {}
    require(
        isinstance(options, dict)
        and not set(options) - {'window_days', 'reversals'},
        'AP01 PARAM1: window_days, reversals'
    )
    window = options.get('window_days', 30)
    require(
        isinstance(window, int)
        and not isinstance(window, bool)
        and window >= 0,
        'AP01 window_days must be integer >= 0'
    )
    config = settings(dict(
        context,
        control=dict(
            context['control'],
            param1=json.dumps({
                'reversals': options.get('reversals', 'EXCLUDE_LINKED')
            })
        )
    ))
    if config['companies'] is None:
        book = load_workbook(
            Path(context['config_path']),
            read_only=True,
            data_only=False
        )
        try:
            ws = book['companies']
            cols = [
                c.column for c in ws[1]
                if text(c.value).upper() == 'INPUT'
            ]
            require(len(cols) == 1, 'companies/Input missing or ambiguous')
            companies = set()
            for row in ws.iter_rows(min_row=2):
                cell = row[cols[0] - 1]
                if text(cell.value):
                    require(
                        cell.data_type != 'f',
                        'companies/Input formula'
                    )
                    companies.add(ident(cell.value, 4))
        finally:
            book.close()
    else:
        companies = config['companies']
    require(companies, 'AP01 no configured paying companies')
    config.update(window_days=window, companies=companies)
    return config


def _load(context, config):
    folder = Path(context['input_folder'])
    files = {}
    for path in folder.rglob('*'):
        if (
            not path.is_file()
            or path.suffix.lower() != '.xlsx'
            or path.name.startswith('~$')
        ):
            continue
        for company in config['companies']:
            expected = (
                'lbrappay' + company.lower()
                + config['end'].strftime('%Y%m%d')
            )
            if label(path.stem) == expected:
                require(
                    company not in files,
                    'AP01 duplicate source for ' + company
                )
                files[company] = path

    evidence = folder / (
        f'LBR AP_PAY_COVERAGE_{config["end"]:%Y%m%d}.json'
    )
    declared = set()
    if evidence.is_file():
        payload = json.loads(
            evidence.read_text(encoding='utf-8-sig')
        )
        require(
            payload.get('from') == str(config['start'])
            and payload.get('to') == str(config['end']),
            'AP01 coverage declaration period mismatch'
        )
        values = payload.get('sap_no_data_reported', [])
        require(
            isinstance(values, list)
            and all(isinstance(v, str) for v in values),
            'AP01 invalid coverage declaration'
        )
        declared = {
            ident(v, 4) for v in values
        } & config['companies']

    require(
        not declared & set(files),
        'AP01 company has both data and SAP-no-data declaration'
    )
    missing = config['companies'] - set(files) - declared
    metrics = Counter()
    metrics['Companies without source/evidence'] = len(missing)
    metrics['Companies with SAP no-data declaration'] = len(declared)
    payments = {}
    linked = set()
    invalid = []

    def present(value):
        value = text(value)
        return bool(value) and not all(c == '0' for c in value)

    for company, path in sorted(files.items()):
        print('AP01 - Reading:', path.name, flush=True)
        book = load_workbook(
            path, read_only=True, data_only=False
        )
        try:
            require('Sheet1' in book.sheetnames, path.name + ': missing Sheet1')
            iterator = book['Sheet1'].iter_rows()
            first = next(iterator, None)
            require(first is not None, path.name + ': empty workbook')
            headers = [text(c.value) for c in first]
            while headers and not headers[-1]:
                headers.pop()
            require(
                headers == PAY_HEADERS,
                path.name + ': unexpected layout'
            )

            for rn, cells in enumerate(iterator, 2):
                if not any(text(c.value) for c in cells):
                    continue
                metrics['Source rows read'] += 1
                require(
                    not any(c.data_type == 'f' for c in cells),
                    f'{path.name}, row {rn}: formula'
                )
                values = [c.value for c in cells]
                require(
                    not any(text(x) for x in values[24:]),
                    'AP01 data outside layout'
                )
                v = values[:24]
                v += [None] * (24 - len(v))
                blanks = [
                    not text(v[i]) for i in (0, 1, 3, 4)
                ]
                if all(blanks) and all(
                    not text(x)
                    for i, x in enumerate(v)
                    if i not in {9, 10, 11, 12, 13}
                ):
                    metrics['SAP export totals'] += 1
                    continue
                require(
                    not any(blanks),
                    f'{path.name}, row {rn}: incomplete REGUH key'
                )
                require(
                    ident(v[3], 4) == company,
                    path.name + ': company/name mismatch'
                )
                source = f'{path.resolve()}#row={rn}'
                flag = text(v[2]).upper()
                require(
                    flag in {'', 'X'},
                    'AP01 unknown proposal indicator'
                )
                if flag == 'X':
                    metrics['Proposal rows excluded'] += 1
                    continue

                metrics['Non-proposal rows'] += 1
                posting = sap_date(v[8], book.epoch)
                require(
                    posting is not None,
                    'AP01 missing payment posting date'
                )
                if not config['start'] <= posting <= config['end']:
                    metrics['Non-proposal rows outside period'] += 1
                    continue

                issues = []
                amount = money(v[10])
                local = money(v[12])
                currency = text(v[9]).upper()
                if not present(v[7]):
                    issues.append('PAYMENT_DOCUMENT_MISSING')
                if not present(v[4]):
                    issues.append('VENDOR_MISSING')
                if present(v[5]):
                    issues.append('CUSTOMER_ALSO_PRESENT')
                if not re.fullmatch(r'[A-Z]{3}', currency):
                    issues.append('CURRENCY_INVALID')
                if text(v[11]) and text(v[11]).upper() != currency:
                    issues.append('FC_CURRENCY_CONFLICT')
                if not all(present(v[i]) for i in (15, 16, 17)):
                    issues.append('FI_HEADER_MISSING_OR_PARTIAL')
                if amount > 0:
                    issues.append('POSITIVE_PAYMENT_REQUIRES_CLASSIFICATION')

                if not issues:
                    key = (
                        ident(v[15], 4),
                        ident(v[17], 4),
                        ident(v[16], 10)
                    )
                    if (
                        key[0] != company
                        or key[2] != ident(v[7], 10)
                        or sap_date(v[18], book.epoch) != posting
                    ):
                        issues.append('FI_JOIN_INCONSISTENT')

                reversal = ident(v[20], 10) if present(v[20]) else ''
                reversal_year = ident(v[21], 4) if present(v[21]) else ''
                if bool(reversal) != bool(reversal_year):
                    issues.append('REVERSAL_LINK_PARTIAL')

                if issues:
                    invalid.append((source, tuple(issues)))
                    continue
                if amount == 0:
                    metrics['Zero amount rows excluded'] += 1
                    continue

                run = sap_date(v[0], book.epoch)
                require(run is not None, 'AP01 missing run date')
                record = dict(
                    company=company,
                    year=key[1],
                    doc=key[2],
                    vendor=ident(v[4], 10),
                    currency=currency,
                    amount=amount,
                    local=local,
                    posting=posting,
                    reversal=reversal,
                    reversalyear=reversal_year,
                    indicator=text(v[23]),
                    method=text(v[14]),
                    runs={(str(run), text(v[1]))},
                    sources=[source]
                )
                signature = tuple(
                    record[name] for name in (
                        'company', 'year', 'doc', 'vendor',
                        'currency', 'amount', 'local', 'posting',
                        'reversal', 'reversalyear', 'indicator', 'method'
                    )
                )
                if key in payments:
                    require(
                        payments[key]['signature'] == signature,
                        'AP01 contradictory REGUH data for same FI payment: '
                        + repr(key)
                    )
                    payments[key]['sources'].append(source)
                    payments[key]['runs'].update(record['runs'])
                    metrics['Repeated same FI payment collapsed'] += 1
                else:
                    record['signature'] = signature
                    payments[key] = record

                if reversal:
                    linked.add(key)
                    linked.add((company, reversal_year, reversal))
                if text(v[23]) and set(text(v[23])) != {'0'}:
                    linked.add(key)
        finally:
            book.close()

    metrics['Unresolved source rows'] = len(invalid)
    metrics['Unique valid FI payments before reversal policy'] = len(payments)
    for source, reasons in invalid:
        print('AP01 - Unresolved:', source, ';'.join(reasons))
    for company in sorted(declared):
        print(
            'AP01 - SAP no data reported:',
            company, '| evidence:', evidence
        )
    for company in sorted(missing):
        print('AP01 - Source missing:', company)

    selected = {
        key: record for key, record in payments.items()
        if config['reversals'] != 'EXCLUDE_LINKED'
        or key not in linked
    }
    metrics['Payments excluded by reversal links'] = (
        len(payments) - len(selected)
    )
    metrics['Comparable unique payments'] = len(selected)
    return selected, metrics


def _pairs(payments, window):
    groups = defaultdict(list)
    for key, record in payments.items():
        group = (
            record['company'], record['vendor'],
            record['currency'], record['amount']
        )
        groups[group].append((key, record))

    result = []
    for group, items in sorted(groups.items()):
        items.sort(key=lambda item: (item[1]['posting'], item[0]))
        for i, (ka, a) in enumerate(items):
            for kb, b in items[i + 1:]:
                delta = (b['posting'] - a['posting']).days
                if delta > window:
                    break
                require(
                    len(result) < 1048574,
                    'AP01 pair output exceeds Excel row limit'
                )
                result.append({
                    'Pair ID': f'AP01-{len(result)+1:06d}',
                    'Company': a['company'],
                    'Vendor Code': a['vendor'],
                    'Payment Amount': a['amount'],
                    'Payment Currency': a['currency'],
                    'Payment Document A': a['doc'],
                    'Fiscal Year A': a['year'],
                    'Payment Date A': a['posting'],
                    'Payment Document B': b['doc'],
                    'Fiscal Year B': b['year'],
                    'Payment Date B': b['posting'],
                    'Days Apart': delta,
                    'Payment Method A': a['method'],
                    'Payment Method B': b['method'],
                    'Payment Key A': '|'.join(ka),
                    'Payment Key B': '|'.join(kb),
                    'Run References A': ' ; '.join(
                        d + '|' + run_id
                        for d, run_id in sorted(a['runs'])
                    ),
                    'Run References B': ' ; '.join(
                        d + '|' + run_id
                        for d, run_id in sorted(b['runs'])
                    ),
                    'Sources A': ' ; '.join(sorted(set(a['sources']))),
                    'Sources B': ' ; '.join(sorted(set(b['sources']))),
                    'Reversal Document A': a['reversal'],
                    'Reversal Year A': a['reversalyear'],
                    'Reversal Indicator A': a['indicator'],
                    'Reversal Document B': b['reversal'],
                    'Reversal Year B': b['reversalyear'],
                    'Reversal Indicator B': b['indicator']
                })
    return result


def run_ap_001(context):
    config = _options(context)
    payments, metrics = _load(context, config)
    output = _pairs(payments, config['window_days'])
    metrics['Potential duplicate pairs'] = len(output)
    metrics['Payment documents in candidate pairs'] = len({
        record[name] for record in output
        for name in ('Payment Key A', 'Payment Key B')
    })
    status = (
        'PENDING'
        if metrics['Unresolved source rows']
        or metrics['Companies without source/evidence']
        else 'OK'
    )
    visible = [
        'Pair ID', 'Company', 'Vendor Code',
        'Payment Amount', 'Payment Currency',
        'Payment Document A', 'Fiscal Year A', 'Payment Date A',
        'Payment Document B', 'Fiscal Year B', 'Payment Date B',
        'Days Apart', 'Payment Method A', 'Payment Method B'
    ]
    technical = [
        'Payment Key A', 'Payment Key B',
        'Run References A', 'Run References B', 'Sources A', 'Sources B',
        'Reversal Document A', 'Reversal Year A', 'Reversal Indicator A',
        'Reversal Document B', 'Reversal Year B', 'Reversal Indicator B'
    ]
    note = (
        'Analysis pending for unresolved source evidence. '
        'No candidate pairs were identified in the comparable supplied data.'
        if status == 'PENDING'
        else
        'No potential duplicate payment pairs were identified in the supplied '
        'automatic-payment data for the analysis period.'
    )
    path = write_report(
        context, output, config, metrics,
        sheet_name='AP01',
        visible=visible,
        technical=technical,
        empty_note=note
    )
    for name, value in metrics.items():
        print(f'AP01 - {name}: {value}')
    print(
        'AP01 - Window days:', config['window_days'],
        '| Reversals:', config['reversals']
    )
    print(
        'AP01 - Pair match: paying company + vendor + currency + '
        'exact signed amount; distinct FI payment documents.'
    )
    print(
        'AP01 - Period and gap use FI-confirmed posting dates, not run dates.'
    )
    print(
        'AP01 - Each row is one candidate pair, not a FI journal. '
        'One payment may occur in several pairs.'
    )
    print(
        'AP01 - Source scope: automatic payment program records; '
        'manual payments/bank execution not certified.'
    )
    print('AP01 - Status:', status, '| Output:', path)
    return dict(
        status=status,
        output_file=path,
        sheet_name='AP01',
        rows=len(output),
        summary=dict(metrics)
    )
