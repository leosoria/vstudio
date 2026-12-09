"""
VM_002 - Vendors sharing the same address.

Objective
---------
Identify different vendors that share the same normalized address within the
same company.

The input workbook resolution, reading, header mapping, key validation and
population normalization are delegated exclusively to core.vm_common.
"""

from time import perf_counter
from typing import Any

import pandas as pd

from core.vm_common import (
    build_vendor_master_population,
    build_vm_last_invoice_population,
    get_valid_vendor_population,
    load_vm_vendor_postings,
    load_vm_vendors,
    normalize_company,
    normalize_exact_key,
    safe_text,
    write_vm_control_sheet,
)


CONTROL_ID = "VM_002"
SHEET_NAME = "VM02"

IDENTITY_COLUMNS = [
    "Company",
    "Vendor Code",
]

ADDRESS_KEY_COLUMNS = [
    "Street",
    "City",
    "ZipCode",
    "Country",
]

OUTPUT_COLUMNS = [
    "CoCo",
    "Vendor Code",
    "Address Type",
    "Street",
    "City",
    "ZipCode",
    "State",
    "Country",
    "Group",
    "Company",
    "Vendor Name",
    "Last Invoice Number",
    "Last Transaction Date",
    "Last Inv Amt Doc Currency",
    "Last Inv Amt Doc Currency Indicator",
]


def _print_timing(
    stage_name: str,
    started: float,
) -> float:
    """Print one lightweight stage timing."""
    finished = perf_counter()

    print(
        f"{CONTROL_ID} {stage_name}: "
        f"{finished - started:.2f} seconds"
    )

    return finished


def _configured_companies(
    context: dict[str, Any],
) -> set[str]:
    """
    Return normalized company codes configured for VM.

    An empty value or ALL means that every company present in the validated
    vendor population is included.
    """
    module_config = context.get(
        "module"
    )

    if not isinstance(
        module_config,
        dict,
    ):
        raise ValueError(
            "VM_002 requires context['module'] configuration."
        )

    raw_companies = module_config.get(
        "companies",
        "",
    )

    if raw_companies is None:
        return set()

    if isinstance(
        raw_companies,
        (
            list,
            tuple,
            set,
        ),
    ):
        raw_values = list(
            raw_companies
        )
    else:
        text = safe_text(
            raw_companies
        )

        if (
            text == ""
            or text.upper() in {
                "ALL",
                "*",
                "TODAS",
                "TODOS",
            }
        ):
            return set()

        raw_values = (
            text.replace(";", ",")
            .replace("|", ",")
            .split(",")
        )

    normalized_values = {
        normalize_company(value)
        for value in raw_values
        if safe_text(value) != ""
    }

    if normalized_values.intersection(
        {
            "ALL",
            "*",
            "TODAS",
            "TODOS",
        }
    ):
        return set()

    return normalized_values


def _filter_configured_companies(
    vendor_master: pd.DataFrame,
    context: dict[str, Any],
) -> tuple[pd.DataFrame, int]:
    """
    Apply the VM CONFIG company population.

    Company filtering is performed after common normalization, so values such
    as 15, 0015 and 15.0 resolve consistently to 0015.
    """
    companies = _configured_companies(
        context
    )

    if not companies:
        return vendor_master.copy(), 0

    company_values = vendor_master[
        "Company"
    ].map(normalize_company)

    included = company_values.isin(
        companies
    )

    excluded_rows = int(
        (~included).sum()
    )

    return (
        vendor_master.loc[included]
        .copy()
        .reset_index(drop=True),
        excluded_rows,
    )


def _load_vm02_population(
    context: dict[str, Any],
) -> tuple[pd.DataFrame, dict[str, Any]]:
    """
    Load the validated VM02 vendor population and enrich it with the latest AP
    invoice from VPBSIK/VPBSAK.

    Each input workbook is loaded at most once in this control execution.
    """
    vendor_source = load_vm_vendors(
        context
    )

    vendor_master = build_vendor_master_population(
        vendor_source
    )

    vendor_master, excluded_company = (
        _filter_configured_companies(
            vendor_master,
            context,
        )
    )

    valid_population, population_metrics = (
        get_valid_vendor_population(
            vendor_master
        )
    )

    if valid_population.empty:
        raise ValueError(
            f"{CONTROL_ID}: valid vendor population is empty after "
            "CONFIG company and common VM exclusion rules."
        )

    postings, posting_metadata = (
        load_vm_vendor_postings(
            context
        )
    )

    if (
        postings is None
        or not posting_metadata.get(
            "available",
            False,
        )
    ):
        raise FileNotFoundError(
            f"{CONTROL_ID}: VPBSIK and VPBSAK are required to "
            "populate the last-invoice display columns."
        )

    last_invoices = (
        build_vm_last_invoice_population(
            postings
        )
    )

    valid_population = valid_population.merge(
        last_invoices,
        how="left",
        on=[
            "Company",
            "Vendor Code",
        ],
        validate="one_to_one",
    )

    for column in (
        "Last Invoice Number",
        "Last Transaction Date",
        "Last Inv Amt Doc Currency Indicator",
    ):
        valid_population[column] = (
            valid_population[column]
            .astype("string")
            .fillna("")
        )

    valid_population[
        "Last Inv Amt Doc Currency"
    ] = pd.to_numeric(
        valid_population[
            "Last Inv Amt Doc Currency"
        ],
        errors="coerce",
    )

    metrics = {
        "source_rows": len(
            vendor_source
        ),
        "master_rows": len(
            vendor_master
        ),
        "excluded_company": (
            excluded_company
        ),
        "posting_rows": len(
            postings
        ),
        "invoice_posting_rows": int(
            postings[
                "Document Type"
            ]
            .astype("string")
            .str.strip()
            .str.upper()
            .isin(
                {
                    "RE",
                    "KR",
                }
            )
            .sum()
        ),
        "vendors_with_last_invoice": len(
            last_invoices
        ),
        **population_metrics,
    }

    return valid_population, metrics


def _normalize_address_columns(
    dataframe: pd.DataFrame,
) -> pd.DataFrame:
    """
    Create normalized address components once per unique source value.

    Unicode and regular-expression normalization are Python operations. Running
    them once per distinct value is cheaper than repeating them for every row.
    """
    normalized = pd.DataFrame(
        index=dataframe.index
    )

    for column in ADDRESS_KEY_COLUMNS:
        source = (
            dataframe[column]
            .astype("string")
            .fillna("")
        )

        unique_values = pd.Index(
            source.unique(),
            dtype="string",
        )

        lookup = pd.Series(
            (
                normalize_exact_key(value)
                for value in unique_values
            ),
            index=unique_values,
            dtype="string",
        )

        normalized[column] = (
            source.map(lookup)
            .fillna("")
        )

    return normalized


def _add_display_columns(
    dataframe: pd.DataFrame,
) -> pd.DataFrame:
    """
    Map LBR vendor-master columns to the required VM02 output layout.

    The current VM vendor extract does not contain invoice history, so the four
    last-invoice display columns remain blank. No unsupported transaction or FX
    inference is performed silently.
    """
    result = dataframe.copy()

    result["CoCo"] = result[
        "Company"
    ].map(normalize_company)

    result["Company"] = (
        result["Company Name"]
        .astype("string")
        .fillna("")
        .str.strip()
    )

    # ECC LFA1 provides one central vendor address rather than separate B/S
    # address rows. It is represented as B for compatibility with output.
    result["Address Type"] = "B"

    invoice_display_columns = (
        "Last Invoice Number",
        "Last Transaction Date",
        "Last Inv Amt Doc Currency",
        "Last Inv Amt Doc Currency Indicator",
    )

    for column in invoice_display_columns:
        if column not in result.columns:
            result[column] = ""

    return result


def build_vm_002(
    vendor_population: pd.DataFrame,
) -> pd.DataFrame:
    """
    Return vendors sharing the same address within the same company.

    Address key:
        normalized Street | City | ZipCode | Country

    Exception rule:
        at least two distinct Vendor Codes share the same nonblank address key
        within one company.
    """
    required_columns = {
        "Company",
        "Company Name",
        "Vendor Code",
        "Vendor Name",
        "Street",
        "City",
        "ZipCode",
        "State",
        "Country",
    }

    missing_columns = sorted(
        required_columns.difference(
            vendor_population.columns
        )
    )

    if missing_columns:
        raise ValueError(
            f"{CONTROL_ID}: vendor population is missing columns: "
            f"{missing_columns}."
        )

    if vendor_population.empty:
        return pd.DataFrame(
            columns=OUTPUT_COLUMNS
        )

    data = vendor_population.copy()

    duplicate_vendor = data.duplicated(
        subset=IDENTITY_COLUMNS,
        keep=False,
    )

    if duplicate_vendor.any():
        duplicated_keys = (
            data.loc[
                duplicate_vendor,
                IDENTITY_COLUMNS,
            ]
            .drop_duplicates()
            .head(20)
            .to_dict("records")
        )

        raise ValueError(
            f"{CONTROL_ID}: vendor master is not unique by "
            f"{IDENTITY_COLUMNS}. Examples: {duplicated_keys}"
        )

    normalized = _normalize_address_columns(
        data
    )

    address_key = (
        normalized["Street"]
        .str.cat(
            normalized["City"],
            sep="|",
        )
        .str.cat(
            normalized["ZipCode"],
            sep="|",
        )
        .str.cat(
            normalized["Country"],
            sep="|",
        )
    )

    address_content = address_key.str.replace(
        "|",
        "",
        regex=False,
    )

    data["_Address Key"] = (
        data["Company"]
        .map(normalize_company)
        .astype("string")
        .str.cat(
            address_key,
            sep="\u00a6",
        )
    )

    # Excludes an address only when Street, City, ZipCode and Country are
    # all empty after normalization.
    comparable = data.loc[
        address_content.ne("")
    ].copy()

    if comparable.empty:
        return pd.DataFrame(
            columns=OUTPUT_COLUMNS
        )

    distinct_vendor_count = (
        comparable.groupby(
            "_Address Key",
            sort=False,
            observed=True,
        )["Vendor Code"]
        .transform("nunique")
    )

    exceptions = comparable.loc[
        distinct_vendor_count.ge(2)
    ].copy()

    if exceptions.empty:
        return pd.DataFrame(
            columns=OUTPUT_COLUMNS
        )

    # Deterministic groups numbered from 1.
    exceptions["Group"] = (
        pd.factorize(
            exceptions["_Address Key"],
            sort=True,
        )[0]
        + 1
    )

    output = _add_display_columns(
        exceptions
    )

    for column in OUTPUT_COLUMNS:
        if column not in output.columns:
            output[column] = ""

    return (
        output.sort_values(
            [
                "Group",
                "CoCo",
                "Vendor Code",
            ],
            kind="stable",
        )
        .loc[:, OUTPUT_COLUMNS]
        .reset_index(drop=True)
    )



# VM02_APPROVED_VIEW_V2
def _write_vm02_approved_view(*, population, **writer_args):
    """Present existing matches without changing analytical criteria."""
    from collections import Counter
    import copy

    import pandas as pd
    from openpyxl import load_workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    from core.vm_common import (
        normalize_company,
        normalize_vendor_code,
        safe_text,
        write_vm_control_sheet,
        _save_vm_workbook_atomic,
    )

    def require(condition, message):
        if not condition:
            raise ValueError("VM02 presentation: " + message)

    def text(value):
        return safe_text(value)

    pairs = writer_args["dataframe"]
    flags = [
        "Central Deletion Flag",
        "Company Deletion Flag",
        "Central Posting Block",
        "Purchasing Block",
        "Central Payment Block",
    ]
    required_population = {"Company", "Vendor Code", *flags}
    require(
        required_population.issubset(population.columns),
        "Missing status fields: "
        + str(sorted(required_population - set(population.columns))),
    )

    statuses = {}
    for row in population[
        ["Company", "Vendor Code"] + flags
    ].itertuples(index=False, name=None):
        identity = (
            normalize_company(row[0]),
            normalize_vendor_code(row[1]),
        )
        if any(text(value) for value in row[2:4]):
            status = "INACTIVE"
        elif any(text(value).upper() == "X" for value in row[4:]):
            status = "BLOCKED"
        else:
            status = "ACTIVE"

        if identity in statuses:
            require(
                statuses[identity] == status,
                f"Conflicting statuses for {identity}",
            )
        statuses[identity] = status

    invoice_columns = [
        "Last Invoice Number",
        "Last Transaction Date",
        "Last Inv Amt Doc Currency",
        "Last Inv Amt Doc Currency Indicator",
    ]
    columns = [
        "Group",
        "Company Code",
        "Company Name",
        "Matching Address",
        "Vendors in Group",
        "Vendor Code",
        "Vendor Name",
        *invoice_columns,
        "Vendor Status",
        "Row Type",
    ]

    required_pairs = {"Group", "Matching Address"}
    for side in ("Left", "Right"):
        required_pairs.update({
            f"CoCo {side}",
            f"Vendor Code {side}",
            f"Vendor Name {side}",
            f"Company Name {side}",
            *[f"{column} {side}" for column in invoice_columns],
        })

    require(
        required_pairs.issubset(pairs.columns),
        "Missing matching-output fields: "
        + str(sorted(required_pairs - set(pairs.columns))),
    )

    def signature(values):
        return tuple(text(value) for value in values)

    groups = {}
    original_memberships = set()

    for row in pairs.to_dict("records"):
        address = text(row["Matching Address"])
        left_company = normalize_company(row["CoCo Left"])
        right_company = normalize_company(row["CoCo Right"])

        # The grouping follows the engine's Group and matching evidence.
        # No new matching condition or supplier exclusion is introduced.
        companies = tuple(sorted({left_company, right_company}))
        key = (text(row["Group"]), companies, address)

        group = groups.setdefault(
            key,
            {
                "original_group": row["Group"],
                "address": address,
                "vendors": {},
            },
        )

        for side in ("Left", "Right"):
            company = normalize_company(row[f"CoCo {side}"])
            vendor = normalize_vendor_code(row[f"Vendor Code {side}"])
            identity = (company, vendor)
            require(
                identity in statuses,
                f"Supplier status absent from evaluated population: {identity}",
            )

            details = [
                text(row[f"Company Name {side}"]),
                text(row[f"Vendor Name {side}"]),
                *[row[f"{column} {side}"] for column in invoice_columns],
                statuses[identity],
            ]

            previous = group["vendors"].get(identity)
            if previous is not None:
                require(
                    signature(previous) == signature(details),
                    f"Conflicting display data for {identity}",
                )
            else:
                group["vendors"][identity] = details

            original_memberships.add((key, identity))

    rows = []
    summary_rows = []
    detail_ranges = []
    presented_memberships = set()

    def order(item):
        key, group = item
        return (
            -len(group["vendors"]),
            key[1],
            key[2],
            key[0],
        )

    for number, (key, group) in enumerate(
        sorted(groups.items(), key=order),
        start=1,
    ):
        vendors = sorted(group["vendors"].items())
        company_codes = sorted({identity[0] for identity, _ in vendors})
        company_names = sorted({details[0] for _, details in vendors})
        group_statuses = {details[-1] for _, details in vendors}

        summary_status = (
            next(iter(group_statuses))
            if len(group_statuses) == 1 else "MIXED"
        )

        summary = [
            number,
            " / ".join(company_codes),
            " / ".join(company_names),
            group["address"],
            len(vendors),
            "",
            "Expand (+) to view vendors",
            "", "", "", "",
            summary_status,
            "SUMMARY",
        ]
        rows.append(summary)
        summary_row = len(rows) + 1
        summary_rows.append(summary_row)
        first_detail = summary_row + 1

        for identity, details in vendors:
            rows.append([
                number,
                identity[0],
                details[0],
                group["address"],
                len(vendors),
                identity[1],
                details[1],
                *details[2:6],
                details[6],
                "DETAIL",
            ])
            presented_memberships.add((key, identity))

        detail_ranges.append((first_detail, len(rows) + 1))

    require(
        presented_memberships == original_memberships,
        "Supplier membership changed during presentation.",
    )

    output = pd.DataFrame(rows, columns=columns)

    # Use the existing writer: it preserves the other report sheets.
    output_file = write_vm_control_sheet(
        context=writer_args["context"],
        sheet_name=writer_args["sheet_name"],
        dataframe=output,
        integer_columns=["Group", "Vendors in Group"],
        date_columns=["Last Transaction Date"],
        amount_columns=["Last Inv Amt Doc Currency"],
    )

    workbook = load_workbook(output_file)
    try:
        sheet = workbook[writer_args["sheet_name"]]

        # Retain the existing writer's header style.
        for cell in sheet[1]:
            cell.alignment = Alignment(
                horizontal="left",
                vertical="center",
                wrap_text=False,
            )

        # Normal data; bold summaries; no data fill.
        for row in sheet.iter_rows(min_row=2):
            is_summary = row[-1].value == "SUMMARY"
            for cell in row:
                cell.fill = PatternFill(fill_type=None)
                cell.font = Font(
                    name="Calibri",
                    size=11,
                    bold=is_summary,
                    color="000000",
                )
                cell.alignment = Alignment(
                    vertical="center",
                    wrap_text=False,
                )

        sheet.auto_filter.ref = None
        sheet.freeze_panes = "A2"
        sheet.sheet_properties.outlinePr.summaryBelow = False
        sheet.sheet_view.showOutlineSymbols = True
        sheet.sheet_format.outlineLevelRow = 1

        for first, last in detail_ranges:
            sheet.row_dimensions.group(
                first, last, outline_level=1, hidden=True
            )
        for number in summary_rows:
            sheet.row_dimensions[number].collapsed = True

        sheet.sheet_format.defaultRowHeight = 15
        for number in range(1, sheet.max_row + 1):
            sheet.row_dimensions[number].height = 15

        widths = [9, 15, 31, 65, 18, 19, 45, 23, 23, 27, 30, 18, 13]
        for index, width in enumerate(widths, start=1):
            sheet.column_dimensions[
                get_column_letter(index)
            ].width = width
        sheet.column_dimensions["M"].hidden = True

        for row in sheet.iter_rows(min_row=2):
            row[1].number_format = "@"
            row[5].number_format = "@"

        require(
            len(rows) == len(summary_rows) + len(original_memberships),
            "Unexpected number of presentation rows.",
        )
        require(
            all(
                sheet.row_dimensions[number].height == 15
                for number in range(1, sheet.max_row + 1)
            ),
            "Unexpected row height.",
        )

        _save_vm_workbook_atomic(
            workbook=workbook,
            output_file=output_file,
        )
    finally:
        workbook.close()

    pair_count = (
        pairs[
            ["CoCo Left", "Vendor Code Left", "CoCo Right", "Vendor Code Right"]
        ].drop_duplicates().shape[0]
    )
    status_counts = Counter(
        details[-1]
        for group in groups.values()
        for details in group["vendors"].values()
    )

    print(f"VM_002 matching pairs preserved: {pair_count}")
    print(f"VM_002 summary groups: {len(groups)}")
    print(f"VM_002 supplier detail rows: {len(original_memberships)}")
    print(f"VM_002 displayed supplier statuses: {dict(status_counts)}")
    print("VM_002 presentation membership validation: PASS")
    print("VM_002 all row heights, including header: 15")

    return output_file


def run_vm_002(context):
    """Execute unchanged matching with the approved VM02 presentation."""
    from core.vm_common import run_configured_vm

    return run_configured_vm(
        context,
        sheet_name="VM02",
        output_writer=_write_vm02_approved_view,
    )
