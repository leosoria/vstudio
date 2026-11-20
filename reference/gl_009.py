"""GL_009 - Potential duplicate complete general journals.

A duplicate group contains distinct journals from the same company, posted on
the same Posting Date, whose complete accounting-line signatures contain
exactly the same GL accounts and signed local-currency amounts. The signature
ignores original line order but preserves repeated identical lines.

Output:
- GL09: one summary row per matched journal.
- GL09_DETAIL: every accounting line of every matched journal.
"""

import posixpath
import shutil
import tempfile
import zipfile
from pathlib import Path
from time import perf_counter
from xml.etree import ElementTree

import pandas as pd
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

from core.gl_common import (
    build_company_name_map,
    build_gl_account_name_map,
    filter_by_company,
    get_gl_output_file,
    get_optional_column,
    load_gl_bsas_data,
    load_gl_bsis_data,
    load_gl_fx_rates_data,
    load_gl_master_data,
    normalize_company_output,
    normalize_fx_rates,
    open_or_create_gl_output_workbook,
    recreate_gl_sheet,
    require_columns,
    save_gl_output_workbook,
    select_fx_rate_to_usd,
    to_datetime_value,
    write_dataframe_to_sheet,
)


SUMMARY_SHEET_NAME = "GL09"
DETAIL_SHEET_NAME = "GL09_DETAIL"
REPORT_CURRENCY = "USD"

EXCEL_MAX_ROWS = 1_048_576
EXCEL_MAX_DATA_ROWS = EXCEL_MAX_ROWS - 1

JOURNAL_KEY = [
    "Company Code",
    "Fiscal Year",
    "Document Number",
]

LINE_KEY = JOURNAL_KEY + [
    "Line Number",
]

REQUIRED_COLUMNS = {
    "company_code": [
        "Empr",
        "Empr.1",
        "BUKRS",
        "BKPF-BUKRS",
        "BSIS-BUKRS",
        "BSAS-BUKRS",
    ],
    "fiscal_year": [
        "Ano",
        "GJAHR",
        "BKPF-GJAHR",
        "BSIS-GJAHR",
        "BSAS-GJAHR",
    ],
    "document_number": [
        "Nº doc.",
        "Nº doc..1",
        "Nº doc",
        "BELNR",
        "BKPF-BELNR",
        "BSIS-BELNR",
        "BSAS-BELNR",
    ],
    "line_number": [
        "Itm",
        "BUZEI",
        "BSIS-BUZEI",
        "BSAS-BUZEI",
    ],
    "gl_account": [
        "Razão",
        "Razao",
        "Cta.Razão",
        "Cta.Razão.1",
        "HKONT",
        "BSIS-HKONT",
        "BSAS-HKONT",
    ],
    "debit_credit": [
        "D/C",
        "SHKZG",
        "BSIS-SHKZG",
        "BSAS-SHKZG",
    ],
    "amount_local": [
        "Montante em MI",
        "DMBTR",
        "BSIS-DMBTR",
        "BSAS-DMBTR",
    ],
    "amount_document": [
        "Montante",
        "WRBTR",
        "BSIS-WRBTR",
        "BSAS-WRBTR",
    ],
    "document_currency": [
        "Moeda",
        "Moeda.1",
        "WAERS",
        "BKPF-WAERS",
    ],
    "document_date": [
        "Data doc.",
        "Data doc",
        "BLDAT",
        "BKPF-BLDAT",
    ],
    "entry_date": [
        "Dt.entr.",
        "Dt.entr",
        "CPUDT",
        "BKPF-CPUDT",
    ],
    "posting_date": [
        "Dt.lçto.",
        "Dt.lçto",
        "Dt.lcto.",
        "Dt.lcto",
        "BUDAT",
        "BKPF-BUDAT",
    ],
}

OPTIONAL_COLUMNS = {
    "document_type": [
        "Tp.doc.",
        "Tp.doc",
        "BLART",
        "BKPF-BLART",
    ],
    "document_text": [
        "Texto cabeçalho documento",
        "Texto cabecalho documento",
        "BKTXT",
        "BKPF-BKTXT",
    ],
    "line_text": [
        "Texto",
        "SGTXT",
        "BSIS-SGTXT",
        "BSAS-SGTXT",
    ],
    "create_user": [
        "Pré-edição",
        "Pre-edição",
        "Pré-edicao",
        "Pre-edicao",
        "PPNAM",
        "BKPF-PPNAM",
    ],
    "approver_user": [
        "Nome do usuário",
        "Nome do usuario",
        "USNAM",
        "BKPF-USNAM",
    ],
    "transaction_code": [
        "CódT",
        "CodT",
        "TCODE",
        "BKPF-TCODE",
    ],
    "clearing_document": [
        "DocCompens",
        "AUGBL",
        "BSIS-AUGBL",
        "BSAS-AUGBL",
    ],
    "clearing_date": [
        "Compensaç.",
        "Compensac.",
        "Compensação",
        "Compensacao",
        "AUGDT",
        "BSIS-AUGDT",
        "BSAS-AUGDT",
    ],
}

SUMMARY_COLUMNS = [
    "Exception Group ID",
    "Journal ID",
    "Company Code",
    "Company Name",
    "Posting Date",
    "Fiscal Year",
    "Document Number",
    "Document Type",
    "Document Text",
    "Create User ID",
    "Approver User ID",
    "Transaction Code",
    "Journal Line Count",
    "Distinct GL Account Count",
    "Header Total Local",
    "Duplicate Journal Count",
    "Duplicate Group Line Count",
    "Report Currency",
    "Header Total USD",
    "FX Method",
    "FX Rate",
    "FX Rate Date",
    "Source",
]

DETAIL_COLUMNS = [
    "Exception Group ID",
    "Journal ID",
    "Company Code",
    "Company Name",
    "GL Account",
    "GL Account Description",
    "Document Type",
    "Document Number",
    "Document Text",
    "Line Text",
    "Line Number",
    "Debit",
    "Credit",
    "Amount in Local Currency",
    "Amount in Reporting Currency",
    "Report Currency",
    "Amount in Document Currency",
    "Document Currency",
    "Document Date",
    "Date Entered",
    "Posting Date",
    "Create User ID",
    "Create User Name",
    "Approver User ID",
    "Approver User Name",
    "Fiscal Period",
    "Transaction Code",
    "Transaction Code Description",
    "Fiscal Year",
    "Amount in Local Currency Rounded",
    "Amount in Reporting Currency Rounded",
    "Duplicate Journal Count",
    "Duplicate Line Count",
    "FX Method",
    "FX Rate",
    "FX Rate Date",
    "Source",
    "Trigger GL Account",
    "Trigger Local Amount",
    "Match Reason",
]

SUMMARY_DATE_COLUMNS = [
    "Posting Date",
    "FX Rate Date",
]

SUMMARY_AMOUNT_COLUMNS = [
    "Header Total Local",
    "Header Total USD",
    "FX Rate",
]

SUMMARY_INTEGER_COLUMNS = [
    "Journal Line Count",
    "Distinct GL Account Count",
    "Duplicate Journal Count",
    "Duplicate Group Line Count",
]

DETAIL_DATE_COLUMNS = [
    "Document Date",
    "Date Entered",
    "Posting Date",
    "FX Rate Date",
]

DETAIL_AMOUNT_COLUMNS = [
    "Debit",
    "Credit",
    "Amount in Local Currency",
    "Amount in Reporting Currency",
    "Amount in Document Currency",
    "Amount in Local Currency Rounded",
    "Amount in Reporting Currency Rounded",
    "Trigger Local Amount",
    "FX Rate",
]

DETAIL_INTEGER_COLUMNS = [
    "Duplicate Journal Count",
    "Duplicate Line Count",
]

SUMMARY_COLUMN_WIDTHS = {
    "Exception Group ID": 20,
    "Journal ID": 34,
    "Company Code": 14,
    "Company Name": 28,
    "Posting Date": 15,
    "Fiscal Year": 14,
    "Document Number": 20,
    "Document Type": 15,
    "Document Text": 36,
    "Create User ID": 18,
    "Approver User ID": 18,
    "Transaction Code": 18,
    "Journal Line Count": 19,
    "Distinct GL Account Count": 25,
    "Header Total Local": 22,
    "Duplicate Journal Count": 24,
    "Duplicate Group Line Count": 28,
    "Report Currency": 16,
    "Header Total USD": 22,
    "FX Method": 34,
    "FX Rate": 18,
    "FX Rate Date": 15,
    "Source": 14,
}

DETAIL_COLUMN_WIDTHS = {
    "Exception Group ID": 20,
    "Journal ID": 34,
    "Company Code": 14,
    "Company Name": 28,
    "GL Account": 18,
    "GL Account Description": 34,
    "Document Type": 15,
    "Document Number": 20,
    "Document Text": 36,
    "Line Text": 36,
    "Line Number": 14,
    "Debit": 18,
    "Credit": 18,
    "Amount in Local Currency": 26,
    "Amount in Reporting Currency": 28,
    "Report Currency": 16,
    "Amount in Document Currency": 28,
    "Document Currency": 18,
    "Document Date": 15,
    "Date Entered": 15,
    "Posting Date": 15,
    "Create User ID": 18,
    "Create User Name": 24,
    "Approver User ID": 18,
    "Approver User Name": 24,
    "Fiscal Period": 15,
    "Transaction Code": 18,
    "Transaction Code Description": 32,
    "Fiscal Year": 14,
    "Amount in Local Currency Rounded": 32,
    "Amount in Reporting Currency Rounded": 34,
    "Duplicate Journal Count": 24,
    "Duplicate Line Count": 21,
    "Duplicate Key": 20,
    "FX Method": 34,
    "FX Rate": 18,
    "FX Rate Date": 15,
    "Source": 14,
    "Trigger GL Account": 20,
    "Trigger Local Amount": 22,
    "Match Reason": 56,
}

SPREADSHEET_NAMESPACE = (
    "http://schemas.openxmlformats.org/"
    "spreadsheetml/2006/main"
)

DOCUMENT_RELATIONSHIP_NAMESPACE = (
    "http://schemas.openxmlformats.org/"
    "officeDocument/2006/relationships"
)

PACKAGE_RELATIONSHIP_NAMESPACE = (
    "http://schemas.openxmlformats.org/"
    "package/2006/relationships"
)

EMPTY_WORKSHEET_XML = (
    '<?xml version="1.0" '
    'encoding="UTF-8" '
    'standalone="yes"?>'
    f'<worksheet xmlns="{SPREADSHEET_NAMESPACE}">'
    "<sheetData/>"
    "</worksheet>"
).encode("utf-8")


def _blank(index):
    return pd.Series(
        "",
        index=index,
        dtype="object",
    )


def _optional(
    dataframe,
    resolved_columns,
    logical_name,
):
    column_name = resolved_columns.get(
        logical_name
    )

    if column_name is None:
        return _blank(
            dataframe.index
        )

    return dataframe[
        column_name
    ]


def _clean_text(series):
    text = series.astype(
        "string"
    ).fillna("")

    return (
        text.str.strip()
        .replace(
            {
                "nan": "",
                "None": "",
                "<NA>": "",
            }
        )
        .astype("object")
    )


def _normalize_code(series):
    return _clean_text(
        series
    ).str.replace(
        r"\.0$",
        "",
        regex=True,
    )


def _normalize_company(series):
    return _normalize_code(
        series
    ).map(
        normalize_company_output
    )


def _parse_number(series):
    text = _clean_text(
        series
    )

    negative_parentheses = text.str.match(
        r"^\(.*\)$"
    )

    text = (
        text.str.replace(
            r"[()]",
            "",
            regex=True,
        )
        .str.replace(
            " ",
            "",
            regex=False,
        )
    )

    both_separators = (
        text.str.contains(
            ",",
            regex=False,
        )
        & text.str.contains(
            ".",
            regex=False,
        )
    )

    comma_decimal = text.str.contains(
        r",\d{1,6}$",
        regex=True,
    )

    text = text.where(
        ~both_separators,
        (
            text.str.replace(
                ".",
                "",
                regex=False,
            )
            .str.replace(
                ",",
                ".",
                regex=False,
            )
        ),
    )

    text = text.where(
        both_separators | ~comma_decimal,
        (
            text.str.replace(
                ".",
                "",
                regex=False,
            )
            .str.replace(
                ",",
                ".",
                regex=False,
            )
        ),
    )

    text = text.where(
        both_separators | comma_decimal,
        text.str.replace(
            ",",
            "",
            regex=False,
        ),
    )

    values = pd.to_numeric(
        text,
        errors="coerce",
    )

    return values.where(
        ~negative_parentheses,
        -values.abs(),
    )


def _parse_date(series):
    parsed_dates = pd.to_datetime(
        series,
        errors="coerce",
        dayfirst=True,
    )

    numeric_dates = pd.to_numeric(
        series,
        errors="coerce",
    )

    excel_dates = pd.to_datetime(
        numeric_dates,
        unit="D",
        origin="1899-12-30",
        errors="coerce",
    )

    return parsed_dates.where(
        parsed_dates.notna(),
        excel_dates,
    )


def _to_integer_cents(series):
    numeric_values = pd.to_numeric(
        series,
        errors="coerce",
    )

    return (
        numeric_values
        .mul(100)
        .round()
        .astype("Int64")
    )


def _resolve_optional_columns(dataframe):
    return {
        logical_name: get_optional_column(
            dataframe,
            possible_names,
        )
        for logical_name, possible_names
        in OPTIONAL_COLUMNS.items()
    }


def _apply_fast_formatting(
    worksheet,
    dataframe,
    date_columns,
    amount_columns,
    integer_columns,
    column_widths,
):
    worksheet.freeze_panes = "A2"
    worksheet.auto_filter.ref = (
        worksheet.dimensions
    )

    header_fill = PatternFill(
        fill_type="solid",
        fgColor="D9EAF7",
    )

    header_font = Font(
        bold=True
    )

    for cell in worksheet[1]:
        cell.font = header_font
        cell.fill = header_fill

    column_positions = {
        column_name: column_index
        for column_index, column_name
        in enumerate(
            dataframe.columns,
            start=1,
        )
    }

    for (
        column_name,
        column_width,
    ) in column_widths.items():
        column_index = (
            column_positions.get(
                column_name
            )
        )

        if column_index is None:
            continue

        worksheet.column_dimensions[
            get_column_letter(
                column_index
            )
        ].width = column_width

    format_by_column = {
        **{
            column_name: "dd/mm/yyyy"
            for column_name
            in date_columns
        },
        **{
            column_name: (
                "#,##0.00;[Red]-#,##0.00"
            )
            for column_name
            in amount_columns
        },
        **{
            column_name: "0"
            for column_name
            in integer_columns
        },
    }

    for (
        column_name,
        number_format,
    ) in format_by_column.items():
        column_index = (
            column_positions.get(
                column_name
            )
        )

        if column_index is None:
            continue

        for row_index in range(
            2,
            worksheet.max_row + 1,
        ):
            worksheet.cell(
                row=row_index,
                column=column_index,
            ).number_format = number_format


def _find_sheet_xml_paths(
    workbook_archive,
    sheet_names,
):
    requested_names = {
        str(sheet_name).strip().casefold()
        for sheet_name in sheet_names
    }

    workbook_xml = ElementTree.fromstring(
        workbook_archive.read(
            "xl/workbook.xml"
        )
    )

    relationship_ids = set()

    for sheet in workbook_xml.findall(
        f".//{{{SPREADSHEET_NAMESPACE}}}sheet"
    ):
        current_name = str(
            sheet.attrib.get(
                "name",
                "",
            )
        ).strip()

        if (
            current_name.casefold()
            not in requested_names
        ):
            continue

        relationship_id = sheet.attrib.get(
            (
                "{"
                f"{DOCUMENT_RELATIONSHIP_NAMESPACE}"
                "}id"
            )
        )

        if relationship_id:
            relationship_ids.add(
                relationship_id
            )

    if not relationship_ids:
        return set()

    relationships_xml = ElementTree.fromstring(
        workbook_archive.read(
            "xl/_rels/workbook.xml.rels"
        )
    )

    xml_paths = set()

    for relationship in relationships_xml.findall(
        (
            "{"
            f"{PACKAGE_RELATIONSHIP_NAMESPACE}"
            "}Relationship"
        )
    ):
        if (
            relationship.attrib.get("Id")
            not in relationship_ids
        ):
            continue

        target = relationship.attrib.get(
            "Target",
            "",
        )

        if target.startswith("/"):
            xml_paths.add(
                target.lstrip("/")
            )
        else:
            xml_paths.add(
                posixpath.normpath(
                    posixpath.join(
                        "xl",
                        target,
                    )
                )
            )

    return xml_paths


def _create_lightweight_local_workbook(
    source_file,
    local_file,
):
    source_file = Path(
        source_file
    )

    local_file = Path(
        local_file
    )

    with zipfile.ZipFile(
        source_file,
        "r",
    ) as source_archive:
        target_xml_paths = (
            _find_sheet_xml_paths(
                source_archive,
                [
                    SUMMARY_SHEET_NAME,
                    DETAIL_SHEET_NAME,
                ],
            )
        )

        with zipfile.ZipFile(
            local_file,
            "w",
            compression=zipfile.ZIP_DEFLATED,
            compresslevel=1,
            allowZip64=True,
        ) as local_archive:
            for member in (
                source_archive.infolist()
            ):
                if member.is_dir():
                    local_archive.writestr(
                        member,
                        b"",
                    )
                    continue

                if (
                    member.filename
                    in target_xml_paths
                ):
                    local_archive.writestr(
                        member,
                        EMPTY_WORKSHEET_XML,
                    )
                    continue

                with source_archive.open(
                    member,
                    "r",
                ) as source_member:
                    with local_archive.open(
                        member,
                        "w",
                    ) as local_member:
                        shutil.copyfileobj(
                            source_member,
                            local_member,
                            length=1024 * 1024,
                        )


def _company_currency_map(
    master_dataframe,
):
    if master_dataframe.empty:
        return {}

    company_column = get_optional_column(
        master_dataframe,
        [
            "BUKRS",
            "Empr",
            "Company Code",
        ],
    )

    currency_column = get_optional_column(
        master_dataframe,
        [
            "WAERS",
            "Moeda",
            "Currency",
            "Company Main Currency",
        ],
    )

    if (
        company_column is None
        or currency_column is None
    ):
        return {}

    currency_dataframe = pd.DataFrame(
        {
            "company": _normalize_company(
                master_dataframe[
                    company_column
                ]
            ),
            "currency": _clean_text(
                master_dataframe[
                    currency_column
                ]
            ).str.upper(),
        }
    )

    currency_dataframe = (
        currency_dataframe[
            (
                currency_dataframe[
                    "company"
                ] != ""
            )
            & (
                currency_dataframe[
                    "currency"
                ] != ""
            )
        ]
        .drop_duplicates(
            subset=["company"],
            keep="first",
        )
    )

    return (
        currency_dataframe
        .set_index(
            "company"
        )["currency"]
        .to_dict()
    )


def _prepare_source(
    source_dataframe,
    context,
    source_name,
):
    if source_dataframe.empty:
        return pd.DataFrame()

    required_columns = require_columns(
        source_dataframe,
        REQUIRED_COLUMNS,
        f"GL09 {source_name}",
    )

    optional_columns = (
        _resolve_optional_columns(
            source_dataframe
        )
    )

    module_config = context["module"]

    filtered_dataframe = filter_by_company(
        source_dataframe,
        required_columns[
            "company_code"
        ],
        module_config.get(
            "companies",
            "",
        ),
    )

    posting_date = _parse_date(
        filtered_dataframe[
            required_columns[
                "posting_date"
            ]
        ]
    )

    from_date = to_datetime_value(
        module_config.get(
            "from",
            "",
        )
    )

    to_date = to_datetime_value(
        module_config.get(
            "to",
            "",
        )
    )

    posting_mask = posting_date.between(
        from_date,
        to_date,
        inclusive="both",
    )

    filtered_dataframe = (
        filtered_dataframe.loc[
            posting_mask
        ].copy()
    )

    posting_date = posting_date.loc[
        filtered_dataframe.index
    ]

    debit_credit_indicator = _clean_text(
        filtered_dataframe[
            required_columns[
                "debit_credit"
            ]
        ]
    ).str.upper()

    amount_local_absolute = _parse_number(
        filtered_dataframe[
            required_columns[
                "amount_local"
            ]
        ]
    ).abs()

    amount_document_absolute = _parse_number(
        filtered_dataframe[
            required_columns[
                "amount_document"
            ]
        ]
    ).abs()

    amount_local_signed = (
        amount_local_absolute.where(
            debit_credit_indicator != "H",
            -amount_local_absolute,
        )
    )

    amount_document_signed = (
        amount_document_absolute.where(
            debit_credit_indicator != "H",
            -amount_document_absolute,
        )
    )

    result = pd.DataFrame(
        index=filtered_dataframe.index
    )

    result["Company Code"] = _normalize_company(
        filtered_dataframe[
            required_columns[
                "company_code"
            ]
        ]
    )

    result["Fiscal Year"] = _normalize_code(
        filtered_dataframe[
            required_columns[
                "fiscal_year"
            ]
        ]
    )

    result["Document Number"] = _normalize_code(
        filtered_dataframe[
            required_columns[
                "document_number"
            ]
        ]
    )

    result["Line Number"] = _normalize_code(
        filtered_dataframe[
            required_columns[
                "line_number"
            ]
        ]
    )

    result["GL Account"] = _normalize_code(
        filtered_dataframe[
            required_columns[
                "gl_account"
            ]
        ]
    )

    result["_DEBIT_CREDIT"] = (
        debit_credit_indicator
    )

    result["_LOCAL_SIGNED"] = (
        amount_local_signed
    )

    result["_LOCAL_CENTS"] = (
        _to_integer_cents(
            amount_local_signed
        )
    )

    result["Document Type"] = _clean_text(
        _optional(
            filtered_dataframe,
            optional_columns,
            "document_type",
        )
    )

    result["Document Text"] = _clean_text(
        _optional(
            filtered_dataframe,
            optional_columns,
            "document_text",
        )
    )

    result["Line Text"] = _clean_text(
        _optional(
            filtered_dataframe,
            optional_columns,
            "line_text",
        )
    )

    result["Debit"] = (
        amount_local_absolute.where(
            debit_credit_indicator == "S",
            pd.NA,
        )
    )

    result["Credit"] = (
        amount_local_absolute.where(
            debit_credit_indicator == "H",
            pd.NA,
        )
    )

    result[
        "Amount in Local Currency"
    ] = amount_local_signed

    result[
        "Amount in Document Currency"
    ] = amount_document_signed

    result["Document Currency"] = _clean_text(
        filtered_dataframe[
            required_columns[
                "document_currency"
            ]
        ]
    ).str.upper()

    result["Document Date"] = _parse_date(
        filtered_dataframe[
            required_columns[
                "document_date"
            ]
        ]
    )

    result["Date Entered"] = _parse_date(
        filtered_dataframe[
            required_columns[
                "entry_date"
            ]
        ]
    )

    result["Posting Date"] = (
        posting_date.dt.normalize()
    )

    result["Create User ID"] = _clean_text(
        _optional(
            filtered_dataframe,
            optional_columns,
            "create_user",
        )
    )

    result["Approver User ID"] = _clean_text(
        _optional(
            filtered_dataframe,
            optional_columns,
            "approver_user",
        )
    )

    result["Transaction Code"] = _clean_text(
        _optional(
            filtered_dataframe,
            optional_columns,
            "transaction_code",
        )
    )

    result["_CLEARING_DOCUMENT"] = _normalize_code(
        _optional(
            filtered_dataframe,
            optional_columns,
            "clearing_document",
        )
    )

    result["_CLEARING_DATE"] = _parse_date(
        _optional(
            filtered_dataframe,
            optional_columns,
            "clearing_date",
        )
    )

    result["Source"] = (
        source_name
    )

    print(
        f"GL09 {source_name} rows read: "
        f"{len(source_dataframe)}"
    )

    print(
        f"GL09 {source_name} rows after CONFIG filters: "
        f"{len(result)}"
    )

    return result.reset_index(
        drop=True
    )


def _raise_material_source_conflicts(
    combined_dataframe,
):
    overlap_mask = (
        combined_dataframe.duplicated(
            subset=LINE_KEY,
            keep=False,
        )
    )

    overlaps = combined_dataframe.loc[
        overlap_mask
    ].copy()

    if overlaps.empty:
        return

    material_columns = [
        "GL Account",
        "_DEBIT_CREDIT",
        "_LOCAL_CENTS",
    ]

    distinct_versions = (
        overlaps[
            LINE_KEY
            + material_columns
        ]
        .drop_duplicates()
    )

    version_counts = (
        distinct_versions
        .groupby(
            LINE_KEY,
            sort=False,
            dropna=False,
        )
        .size()
    )

    conflicting_keys = (
        version_counts.loc[
            version_counts > 1
        ]
        .reset_index()[
            LINE_KEY
        ]
    )

    if conflicting_keys.empty:
        return

    conflict_details = (
        overlaps.merge(
            conflicting_keys,
            on=LINE_KEY,
            how="inner",
        )[
            LINE_KEY
            + [
                "Source",
                "GL Account",
                "_DEBIT_CREDIT",
                "_LOCAL_CENTS",
            ]
        ]
        .drop_duplicates()
        .head(20)
        .to_dict(
            orient="records"
        )
    )

    raise ValueError(
        "GL09 found incompatible BSIS/BSAS "
        "versions for the same accounting Line Key. "
        f"Conflicting Line Keys: {len(conflicting_keys)}. "
        f"First conflict details: {conflict_details}"
    )


def _deduplicate_sources(
    bsis_dataframe,
    bsas_dataframe,
):
    combined_dataframe = pd.concat(
        [
            bsis_dataframe,
            bsas_dataframe,
        ],
        ignore_index=True,
    )

    if combined_dataframe.empty:
        return (
            combined_dataframe,
            0,
        )

    _raise_material_source_conflicts(
        combined_dataframe
    )

    source_traceability = (
        combined_dataframe
        .groupby(
            LINE_KEY,
            sort=False,
            dropna=False,
        )["Source"]
        .agg(
            lambda values: "/".join(
                sorted(
                    set(values)
                )
            )
        )
        .rename(
            "_MERGED_SOURCE"
        )
        .reset_index()
    )

    combined_dataframe[
        "_SOURCE_PRIORITY"
    ] = (
        combined_dataframe[
            "Source"
        ]
        .map(
            {
                "BSIS": 0,
                "BSAS": 1,
            }
        )
        .fillna(0)
    )

    combined_dataframe[
        "_ORIGINAL_ORDER"
    ] = range(
        len(combined_dataframe)
    )

    original_rows = len(
        combined_dataframe
    )

    combined_dataframe = (
        combined_dataframe
        .sort_values(
            by=[
                "_SOURCE_PRIORITY",
                "_ORIGINAL_ORDER",
            ],
            kind="stable",
        )
        .drop_duplicates(
            subset=LINE_KEY,
            keep="last",
        )
        .merge(
            source_traceability,
            on=LINE_KEY,
            how="left",
            validate="one_to_one",
        )
    )

    combined_dataframe[
        "Source"
    ] = combined_dataframe[
        "_MERGED_SOURCE"
    ].fillna(
        combined_dataframe[
            "Source"
        ]
    )

    combined_dataframe = (
        combined_dataframe.drop(
            columns=[
                "_MERGED_SOURCE",
                "_SOURCE_PRIORITY",
                "_ORIGINAL_ORDER",
            ]
        )
    )

    remaining_duplicates = (
        combined_dataframe.duplicated(
            subset=LINE_KEY,
            keep=False,
        )
    )

    if remaining_duplicates.any():
        raise ValueError(
            "GL09 technical deduplication failed: "
            f"{int(remaining_duplicates.sum())} rows "
            "still repeat an accounting Line Key."
        )

    return (
        combined_dataframe,
        original_rows
        - len(combined_dataframe),
    )


def _exclude_invalid_required_journals(
    dataframe,
):
    valid_line_mask = (
        dataframe["Company Code"].ne("")
        & dataframe["Fiscal Year"].ne("")
        & dataframe["Document Number"].ne("")
        & dataframe["Line Number"].ne("")
        & dataframe["GL Account"].ne("")
        & dataframe["Posting Date"].notna()
        & dataframe["_LOCAL_CENTS"].notna()
    )

    invalid_journals = (
        dataframe.loc[
            ~valid_line_mask,
            JOURNAL_KEY,
        ]
        .drop_duplicates()
    )

    if invalid_journals.empty:
        return (
            dataframe.copy(),
            invalid_journals,
        )

    invalid_journals[
        "_INVALID_JOURNAL"
    ] = True

    validated_dataframe = (
        dataframe.merge(
            invalid_journals,
            on=JOURNAL_KEY,
            how="left",
            validate="many_to_one",
        )
    )

    validated_dataframe = (
        validated_dataframe.loc[
            validated_dataframe[
                "_INVALID_JOURNAL"
            ].ne(True)
        ]
        .drop(
            columns=[
                "_INVALID_JOURNAL"
            ]
        )
        .copy()
    )

    return (
        validated_dataframe,
        invalid_journals[
            JOURNAL_KEY
        ].copy(),
    )


def _journal_balance_statistics(
    dataframe,
):
    balance_source = dataframe[
        JOURNAL_KEY
        + [
            "_LOCAL_CENTS",
        ]
    ].copy()

    balance_source[
        "_DEBIT_CENTS"
    ] = balance_source[
        "_LOCAL_CENTS"
    ].clip(
        lower=0
    )

    balance_source[
        "_CREDIT_CENTS"
    ] = (
        -balance_source[
            "_LOCAL_CENTS"
        ].clip(
            upper=0
        )
    )

    return (
        balance_source
        .groupby(
            JOURNAL_KEY,
            sort=False,
            dropna=False,
        )
        .agg(
            Journal_Debit_Cents=(
                "_DEBIT_CENTS",
                "sum",
            ),
            Journal_Credit_Cents=(
                "_CREDIT_CENTS",
                "sum",
            ),
            Journal_Line_Count=(
                "_LOCAL_CENTS",
                "size",
            ),
        )
        .reset_index()
        .assign(
            Journal_Balance_Difference_Cents=(
                lambda frame: (
                    frame[
                        "Journal_Debit_Cents"
                    ]
                    - frame[
                        "Journal_Credit_Cents"
                    ]
                )
            )
        )
    )


def _build_canonical_signatures(
    balanced_dataframe,
    balance_statistics,
):
    signature_source = balanced_dataframe[
        JOURNAL_KEY
        + [
            "Posting Date",
            "GL Account",
            "_LOCAL_CENTS",
        ]
    ].copy()

    signature_source[
        "_SIGNATURE_COMPONENT"
    ] = list(
        zip(
            signature_source[
                "GL Account"
            ].astype(str),
            signature_source[
                "_LOCAL_CENTS"
            ].astype("int64"),
        )
    )

    signatures = (
        signature_source
        .groupby(
            JOURNAL_KEY,
            sort=False,
            dropna=False,
        )
        .agg(
            Posting_Date=(
                "Posting Date",
                "first",
            ),
            Posting_Date_Count=(
                "Posting Date",
                "nunique",
            ),
            Canonical_Signature=(
                "_SIGNATURE_COMPONENT",
                lambda components: tuple(
                    sorted(components)
                ),
            ),
        )
        .reset_index()
    )

    inconsistent_dates = signatures.loc[
        signatures[
            "Posting_Date_Count"
        ].ne(1)
    ]

    if not inconsistent_dates.empty:
        raise ValueError(
            "GL09 found journals with more than one "
            "Posting Date inside the same journal identity. "
            f"Count: {len(inconsistent_dates)}. "
            "Sample: "
            f"{inconsistent_dates[JOURNAL_KEY].head(20).to_dict(orient='records')}"
        )

    signatures = (
        signatures.drop(
            columns=[
                "Posting_Date_Count"
            ]
        )
        .rename(
            columns={
                "Posting_Date": "Posting Date",
                "Canonical_Signature": (
                    "_CANONICAL_SIGNATURE"
                ),
            }
        )
        .merge(
            balance_statistics,
            on=JOURNAL_KEY,
            how="left",
            validate="one_to_one",
        )
    )

    return signatures


def _assign_exception_groups(
    journal_signatures,
):
    functional_key = [
        "Company Code",
        "Posting Date",
        "_CANONICAL_SIGNATURE",
    ]

    signature_statistics = (
        journal_signatures
        .groupby(
            functional_key,
            sort=False,
            dropna=False,
        )
        .agg(
            **{
                "Duplicate Journal Count": (
                    "Document Number",
                    "size",
                ),
                "Duplicate Line Count": (
                    "Journal_Line_Count",
                    "sum",
                ),
            }
        )
        .reset_index()
    )

    duplicate_signatures = (
        signature_statistics.loc[
            signature_statistics[
                "Duplicate Journal Count"
            ] > 1
        ].copy()
    )

    if duplicate_signatures.empty:
        duplicate_signatures[
            "Duplicate Key"
        ] = pd.Series(
            dtype="object"
        )

        return duplicate_signatures

    duplicate_signatures[
        "_SIGNATURE_SORT"
    ] = duplicate_signatures[
        "_CANONICAL_SIGNATURE"
    ].map(repr)

    duplicate_signatures = (
        duplicate_signatures
        .sort_values(
            by=[
                "Company Code",
                "Posting Date",
                "_SIGNATURE_SORT",
            ],
            kind="stable",
        )
        .reset_index(drop=True)
    )

    duplicate_signatures[
        "Duplicate Key"
    ] = [
        f"GL09-{position:06d}"
        for position in range(
            1,
            len(duplicate_signatures) + 1,
        )
    ]

    return duplicate_signatures.drop(
        columns=[
            "_SIGNATURE_SORT"
        ]
    )


def _validate_output_integrity(
    source_dataframe,
    detail_dataframe,
):
    if detail_dataframe.empty:
        return

    selected_journals = (
        detail_dataframe[
            JOURNAL_KEY
        ]
        .drop_duplicates()
    )

    expected_lines = (
        source_dataframe.merge(
            selected_journals,
            on=JOURNAL_KEY,
            how="inner",
            validate="many_to_one",
        )[
            LINE_KEY
        ]
        .drop_duplicates()
    )

    actual_lines = (
        detail_dataframe[
            LINE_KEY
        ]
        .drop_duplicates()
    )

    comparison = expected_lines.merge(
        actual_lines,
        on=LINE_KEY,
        how="outer",
        indicator=True,
    )

    missing_lines = comparison.loc[
        comparison["_merge"].eq(
            "left_only"
        ),
        LINE_KEY,
    ]

    unexpected_lines = comparison.loc[
        comparison["_merge"].eq(
            "right_only"
        ),
        LINE_KEY,
    ]

    if (
        missing_lines.empty
        and unexpected_lines.empty
    ):
        return

    raise ValueError(
        "GL09 output integrity validation failed. "
        f"Missing Line Keys: "
        f"{missing_lines.head(20).to_dict(orient='records')}. "
        f"Unexpected Line Keys: "
        f"{unexpected_lines.head(20).to_dict(orient='records')}. "
        f"Expected unique lines: {len(expected_lines)}. "
        f"Actual unique lines: {len(actual_lines)}."
    )


def _add_usd_amount(
    dataframe,
    master_dataframe,
    fx_dataframe,
):
    result = dataframe.copy()

    result[
        "Amount in Reporting Currency"
    ] = pd.NA

    result["FX Method"] = ""
    result["FX Rate"] = pd.NA
    result["FX Rate Date"] = pd.NaT

    if result.empty:
        return result

    company_currencies = (
        result["Company Code"]
        .map(
            _company_currency_map(
                master_dataframe
            )
        )
        .fillna("")
        .str.upper()
    )

    document_currencies = (
        result["Document Currency"]
        .fillna("")
        .str.upper()
    )

    fx_dates = (
        result["Posting Date"]
        .where(
            result[
                "Posting Date"
            ].notna(),
            result[
                "Document Date"
            ],
        )
    )

    company_usd = company_currencies.isin(
        [
            "USD",
            "$",
        ]
    )

    document_usd = (
        ~company_usd
        & document_currencies.isin(
            [
                "USD",
                "$",
            ]
        )
    )

    direct_usd = (
        company_usd
        | document_usd
    )

    result.loc[
        company_usd,
        "Amount in Reporting Currency",
    ] = result.loc[
        company_usd,
        "Amount in Local Currency",
    ]

    result.loc[
        company_usd,
        "FX Method",
    ] = (
        "Local amount "
        "(company currency USD)"
    )

    result.loc[
        document_usd,
        "Amount in Reporting Currency",
    ] = result.loc[
        document_usd,
        "Amount in Document Currency",
    ]

    result.loc[
        document_usd,
        "FX Method",
    ] = (
        "Document amount "
        "(document currency USD)"
    )

    result.loc[
        direct_usd,
        "FX Rate",
    ] = 1.0

    result.loc[
        direct_usd,
        "FX Rate Date",
    ] = fx_dates.loc[
        direct_usd
    ]

    pending_conversion = (
        ~direct_usd
    )

    if (
        pending_conversion.any()
        and not fx_dataframe.empty
    ):
        normalized_fx_dataframe = (
            normalize_fx_rates(
                fx_dataframe
            )
        )

        conversion_currencies = (
            company_currencies.where(
                company_currencies.ne(""),
                document_currencies,
            )
        )

        unique_rate_keys = (
            pd.DataFrame(
                {
                    "currency": (
                        conversion_currencies.loc[
                            pending_conversion
                        ]
                    ),
                    "date": fx_dates.loc[
                        pending_conversion
                    ],
                }
            )
            .drop_duplicates()
        )

        rate_rows = []

        for rate_key in (
            unique_rate_keys.itertuples(
                index=False
            )
        ):
            fx_details = (
                select_fx_rate_to_usd(
                    normalized_fx_dataframe,
                    rate_key.currency,
                    rate_key.date,
                )
            )

            rate_rows.append(
                {
                    "currency": (
                        rate_key.currency
                    ),
                    "date": rate_key.date,
                    "factor": (
                        pd.NA
                        if fx_details is None
                        else fx_details[
                            "fx_to_usd"
                        ]
                    ),
                    "method": (
                        ""
                        if fx_details is None
                        else fx_details[
                            "method"
                        ]
                    ),
                    "rate": (
                        pd.NA
                        if fx_details is None
                        else fx_details[
                            "usd_rate"
                        ]
                    ),
                    "rate_date": (
                        pd.NaT
                        if fx_details is None
                        else fx_details[
                            "rate_date"
                        ]
                    ),
                }
            )

        rate_dataframe = pd.DataFrame(
            rate_rows
        )

        pending_dataframe = (
            pd.DataFrame(
                {
                    "_index": result.index[
                        pending_conversion
                    ],
                    "currency": (
                        conversion_currencies.loc[
                            pending_conversion
                        ]
                    ),
                    "date": fx_dates.loc[
                        pending_conversion
                    ],
                }
            )
            .merge(
                rate_dataframe,
                on=[
                    "currency",
                    "date",
                ],
                how="left",
            )
            .set_index(
                "_index"
            )
        )

        fx_to_usd = pd.to_numeric(
            pending_dataframe[
                "factor"
            ],
            errors="coerce",
        )

        result.loc[
            pending_dataframe.index,
            "Amount in Reporting Currency",
        ] = (
            result.loc[
                pending_dataframe.index,
                "Amount in Local Currency",
            ]
            * fx_to_usd
        )

        result.loc[
            pending_dataframe.index,
            "FX Method",
        ] = pending_dataframe[
            "method"
        ]

        result.loc[
            pending_dataframe.index,
            "FX Rate",
        ] = pending_dataframe[
            "rate"
        ]

        result.loc[
            pending_dataframe.index,
            "FX Rate Date",
        ] = pending_dataframe[
            "rate_date"
        ]

    result[
        "Amount in Reporting Currency"
    ] = pd.to_numeric(
        result[
            "Amount in Reporting Currency"
        ],
        errors="coerce",
    )

    return result


def _build_summary(
    detail_dataframe,
):
    if detail_dataframe.empty:
        return pd.DataFrame(
            columns=SUMMARY_COLUMNS
        )

    summary_source = (
        detail_dataframe.sort_values(
            by=JOURNAL_KEY
            + [
                "Line Number",
            ],
            kind="stable",
        )
    )

    summary_dataframe = (
        summary_source
        .groupby(
            JOURNAL_KEY,
            sort=False,
            dropna=False,
        )
        .agg(
            **{
                "Exception Group ID": (
                    "Exception Group ID",
                    "first",
                ),
                "Journal ID": (
                    "Journal ID",
                    "first",
                ),
                "Company Name": (
                    "Company Name",
                    "first",
                ),
                "Posting Date": (
                    "Posting Date",
                    "first",
                ),
                "Document Type": (
                    "Document Type",
                    "first",
                ),
                "Document Text": (
                    "Document Text",
                    "first",
                ),
                "Create User ID": (
                    "Create User ID",
                    "first",
                ),
                "Approver User ID": (
                    "Approver User ID",
                    "first",
                ),
                "Transaction Code": (
                    "Transaction Code",
                    "first",
                ),
                "Journal Line Count": (
                    "Line Number",
                    "size",
                ),
                "Distinct GL Account Count": (
                    "GL Account",
                    "nunique",
                ),
                "Header Total Local": (
                    "Debit",
                    "sum",
                ),
                "Duplicate Journal Count": (
                    "Duplicate Journal Count",
                    "first",
                ),
                "Duplicate Group Line Count": (
                    "Duplicate Line Count",
                    "first",
                ),
                "Report Currency": (
                    "Report Currency",
                    "first",
                ),
                "Header Total USD": (
                    "Amount in Reporting Currency",
                    lambda values: (
                        pd.to_numeric(
                            values,
                            errors="coerce",
                        )
                        .clip(lower=0)
                        .sum(
                            min_count=1
                        )
                    ),
                ),
                "FX Method": (
                    "FX Method",
                    lambda values: (
                        ", ".join(
                            sorted(
                                {
                                    str(value).strip()
                                    for value in values
                                    if str(value).strip()
                                    not in {
                                        "",
                                        "nan",
                                        "None",
                                        "<NA>",
                                    }
                                }
                            )
                        )
                    ),
                ),
                "FX Rate": (
                    "FX Rate",
                    "first",
                ),
                "FX Rate Date": (
                    "FX Rate Date",
                    "first",
                ),
                "Source": (
                    "Source",
                    lambda values: (
                        "/".join(
                            sorted(
                                {
                                    str(value).strip()
                                    for value in values
                                    if str(value).strip()
                                }
                            )
                        )
                    ),
                ),
            }
        )
        .reset_index()
        .sort_values(
            by=[
                "Exception Group ID",
                "Journal ID",
            ],
            kind="stable",
        )
        .reset_index(drop=True)
    )

    return summary_dataframe[
        SUMMARY_COLUMNS
    ]


def create_gl09_duplicate_journals(
    bsis_dataframe,
    bsas_dataframe,
    master_dataframe,
    fx_dataframe,
    context,
):
    stage_started = perf_counter()

    bsis_prepared = _prepare_source(
        bsis_dataframe,
        context,
        "BSIS",
    )

    bsas_prepared = _prepare_source(
        bsas_dataframe,
        context,
        "BSAS",
    )

    print(
        "GL09 preparation seconds: "
        f"{perf_counter() - stage_started:.2f}"
    )

    stage_started = perf_counter()

    (
        consolidated_dataframe,
        removed_rows,
    ) = _deduplicate_sources(
        bsis_prepared,
        bsas_prepared,
    )

    print(
        "GL09 combined rows: "
        f"{len(bsis_prepared) + len(bsas_prepared)}"
    )

    print(
        "GL09 technical duplicates removed: "
        f"{removed_rows}"
    )

    print(
        "GL09 technical deduplication seconds: "
        f"{perf_counter() - stage_started:.2f}"
    )

    (
        full_source_population,
        invalid_journals,
    ) = _exclude_invalid_required_journals(
        consolidated_dataframe
    )

    print(
        "GL09 journals excluded for incomplete "
        "keys/date/account/amount: "
        f"{len(invalid_journals)}"
    )

    balance_statistics = (
        _journal_balance_statistics(
            full_source_population
        )
    )

    unbalanced_journals = (
        balance_statistics.loc[
            balance_statistics[
                "Journal_Balance_Difference_Cents"
            ].ne(0)
        ].copy()
    )

    if not unbalanced_journals.empty:
        warning_sample = (
            unbalanced_journals[
                JOURNAL_KEY
                + [
                    "Journal_Debit_Cents",
                    "Journal_Credit_Cents",
                    "Journal_Balance_Difference_Cents",
                ]
            ]
            .head(20)
            .to_dict(
                orient="records"
            )
        )

        print(
            "WARNING: GL09 unbalanced source "
            "journals excluded: "
            f"{len(unbalanced_journals)}"
        )

        print(
            "WARNING: GL09 unbalanced journal "
            f"sample: {warning_sample}"
        )

    zero_value_journals = (
        balance_statistics.loc[
            balance_statistics[
                "Journal_Balance_Difference_Cents"
            ].eq(0)
            & balance_statistics[
                "Journal_Debit_Cents"
            ].eq(0)
            & balance_statistics[
                "Journal_Credit_Cents"
            ].eq(0)
        ].copy()
    )

    if not zero_value_journals.empty:
        zero_value_sample = (
            zero_value_journals[
                JOURNAL_KEY
                + [
                    "Journal_Debit_Cents",
                    "Journal_Credit_Cents",
                    "Journal_Line_Count",
                ]
            ]
            .head(20)
            .to_dict(
                orient="records"
            )
        )

        print(
            "GL09 zero-value journals excluded: "
            f"{len(zero_value_journals)}"
        )

        print(
            "GL09 zero-value journal sample: "
            f"{zero_value_sample}"
        )

    balanced_statistics = (
        balance_statistics.loc[
            balance_statistics[
                "Journal_Balance_Difference_Cents"
            ].eq(0)
            & balance_statistics[
                "Journal_Debit_Cents"
            ].gt(0)
            & balance_statistics[
                "Journal_Credit_Cents"
            ].gt(0)
        ].copy()
    )

    balanced_population = (
        full_source_population.merge(
            balanced_statistics[
                JOURNAL_KEY
            ],
            on=JOURNAL_KEY,
            how="inner",
            validate="many_to_one",
        )
    )

    signature_started = perf_counter()

    journal_signatures = (
        _build_canonical_signatures(
            balanced_population,
            balanced_statistics,
        )
    )

    duplicate_signatures = (
        _assign_exception_groups(
            journal_signatures
        )
    )

    if duplicate_signatures.empty:
        detail_dataframe = pd.DataFrame(
            columns=DETAIL_COLUMNS
        )

        summary_dataframe = pd.DataFrame(
            columns=SUMMARY_COLUMNS
        )

        matched_journal_count = 0
    else:
        functional_key = [
            "Company Code",
            "Posting Date",
            "_CANONICAL_SIGNATURE",
        ]

        matched_journals = (
            journal_signatures.merge(
                duplicate_signatures[
                    functional_key
                    + [
                        "Duplicate Journal Count",
                        "Duplicate Line Count",
                        "Duplicate Key",
                    ]
                ],
                on=functional_key,
                how="inner",
                validate="many_to_one",
            )
        )

        matched_journal_count = len(
            matched_journals
        )

        detail_dataframe = (
            balanced_population.merge(
                matched_journals[
                    JOURNAL_KEY
                    + [
                        "Duplicate Journal Count",
                        "Duplicate Line Count",
                        "Duplicate Key",
                    ]
                ],
                on=JOURNAL_KEY,
                how="inner",
                validate="many_to_one",
            )
        )

        detail_dataframe[
            "Exception Group ID"
        ] = detail_dataframe[
            "Duplicate Key"
        ]

        detail_dataframe[
            "Journal ID"
        ] = (
            detail_dataframe[
                "Company Code"
            ].astype(str)
            + " | "
            + detail_dataframe[
                "Fiscal Year"
            ].astype(str)
            + " | "
            + detail_dataframe[
                "Document Number"
            ].astype(str)
        )

        _validate_output_integrity(
            balanced_population,
            detail_dataframe,
        )

        detail_dataframe = _add_usd_amount(
            detail_dataframe,
            master_dataframe,
            fx_dataframe,
        )

        detail_dataframe[
            "Amount in Local Currency Rounded"
        ] = (
            pd.to_numeric(
                detail_dataframe[
                    "Amount in Local Currency"
                ],
                errors="coerce",
            )
            .round(2)
            .mask(
                lambda values: values.eq(0),
                0.0,
            )
        )

        detail_dataframe[
            "Amount in Reporting Currency Rounded"
        ] = (
            pd.to_numeric(
                detail_dataframe[
                    "Amount in Reporting Currency"
                ],
                errors="coerce",
            )
            .round(2)
            .mask(
                lambda values: values.eq(0),
                0.0,
            )
        )

        company_name_map = (
            build_company_name_map(
                master_dataframe
            )
        )

        account_name_map = (
            build_gl_account_name_map(
                master_dataframe
            )
        )

        detail_dataframe[
            "Company Name"
        ] = (
            detail_dataframe[
                "Company Code"
            ]
            .map(
                company_name_map
            )
            .fillna("")
        )

        detail_dataframe[
            "GL Account Description"
        ] = (
            detail_dataframe[
                "GL Account"
            ]
            .map(
                account_name_map
            )
            .fillna("")
        )

        detail_dataframe[
            "Report Currency"
        ] = REPORT_CURRENCY

        detail_dataframe[
            "Create User Name"
        ] = ""

        detail_dataframe[
            "Approver User Name"
        ] = ""

        detail_dataframe[
            "Fiscal Period"
        ] = (
            detail_dataframe[
                "Posting Date"
            ]
            .dt.strftime(
                "%Y-%m"
            )
            .fillna("")
        )

        detail_dataframe[
            "Transaction Code Description"
        ] = ""

        detail_dataframe[
            "Trigger GL Account"
        ] = ""

        detail_dataframe[
            "Trigger Local Amount"
        ] = pd.NA

        detail_dataframe[
            "Match Reason"
        ] = (
            "Complete journal signature matched "
            "on same Posting Date"
        )

        detail_dataframe[
            "_LINE_SORT_NUMERIC"
        ] = pd.to_numeric(
            detail_dataframe[
                "Line Number"
            ],
            errors="coerce",
        )

        detail_dataframe[
            "_LINE_SORT_TEXT"
        ] = (
            detail_dataframe[
                "Line Number"
            ]
            .fillna("")
            .astype(str)
        )

        detail_dataframe = (
            detail_dataframe
            .sort_values(
                by=[
                    "Exception Group ID",
                    "Journal ID",
                    "_LINE_SORT_NUMERIC",
                    "_LINE_SORT_TEXT",
                ],
                kind="stable",
                na_position="last",
            )
            .drop(
                columns=[
                    "_LINE_SORT_NUMERIC",
                    "_LINE_SORT_TEXT",
                ]
            )
            .reset_index(drop=True)
        )

        detail_dataframe = (
            detail_dataframe[
                DETAIL_COLUMNS
            ]
        )

        summary_dataframe = _build_summary(
            detail_dataframe
        )

    print(
        "GL09 complete-journal signature seconds: "
        f"{perf_counter() - signature_started:.2f}"
    )

    print(
        "GL09 balanced non-zero journals analyzed: "
        f"{len(balanced_statistics)}"
    )

    print(
        "GL09 zero-value journals excluded from "
        "duplicate detection: "
        f"{len(zero_value_journals)}"
    )

    print(
        "GL09 duplicate same-day complete-journal "
        "groups: "
        f"{len(duplicate_signatures)}"
    )

    print(
        "GL09 matched distinct journals: "
        f"{matched_journal_count}"
    )

    print(
        "GL09 summary rows: "
        f"{len(summary_dataframe)}"
    )

    print(
        "GL09 detail rows: "
        f"{len(detail_dataframe)}"
    )

    if len(
        summary_dataframe
    ) > EXCEL_MAX_DATA_ROWS:
        raise ValueError(
            "GL09 summary produced "
            f"{len(summary_dataframe):,} data rows, "
            "exceeding the Excel single-sheet limit "
            f"of {EXCEL_MAX_DATA_ROWS:,}. "
            "The result was not truncated or split."
        )

    if len(
        detail_dataframe
    ) > EXCEL_MAX_DATA_ROWS:
        raise ValueError(
            "GL09_DETAIL produced "
            f"{len(detail_dataframe):,} data rows, "
            "exceeding the Excel single-sheet limit "
            f"of {EXCEL_MAX_DATA_ROWS:,}. "
            "The result was not truncated or split."
        )

    return (
        summary_dataframe,
        detail_dataframe,
    )


def write_gl09_output(
    summary_dataframe,
    detail_dataframe,
    context,
):
    write_started = perf_counter()

    output_file = get_gl_output_file(
        context
    )

    if len(
        summary_dataframe
    ) > EXCEL_MAX_DATA_ROWS:
        raise ValueError(
            "GL09 summary exceeds the Excel "
            "single-sheet data-row limit."
        )

    if len(
        detail_dataframe
    ) > EXCEL_MAX_DATA_ROWS:
        raise ValueError(
            "GL09_DETAIL exceeds the Excel "
            "single-sheet data-row limit."
        )

    with tempfile.TemporaryDirectory(
        prefix="lbr_gl09_"
    ) as temporary_folder:
        local_output_file = (
            Path(temporary_folder)
            / output_file.name
        )

        if output_file.exists():
            stage_started = perf_counter()

            _create_lightweight_local_workbook(
                output_file,
                local_output_file,
            )

            print(
                "GL09 local staging seconds: "
                f"{perf_counter() - stage_started:.2f}"
            )
        else:
            print(
                "GL09 output workbook does not exist; "
                "creating it locally with openpyxl."
            )

        stage_started = perf_counter()

        workbook = open_or_create_gl_output_workbook(
            local_output_file
        )

        print(
            "GL09 workbook open seconds: "
            f"{perf_counter() - stage_started:.2f}"
        )

        summary_worksheet = recreate_gl_sheet(
            workbook,
            SUMMARY_SHEET_NAME,
        )

        detail_worksheet = recreate_gl_sheet(
            workbook,
            DETAIL_SHEET_NAME,
        )

        stage_started = perf_counter()

        write_dataframe_to_sheet(
            worksheet=summary_worksheet,
            dataframe=summary_dataframe,
        )

        print(
            "GL09 summary data write seconds: "
            f"{perf_counter() - stage_started:.2f}"
        )

        stage_started = perf_counter()

        _apply_fast_formatting(
            worksheet=summary_worksheet,
            dataframe=summary_dataframe,
            date_columns=SUMMARY_DATE_COLUMNS,
            amount_columns=SUMMARY_AMOUNT_COLUMNS,
            integer_columns=SUMMARY_INTEGER_COLUMNS,
            column_widths=SUMMARY_COLUMN_WIDTHS,
        )

        print(
            "GL09 summary formatting seconds: "
            f"{perf_counter() - stage_started:.2f}"
        )

        stage_started = perf_counter()

        write_dataframe_to_sheet(
            worksheet=detail_worksheet,
            dataframe=detail_dataframe,
        )

        print(
            "GL09 detail data write seconds: "
            f"{perf_counter() - stage_started:.2f}"
        )

        stage_started = perf_counter()

        _apply_fast_formatting(
            worksheet=detail_worksheet,
            dataframe=detail_dataframe,
            date_columns=DETAIL_DATE_COLUMNS,
            amount_columns=DETAIL_AMOUNT_COLUMNS,
            integer_columns=DETAIL_INTEGER_COLUMNS,
            column_widths=DETAIL_COLUMN_WIDTHS,
        )

        print(
            "GL09 detail formatting seconds: "
            f"{perf_counter() - stage_started:.2f}"
        )

        stage_started = perf_counter()

        save_gl_output_workbook(
            workbook,
            local_output_file,
        )

        print(
            "GL09 local workbook save seconds: "
            f"{perf_counter() - stage_started:.2f}"
        )

        workbook.close()

        stage_started = perf_counter()

        try:
            shutil.copy2(
                local_output_file,
                output_file,
            )
        except PermissionError as error:
            raise PermissionError(
                "Could not replace GL output workbook: "
                f"{output_file}. "
                "Close the workbook and run again."
            ) from error

        print(
            "GL09 final workbook copy seconds: "
            f"{perf_counter() - stage_started:.2f}"
        )

    print(
        f"GL09 output workbook: "
        f"{output_file}"
    )

    print(
        "GL09 sheets replaced: "
        "GL09, GL09_DETAIL"
    )

    print(
        "GL09 summary rows written: "
        f"{len(summary_dataframe)}"
    )

    print(
        "GL09 detail rows written: "
        f"{len(detail_dataframe)}"
    )

    print(
        "GL09 workbook write seconds: "
        f"{perf_counter() - write_started:.2f}"
    )

    return output_file


def run_gl_009(context):
    """Execute GL09 and write summary and full-detail worksheets."""
    started_at = perf_counter()

    print("=" * 80)

    print(
        "Running GL_009 - Potential Duplicate "
        "Complete General Journals"
    )

    print(
        "GL09 criterion: Company Code + Posting Date "
        "+ complete canonical journal signature"
    )

    print(
        "GL09 signature: exactly the same GL accounts "
        "and signed local-currency amounts"
    )

    print(
        "GL09 output: GL09 summary by journal and "
        "GL09_DETAIL with complete accounting lines"
    )

    bsis_dataframe = load_gl_bsis_data(
        context
    )

    bsas_dataframe = load_gl_bsas_data(
        context
    )

    master_dataframe = load_gl_master_data(
        context
    )

    fx_dataframe = load_gl_fx_rates_data(
        context
    )

    if (
        bsis_dataframe.empty
        and bsas_dataframe.empty
    ):
        raise FileNotFoundError(
            "GL09 requires BSIS and/or "
            "BSAS journal input."
        )

    (
        summary_dataframe,
        detail_dataframe,
    ) = create_gl09_duplicate_journals(
        bsis_dataframe=bsis_dataframe,
        bsas_dataframe=bsas_dataframe,
        master_dataframe=master_dataframe,
        fx_dataframe=fx_dataframe,
        context=context,
    )

    write_gl09_output(
        summary_dataframe=summary_dataframe,
        detail_dataframe=detail_dataframe,
        context=context,
    )

    company_count = (
        summary_dataframe[
            "Company Code"
        ].nunique()
        if not summary_dataframe.empty
        else 0
    )

    journal_count = len(
        summary_dataframe
    )

    group_count = (
        summary_dataframe[
            "Exception Group ID"
        ].nunique()
        if not summary_dataframe.empty
        else 0
    )

    print(
        "GL09 companies reported: "
        f"{company_count}"
    )

    print(
        "GL09 journals reported: "
        f"{journal_count}"
    )

    print(
        "GL09 exception groups reported: "
        f"{group_count}"
    )

    print(
        "GL09 detail lines reported: "
        f"{len(detail_dataframe)}"
    )

    print(
        "GL09 elapsed seconds: "
        f"{perf_counter() - started_at:.2f}"
    )

    return summary_dataframe

