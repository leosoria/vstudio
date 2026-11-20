"""
GL_002 - Suspicious General Journals: Round Thousand Amounts.

Corrected version:
- Consolidates BSIS and BSAS before evaluating journals.
- Calculates the complete debit and credit totals of each journal.
- Identifies balanced journals whose complete local total is an exact
  non-zero multiple of one thousand.
- Reports every accounting line of each identified journal.
- Validates line-level integrity and individual journal balancing.
- Applies FX only to the complete journals reported by GL02.
"""

import pandas as pd

from core.gl_common import (
    apply_standard_gl_formatting,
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
    normalize_text,
    open_or_create_gl_output_workbook,
    recreate_gl_sheet,
    require_columns,
    save_gl_output_workbook,
    select_fx_rate_to_usd,
    to_datetime_value,
    write_dataframe_to_sheet,
    write_single_sheet_workbook_fast,
)


SHEET_NAME = "GL02"
ROUND_THOUSAND_CENTS = 1000 * 100
KNOWN_NEGATIVE_DOCUMENT = "2000001651"


REQUIRED_COLUMNS = {
    "company_code": ["Empr", "BUKRS"],
    "document_number": ["Nº doc.", "Nº doc", "BELNR"],
    "fiscal_year": ["Ano", "GJAHR"],
    "document_type": ["Tp.doc.", "Tp.doc", "BLART"],
    "document_date": ["Data doc.", "Data doc", "BLDAT"],
    "posting_date": [
        "Dt.lçto.",
        "Dt.lçto",
        "Dt.lcto.",
        "Dt.lcto",
        "BUDAT",
    ],
    "entry_date": ["Dt.entr.", "Dt.entr", "CPUDT"],
    "entry_time": ["Hora", "CPUTM"],
    "user": ["Nome do usuário", "Nome do usuario", "USNAM"],
    "transaction_code": ["CódT", "CodT", "TCODE"],
    "header_text": [
        "Texto cabeçalho documento",
        "Texto cabecalho documento",
        "BKTXT",
    ],
    "currency": ["Moeda", "WAERS"],
    "reference": ["Referência", "Referencia", "XBLNR"],
    "line_item": ["Itm", "BUZEI"],
    "gl_account": ["Razão", "Razao", "HKONT"],
    "debit_credit_indicator": ["D/C", "SHKZG"],
    "amount_local_currency": ["Montante em MI", "DMBTR"],
    "amount_document_currency": ["Montante", "WRBTR"],
    "line_text": ["Texto", "SGTXT"],
}


OPTIONAL_COLUMNS = {
    "clearing_document": ["DocCompens", "AUGBL"],
    "clearing_date": [
        "Compensaç.",
        "Compensac.",
        "Compensação",
        "Compensacao",
        "AUGDT",
    ],
    "reversal_document": [
        "Estorno c/",
        "Estorno c/.1",
        "Estorno c/.2",
        "Estorno c/.3",
        "Estorno c",
        "Estorno c.1",
        "Estorno c.2",
        "Estorno c.3",
        "STBLG",
    ],
    "reversal_year": [
        "Ano.4",
        "Ano.3",
        "Ano.2",
        "Ano.1",
        "STJAH",
    ],
    "reversal_reason": [
        "Motiv.est",
        "Motiv.est.1",
        "Motiv.est.2",
        "Motiv.est.3",
        "Motiv est",
        "Motiv est.1",
        "Motiv est.2",
        "Motiv est.3",
        "STGRD",
    ],
}


OUTPUT_COLUMNS = [
    "CoCo",
    "Company",
    "Company Main Currency",
    "Company System Currency",
    "Journal Number",
    "TransId",
    "Line",
    "Journal Type",
    "Posting Date",
    "Document Date",
    "Entry Date",
    "Update Date",
    "Entry Weekday",
    "Journal Memo",
    "Journal Entry Status",
    "Reverses TransId",
    "Auto Reversal",
    "Account Code",
    "Account Name",
    "Line Memo",
    "Debit",
    "Credit",
    "Line Amount Local",
    "FC Currency",
    "Debit Credit Indicator",
    "Line Amount USD",
    "USD Method",
    "USD Rate",
    "USD Rate Date",
    "Header Total Local",
    "Header Total USD",
    "Creator ID",
    "Creator Name",
    "Approver ID",
    "Approver Name",
    "Period Code",
    "Period Name",
    "Period From",
    "Period To",
    "Current Period Status",
    "Latest Period Log Status",
    "Latest Period Log Date",
    "Period Open Date",
    "Period Close Date",
    "Latest Period Open Date",
    "Latest Period Close Date",
    "Days From Period End",
    "Posted Before Period Open",
    "Posting Month",
]


DATE_COLUMNS = {
    "Posting Date",
    "Document Date",
    "Entry Date",
    "Update Date",
    "USD Rate Date",
    "Period From",
    "Period To",
    "Latest Period Log Date",
    "Period Open Date",
    "Period Close Date",
    "Latest Period Open Date",
    "Latest Period Close Date",
}


AMOUNT_COLUMNS = {
    "Debit",
    "Credit",
    "Line Amount Local",
    "Line Amount USD",
    "USD Rate",
    "Header Total Local",
    "Header Total USD",
}


INTEGER_COLUMNS = {
    "Entry Weekday",
    "Days From Period End",
}


INTERNAL_COLUMNS = {
    "_SOURCE",
    "_JOURNAL_DEBIT_CENTS",
    "_JOURNAL_CREDIT_CENTS",
    "_JOURNAL_BALANCE_DIFFERENCE_CENTS",
}


def print_header(title):
    print(title)
    print("-" * len(title))


def blank_series(index):
    return pd.Series("", index=index, dtype="object")


def get_optional_series(dataframe, column_name):
    if column_name is None:
        return blank_series(dataframe.index)

    return dataframe[column_name]


def clean_text_series(series):
    result = series.copy()
    result = result.where(result.notna(), "")
    result = result.astype(str).str.strip()
    result = result.mask(
        result.str.lower() == "nan",
        "",
    )
    result = result.str.replace(
        r"\.0$",
        "",
        regex=True,
    )

    return result


def normalize_company_series(series):
    result = clean_text_series(series)
    numeric_mask = result.str.fullmatch(
        r"\d+"
    )

    if numeric_mask.any():
        result.loc[numeric_mask] = (
            pd.to_numeric(
                result.loc[numeric_mask],
                errors="coerce",
            )
            .astype("Int64")
            .astype(str)
        )

    return result


def normalize_code_series(series):
    return clean_text_series(series)


def parse_date_series(series):
    if pd.api.types.is_datetime64_any_dtype(
        series
    ):
        return pd.to_datetime(
            series,
            errors="coerce",
        )

    result = pd.Series(
        pd.NaT,
        index=series.index,
        dtype="datetime64[ns]",
    )
    text_series = clean_text_series(series)

    blank_mask = text_series == ""
    yyyymmdd_mask = (
        ~blank_mask
        & text_series.str.fullmatch(
            r"\d{8}",
            na=False,
        )
    )
    yyyy_mm_dd_mask = (
        ~blank_mask
        & text_series.str.fullmatch(
            r"\d{4}-\d{2}-\d{2}.*",
            na=False,
        )
    )
    remaining_mask = (
        ~blank_mask
        & ~yyyymmdd_mask
        & ~yyyy_mm_dd_mask
    )

    if yyyymmdd_mask.any():
        result.loc[yyyymmdd_mask] = (
            pd.to_datetime(
                text_series.loc[
                    yyyymmdd_mask
                ],
                format="%Y%m%d",
                errors="coerce",
            )
        )

    if yyyy_mm_dd_mask.any():
        result.loc[yyyy_mm_dd_mask] = (
            pd.to_datetime(
                text_series.loc[
                    yyyy_mm_dd_mask
                ].str[:10],
                format="%Y-%m-%d",
                errors="coerce",
            )
        )

    if remaining_mask.any():
        result.loc[remaining_mask] = (
            pd.to_datetime(
                text_series.loc[
                    remaining_mask
                ],
                errors="coerce",
                dayfirst=True,
            )
        )

    return result


def parse_number_series(series):
    if pd.api.types.is_numeric_dtype(series):
        return pd.to_numeric(
            series,
            errors="coerce",
        )

    text_series = clean_text_series(series)
    text_series = text_series.str.replace(
        " ",
        "",
        regex=False,
    )

    has_comma = text_series.str.contains(
        ",",
        regex=False,
        na=False,
    )
    has_dot = text_series.str.contains(
        ".",
        regex=False,
        na=False,
    )

    comma_decimal_mask = (
        has_comma & ~has_dot
    )
    text_series = text_series.where(
        ~comma_decimal_mask,
        text_series.str.replace(
            ",",
            ".",
            regex=False,
        ),
    )

    both_mask = has_comma & has_dot
    last_comma = text_series.str.rfind(",")
    last_dot = text_series.str.rfind(".")

    european_mask = (
        both_mask & (last_comma > last_dot)
    )
    text_series = text_series.where(
        ~european_mask,
        text_series.str.replace(
            ".",
            "",
            regex=False,
        ).str.replace(
            ",",
            ".",
            regex=False,
        ),
    )

    us_mask = (
        both_mask & (last_dot > last_comma)
    )
    text_series = text_series.where(
        ~us_mask,
        text_series.str.replace(
            ",",
            "",
            regex=False,
        ),
    )

    return pd.to_numeric(
        text_series,
        errors="coerce",
    )


def build_trans_id_series(
    company_code,
    fiscal_year,
    document_number,
):
    return (
        company_code.astype(str)
        + "|"
        + fiscal_year.astype(str)
        + "|"
        + document_number.astype(str)
    )


def build_reverses_trans_id_series(
    company_code,
    reversal_year,
    reversal_document,
):
    reversal_document = normalize_code_series(
        reversal_document
    )
    reversal_year = normalize_code_series(
        reversal_year
    )

    reverses_trans_id = (
        company_code.astype(str)
        + "|"
        + reversal_year.astype(str)
        + "|"
        + reversal_document.astype(str)
    )

    return reverses_trans_id.mask(
        reversal_document == "",
        "",
    )


def first_non_blank_value(series):
    cleaned_series = clean_text_series(
        series
    )
    non_blank_series = cleaned_series[
        cleaned_series != ""
    ]

    if non_blank_series.empty:
        return ""

    return non_blank_series.iloc[0]


def format_period_code_series(date_series):
    return date_series.dt.strftime(
        "%Y-%m"
    ).fillna("")


def get_month_start_series(date_series):
    return (
        date_series
        .dt.to_period("M")
        .dt.start_time
    )


def get_month_end_series(date_series):
    return (
        date_series
        .dt.to_period("M")
        .dt.end_time
        .dt.normalize()
    )


def calculate_days_from_period_end_series(
    posting_date_series,
    period_to_series,
):
    return (
        posting_date_series.dt.normalize()
        - period_to_series.dt.normalize()
    ).dt.days


def resolve_optional_columns(
    source_dataframe,
):
    resolved_columns = {}

    for (
        logical_name,
        possible_names,
    ) in OPTIONAL_COLUMNS.items():
        resolved_columns[logical_name] = (
            get_optional_column(
                source_dataframe,
                possible_names,
            )
        )

    return resolved_columns


def build_company_currency_map(
    master_dataframe,
):
    if master_dataframe.empty:
        return {}

    bukrs_column = get_optional_column(
        master_dataframe,
        ["BUKRS", "Empr"],
    )
    currency_column = get_optional_column(
        master_dataframe,
        ["WAERS", "Moeda", "Currency"],
    )

    if (
        bukrs_column is None
        or currency_column is None
    ):
        return {}

    result = {}

    for _, row in master_dataframe.iterrows():
        company_code = normalize_company_output(
            row.get(bukrs_column, "")
        )
        currency = normalize_text(
            row.get(currency_column, "")
        ).upper()

        if company_code == "":
            continue

        if company_code not in result:
            result[company_code] = currency

    return result


def prepare_source_dataframe(
    source_dataframe,
    context,
    source_name,
):
    if source_dataframe.empty:
        return pd.DataFrame(), {}, {}

    print(
        f"Resolving columns for {source_name}..."
    )

    required_columns = require_columns(
        dataframe=source_dataframe,
        required_columns=REQUIRED_COLUMNS,
        source_name=f"GL {source_name}",
    )
    optional_columns = resolve_optional_columns(
        source_dataframe
    )
    module_config = context["module"]

    print(
        f"{source_name} rows before company "
        f"filter: {len(source_dataframe)}"
    )

    result = filter_by_company(
        dataframe=source_dataframe,
        company_column=required_columns[
            "company_code"
        ],
        companies_filter=module_config.get(
            "companies",
            "",
        ),
    )

    print(
        f"{source_name} rows after company "
        f"filter: {len(result)}"
    )

    posting_date = parse_date_series(
        result[
            required_columns["posting_date"]
        ]
    )
    from_date = to_datetime_value(
        module_config.get("from", "")
    )
    to_date = to_datetime_value(
        module_config.get("to", "")
    )

    posting_date_filter = (
        (posting_date >= from_date)
        & (posting_date <= to_date)
    )

    result = result.loc[
        posting_date_filter
    ].copy()
    posting_date = posting_date.loc[
        result.index
    ]

    print(
        f"{source_name} rows after posting date "
        f"filter: {len(result)}"
    )

    if result.empty:
        return (
            result,
            required_columns,
            optional_columns,
        )

    company_code = normalize_company_series(
        result[
            required_columns["company_code"]
        ]
    )
    fiscal_year = normalize_code_series(
        result[
            required_columns["fiscal_year"]
        ]
    )
    document_number = normalize_code_series(
        result[
            required_columns[
                "document_number"
            ]
        ]
    )
    line_item = normalize_code_series(
        result[
            required_columns["line_item"]
        ]
    )
    entry_date = parse_date_series(
        result[
            required_columns["entry_date"]
        ]
    )

    result["_SAP_COMPANY_CODE"] = (
        company_code
    )
    result["_SAP_FISCAL_YEAR"] = (
        fiscal_year
    )
    result["_SAP_DOCUMENT_NUMBER"] = (
        document_number
    )
    result["_SAP_LINE_ITEM"] = line_item
    result["_POSTING_DATE"] = posting_date
    result["_ENTRY_DATE"] = entry_date
    result["_ENTRY_WEEKDAY"] = (
        entry_date.dt.dayofweek
    )
    result["_TRANS_ID"] = (
        build_trans_id_series(
            company_code=company_code,
            fiscal_year=fiscal_year,
            document_number=document_number,
        )
    )
    result["_SOURCE"] = source_name

    return (
        result,
        required_columns,
        optional_columns,
    )


def get_round_thousand_mask(
    header_total_series,
):
    """
    Return True when a complete journal total is a
    non-zero exact multiple of 1,000.00.

    The comparison uses integer cents and does not
    depend on direct float equality.
    """
    header_total = pd.to_numeric(
        header_total_series,
        errors="coerce",
    ).abs()

    header_total_cents = (
        header_total
        .mul(100)
        .round()
        .astype("Int64")
    )

    return (
        header_total_cents.notna()
        & (
            header_total_cents
            >= ROUND_THOUSAND_CENTS
        )
        & (
            (
                header_total_cents
                % ROUND_THOUSAND_CENTS
            )
            == 0
        )
    )


def build_header_total_base(
    prepared_dataframe,
    required_columns,
):
    if prepared_dataframe.empty:
        return pd.DataFrame(
            columns=[
                "TransId",
                "Debit Total",
                "Credit Total",
            ]
        )

    sap_indicator = clean_text_series(
        prepared_dataframe[
            required_columns[
                "debit_credit_indicator"
            ]
        ]
    ).str.upper()

    amount_local_abs = parse_number_series(
        prepared_dataframe[
            required_columns[
                "amount_local_currency"
            ]
        ]
    ).abs()

    debit = amount_local_abs.where(
        sap_indicator == "S",
        0,
    ).fillna(0)

    credit = amount_local_abs.where(
        sap_indicator == "H",
        0,
    ).fillna(0)

    return pd.DataFrame(
        {
            "TransId": prepared_dataframe[
                "_TRANS_ID"
            ],
            "Debit Total": debit,
            "Credit Total": credit,
        }
    )


def build_header_total_map(
    header_total_base_dataframe,
):
    if header_total_base_dataframe.empty:
        return pd.Series(
            dtype="float64"
        )

    grouped = (
        header_total_base_dataframe
        .groupby(
            "TransId",
            dropna=False,
        )[
            [
                "Debit Total",
                "Credit Total",
            ]
        ]
        .sum()
    )

    grouped["Header Total Local"] = (
        grouped[
            [
                "Debit Total",
                "Credit Total",
            ]
        ].max(axis=1)
    )

    return grouped["Header Total Local"]


def build_like_gl_lines(
    prepared_dataframe,
    required_columns,
    optional_columns,
    master_dataframe,
):
    if prepared_dataframe.empty:
        return pd.DataFrame(
            columns=OUTPUT_COLUMNS
        )

    company_name_map = (
        build_company_name_map(
            master_dataframe
        )
    )
    company_currency_map = (
        build_company_currency_map(
            master_dataframe
        )
    )
    gl_account_name_map = (
        build_gl_account_name_map(
            master_dataframe
        )
    )

    sap_company_code = prepared_dataframe[
        "_SAP_COMPANY_CODE"
    ]
    sap_document_number = (
        prepared_dataframe[
            "_SAP_DOCUMENT_NUMBER"
        ]
    )
    sap_line_item = prepared_dataframe[
        "_SAP_LINE_ITEM"
    ]
    trans_id = prepared_dataframe[
        "_TRANS_ID"
    ]

    posting_date = prepared_dataframe[
        "_POSTING_DATE"
    ]
    document_date = parse_date_series(
        prepared_dataframe[
            required_columns["document_date"]
        ]
    )
    entry_date = prepared_dataframe[
        "_ENTRY_DATE"
    ]

    period_code = format_period_code_series(
        posting_date
    )
    period_from = get_month_start_series(
        posting_date
    )
    period_to = get_month_end_series(
        posting_date
    )
    posting_month = (
        format_period_code_series(
            posting_date
        )
    )

    sap_document_type = clean_text_series(
        prepared_dataframe[
            required_columns["document_type"]
        ]
    )
    sap_indicator = clean_text_series(
        prepared_dataframe[
            required_columns[
                "debit_credit_indicator"
            ]
        ]
    ).str.upper()

    amount_local_abs = parse_number_series(
        prepared_dataframe[
            required_columns[
                "amount_local_currency"
            ]
        ]
    ).abs()

    debit = amount_local_abs.where(
        sap_indicator == "S",
        pd.NA,
    )
    credit = amount_local_abs.where(
        sap_indicator == "H",
        pd.NA,
    )

    line_amount_local = (
        amount_local_abs.copy()
    )
    line_amount_local = (
        line_amount_local.where(
            sap_indicator != "H",
            line_amount_local * -1,
        )
    )

    debit_credit_indicator = (
        sap_indicator
        .map(
            {
                "S": "D",
                "H": "C",
            }
        )
        .fillna(sap_indicator)
    )

    gl_account = normalize_code_series(
        prepared_dataframe[
            required_columns["gl_account"]
        ]
    )

    reversal_document = (
        normalize_code_series(
            get_optional_series(
                prepared_dataframe,
                optional_columns[
                    "reversal_document"
                ],
            )
        )
    )
    reversal_year = normalize_code_series(
        get_optional_series(
            prepared_dataframe,
            optional_columns[
                "reversal_year"
            ],
        )
    )

    reverses_trans_id = (
        build_reverses_trans_id_series(
            company_code=sap_company_code,
            reversal_year=reversal_year,
            reversal_document=(
                reversal_document
            ),
        )
    )

    journal_entry_status = pd.Series(
        "Normal Entry",
        index=prepared_dataframe.index,
        dtype="object",
    )
    journal_entry_status = (
        journal_entry_status.mask(
            reversal_document != "",
            "Reversed",
        )
    )

    output_dataframe = pd.DataFrame(
        {
            "CoCo": sap_company_code,
            "Company": (
                sap_company_code
                .map(company_name_map)
                .fillna("")
            ),
            "Company Main Currency": (
                sap_company_code
                .map(company_currency_map)
                .fillna("")
            ),
            "Company System Currency": "",
            "Journal Number": (
                sap_document_number
            ),
            "TransId": trans_id,
            "Line": sap_line_item,
            "Journal Type": (
                sap_document_type
            ),
            "Posting Date": posting_date,
            "Document Date": document_date,
            "Entry Date": entry_date,
            "Update Date": entry_date,
            "Entry Weekday": (
                prepared_dataframe[
                    "_ENTRY_WEEKDAY"
                ]
            ),
            "Journal Memo": (
                clean_text_series(
                    prepared_dataframe[
                        required_columns[
                            "header_text"
                        ]
                    ]
                )
            ),
            "Journal Entry Status": (
                journal_entry_status
            ),
            "Reverses TransId": (
                reverses_trans_id
            ),
            "Auto Reversal": "N",
            "Account Code": gl_account,
            "Account Name": (
                gl_account
                .map(gl_account_name_map)
                .fillna("")
            ),
            "Line Memo": (
                clean_text_series(
                    prepared_dataframe[
                        required_columns[
                            "line_text"
                        ]
                    ]
                )
            ),
            "Debit": debit,
            "Credit": credit,
            "Line Amount Local": (
                line_amount_local
            ),
            "FC Currency": (
                clean_text_series(
                    prepared_dataframe[
                        required_columns[
                            "currency"
                        ]
                    ]
                )
            ),
            "Debit Credit Indicator": (
                debit_credit_indicator
            ),
            "Line Amount USD": pd.NA,
            "USD Method": "",
            "USD Rate": pd.NA,
            "USD Rate Date": pd.NaT,
            "Header Total Local": pd.NA,
            "Header Total USD": pd.NA,
            "Creator ID": (
                clean_text_series(
                    prepared_dataframe[
                        required_columns[
                            "user"
                        ]
                    ]
                )
            ),
            "Creator Name": "",
            "Approver ID": "",
            "Approver Name": "",
            "Period Code": period_code,
            "Period Name": period_code,
            "Period From": period_from,
            "Period To": period_to,
            "Current Period Status": "",
            "Latest Period Log Status": "",
            "Latest Period Log Date": (
                pd.NaT
            ),
            "Period Open Date": pd.NaT,
            "Period Close Date": pd.NaT,
            "Latest Period Open Date": (
                pd.NaT
            ),
            "Latest Period Close Date": (
                pd.NaT
            ),
            "Days From Period End": (
                calculate_days_from_period_end_series(
                    posting_date_series=(
                        posting_date
                    ),
                    period_to_series=(
                        period_to
                    ),
                )
            ),
            "Posted Before Period Open": "",
            "Posting Month": posting_month,
        }
    )

    return output_dataframe[
        OUTPUT_COLUMNS
    ].copy()


def add_usd_fields(
    line_dataframe,
    fx_dataframe,
):
    result = line_dataframe.copy()

    if result.empty:
        return result

    if fx_dataframe.empty:
        return result

    normalized_fx_dataframe = (
        normalize_fx_rates(fx_dataframe)
    )
    fx_cache = {}

    line_amount_usd_values = []
    usd_method_values = []
    usd_rate_values = []
    usd_rate_date_values = []
    header_total_usd_values = []

    for _, row in result.iterrows():
        currency = normalize_text(
            row.get("FC Currency", "")
        ).upper()

        fx_date = row.get(
            "Posting Date",
            pd.NaT,
        )

        if pd.isna(fx_date):
            fx_date = row.get(
                "Document Date",
                pd.NaT,
            )

        if pd.isna(fx_date):
            cache_key = (
                currency,
                "",
            )
        else:
            cache_key = (
                currency,
                fx_date.strftime(
                    "%Y-%m-%d"
                ),
            )

        if cache_key in fx_cache:
            fx_details = fx_cache[
                cache_key
            ]
        else:
            fx_details = (
                select_fx_rate_to_usd(
                    normalized_fx_dataframe=(
                        normalized_fx_dataframe
                    ),
                    currency=currency,
                    requested_date=fx_date,
                )
            )
            fx_cache[cache_key] = (
                fx_details
            )

        if fx_details is None:
            line_amount_usd_values.append(
                pd.NA
            )
            usd_method_values.append("")
            usd_rate_values.append(pd.NA)
            usd_rate_date_values.append(
                pd.NaT
            )
            header_total_usd_values.append(
                pd.NA
            )
            continue

        line_amount_local = pd.to_numeric(
            pd.Series(
                [
                    row.get(
                        "Line Amount Local",
                        pd.NA,
                    )
                ]
            ),
            errors="coerce",
        ).iloc[0]

        header_total_local = pd.to_numeric(
            pd.Series(
                [
                    row.get(
                        "Header Total Local",
                        pd.NA,
                    )
                ]
            ),
            errors="coerce",
        ).iloc[0]

        if pd.isna(line_amount_local):
            line_amount_usd_values.append(
                pd.NA
            )
        else:
            line_amount_usd_values.append(
                line_amount_local
                * fx_details["fx_to_usd"]
            )

        if pd.isna(header_total_local):
            header_total_usd_values.append(
                pd.NA
            )
        else:
            header_total_usd_values.append(
                header_total_local
                * fx_details["fx_to_usd"]
            )

        usd_method_values.append(
            fx_details["method"]
        )
        usd_rate_values.append(
            fx_details["usd_rate"]
        )
        usd_rate_date_values.append(
            fx_details["rate_date"]
        )

    result["Company System Currency"] = (
        "USD"
    )
    result["Line Amount USD"] = (
        line_amount_usd_values
    )
    result["USD Method"] = (
        usd_method_values
    )
    result["USD Rate"] = usd_rate_values
    result["USD Rate Date"] = (
        usd_rate_date_values
    )
    result["Header Total USD"] = (
        header_total_usd_values
    )

    missing_usd = (
        result["Line Amount USD"]
        .isna()
        .sum()
    )

    if missing_usd > 0:
        print()
        print(
            "WARNING: Some GL FX rates "
            "were not found."
        )
        print(
            "USD columns are blank for "
            "those rows."
        )
        print(
            "Rows without USD amount: "
            f"{missing_usd}"
        )
        print()

    return result


def prepare_gl02_source(
    source_dataframe,
    context,
    source_name,
):
    """
    Prepare one complete GL source.

    The GL02 condition is deliberately not applied
    here. BSIS and BSAS must be consolidated before
    complete journal totals are calculated.
    """
    if source_dataframe.empty:
        return pd.DataFrame(), {}, {}

    return prepare_source_dataframe(
        source_dataframe=source_dataframe,
        context=context,
        source_name=source_name,
    )


def get_line_key_set(dataframe):
    """
    Return the minimum accounting-line identity set.

    TransId contains:
    Company + Fiscal Year + Document Number.

    The complete line key is:
    TransId + Line Number.
    """
    if dataframe.empty:
        return set()

    trans_id = clean_text_series(
        dataframe["TransId"]
    )
    line = clean_text_series(
        dataframe["Line"]
    )

    return set(
        zip(
            trans_id.tolist(),
            line.tolist(),
        )
    )


def validate_duplicate_accounting_values(
    duplicated_dataframe,
):
    """
    Verify that duplicated TransId + Line records
    agree on accounting-significant values.
    """
    if duplicated_dataframe.empty:
        return

    validation = (
        duplicated_dataframe.copy()
    )

    validation["_ACCOUNT_COMPARE"] = (
        clean_text_series(
            validation["Account Code"]
        )
    )
    validation["_INDICATOR_COMPARE"] = (
        clean_text_series(
            validation[
                "Debit Credit Indicator"
            ]
        ).str.upper()
    )
    validation["_AMOUNT_CENTS_COMPARE"] = (
        pd.to_numeric(
            validation[
                "Line Amount Local"
            ],
            errors="coerce",
        )
        .mul(100)
        .round()
        .astype("Int64")
    )

    conflicting_keys = []

    for (
        trans_id,
        line,
    ), group in validation.groupby(
        [
            "TransId",
            "Line",
        ],
        dropna=False,
        sort=False,
    ):
        account_values = set(
            group[
                "_ACCOUNT_COMPARE"
            ].tolist()
        )
        indicator_values = set(
            group[
                "_INDICATOR_COMPARE"
            ].tolist()
        )
        amount_values = set(
            group[
                "_AMOUNT_CENTS_COMPARE"
            ]
            .dropna()
            .astype(int)
            .tolist()
        )
        has_missing_amount = (
            group[
                "_AMOUNT_CENTS_COMPARE"
            ].isna().any()
        )

        if (
            len(account_values) > 1
            or len(indicator_values) > 1
            or len(amount_values) > 1
            or has_missing_amount
        ):
            conflicting_keys.append(
                (
                    str(trans_id),
                    str(line),
                )
            )

    if conflicting_keys:
        preview = ", ".join(
            (
                f"{trans_id}|Line={line}"
                for trans_id, line
                in conflicting_keys[:20]
            )
        )

        raise RuntimeError(
            "GL02 found conflicting BSIS/BSAS "
            "records for the same accounting "
            "line key. The control cannot safely "
            "deduplicate these records. "
            f"Conflicting keys: {preview}"
        )


def deduplicate_gl02_lines(dataframe):
    """
    Keep one copy of each accounting line.

    The accounting-line identity is TransId + Line.
    When the same valid line exists in BSIS and BSAS,
    BSAS is retained because it represents the later
    cleared state.

    Conflicting account, indicator or local amount
    values are treated as an integrity error.
    """
    if dataframe.empty:
        return dataframe

    result = dataframe.copy()

    line_key = [
        "TransId",
        "Line",
    ]

    duplicated_any = result.duplicated(
        line_key,
        keep=False,
    )

    validate_duplicate_accounting_values(
        result.loc[
            duplicated_any
        ].copy()
    )

    result["_SOURCE_PRIORITY"] = (
        result["_SOURCE"]
        .astype(str)
        .str.upper()
        .map(
            {
                "BSIS": 1,
                "BSAS": 2,
            }
        )
        .fillna(0)
    )
    result["_ORIGINAL_ORDER"] = range(
        len(result)
    )

    result = result.sort_values(
        line_key
        + [
            "_SOURCE_PRIORITY",
            "_ORIGINAL_ORDER",
        ],
        kind="stable",
    )

    duplicated = result.duplicated(
        line_key,
        keep="last",
    )
    duplicates_removed = int(
        duplicated.sum()
    )

    print(
        "GL02 duplicated BSIS/BSAS "
        "accounting lines removed: "
        f"{duplicates_removed}"
    )

    result = (
        result.loc[~duplicated]
        .drop(
            columns=[
                "_SOURCE_PRIORITY",
                "_ORIGINAL_ORDER",
            ]
        )
        .reset_index(drop=True)
    )

    if result.duplicated(
        line_key,
        keep=False,
    ).any():
        raise RuntimeError(
            "GL02 line deduplication failed. "
            "Duplicate TransId + Line keys remain."
        )

    return result


def add_gl02_header_totals(dataframe):
    """
    Calculate debit, credit and balance by complete
    journal using integer cents.

    Header Total Local is the greater of the complete
    Debit and Credit totals. For a valid balanced
    journal both totals are equal.
    """
    result = dataframe.copy()

    if result.empty:
        return result

    debit_numeric = pd.to_numeric(
        result["Debit"],
        errors="coerce",
    )
    credit_numeric = pd.to_numeric(
        result["Credit"],
        errors="coerce",
    )

    debit_cents = (
        debit_numeric
        .fillna(0)
        .mul(100)
        .round()
        .astype("int64")
    )
    credit_cents = (
        credit_numeric
        .fillna(0)
        .mul(100)
        .round()
        .astype("int64")
    )

    totals_base = pd.DataFrame(
        {
            "TransId": result["TransId"],
            "_DEBIT_CENTS": debit_cents,
            "_CREDIT_CENTS": credit_cents,
        },
        index=result.index,
    )

    totals = (
        totals_base
        .groupby(
            "TransId",
            dropna=False,
        )[
            [
                "_DEBIT_CENTS",
                "_CREDIT_CENTS",
            ]
        ]
        .sum()
    )

    totals[
        "_JOURNAL_BALANCE_DIFFERENCE_CENTS"
    ] = (
        totals["_DEBIT_CENTS"]
        - totals["_CREDIT_CENTS"]
    )

    totals[
        "_HEADER_TOTAL_LOCAL_CENTS"
    ] = totals[
        [
            "_DEBIT_CENTS",
            "_CREDIT_CENTS",
        ]
    ].max(axis=1)

    result["_JOURNAL_DEBIT_CENTS"] = (
        result["TransId"].map(
            totals["_DEBIT_CENTS"]
        )
    )
    result["_JOURNAL_CREDIT_CENTS"] = (
        result["TransId"].map(
            totals["_CREDIT_CENTS"]
        )
    )
    result[
        "_JOURNAL_BALANCE_DIFFERENCE_CENTS"
    ] = result["TransId"].map(
        totals[
            "_JOURNAL_BALANCE_DIFFERENCE_CENTS"
        ]
    )

    result["Header Total Local"] = (
        result["TransId"]
        .map(
            totals[
                "_HEADER_TOTAL_LOCAL_CENTS"
            ]
        )
        .div(100)
    )

    return result


def build_journal_summary(dataframe):
    """
    Build one validation row per complete journal.
    """
    if dataframe.empty:
        return pd.DataFrame(
            columns=[
                "TransId",
                "Journal Number",
                "Line Count",
                "Journal Debit Cents",
                "Journal Credit Cents",
                "Journal Balance Difference Cents",
                "Journal Debit Total",
                "Journal Credit Total",
                "Journal Balance Difference",
                "Header Total Local",
            ]
        )

    summary = (
        dataframe
        .groupby(
            "TransId",
            dropna=False,
            sort=False,
        )
        .agg(
            {
                "Journal Number": "first",
                "Line": "size",
                "_JOURNAL_DEBIT_CENTS": (
                    "first"
                ),
                "_JOURNAL_CREDIT_CENTS": (
                    "first"
                ),
                "_JOURNAL_BALANCE_DIFFERENCE_CENTS": (
                    "first"
                ),
                "Header Total Local": "first",
            }
        )
        .rename(
            columns={
                "Line": "Line Count",
                "_JOURNAL_DEBIT_CENTS": (
                    "Journal Debit Cents"
                ),
                "_JOURNAL_CREDIT_CENTS": (
                    "Journal Credit Cents"
                ),
                "_JOURNAL_BALANCE_DIFFERENCE_CENTS": (
                    "Journal Balance "
                    "Difference Cents"
                ),
            }
        )
        .reset_index()
    )

    summary["Journal Debit Total"] = (
        summary[
            "Journal Debit Cents"
        ].div(100)
    )
    summary["Journal Credit Total"] = (
        summary[
            "Journal Credit Cents"
        ].div(100)
    )
    summary[
        "Journal Balance Difference"
    ] = (
        summary[
            "Journal Balance Difference Cents"
        ].div(100)
    )

    return summary


def report_unbalanced_round_candidates(
    journal_summary,
):
    """
    Report round-total candidates that do not
    balance in the consolidated source.

    These journals are data/integrity exceptions
    and are not exported as normal GL02 results.
    """
    if journal_summary.empty:
        return

    for _, row in journal_summary.iterrows():
        print(
            "GL02 SOURCE INTEGRITY WARNING | "
            f"TransId: {row['TransId']} | "
            f"Lines: {int(row['Line Count'])} | "
            "Debit: "
            f"{row['Journal Debit Total']:.2f} | "
            "Credit: "
            f"{row['Journal Credit Total']:.2f} | "
            "Difference: "
            f"{row['Journal Balance Difference']:.2f} | "
            "Header Total Local: "
            f"{row['Header Total Local']:.2f}"
        )


def select_gl02_exception_trans_ids(
    consolidated_dataframe,
):
    """
    Select complete journals that:

    1. Balance individually to the cent.
    2. Have a complete Header Total Local that is
       an exact non-zero multiple of 1,000.00.
    """
    if consolidated_dataframe.empty:
        return set()

    journal_summary = build_journal_summary(
        consolidated_dataframe
    )

    round_total_mask = (
        get_round_thousand_mask(
            journal_summary[
                "Header Total Local"
            ]
        )
    )
    balanced_mask = (
        journal_summary[
            "Journal Balance Difference Cents"
        ]
        == 0
    )

    unbalanced_round_candidates = (
        journal_summary.loc[
            round_total_mask
            & ~balanced_mask
        ].copy()
    )

    if not unbalanced_round_candidates.empty:
        print()
        print(
            "WARNING: Round-total candidates "
            "that do not balance in the "
            "consolidated source were excluded."
        )
        report_unbalanced_round_candidates(
            unbalanced_round_candidates
        )
        print()

    exception_summary = (
        journal_summary.loc[
            round_total_mask
            & balanced_mask
        ].copy()
    )

    exception_trans_ids = set(
        clean_text_series(
            exception_summary["TransId"]
        ).tolist()
    )

    print(
        "GL02 balanced journals with a "
        "round-thousand complete total: "
        f"{len(exception_trans_ids)}"
    )

    return exception_trans_ids


def validate_output_journal_integrity(
    full_source_dataframe,
    output_dataframe,
    exception_trans_ids,
):
    """
    Validate exact line-key equality and individual
    balancing for every selected journal.
    """
    if not exception_trans_ids:
        if not output_dataframe.empty:
            raise RuntimeError(
                "GL02 produced output rows without "
                "exception journal keys."
            )
        return

    source_selected = (
        full_source_dataframe.loc[
            full_source_dataframe[
                "TransId"
            ].isin(exception_trans_ids)
        ].copy()
    )

    output_trans_ids = set(
        clean_text_series(
            output_dataframe["TransId"]
        ).tolist()
    )

    if output_trans_ids != exception_trans_ids:
        missing_trans_ids = sorted(
            exception_trans_ids
            - output_trans_ids
        )
        unexpected_trans_ids = sorted(
            output_trans_ids
            - exception_trans_ids
        )

        raise RuntimeError(
            "GL02 exception journal expansion "
            "failed. "
            f"Missing TransIds: "
            f"{missing_trans_ids[:20]}. "
            f"Unexpected TransIds: "
            f"{unexpected_trans_ids[:20]}."
        )

    integrity_errors = []

    for trans_id in sorted(
        exception_trans_ids
    ):
        source_journal = (
            source_selected.loc[
                source_selected[
                    "TransId"
                ]
                == trans_id
            ]
        )
        output_journal = (
            output_dataframe.loc[
                output_dataframe[
                    "TransId"
                ]
                == trans_id
            ]
        )

        source_keys = get_line_key_set(
            source_journal
        )
        output_keys = get_line_key_set(
            output_journal
        )

        output_debit_cents = int(
            pd.to_numeric(
                output_journal["Debit"],
                errors="coerce",
            )
            .fillna(0)
            .mul(100)
            .round()
            .sum()
        )
        output_credit_cents = int(
            pd.to_numeric(
                output_journal["Credit"],
                errors="coerce",
            )
            .fillna(0)
            .mul(100)
            .round()
            .sum()
        )
        output_difference_cents = (
            output_debit_cents
            - output_credit_cents
        )

        if (
            source_keys != output_keys
            or output_difference_cents != 0
        ):
            integrity_errors.append(
                {
                    "TransId": trans_id,
                    "Source Keys": sorted(
                        source_keys
                    ),
                    "Output Keys": sorted(
                        output_keys
                    ),
                    "Source Line Count": len(
                        source_journal
                    ),
                    "Output Line Count": len(
                        output_journal
                    ),
                    "Debit Total": (
                        output_debit_cents
                        / 100
                    ),
                    "Credit Total": (
                        output_credit_cents
                        / 100
                    ),
                    "Difference": (
                        output_difference_cents
                        / 100
                    ),
                }
            )

    if integrity_errors:
        error_lines = [
            (
                "GL02 output integrity "
                "validation failed."
            )
        ]

        for error in integrity_errors[:20]:
            error_lines.append(
                "TransId: "
                f"{error['TransId']} | "
                "Source line count: "
                f"{error['Source Line Count']} | "
                "Output line count: "
                f"{error['Output Line Count']} | "
                "Debit: "
                f"{error['Debit Total']:.2f} | "
                "Credit: "
                f"{error['Credit Total']:.2f} | "
                "Difference: "
                f"{error['Difference']:.2f} | "
                "Source keys: "
                f"{error['Source Keys']} | "
                "Output keys: "
                f"{error['Output Keys']}"
            )

        raise RuntimeError(
            "\n".join(error_lines)
        )

    print(
        "GL02 journal integrity "
        "validation: OK"
    )
    print(
        "GL02 individual journal balance "
        "validation: OK"
    )


def validate_known_negative_document(
    output_dataframe,
):
    """
    Auditor-provided negative example.

    Document 2000001651 has a complete total of
    5,255.67 and must not appear in GL02.
    """
    if output_dataframe.empty:
        print(
            "GL02 known negative document "
            f"{KNOWN_NEGATIVE_DOCUMENT}: "
            "not present in output (OK)"
        )
        return

    journal_numbers = clean_text_series(
        output_dataframe[
            "Journal Number"
        ]
    )

    matching_mask = (
        journal_numbers
        == KNOWN_NEGATIVE_DOCUMENT
    )

    if matching_mask.any():
        matching_trans_ids = sorted(
            set(
                clean_text_series(
                    output_dataframe.loc[
                        matching_mask,
                        "TransId",
                    ]
                ).tolist()
            )
        )

        raise RuntimeError(
            "GL02 known negative validation "
            "failed. Document "
            f"{KNOWN_NEGATIVE_DOCUMENT} has a "
            "non-round complete total of "
            "5,255.67 and must not appear. "
            f"Matching TransIds: "
            f"{matching_trans_ids}"
        )

    print(
        "GL02 known negative document "
        f"{KNOWN_NEGATIVE_DOCUMENT}: "
        "not present in output (OK)"
    )


def remove_internal_gl02_columns(
    dataframe,
):
    result = dataframe.copy()

    columns_to_drop = [
        column
        for column in INTERNAL_COLUMNS
        if column in result.columns
    ]

    if columns_to_drop:
        result = result.drop(
            columns=columns_to_drop
        )

    return result


def create_gl02_round_thousand_journals(
    bsis_dataframe,
    bsas_dataframe,
    master_dataframe,
    fx_dataframe,
    context,
):
    """
    Identify balanced journals whose complete local
    total is an exact round-thousand amount and return
    every accounting line belonging to each journal.
    """
    if (
        bsis_dataframe.empty
        and bsas_dataframe.empty
    ):
        raise FileNotFoundError(
            "No GL input files were found. "
            "Expected at least one of:\n"
            "- input/LBR GL_JE_BSIS_YYYYMMDD.xlsx\n"
            "- input/LBR GL_JE_BSAS_YYYYMMDD.xlsx"
        )

    source_dataframes = []

    for (
        source_name,
        source_dataframe,
    ) in (
        (
            "BSIS",
            bsis_dataframe,
        ),
        (
            "BSAS",
            bsas_dataframe,
        ),
    ):
        (
            prepared,
            required,
            optional,
        ) = prepare_gl02_source(
            source_dataframe=source_dataframe,
            context=context,
            source_name=source_name,
        )

        if prepared.empty:
            continue

        print(
            f"{source_name} building complete "
            "normalized GL population..."
        )

        output = build_like_gl_lines(
            prepared_dataframe=prepared,
            required_columns=required,
            optional_columns=optional,
            master_dataframe=master_dataframe,
        )

        output["_SOURCE"] = source_name
        source_dataframes.append(output)

    if not source_dataframes:
        empty_output = pd.DataFrame(
            columns=OUTPUT_COLUMNS
        )
        validate_known_negative_document(
            empty_output
        )
        return empty_output

    print(
        "Consolidating complete BSIS and "
        "BSAS populations..."
    )

    consolidated_dataframe = pd.concat(
        source_dataframes,
        ignore_index=True,
    )

    print(
        "GL02 consolidated rows before "
        "deduplication: "
        f"{len(consolidated_dataframe)}"
    )

    consolidated_dataframe = (
        deduplicate_gl02_lines(
            consolidated_dataframe
        )
    )

    print(
        "GL02 consolidated accounting lines "
        "after deduplication: "
        f"{len(consolidated_dataframe)}"
    )

    consolidated_dataframe = (
        add_gl02_header_totals(
            consolidated_dataframe
        )
    )

    exception_trans_ids = (
        select_gl02_exception_trans_ids(
            consolidated_dataframe
        )
    )

    if not exception_trans_ids:
        empty_output = pd.DataFrame(
            columns=OUTPUT_COLUMNS
        )
        validate_known_negative_document(
            empty_output
        )
        return empty_output

    output_dataframe = (
        consolidated_dataframe.loc[
            consolidated_dataframe[
                "TransId"
            ].isin(exception_trans_ids)
        ].copy()
    )

    print(
        "GL02 complete accounting lines kept "
        "for qualifying journals: "
        f"{len(output_dataframe)}"
    )

    validate_output_journal_integrity(
        full_source_dataframe=(
            consolidated_dataframe
        ),
        output_dataframe=output_dataframe,
        exception_trans_ids=(
            exception_trans_ids
        ),
    )

    validate_known_negative_document(
        output_dataframe
    )

    output_dataframe = add_usd_fields(
        line_dataframe=output_dataframe,
        fx_dataframe=fx_dataframe,
    )

    output_dataframe["_LINE_SORT"] = (
        pd.to_numeric(
            output_dataframe["Line"],
            errors="coerce",
        )
    )

    output_dataframe = (
        output_dataframe
        .sort_values(
            by=[
                "Posting Date",
                "CoCo",
                "Journal Number",
                "_LINE_SORT",
                "Line",
            ],
            kind="stable",
            na_position="last",
        )
        .drop(
            columns=["_LINE_SORT"]
        )
        .reset_index(drop=True)
    )

    output_dataframe = (
        remove_internal_gl02_columns(
            output_dataframe
        )
    )

    return output_dataframe[
        OUTPUT_COLUMNS
    ].copy()


def run_gl_002(context):
    print_header(
        "Running GL_002 - Suspicious General "
        "Journals: Round Thousand Amounts"
    )

    bsis_dataframe = load_gl_bsis_data(
        context
    )
    print(
        "BSIS rows loaded: "
        f"{len(bsis_dataframe)}"
    )

    bsas_dataframe = load_gl_bsas_data(
        context
    )
    print(
        "BSAS rows loaded: "
        f"{len(bsas_dataframe)}"
    )

    master_dataframe = load_gl_master_data(
        context
    )
    print(
        "GL master rows loaded: "
        f"{len(master_dataframe)}"
    )

    fx_dataframe = load_gl_fx_rates_data(
        context
    )
    print(
        "GL FxRates rows loaded: "
        f"{len(fx_dataframe)}"
    )

    print(
        "Creating GL02 round-thousand "
        "complete journals..."
    )

    output_dataframe = (
        create_gl02_round_thousand_journals(
            bsis_dataframe=bsis_dataframe,
            bsas_dataframe=bsas_dataframe,
            master_dataframe=master_dataframe,
            fx_dataframe=fx_dataframe,
            context=context,
        )
    )

    print(
        "GL02 round thousand line rows "
        "prepared: "
        f"{len(output_dataframe)}"
    )

    output_file = get_gl_output_file(
        context
    )

    print(
        f"Output workbook: {output_file}"
    )

    if not output_file.exists():
        print(
            "Output workbook does not exist. "
            "Using fast GL02 writer..."
        )

        fast_written = (
            write_single_sheet_workbook_fast(
                output_file=output_file,
                sheet_name=SHEET_NAME,
                dataframe=output_dataframe,
                date_columns=DATE_COLUMNS,
                amount_columns=AMOUNT_COLUMNS,
                integer_columns=INTEGER_COLUMNS,
            )
        )

        if fast_written:
            print(
                "GL02 rows written: "
                f"{len(output_dataframe)}"
            )
            print(
                "GL output workbook: "
                f"{output_file}"
            )
            print()
            return

    print(
        "Output workbook already exists or "
        "fast writer is unavailable."
    )
    print(
        "Using preserve-sheets openpyxl "
        "writer..."
    )

    workbook = (
        open_or_create_gl_output_workbook(
            output_file
        )
    )
    worksheet = recreate_gl_sheet(
        workbook,
        SHEET_NAME,
    )

    print(
        "Writing GL02 rows to worksheet..."
    )
    write_dataframe_to_sheet(
        worksheet,
        output_dataframe,
    )

    print(
        "Applying GL02 formatting..."
    )
    apply_standard_gl_formatting(
        worksheet=worksheet,
        dataframe=output_dataframe,
        date_columns=DATE_COLUMNS,
        amount_columns=AMOUNT_COLUMNS,
        integer_columns=INTEGER_COLUMNS,
    )

    print(
        "Saving GL output workbook..."
    )
    save_gl_output_workbook(
        workbook,
        output_file,
    )

    print(
        "GL02 rows written: "
        f"{len(output_dataframe)}"
    )
    print(
        "GL output workbook: "
        f"{output_file}"
    )
    print()
