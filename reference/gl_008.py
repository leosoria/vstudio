"""
GL_008 - General Journals To Accounts Inactive For More Than Six Months.

The control identifies GL accounts that had activity in the past, remained
inactive for at least 180 days, and subsequently became active again during
the configured review period.

Activity is evaluated by Company Code + GL Account using Date Entered
(BKPF-CPUDT).

Posting Date is retained for reporting and FX conversion only.
Posting Date is NOT used to calculate inactivity.

BSIS and BSAS are loaded using the standard GL loaders. Split SAP extracts
such as:

LBR GL_JE_BSIS_1
LBR GL_JE_BSIS_2
LBR GL_JE_BSIS_3

and:

LBR GL_JE_BSAS_1
LBR GL_JE_BSAS_2
LBR GL_JE_BSAS_3

are expected to be combined by core.gl_common.

Confirmed business rules:
- Inactivity is evaluated by Company Code + GL Account.
- Activity date = Date Entered.
- Threshold = exactly 180 days.
- A previous movement must exist.
- First observed movements are excluded.
- Therefore new accounts without previous activity are excluded.
- FROM / TO are applied to the reactivation Date Entered.
- The sequence of movements is calculated before applying FROM / TO.
- A qualifying exception is a GL account that becomes active again after
  at least 180 days without activity.
"""

import re
import unicodedata

import pandas as pd

from core.gl_common import (
    apply_standard_gl_formatting,
    build_company_name_map,
    build_gl_account_name_map,
    filter_by_company,
    get_gl_output_file,
    load_gl_bsas_data,
    load_gl_bsis_data,
    load_gl_fx_rates_data,
    load_gl_master_data,
    normalize_fx_rates,
    open_or_create_gl_output_workbook,
    recreate_gl_sheet,
    save_gl_output_workbook,
    select_fx_rate_to_usd,
    write_dataframe_to_sheet,
    write_single_sheet_workbook_fast,
)


SHEET_NAME = "GL08"
DEFAULT_INACTIVE_DAYS = 180


FIELD_ALIASES = {
    "company_code": ["Empr", "BKPF-BUKRS", "BUKRS"],
    "document_number": ["Nº doc.", "Nº doc", "BKPF-BELNR", "BELNR"],
    "fiscal_year": ["Ano", "BKPF-GJAHR", "GJAHR"],
    "document_type": ["Tp.doc.", "Tp.doc", "BKPF-BLART", "BLART"],
    "document_date": ["Data doc.", "Data doc", "BKPF-BLDAT", "BLDAT"],
    "posting_date": [
        "Dt.lçto.",
        "Dt.lçto",
        "Dt.lcto.",
        "Dt.lcto",
        "BKPF-BUDAT",
        "BUDAT",
    ],
    "entry_date": ["Dt.entr.", "Dt.entr", "BKPF-CPUDT", "CPUDT"],
    "approver_user": [
        "Nome do usuário",
        "Nome do usuario",
        "BKPF-USNAM",
        "USNAM",
    ],
    "creator_user": [
        "Pré-edição",
        "Pre-edição",
        "Pré-edicao",
        "Pre-edicao",
        "Pré edição",
        "Pre edição",
        "BKPF-PPNAM",
        "PPNAM",
    ],
    "transaction_code": ["CódT", "CodT", "BKPF-TCODE", "TCODE"],
    "header_text": [
        "Texto cabeçalho documento",
        "Texto cabecalho documento",
        "BKPF-BKTXT",
        "BKTXT",
    ],
    "currency": ["Moeda", "BKPF-WAERS", "WAERS"],
    "line_item": ["Itm", "BSIS-BUZEI", "BSAS-BUZEI", "BUZEI"],
    "gl_account": [
        "Razão",
        "Razao",
        "BSIS-HKONT",
        "BSAS-HKONT",
        "HKONT",
    ],
    "debit_credit_indicator": [
        "D/C",
        "BSIS-SHKZG",
        "BSAS-SHKZG",
        "SHKZG",
    ],
    "amount_local_currency": [
        "Montante em MI",
        "BSIS-DMBTR",
        "BSAS-DMBTR",
        "DMBTR",
    ],
    "amount_document_currency": [
        "Montante",
        "BSIS-WRBTR",
        "BSAS-WRBTR",
        "WRBTR",
    ],
    "line_text": [
        "Texto",
        "BSIS-SGTXT",
        "BSAS-SGTXT",
        "SGTXT",
    ],
    "fiscal_period": [
        "Período",
        "Periodo",
        "BKPF-MONAT",
        "MONAT",
    ],
}


REQUIRED_FIELDS = {
    "company_code",
    "document_number",
    "fiscal_year",
    "posting_date",
    "entry_date",
    "line_item",
    "gl_account",
}


OUTPUT_COLUMNS = [
    "Journal Key",
    "Row Role (Trigger/Companion)",
    "Company Code",
    "Company Name",
    "Fiscal Year",
    "Document Number",
    "Document Type",
    "Posting Date",
    "Document Date",
    "GL08 Event Date (Date Entered)",
    "Line Number",
    "Is Trigger Line",
    "GL Account",
    "GL Account Description",
    "GL Account Creation Date",
    "GL08 Event Key",
    "GL08 Event Type",
    "Previous Movement Date Entered",
    "Inactive Days",
    "GL08 Evidence Basis",
    "GL08 Reason",
    "Debit",
    "Credit",
    "Journal Debit Total",
    "Journal Credit Total",
    "Journal Balance Difference",
    "Journal Balance Status",
    "Amount in Local Currency",
    "Amount in Reporting Currency",
    "Report Currency",
    "Amount in Document Currency",
    "Document Currency",
    "Create User ID",
    "Approver User ID",
    "Transaction Code",
]


DATE_COLUMNS = {
    "Posting Date",
    "Document Date",
    "GL08 Event Date (Date Entered)",
    "GL Account Creation Date",
    "Previous Movement Date Entered",
}


AMOUNT_COLUMNS = {
    "Debit",
    "Credit",
    "Journal Debit Total",
    "Journal Credit Total",
    "Journal Balance Difference",
    "Amount in Local Currency",
    "Amount in Reporting Currency",
    "Amount in Document Currency",
}


INTEGER_COLUMNS = {
    "Fiscal Year",
    "Line Number",
    "Inactive Days",
}


def print_header(title):
    print(title)
    print("-" * len(title))


def normalize_header(value):
    text = unicodedata.normalize(
        "NFKD",
        str(value).strip().lower(),
    )

    return "".join(
        character
        for character in text
        if not unicodedata.combining(character)
    )


def normalize_text_series(series):
    result = series.where(
        series.notna(),
        "",
    ).astype(str).str.strip()

    result = result.mask(
        result.str.lower().isin({"nan", "none", "nat"}),
        "",
    )

    return result.str.replace(
        r"\.0$",
        "",
        regex=True,
    )


def normalize_code_series(series):
    return normalize_text_series(series)


def normalize_company_series(series):
    result = normalize_text_series(series)
    numeric_mask = result.str.fullmatch(
        r"\d+",
        na=False,
    )

    numeric_values = pd.to_numeric(
        result.where(numeric_mask),
        errors="coerce",
    )

    normalized_numeric = numeric_values.astype(
        "Int64",
    ).astype(str)

    return result.where(
        ~numeric_mask,
        normalized_numeric,
    )


def parse_date_series(series):
    if pd.api.types.is_datetime64_any_dtype(series):
        return pd.to_datetime(
            series,
            errors="coerce",
        ).dt.normalize()

    text = normalize_text_series(series)

    result = pd.Series(
        pd.NaT,
        index=series.index,
        dtype="datetime64[ns]",
    )

    yyyymmdd = text.str.fullmatch(
        r"\d{8}",
        na=False,
    )

    iso_date = text.str.match(
        r"\d{4}-\d{2}-\d{2}",
        na=False,
    )

    remaining = (
        (text != "")
        & ~yyyymmdd
        & ~iso_date
    )

    if yyyymmdd.any():
        result.loc[yyyymmdd] = pd.to_datetime(
            text.loc[yyyymmdd],
            format="%Y%m%d",
            errors="coerce",
        )

    if iso_date.any():
        result.loc[iso_date] = pd.to_datetime(
            text.loc[iso_date].str[:10],
            format="%Y-%m-%d",
            errors="coerce",
        )

    if remaining.any():
        result.loc[remaining] = pd.to_datetime(
            text.loc[remaining],
            errors="coerce",
            dayfirst=True,
        )

    return result.dt.normalize()


def parse_number_series(series):
    if pd.api.types.is_numeric_dtype(series):
        return pd.to_numeric(
            series,
            errors="coerce",
        )

    text = normalize_text_series(series)
    text = text.str.replace(
        " ",
        "",
        regex=False,
    )

    both = (
        text.str.contains(",", regex=False)
        & text.str.contains(".", regex=False)
    )

    comma_decimal = (
        both
        & (text.str.rfind(",") > text.str.rfind("."))
    )

    dot_decimal = both & ~comma_decimal

    text.loc[comma_decimal] = (
        text.loc[comma_decimal]
        .str.replace(".", "", regex=False)
        .str.replace(",", ".", regex=False)
    )

    text.loc[dot_decimal] = (
        text.loc[dot_decimal]
        .str.replace(",", "", regex=False)
    )

    only_comma = (
        text.str.contains(",", regex=False)
        & ~text.str.contains(".", regex=False)
    )

    text.loc[only_comma] = (
        text.loc[only_comma]
        .str.replace(",", ".", regex=False)
    )

    return pd.to_numeric(
        text,
        errors="coerce",
    )


def empty_series(dataframe, dtype="object"):
    return pd.Series(
        index=dataframe.index,
        dtype=dtype,
    )


def get_series(
    dataframe,
    columns,
    field_name,
    dtype="object",
):
    column_name = columns.get(field_name)

    if column_name is None:
        if dtype == "datetime64[ns]":
            return pd.Series(
                pd.NaT,
                index=dataframe.index,
                dtype=dtype,
            )

        return pd.Series(
            "",
            index=dataframe.index,
            dtype=dtype,
        )

    return dataframe[column_name]


def find_column(dataframe, aliases):
    normalized_columns = {}

    for column in dataframe.columns:
        normalized_columns.setdefault(
            normalize_header(column),
            [],
        ).append(column)

    for alias in aliases:
        matches = normalized_columns.get(
            normalize_header(alias),
            [],
        )

        if matches:
            return matches[0]

    technical_aliases = [
        normalize_header(alias)
        for alias in aliases
        if "-" in alias
    ]

    for column in dataframe.columns:
        normalized = normalize_header(column)
        base = re.sub(
            r"\.\d+$",
            "",
            normalized,
        )

        if base in technical_aliases:
            return column

    return None


def resolve_columns(
    dataframe,
    source_name,
    require_all=True,
):
    columns = {
        field_name: find_column(
            dataframe,
            aliases,
        )
        for field_name, aliases in FIELD_ALIASES.items()
    }

    if require_all:
        missing = sorted(
            field
            for field in REQUIRED_FIELDS
            if columns.get(field) is None
        )

        if missing:
            raise ValueError(
                f"GL08 could not resolve required fields in "
                f"{source_name}: "
                + ", ".join(missing)
                + f". Available headers: "
                f"{list(dataframe.columns)}"
            )

    return columns


def print_gl08_source_date_diagnostics(
    dataframe,
    source_name,
    stage_name,
):
    """
    Diagnostic only.
    Prints raw Posting Date / Date Entered ranges without
    changing the GL08 population.
    """

    print()
    print(
        f"GL08 DIAGNOSTIC - {source_name} - {stage_name}"
    )

    if dataframe is None or dataframe.empty:
        print("  rows: 0")
        return

    print(
        f"  rows: {len(dataframe)}"
    )

    try:
        columns = resolve_columns(
            dataframe,
            source_name,
            require_all=False,
        )
    except Exception as error:
        print(
            f"  could not resolve columns: {error}"
        )
        return

    posting_column = columns.get(
        "posting_date"
    )

    entry_column = columns.get(
        "entry_date"
    )

    print(
        f"  Posting Date column: {posting_column}"
    )

    print(
        f"  Date Entered column: {entry_column}"
    )

    if posting_column is not None:
        posting = parse_date_series(
            dataframe[
                posting_column
            ]
        )

        valid_posting = posting.dropna()

        if not valid_posting.empty:
            print(
                "  Posting Date range: "
                f"{valid_posting.min().date()} to "
                f"{valid_posting.max().date()}"
            )
        else:
            print(
                "  Posting Date range: NO VALID DATES"
            )

    if entry_column is not None:
        entered = parse_date_series(
            dataframe[
                entry_column
            ]
        )

        valid_entered = entered.dropna()

        if not valid_entered.empty:
            print(
                "  Date Entered range: "
                f"{valid_entered.min().date()} to "
                f"{valid_entered.max().date()}"
            )
        else:
            print(
                "  Date Entered range: NO VALID DATES"
            )

        print(
            "  Date Entered valid rows: "
            f"{int(entered.notna().sum())}"
        )

        print(
            "  Date Entered blank/invalid rows: "
            f"{int(entered.isna().sum())}"
        )

    print()


def prepare_activity_source(
    dataframe,
    context,
    source_name,
):
    if dataframe.empty:
        return pd.DataFrame()

    columns = resolve_columns(
        dataframe,
        source_name,
    )

    module_config = context["module"]

    filtered = filter_by_company(
        dataframe=dataframe,
        company_column=columns["company_code"],
        companies_filter=module_config.get(
            "companies",
            "",
        ),
    ).copy()

    posting_date = parse_date_series(
        filtered[columns["posting_date"]]
    )

    entry_date = parse_date_series(
        filtered[columns["entry_date"]]
    )

    result = pd.DataFrame(
        index=filtered.index,
    )

    result["_COMPANY"] = normalize_company_series(
        filtered[columns["company_code"]]
    )

    result["_ACCOUNT"] = normalize_code_series(
        filtered[columns["gl_account"]]
    )

    result["_FISCAL_YEAR"] = normalize_code_series(
        filtered[columns["fiscal_year"]]
    )

    result["_DOCUMENT"] = normalize_code_series(
        filtered[columns["document_number"]]
    )

    result["_LINE"] = normalize_code_series(
        filtered[columns["line_item"]]
    )

    result["_POSTING_DATE"] = posting_date
    result["_ENTRY_DATE"] = entry_date

    result["_SOURCE"] = source_name

    result["_SOURCE_PRIORITY"] = {
        "BSIS": 1,
        "BSAS": 2,
    }[source_name]

    result["_RAW_INDEX"] = filtered.index

    valid = (
        (result["_COMPANY"] != "")
        & (result["_ACCOUNT"] != "")
        & (result["_FISCAL_YEAR"] != "")
        & (result["_DOCUMENT"] != "")
        & (result["_LINE"] != "")
        & result["_POSTING_DATE"].notna()
        & result["_ENTRY_DATE"].notna()
    )

    invalid_rows = int(
        (~valid).sum()
    )

    if invalid_rows:
        print(
            f"WARNING: {source_name} rows excluded for "
            f"incomplete GL08 key/Posting Date/Date Entered: "
            f"{invalid_rows}"
        )

    result = result.loc[
        valid
    ].reset_index(
        drop=True,
    )

    result["_RAW_ROW"] = list(
        filtered.loc[
            valid
        ].to_dict("records")
    )

    result["_COLUMN_MAP"] = [
        columns
    ] * len(result)

    return result

def build_activity_population(
    sources,
    context,
):
    frames = []

    for source_name in (
        "BSIS",
        "BSAS",
    ):
        prepared = prepare_activity_source(
            sources[source_name],
            context,
            source_name,
        )

        if not prepared.empty:
            print()
            print(
                f"GL08 DIAGNOSTIC - {source_name} - AFTER prepare_activity_source"
            )

            print(
                f"  rows: {len(prepared)}"
            )

            if "_POSTING_DATE" in prepared.columns:
                valid_posting = prepared[
                    "_POSTING_DATE"
                ].dropna()

                if not valid_posting.empty:
                    print(
                        "  Posting Date range: "
                        f"{valid_posting.min().date()} to "
                        f"{valid_posting.max().date()}"
                    )

            if "_ENTRY_DATE" in prepared.columns:
                valid_entered = prepared[
                    "_ENTRY_DATE"
                ].dropna()

                if not valid_entered.empty:
                    print(
                        "  Date Entered range: "
                        f"{valid_entered.min().date()} to "
                        f"{valid_entered.max().date()}"
                    )

            print()

            frames.append(
                prepared
            )

    if not frames:
        return pd.DataFrame()

    activity = pd.concat(
        frames,
        ignore_index=True,
    )

    line_key = [
        "_COMPANY",
        "_FISCAL_YEAR",
        "_DOCUMENT",
        "_LINE",
    ]

    activity = activity.sort_values(
        "_SOURCE_PRIORITY",
        kind="stable",
    )

    before = len(
        activity
    )

    activity = activity.drop_duplicates(
        line_key,
        keep="last",
    ).reset_index(
        drop=True,
    )

    print(
        "GL08 duplicated BSIS/BSAS lines removed: "
        f"{before - len(activity)}"
    )

    return activity

def build_gl_account_creation_map(
    master_dataframe,
):
    """
    Return GL account creation dates keyed by:

        (Company Code, GL Account)

    Creation Date is read from GL_MD using the same SAP fields
    already used by GL05:

        ERDAT / SKA1-ERDAT / Data / Creation Date

    The map is used only for GL08 boundary cases where no
    previous journal movement is visible in the supplied
    180-day lookback.
    """

    if master_dataframe.empty:
        return {}

    company_aliases = [
        "Empr",
        "Empr.1",
        "BUKRS",
        "T001-BUKRS",
        "SKB1-BUKRS",
        "Company Code",
        "CoCo",
    ]

    account_aliases = [
        "Cta.Raz?o",
        "Cta.Raz?o.1",
        "Cta.Raz?o.2",
        "Cta.Razao",
        "Cta.Razao.1",
        "Cta.Razao.2",
        "SAKNR",
        "SKA1-SAKNR",
        "SKB1-SAKNR",
        "SKAT-SAKNR",
        "Row Role (Trigger/Companion)",
        "Is Trigger Line",
        "GL Account",
        "Account Code",
    ]

    creation_aliases = [
        "Data",
        "ERDAT",
        "SKA1-ERDAT",
        "Creation Date",
        "Create Date",
    ]

    company_column = find_column(
        master_dataframe,
        company_aliases,
    )

    account_column = find_column(
        master_dataframe,
        account_aliases,
    )

    creation_column = find_column(
        master_dataframe,
        creation_aliases,
    )

    if creation_column is None:
        print(
            "WARNING: GL08 could not find GL Account "
            "Creation Date in GL_MD."
        )

        print(
            "Boundary cases without an explicit previous "
            "movement cannot be classified."
        )

        return {}

    if account_column is None:
        print(
            "WARNING: GL08 could not find GL Account "
            "in GL_MD."
        )

        return {}

    accounts = normalize_code_series(
        master_dataframe[
            account_column
        ]
    )

    creation_dates = parse_date_series(
        master_dataframe[
            creation_column
        ]
    )

    if company_column is not None:
        companies = normalize_company_series(
            master_dataframe[
                company_column
            ]
        )
    else:
        companies = pd.Series(
            "",
            index=master_dataframe.index,
            dtype="object",
        )

    result = {}

    for index in master_dataframe.index:

        account = accounts.loc[index]

        if not account:
            continue

        creation_date = creation_dates.loc[
            index
        ]

        if pd.isna(creation_date):
            continue

        company = companies.loc[index]

        key = (
            company,
            account,
        )

        existing = result.get(
            key
        )

        if (
            existing is None
            or creation_date < existing
        ):
            result[key] = creation_date

        # Fallback account-only key.
        #
        # Useful if GL_MD contains chart-level account data
        # without a usable Company Code.
        generic_key = (
            "",
            account,
        )

        existing_generic = result.get(
            generic_key
        )

        if (
            existing_generic is None
            or creation_date < existing_generic
        ):
            result[
                generic_key
            ] = creation_date

    print(
        "GL08 GL account creation dates loaded: "
        f"{len(result)}"
    )

    return result



def identify_exceptions(
    activity,
    master_dataframe,
    context,
):
    """
    Identify GL accounts reactivated after >= 180 days.

    Business logic:

    1. Activity is evaluated by Company Code + GL Account.
    2. Activity date is Date Entered (BKPF-CPUDT).
    3. All available BSIS + BSAS movements are evaluated
       chronologically before FROM / TO is applied.
    4. If an explicit previous movement exists, the exact
       Date Entered gap must be >= 180 days.
    5. If no explicit previous movement exists in the supplied
       data, the account can qualify only when:
          - the supplied data covers the complete preceding
            180-day lookback, AND
          - GL Account Creation Date demonstrates that the
            account existed before that lookback.
    6. Newly created accounts are excluded.
    7. Only the qualifying GL Account lines are reported.
       Other accounts from the same journal are not companions.
    """

    if activity.empty:
        return activity

    module_config = context[
        "module"
    ]

    from_date = pd.to_datetime(
        module_config.get(
            "from",
            "",
        ),
        errors="coerce",
    )

    to_date = pd.to_datetime(
        module_config.get(
            "to",
            "",
        ),
        errors="coerce",
    )

    if (
        pd.isna(from_date)
        or pd.isna(to_date)
    ):
        raise ValueError(
            "GL08 requires valid FROM and TO dates "
            "in config.xlsx."
        )

    from_date = (
        from_date.normalize()
    )

    to_date = (
        to_date.normalize()
    )

    if from_date > to_date:
        raise ValueError(
            "GL08 requires FROM to be on or before TO."
        )

    required_lookback_start = (
        from_date
        - pd.Timedelta(
            days=DEFAULT_INACTIVE_DAYS
        )
    )

    earliest_available = activity[
        "_ENTRY_DATE"
    ].min()

    latest_available = activity[
        "_ENTRY_DATE"
    ].max()

    print()
    print(
        "GL08 activity basis: "
        "Date Entered (BKPF-CPUDT)"
    )

    print(
        "GL08 account key: "
        "Company Code + GL Account"
    )

    print(
        "GL08 configured period: "
        f"{from_date.date()} to "
        f"{to_date.date()}"
    )

    print(
        "GL08 required lookback start: "
        f"{required_lookback_start.date()}"
    )

    print(
        "GL08 available Date Entered range: "
        f"{earliest_available.date()} to "
        f"{latest_available.date()}"
    )

    # --------------------------------------------------------
    # INPUT SUFFICIENCY CONTROL
    # --------------------------------------------------------
    #
    # We must have data beginning at least 180 days before FROM.
    #
    # Otherwise an August/September/etc. reactivation could be
    # missed simply because its previous activity occurred before
    # the first supplied file.
    #
    # This is intentionally a hard failure instead of silently
    # producing an incomplete GL08 report.
    # --------------------------------------------------------

    if (
        pd.isna(earliest_available)
        or earliest_available
        > required_lookback_start
    ):
        raise ValueError(
            "\n"
            "GL08 INPUT COVERAGE IS INSUFFICIENT.\n"
            "\n"
            "The control requires Date Entered data starting "
            "at least 180 days before CONFIG FROM.\n"
            "\n"
            f"CONFIG FROM: {from_date.date()}\n"
            f"Required start: "
            f"{required_lookback_start.date()}\n"
            f"Earliest Date Entered available: "
            f"{earliest_available.date() if pd.notna(earliest_available) else 'NONE'}\n"
            "\n"
            "Add normal LBR GL_JE_BSIS_* / "
            "LBR GL_JE_BSAS_* extracts covering the missing "
            "lookback. No Historic-named files are required."
        )

    creation_map = (
        build_gl_account_creation_map(
            master_dataframe
        )
    )

    # --------------------------------------------------------
    # Build account activity events.
    #
    # Multiple journal lines/documents for the same account
    # entered on the same date represent one activity date.
    # --------------------------------------------------------

    event_key = [
        "_COMPANY",
        "_ACCOUNT",
        "_ENTRY_DATE",
    ]

    events = (
        activity[
            event_key
        ]
        .drop_duplicates()
        .sort_values(
            event_key,
            kind="stable",
        )
        .reset_index(
            drop=True,
        )
    )

    events[
        "_PREVIOUS_MOVEMENT"
    ] = events.groupby(
        [
            "_COMPANY",
            "_ACCOUNT",
        ],
        sort=False,
    )[
        "_ENTRY_DATE"
    ].shift(1)

    events[
        "_INACTIVE_DAYS"
    ] = (
        events["_ENTRY_DATE"]
        - events["_PREVIOUS_MOVEMENT"]
    ).dt.days

    events[
        "_IN_PERIOD"
    ] = events[
        "_ENTRY_DATE"
    ].between(
        from_date,
        to_date,
        inclusive="both",
    )

    events[
        "_HAS_PREVIOUS_MOVEMENT"
    ] = events[
        "_PREVIOUS_MOVEMENT"
    ].notna()

    # --------------------------------------------------------
    # Account Creation Date
    # --------------------------------------------------------

    creation_dates = []

    for company, account in zip(
        events["_COMPANY"],
        events["_ACCOUNT"],
    ):
        creation_date = creation_map.get(
            (
                company,
                account,
            )
        )

        if creation_date is None:
            creation_date = creation_map.get(
                (
                    "",
                    account,
                )
            )

        creation_dates.append(
            creation_date
            if creation_date is not None
            else pd.NaT
        )

    events[
        "_ACCOUNT_CREATION_DATE"
    ] = pd.to_datetime(
        creation_dates,
        errors="coerce",
    )

    # --------------------------------------------------------
    # Exact previous-movement rule
    # --------------------------------------------------------

    events[
        "_QUALIFIES_EXACT"
    ] = (
        events[
            "_IN_PERIOD"
        ]
        & events[
            "_HAS_PREVIOUS_MOVEMENT"
        ]
        & (
            events[
                "_INACTIVE_DAYS"
            ]
            >= DEFAULT_INACTIVE_DAYS
        )
    )

    # --------------------------------------------------------
    # Boundary / lookback rule
    # --------------------------------------------------------
    #
    # Example:
    #
    # We have complete data from 02-Feb-2025 onward.
    #
    # Current activity = 20-Aug-2025
    # No movement exists from 21-Feb-2025 through 19-Aug-2025.
    #
    # If the account was created years earlier, we can conclude
    # that it existed throughout the complete 180-day lookback
    # and had no movement during that window.
    #
    # If the account itself was created recently, it is NOT a
    # GL08 exception.
    # --------------------------------------------------------

    events[
        "_LOOKBACK_START"
    ] = (
        events[
            "_ENTRY_DATE"
        ]
        - pd.Timedelta(
            days=DEFAULT_INACTIVE_DAYS
        )
    )

    events[
        "_COMPLETE_LOOKBACK"
    ] = (
        earliest_available
        <= events[
            "_LOOKBACK_START"
        ]
    )

    events[
        "_ACCOUNT_EXISTED_BEFORE_LOOKBACK"
    ] = (
        events[
            "_ACCOUNT_CREATION_DATE"
        ].notna()
        & (
            events[
                "_ACCOUNT_CREATION_DATE"
            ]
            <= events[
                "_LOOKBACK_START"
            ]
        )
    )

    events[
        "_QUALIFIES_LOOKBACK"
    ] = (
        events[
            "_IN_PERIOD"
        ]
        & ~events[
            "_HAS_PREVIOUS_MOVEMENT"
        ]
        & events[
            "_COMPLETE_LOOKBACK"
        ]
        & events[
            "_ACCOUNT_EXISTED_BEFORE_LOOKBACK"
        ]
    )

    events[
        "_QUALIFIES"
    ] = (
        events[
            "_QUALIFIES_EXACT"
        ]
        | events[
            "_QUALIFIES_LOOKBACK"
        ]
    )

    # --------------------------------------------------------
    # Diagnostics
    # --------------------------------------------------------

    exact_count = int(
        events[
            "_QUALIFIES_EXACT"
        ].sum()
    )

    lookback_count = int(
        events[
            "_QUALIFIES_LOOKBACK"
        ].sum()
    )

    in_period_count = int(
        events[
            "_IN_PERIOD"
        ].sum()
    )

    new_account_excluded = int(
        (
            events[
                "_IN_PERIOD"
            ]
            & ~events[
                "_HAS_PREVIOUS_MOVEMENT"
            ]
            & events[
                "_ACCOUNT_CREATION_DATE"
            ].notna()
            & (
                events[
                    "_ACCOUNT_CREATION_DATE"
                ]
                > events[
                    "_LOOKBACK_START"
                ]
            )
        ).sum()
    )

    unknown_creation_excluded = int(
        (
            events[
                "_IN_PERIOD"
            ]
            & ~events[
                "_HAS_PREVIOUS_MOVEMENT"
            ]
            & events[
                "_ACCOUNT_CREATION_DATE"
            ].isna()
        ).sum()
    )

    less_than_180 = int(
        (
            events[
                "_IN_PERIOD"
            ]
            & events[
                "_HAS_PREVIOUS_MOVEMENT"
            ]
            & (
                events[
                    "_INACTIVE_DAYS"
                ]
                < DEFAULT_INACTIVE_DAYS
            )
        ).sum()
    )

    print()
    print(
        "GL08 account activity events in period: "
        f"{in_period_count}"
    )

    print(
        "GL08 exact >=180-day reactivations: "
        f"{exact_count}"
    )

    print(
        "GL08 complete-lookback reactivations "
        "without visible previous movement: "
        f"{lookback_count}"
    )

    print(
        "GL08 newly created accounts excluded: "
        f"{new_account_excluded}"
    )

    print(
        "GL08 first movements excluded because "
        "Creation Date is unavailable: "
        f"{unknown_creation_excluded}"
    )

    print(
        "GL08 events with previous movement "
        "but <180 inactive days: "
        f"{less_than_180}"
    )

    print(
        "GL08 TOTAL qualifying reactivations: "
        f"{int(events['_QUALIFIES'].sum())}"
    )

    # --------------------------------------------------------
    # Qualifying activity dates
    # --------------------------------------------------------

    qualifying = events.loc[
        events[
            "_QUALIFIES"
        ],
        event_key
        + [
            "_PREVIOUS_MOVEMENT",
            "_INACTIVE_DAYS",
            "_ACCOUNT_CREATION_DATE",
            "_QUALIFIES_EXACT",
            "_QUALIFIES_LOOKBACK",
        ],
    ].copy()

    if qualifying.empty:
        empty_result = (
            activity.iloc[
                0:0
            ].copy()
        )

        empty_result[
            "_PREVIOUS_MOVEMENT"
        ] = pd.NaT

        empty_result[
            "_INACTIVE_DAYS"
        ] = pd.NA

        empty_result[
            "_ACCOUNT_CREATION_DATE"
        ] = pd.NaT

        empty_result[
            "_HISTORY_STATUS"
        ] = ""

        empty_result[
            "_REASON"
        ] = ""

        empty_result[
            "_NO_PRIOR_IN_WINDOW"
        ] = False

        return empty_result

    # --------------------------------------------------------
    # Return only the lines of the qualifying GL ACCOUNT.
    #
    # We deliberately merge on:
    #
    # Company + Account + Date Entered
    #
    # NOT merely on the journal/document.
    #
    # Therefore other GL accounts in the same journal are not
    # reported as Companion lines.
    # --------------------------------------------------------

    exceptions = activity.merge(
        qualifying,
        on=event_key,
        how="inner",
        validate="many_to_one",
    )

    exceptions[
        "_NO_PRIOR_IN_WINDOW"
    ] = exceptions[
        "_QUALIFIES_LOOKBACK"
    ].fillna(
        False
    )

    exceptions[
        "_HISTORY_STATUS"
    ] = (
        "Previous movement identified"
    )

    exceptions.loc[
        exceptions[
            "_QUALIFIES_LOOKBACK"
        ],
        "_HISTORY_STATUS",
    ] = (
        "No movement found in complete 180-day "
        "lookback; account existed before lookback"
    )

    exceptions[
        "_REASON"
    ] = (
        "GL account reactivated after 180 days "
        "or more without activity"
    )

    exceptions.loc[
        exceptions[
            "_QUALIFIES_LOOKBACK"
        ],
        "_REASON",
    ] = (
        "No movement in complete 180-day lookback "
        "and GL account existed before lookback"
    )

    return exceptions.sort_values(
        [
            "_COMPANY",
            "_ACCOUNT",
            "_ENTRY_DATE",
            "_DOCUMENT",
            "_LINE",
        ],
        kind="stable",
    ).reset_index(
        drop=True,
    )

def master_maps(master_dataframe):
    if master_dataframe.empty:
        return {}, {}

    return (
        build_company_name_map(
            master_dataframe
        ),
        build_gl_account_name_map(
            master_dataframe
        ),
    )


def raw_value(
    row,
    field_name,
):
    raw = row["_RAW_ROW"]
    columns = row["_COLUMN_MAP"]
    column = columns.get(field_name)

    if column is None:
        return ""

    return raw.get(
        column,
        "",
    )


def expand_exception_journals(
    activity,
    exceptions,
):
    """
    Expand GL08 trigger lines to the complete accounting journals.

    Detection logic remains account-based:
        Company Code + GL Account + Date Entered.

    Once a trigger is identified, all accounting lines belonging
    to the same:
        Company Code + Fiscal Year + Document Number
    are included for audit review.

    Trigger lines retain their GL08 evidence.
    Companion lines receive blank GL08-specific fields.
    """

    if exceptions.empty:
        result = activity.iloc[
            0:0
        ].copy()

        result[
            "_ROW_ROLE"
        ] = ""

        result[
            "_IS_TRIGGER_LINE"
        ] = ""

        return result

    journal_key = [
        "_COMPANY",
        "_FISCAL_YEAR",
        "_DOCUMENT",
    ]

    line_key = [
        "_COMPANY",
        "_FISCAL_YEAR",
        "_DOCUMENT",
        "_LINE",
        "_ACCOUNT",
        "_ENTRY_DATE",
    ]

    triggered_journals = (
        exceptions[
            journal_key
        ]
        .drop_duplicates()
    )

    journal_detail = activity.merge(
        triggered_journals,
        on=journal_key,
        how="inner",
        validate="many_to_one",
    )

    trigger_columns = (
        line_key
        + [
            "_PREVIOUS_MOVEMENT",
            "_INACTIVE_DAYS",
            "_ACCOUNT_CREATION_DATE",
            "_QUALIFIES_EXACT",
            "_QUALIFIES_LOOKBACK",
            "_NO_PRIOR_IN_WINDOW",
            "_HISTORY_STATUS",
            "_REASON",
        ]
    )

    trigger_metadata = (
        exceptions[
            trigger_columns
        ]
        .drop_duplicates(
            subset=line_key,
            keep="first",
        )
        .copy()
    )

    trigger_metadata[
        "_IS_TRIGGER_LINE"
    ] = True

    journal_detail = journal_detail.merge(
        trigger_metadata,
        on=line_key,
        how="left",
        validate="one_to_one",
    )

    journal_detail[
        "_IS_TRIGGER_LINE"
    ] = (
        journal_detail[
            "_IS_TRIGGER_LINE"
        ]
        .fillna(
            False
        )
        .astype(
            bool
        )
    )

    journal_detail[
        "_ROW_ROLE"
    ] = "COMPANION"

    journal_detail.loc[
        journal_detail[
            "_IS_TRIGGER_LINE"
        ],
        "_ROW_ROLE",
    ] = "TRIGGER"

    # --------------------------------------------------------
    # Journal totals are calculated from the complete journal,
    # not merely from the trigger lines.
    # --------------------------------------------------------

    indicator = (
        journal_detail[
            journal_detail.columns[
                journal_detail.columns.get_loc(
                    journal_detail.columns[0]
                )
            ]
        ]
        if False
        else None
    )

    local_values = parse_number_series(
        journal_detail.apply(
            lambda row: raw_value(
                row,
                "amount_local_currency",
            ),
            axis=1,
        )
    ).abs()

    debit_credit = (
        journal_detail.apply(
            lambda row: str(
                raw_value(
                    row,
                    "debit_credit_indicator",
                )
            ).strip().upper(),
            axis=1,
        )
    )

    journal_detail[
        "_JOURNAL_DEBIT"
    ] = local_values.where(
        debit_credit == "S",
        0.0,
    )

    journal_detail[
        "_JOURNAL_CREDIT"
    ] = local_values.where(
        debit_credit == "H",
        0.0,
    )

    journal_totals = (
        journal_detail.groupby(
            journal_key,
            dropna=False,
            sort=False,
        )[
            [
                "_JOURNAL_DEBIT",
                "_JOURNAL_CREDIT",
            ]
        ]
        .sum()
        .reset_index()
        .rename(
            columns={
                "_JOURNAL_DEBIT": (
                    "_JOURNAL_DEBIT_TOTAL"
                ),
                "_JOURNAL_CREDIT": (
                    "_JOURNAL_CREDIT_TOTAL"
                ),
            }
        )
    )

    journal_detail = journal_detail.merge(
        journal_totals,
        on=journal_key,
        how="left",
        validate="many_to_one",
    )

    journal_detail[
        "_JOURNAL_BALANCE_DIFFERENCE"
    ] = (
        journal_detail[
            "_JOURNAL_DEBIT_TOTAL"
        ]
        - journal_detail[
            "_JOURNAL_CREDIT_TOTAL"
        ]
    ).abs()

    journal_detail[
        "_JOURNAL_BALANCE_STATUS"
    ] = "UNBALANCED"

    journal_detail.loc[
        journal_detail[
            "_JOURNAL_BALANCE_DIFFERENCE"
        ]
        <= 0.01,
        "_JOURNAL_BALANCE_STATUS",
    ] = "BALANCED"

    trigger_count = int(
        journal_detail[
            "_IS_TRIGGER_LINE"
        ].sum()
    )

    companion_count = (
        len(journal_detail)
        - trigger_count
    )

    journal_count = (
        journal_detail[
            journal_key
        ]
        .drop_duplicates()
        .shape[0]
    )

    print()
    print(
        "GL08 complete journals reported: "
        f"{journal_count}"
    )

    print(
        "GL08 trigger lines: "
        f"{trigger_count}"
    )

    print(
        "GL08 companion lines: "
        f"{companion_count}"
    )

    print(
        "GL08 total journal-detail lines: "
        f"{len(journal_detail)}"
    )

    return journal_detail.sort_values(
        [
            "_COMPANY",
            "_FISCAL_YEAR",
            "_DOCUMENT",
            "_LINE",
            "_ACCOUNT",
        ],
        kind="stable",
    ).reset_index(
        drop=True,
    )


def build_output(
    exceptions,
    master_dataframe,
):
    """
    Build the GL08 audit output.

    The input contains complete journals:
    - TRIGGER rows are the actual GL08 exceptions.
    - COMPANION rows are included only to show the full journal.

    GL08-specific evidence is populated only on TRIGGER rows.
    """

    if exceptions.empty:
        return pd.DataFrame(
            columns=OUTPUT_COLUMNS
        )

    company_names, account_names = master_maps(
        master_dataframe
    )

    rows = []

    for _, row in exceptions.iterrows():

        is_trigger = bool(
            row.get(
                "_IS_TRIGGER_LINE",
                False,
            )
        )

        indicator = str(
            raw_value(
                row,
                "debit_credit_indicator",
            )
        ).strip().upper()

        local_abs = parse_number_series(
            pd.Series(
                [
                    raw_value(
                        row,
                        "amount_local_currency",
                    )
                ]
            )
        ).abs().iloc[0]

        document_abs = parse_number_series(
            pd.Series(
                [
                    raw_value(
                        row,
                        "amount_document_currency",
                    )
                ]
            )
        ).abs().iloc[0]

        if (
            indicator == "H"
            and pd.notna(local_abs)
        ):
            local_signed = -local_abs
        else:
            local_signed = local_abs

        if (
            indicator == "H"
            and pd.notna(document_abs)
        ):
            document_signed = -document_abs
        else:
            document_signed = document_abs

        inactive_days = (
            row.get(
                "_INACTIVE_DAYS",
                pd.NA,
            )
            if is_trigger
            else pd.NA
        )

        entry_date = row[
            "_ENTRY_DATE"
        ]

        journal_key = (
            f"{row['_COMPANY']}|"
            f"{row['_FISCAL_YEAR']}|"
            f"{row['_DOCUMENT']}"
        )

        if is_trigger:
            event_key = (
                f"{row['_COMPANY']}|"
                f"{row['_ACCOUNT']}|"
                f"{entry_date.strftime('%Y-%m-%d')}"
            )

            event_type = (
                "Exact Previous Movement"
                if bool(
                    row.get(
                        "_QUALIFIES_EXACT",
                        False,
                    )
                )
                else "Complete 180-Day Lookback"
            )

            account_creation_date = row.get(
                "_ACCOUNT_CREATION_DATE",
                pd.NaT,
            )

            previous_movement = row.get(
                "_PREVIOUS_MOVEMENT",
                pd.NaT,
            )

            evidence_basis = row.get(
                "_HISTORY_STATUS",
                "",
            )

            gl08_reason = row.get(
                "_REASON",
                "",
            )

        else:
            event_key = ""
            event_type = ""
            account_creation_date = pd.NaT
            previous_movement = pd.NaT
            evidence_basis = ""
            gl08_reason = ""

        rows.append(
            {
                "Journal Key": journal_key,
                "Row Role (Trigger/Companion)": (
                    "TRIGGER"
                    if is_trigger
                    else "COMPANION"
                ),
                "Company Code": row["_COMPANY"],
                "Company Name": company_names.get(
                    row["_COMPANY"],
                    "",
                ),
                "Fiscal Year": row["_FISCAL_YEAR"],
                "Document Number": row["_DOCUMENT"],
                "Document Type": str(
                    raw_value(
                        row,
                        "document_type",
                    )
                ).strip(),
                "Posting Date": row["_POSTING_DATE"],
                "Document Date": parse_date_series(
                    pd.Series(
                        [
                            raw_value(
                                row,
                                "document_date",
                            )
                        ]
                    )
                ).iloc[0],
                "GL08 Event Date (Date Entered)": (
                    entry_date
                    if is_trigger
                    else pd.NaT
                ),
                "Line Number": row["_LINE"],
                "Is Trigger Line": (
                    "Y"
                    if is_trigger
                    else "N"
                ),
                "GL Account": row["_ACCOUNT"],
                "GL Account Description": (
                    account_names.get(
                        row["_ACCOUNT"],
                        "",
                    )
                ),
                "GL Account Creation Date": (
                    account_creation_date
                ),
                "GL08 Event Key": event_key,
                "GL08 Event Type": event_type,
                "Previous Movement Date Entered": (
                    previous_movement
                ),
                "Inactive Days": (
                    inactive_days
                    if pd.notna(
                        inactive_days
                    )
                    else pd.NA
                ),
                "GL08 Evidence Basis": (
                    evidence_basis
                ),
                "GL08 Reason": gl08_reason,
                "Debit": (
                    local_abs
                    if indicator == "S"
                    else pd.NA
                ),
                "Credit": (
                    local_abs
                    if indicator == "H"
                    else pd.NA
                ),
                "Journal Debit Total": row.get(
                    "_JOURNAL_DEBIT_TOTAL",
                    pd.NA,
                ),
                "Journal Credit Total": row.get(
                    "_JOURNAL_CREDIT_TOTAL",
                    pd.NA,
                ),
                "Journal Balance Difference": row.get(
                    "_JOURNAL_BALANCE_DIFFERENCE",
                    pd.NA,
                ),
                "Journal Balance Status": row.get(
                    "_JOURNAL_BALANCE_STATUS",
                    "",
                ),
                "Amount in Local Currency": (
                    local_signed
                ),
                "Amount in Reporting Currency": (
                    pd.NA
                ),
                "Report Currency": "",
                "Amount in Document Currency": (
                    document_signed
                ),
                "Document Currency": str(
                    raw_value(
                        row,
                        "currency",
                    )
                ).strip().upper(),
                "Create User ID": str(
                    raw_value(
                        row,
                        "creator_user",
                    )
                ).strip(),
                "Approver User ID": str(
                    raw_value(
                        row,
                        "approver_user",
                    )
                ).strip(),
                "Transaction Code": str(
                    raw_value(
                        row,
                        "transaction_code",
                    )
                ).strip(),
            }
        )

    return pd.DataFrame(
        rows,
        columns=OUTPUT_COLUMNS,
    )



def add_reporting_currency(
    output_dataframe,
    fx_dataframe,
):
    result = output_dataframe.copy()

    if result.empty or fx_dataframe.empty:
        if fx_dataframe.empty:
            print(
                "FxRates input was not found. "
                "GL08 reporting-currency columns "
                "remain blank."
            )

        return result

    normalized_fx = normalize_fx_rates(
        fx_dataframe
    )

    fx_cache = {}

    for index, row in result.iterrows():
        currency = str(
            row["Document Currency"]
        ).strip().upper()

        requested_date = row["Posting Date"]

        cache_key = (
            currency,
            requested_date.strftime("%Y-%m-%d"),
        )

        if cache_key not in fx_cache:
            fx_cache[cache_key] = (
                select_fx_rate_to_usd(
                    normalized_fx_dataframe=(
                        normalized_fx
                    ),
                    currency=currency,
                    requested_date=requested_date,
                )
            )

        fx_details = fx_cache[cache_key]

        amount = pd.to_numeric(
            pd.Series(
                [
                    row[
                        "Amount in Document Currency"
                    ]
                ]
            ),
            errors="coerce",
        ).iloc[0]

        if (
            fx_details is None
            or pd.isna(amount)
        ):
            continue

        result.at[
            index,
            "Amount in Reporting Currency",
        ] = (
            amount
            * fx_details["fx_to_usd"]
        )

        result.at[
            index,
            "Report Currency",
        ] = "USD"

    return result


def clean_gl08_output_values(
    dataframe,
):
    """
    Final presentation cleanup only.

    Does not change GL08 qualification logic.
    Converts missing values and string representations
    of missing values to blank Excel cells.
    """

    dataframe = dataframe.copy()

    dataframe = dataframe.astype(
        object
    ).where(
        pd.notna(
            dataframe
        ),
        "",
    )

    missing_strings = {
        "nan": "",
        "NaN": "",
        "NaT": "",
        "<NA>": "",
        "None": "",
    }

    for column in dataframe.columns:

        dataframe[column] = (
            dataframe[column].replace(
                missing_strings
            )
        )

    return dataframe


def apply_gl08_review_formatting(
    output_file,
):
    """
    Improve GL08 review readability without removing audit data.

    Important GL08 fields are highlighted.
    Secondary fields remain in the workbook but are hidden by default.
    """

    from pathlib import Path
    from openpyxl import load_workbook
    from openpyxl.comments import Comment
    from openpyxl.styles import Font, PatternFill

    output_file = Path(
        output_file
    )

    if not output_file.exists():
        return

    workbook = load_workbook(
        output_file
    )

    if SHEET_NAME not in workbook.sheetnames:
        workbook.close()
        return

    worksheet = workbook[
        SHEET_NAME
    ]

    header_map = {}

    for cell in worksheet[1]:
        if cell.value is None:
            continue

        header_map[
            str(cell.value).strip()
        ] = cell.column

    important_headers = {
        "GL Account",
        "GL Account Creation Date",
        "GL08 Event Key",
        "GL08 Event Type",
        "GL08 Event Date (Date Entered)",
        "Previous Movement Date Entered",
        "Inactive Days",
        "GL08 Evidence Basis",
        "GL08 Reason",
    }

    important_fill = PatternFill(
        fill_type="solid",
        fgColor="FFF2CC",
    )

    key_fill = PatternFill(
        fill_type="solid",
        fgColor="D9EAF7",
    )

    for header in important_headers:
        column_number = header_map.get(
            header
        )

        if column_number is None:
            continue

        header_cell = worksheet.cell(
            row=1,
            column=column_number,
        )

        header_cell.fill = (
            important_fill
        )

        header_cell.font = Font(
            bold=True
        )

    for header in [
        "GL08 Event Key",
        "Journal Key",
    ]:
        column_number = header_map.get(
            header
        )

        if column_number is None:
            continue

        worksheet.cell(
            row=1,
            column=column_number,
        ).fill = key_fill

    comments = {
        "GL Account Creation Date": (
            "GL account master-data creation date. "
            "Used to distinguish an existing inactive account "
            "from a newly created account."
        ),
        "GL08 Event Key": (
            "Functional GL08 exception key: "
            "Company Code | GL Account | "
            "GL08 Event Date (Date Entered)."
        ),
        "GL08 Event Type": (
            "Exact Previous Movement = a specific earlier "
            "Date Entered was identified and the inactivity "
            "gap is at least 180 days. "
            "Complete 180-Day Lookback = no movement was found "
            "during a complete 180-day lookback and the GL "
            "account existed before that lookback."
        ),
        "GL08 Event Date (Date Entered)": (
            "BKPF-CPUDT. This is the reactivation date used by "
            "GL08 and the date included in GL08 Event Key."
        ),
        "Previous Movement Date Entered": (
            "Previous BKPF-CPUDT identified for the same "
            "Company Code + GL Account. Blank for complete "
            "180-day lookback cases."
        ),
        "Inactive Days": (
            "Exact number of days between the previous "
            "Date Entered and the current GL08 Event Date. "
            "GL08 threshold is >= 180 days."
        ),
        "Journal Key": (
            "Traceability key: "
            "Company Code | Fiscal Year | Document Number."
        ),
        "GL08 Evidence Basis": (
            "Explains whether an explicit previous movement "
            "was identified or whether qualification is based "
            "on the complete 180-day lookback."
        ),
    }

    for header, comment_text in comments.items():

        column_number = header_map.get(
            header
        )

        if column_number is None:
            continue

        worksheet.cell(
            row=1,
            column=column_number,
        ).comment = Comment(
            comment_text,
            "GL08",
        )

    hidden_headers = {
        "Document Text",
        "Line Text",
        "Create User Name",
        "Approver User Name",
        "Transaction Code Description",
        "Fiscal Period",
        "Months Since Last Movement",
        "Inactive Flag (b) No Movement",
    }

    for header in hidden_headers:

        column_number = header_map.get(
            header
        )

        if column_number is None:
            continue

        column_letter = worksheet.cell(
            row=1,
            column=column_number,
        ).column_letter

        worksheet.column_dimensions[
            column_letter
        ].hidden = True

    worksheet.freeze_panes = "A2"

    workbook.save(
        output_file
    )

    workbook.close()


def write_output(
    output_dataframe,
    context,
):
    output_file = get_gl_output_file(
        context
    )

    print(
        f"Output workbook: {output_file}"
    )

    if not output_file.exists():
        written = write_single_sheet_workbook_fast(
            output_file=output_file,
            sheet_name=SHEET_NAME,
            dataframe=output_dataframe,
            date_columns=DATE_COLUMNS,
            amount_columns=AMOUNT_COLUMNS,
            integer_columns=INTEGER_COLUMNS,
        )

        if written:
            return output_file

    workbook = open_or_create_gl_output_workbook(
        output_file
    )

    worksheet = recreate_gl_sheet(
        workbook,
        SHEET_NAME,
    )

    write_dataframe_to_sheet(
        worksheet=worksheet,
        dataframe=output_dataframe,
    )

    apply_standard_gl_formatting(
        worksheet=worksheet,
        dataframe=output_dataframe,
        date_columns=DATE_COLUMNS,
        amount_columns=AMOUNT_COLUMNS,
        integer_columns=INTEGER_COLUMNS,
    )

    save_gl_output_workbook(
        workbook,
        output_file,
    )

    return output_file


def run_gl_008(context):
    print_header(
        "Running GL_008 - General Journals To "
        "Accounts Inactive For More Than Six Months"
    )

    print(
        f"GL08 threshold: "
        f"{DEFAULT_INACTIVE_DAYS} exact days"
    )

    print(
        "GL08 inactivity basis: "
        "Date Entered (BKPF-CPUDT)"
    )

    print(
        "GL08 account key: "
        "Company Code + GL Account"
    )

    print(
        "GL08 first observed movement: "
        "excluded"
    )

    # Standard project loaders.
    #
    # They should combine:
    #
    # LBR GL_JE_BSIS_1
    # LBR GL_JE_BSIS_2
    # ...
    #
    # LBR GL_JE_BSAS_1
    # LBR GL_JE_BSAS_2
    # ...
    #
    sources = {
        "BSIS": load_gl_bsis_data(
            context,
            include_historical_parts=True,
        ),
        "BSAS": load_gl_bsas_data(
            context,
            include_historical_parts=True,
        ),
    }

    print(
        "GL08 BSIS rows loaded: "
        f"{len(sources['BSIS'])}"
    )

    print_gl08_source_date_diagnostics(
        sources["BSIS"],
        "BSIS",
        "RAW AFTER LOADER",
    )

    print_gl08_source_date_diagnostics(
        sources["BSAS"],
        "BSAS",
        "RAW AFTER LOADER",
    )

    print(
        "GL08 BSAS rows loaded: "
        f"{len(sources['BSAS'])}"
    )

    if (
        sources["BSIS"].empty
        and sources["BSAS"].empty
    ):
        raise FileNotFoundError(
            "GL08 requires at least one "
            "BSIS or BSAS journal input file."
        )

    master_dataframe = (
        load_gl_master_data(
            context
        )
    )

    fx_dataframe = (
        load_gl_fx_rates_data(
            context
        )
    )

    activity = (
        build_activity_population(
            sources,
            context,
        )
    )

    print(
        "GL08 unique accounting lines analyzed: "
        f"{len(activity)}"
    )

    print()
    print(
        "GL08 DIAGNOSTIC - FINAL ACTIVITY POPULATION"
    )

    if not activity.empty:
        if "_POSTING_DATE" in activity.columns:
            posting = activity[
                "_POSTING_DATE"
            ].dropna()

            if not posting.empty:
                print(
                    "  Posting Date range: "
                    f"{posting.min().date()} to "
                    f"{posting.max().date()}"
                )

        if "_ENTRY_DATE" in activity.columns:
            entered = activity[
                "_ENTRY_DATE"
            ].dropna()

            if not entered.empty:
                print(
                    "  Date Entered range: "
                    f"{entered.min().date()} to "
                    f"{entered.max().date()}"
                )

    print()

    exceptions = (
        identify_exceptions(
            activity,
            master_dataframe,
            context,
        )
    )

    print(
        "GL08 exception lines: "
        f"{len(exceptions)}"
    )

    distinct_accounts = (
        exceptions[
            "_ACCOUNT"
        ].nunique()
        if not exceptions.empty
        else 0
    )

    print(
        "GL08 distinct accounts reported: "
        f"{distinct_accounts}"
    )

    journal_detail = (
        expand_exception_journals(
            activity,
            exceptions,
        )
    )

    output_dataframe = (
        build_output(
            journal_detail,
            master_dataframe,
        )
    )

    output_dataframe = (
        add_reporting_currency(
            output_dataframe,
            fx_dataframe,
        )
    )

    missing_reporting = int(
        output_dataframe[
            "Amount in Reporting Currency"
        ].isna().sum()
    )

    print(
        "GL08 rows without reporting-currency "
        f"conversion: {missing_reporting}"
    )

    if not output_dataframe.empty:
        print(
            "GL08 rows by reason:"
        )

        reason_counts = (
            output_dataframe.loc[
                output_dataframe[
                    "Is Trigger Line"
                ] == "Y",
                "GL08 Reason",
            ].value_counts()
        )

        for (
            reason,
            count,
        ) in reason_counts.items():
            print(
                f"- {reason}: {count}"
            )

    output_dataframe = clean_gl08_output_values(
        output_dataframe
    )

    output_file = write_output(
        output_dataframe,
        context,
    )

    apply_gl08_review_formatting(
        output_file
    )

    print(
        "GL08 rows written: "
        f"{len(output_dataframe)}"
    )

    print(
        "GL output workbook: "
        f"{output_file}"
    )

    print()

    return output_dataframe
