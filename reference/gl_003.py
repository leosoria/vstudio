"""
GL_003 - General Journal Narrations With Suspicious Words.

Independent implementation:
- Reads suspicious terms from GL03 PARAM1.
- Consolidates BSIS and BSAS before applying the control criterion.
- Removes only verified technical overlaps.
- Selects a journal when Line Memo or Journal Memo contains a configured term.
- Does not treat blank narrations as exceptions.
- Returns every accounting line of each selected journal.
- Validates exact line-key integrity and individual journal balancing.
- Applies FX only to the final GL03 output population.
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


SHEET_NAME = "GL03"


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
    "Matched Word",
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


def print_header(title):
    print(title)
    print("-" * len(title))


def blank_series(index):
    return pd.Series("", index=index, dtype="object")


def clean_text_series(series):
    result = series.where(series.notna(), "").astype(str).str.strip()
    result = result.mask(
        result.str.lower().isin({"nan", "none", "<na>"}),
        "",
    )
    return result.str.replace(r"\.0$", "", regex=True)


def normalize_company_series(series):
    result = clean_text_series(series)
    numeric_mask = result.str.fullmatch(r"\d+", na=False)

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


def parse_date_series(series):
    if pd.api.types.is_datetime64_any_dtype(series):
        return pd.to_datetime(series, errors="coerce")

    text = clean_text_series(series)
    result = pd.Series(
        pd.NaT,
        index=series.index,
        dtype="datetime64[ns]",
    )
    yyyymmdd = text.str.fullmatch(r"\d{8}", na=False)
    iso_date = text.str.fullmatch(r"\d{4}-\d{2}-\d{2}.*", na=False)
    remaining = (text != "") & ~yyyymmdd & ~iso_date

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

    return result


def parse_number_series(series):
    if pd.api.types.is_numeric_dtype(series):
        return pd.to_numeric(series, errors="coerce")

    text = clean_text_series(series).str.replace(" ", "", regex=False)
    has_comma = text.str.contains(",", regex=False, na=False)
    has_dot = text.str.contains(".", regex=False, na=False)

    comma_decimal = has_comma & ~has_dot
    text = text.where(
        ~comma_decimal,
        text.str.replace(",", ".", regex=False),
    )

    both = has_comma & has_dot
    european = both & (text.str.rfind(",") > text.str.rfind("."))
    text = text.where(
        ~european,
        text.str.replace(".", "", regex=False).str.replace(
            ",",
            ".",
            regex=False,
        ),
    )

    us_format = both & (text.str.rfind(".") > text.str.rfind(","))
    text = text.where(
        ~us_format,
        text.str.replace(",", "", regex=False),
    )

    return pd.to_numeric(text, errors="coerce")


def normalize_match_text(value):
    if value is None or pd.isna(value):
        return ""

    text = str(value).strip().lower()

    if text in {"", "nan", "none", "<na>"}:
        return ""

    text = unicodedata.normalize("NFKD", text)
    text = "".join(
        character
        for character in text
        if not unicodedata.combining(character)
    )
    return re.sub(r"\s+", " ", text).strip()


def normalize_match_series(series):
    return clean_text_series(series).map(normalize_match_text)


def get_suspicious_words(context):
    control_config = context.get("control", {})
    raw_value = control_config.get("param1", "")

    if raw_value is None or pd.isna(raw_value):
        raw_value = ""

    words = []
    seen = set()

    for raw_word in re.split(r"[;,]", str(raw_value)):
        word = normalize_match_text(raw_word)

        if word == "" or word in seen:
            continue

        words.append(word)
        seen.add(word)

    if not words:
        raise ValueError(
            "GL03 configuration error: PARAM1 must contain at least "
            "one suspicious narration term separated by commas or "
            "semicolons."
        )

    return words


def build_word_pattern(word):
    escaped = re.escape(word)

    if " " in word or "-" in word:
        return escaped

    return rf"(?<!\w){escaped}(?!\w)"


def first_matching_word(text_series, suspicious_words):
    matched = pd.Series("", index=text_series.index, dtype="object")

    for word in suspicious_words:
        unmatched = matched == ""

        if not unmatched.any():
            break

        matching = text_series.loc[unmatched].str.contains(
            build_word_pattern(word),
            regex=True,
            na=False,
        )
        matched.loc[matching[matching].index] = word

    return matched


def resolve_optional_columns(dataframe):
    return {
        logical_name: get_optional_column(dataframe, possible_names)
        for logical_name, possible_names in OPTIONAL_COLUMNS.items()
    }


def get_optional_series(dataframe, column_name):
    if column_name is None:
        return blank_series(dataframe.index)

    return dataframe[column_name]


def build_company_currency_map(master_dataframe):
    if master_dataframe.empty:
        return {}

    company_column = get_optional_column(
        master_dataframe,
        ["BUKRS", "Empr"],
    )
    currency_column = get_optional_column(
        master_dataframe,
        ["WAERS", "Moeda", "Currency"],
    )

    if company_column is None or currency_column is None:
        return {}

    result = {}

    for _, row in master_dataframe.iterrows():
        company = normalize_company_output(row.get(company_column, ""))
        currency = normalize_text(row.get(currency_column, "")).upper()

        if company != "" and company not in result:
            result[company] = currency

    return result


def prepare_source_dataframe(source_dataframe, context, source_name):
    if source_dataframe.empty:
        return pd.DataFrame()

    required = require_columns(
        dataframe=source_dataframe,
        required_columns=REQUIRED_COLUMNS,
        source_name=f"GL {source_name}",
    )
    optional = resolve_optional_columns(source_dataframe)
    module_config = context["module"]

    print(f"{source_name} rows before company filter: {len(source_dataframe)}")

    result = filter_by_company(
        dataframe=source_dataframe,
        company_column=required["company_code"],
        companies_filter=module_config.get("companies", ""),
    )

    print(f"{source_name} rows after company filter: {len(result)}")

    posting_date = parse_date_series(result[required["posting_date"]])
    from_date = to_datetime_value(module_config.get("from", ""))
    to_date = to_datetime_value(module_config.get("to", ""))

    result = result.loc[
        (posting_date >= from_date)
        & (posting_date <= to_date)
    ].copy()

    if result.empty:
        print(f"{source_name} rows after posting date filter: 0")
        return result

    posting_date = posting_date.loc[result.index]
    company = normalize_company_series(result[required["company_code"]])
    year = clean_text_series(result[required["fiscal_year"]])
    document = clean_text_series(result[required["document_number"]])
    line = clean_text_series(result[required["line_item"]])
    entry_date = parse_date_series(result[required["entry_date"]])
    indicator = clean_text_series(
        result[required["debit_credit_indicator"]]
    ).str.upper()
    amount_abs = parse_number_series(
        result[required["amount_local_currency"]]
    ).abs()

    trans_id = (
        company.astype(str)
        + "|"
        + year.astype(str)
        + "|"
        + document.astype(str)
    )

    reversal_document = clean_text_series(
        get_optional_series(
            result,
            optional["reversal_document"],
        )
    )
    reversal_year = clean_text_series(
        get_optional_series(
            result,
            optional["reversal_year"],
        )
    )

    result = pd.DataFrame(
        {
            "CoCo": company,
            "Journal Number": document,
            "TransId": trans_id,
            "Line": line,
            "Journal Type": clean_text_series(
                result[required["document_type"]]
            ),
            "Posting Date": posting_date,
            "Document Date": parse_date_series(
                result[required["document_date"]]
            ),
            "Entry Date": entry_date,
            "Update Date": entry_date,
            "Entry Weekday": entry_date.dt.dayofweek,
            "Journal Memo": clean_text_series(
                result[required["header_text"]]
            ),
            "Reversal Document": reversal_document,
            "Reversal Year": reversal_year,
            "Account Code": clean_text_series(
                result[required["gl_account"]]
            ),
            "Line Memo": clean_text_series(
                result[required["line_text"]]
            ),
            "Debit": amount_abs.where(indicator == "S", pd.NA),
            "Credit": amount_abs.where(indicator == "H", pd.NA),
            "Line Amount Local": amount_abs.where(
                indicator != "H",
                amount_abs * -1,
            ),
            "FC Currency": clean_text_series(
                result[required["currency"]]
            ),
            "Debit Credit Indicator": indicator.map(
                {"S": "D", "H": "C"}
            ).fillna(indicator),
            "Creator ID": clean_text_series(
                result[required["user"]]
            ),
            "_SOURCE": source_name,
        },
        index=result.index,
    )

    result["_LINE_KEY"] = (
        result["TransId"].astype(str)
        + "|"
        + result["Line"].astype(str)
    )

    print(f"{source_name} rows after posting date filter: {len(result)}")
    return result.reset_index(drop=True)


def validate_duplicate_lines(duplicated_dataframe):
    if duplicated_dataframe.empty:
        return

    comparison = duplicated_dataframe.copy()
    comparison["_ACCOUNT"] = clean_text_series(
        comparison["Account Code"]
    )
    comparison["_INDICATOR"] = clean_text_series(
        comparison["Debit Credit Indicator"]
    ).str.upper()
    comparison["_AMOUNT_CENTS"] = (
        pd.to_numeric(
            comparison["Line Amount Local"],
            errors="coerce",
        )
        .mul(100)
        .round()
        .astype("Int64")
    )

    conflicts = []

    for line_key, group in comparison.groupby(
        "_LINE_KEY",
        dropna=False,
        sort=False,
    ):
        account_values = set(group["_ACCOUNT"].tolist())
        indicator_values = set(group["_INDICATOR"].tolist())
        amount_values = set(
            group["_AMOUNT_CENTS"].dropna().astype(int).tolist()
        )

        if (
            len(account_values) > 1
            or len(indicator_values) > 1
            or len(amount_values) > 1
            or group["_AMOUNT_CENTS"].isna().any()
        ):
            conflicts.append(str(line_key))

    if conflicts:
        raise RuntimeError(
            "GL03 found conflicting BSIS/BSAS records for the "
            "same accounting line key. Conflicting keys: "
            + ", ".join(conflicts[:20])
        )


def consolidate_sources(source_dataframes):
    result = pd.concat(source_dataframes, ignore_index=True)

    duplicated = result.duplicated("_LINE_KEY", keep=False)
    validate_duplicate_lines(result.loc[duplicated].copy())

    result["_SOURCE_PRIORITY"] = (
        result["_SOURCE"]
        .astype(str)
        .str.upper()
        .map({"BSIS": 1, "BSAS": 2})
        .fillna(0)
    )
    result["_ORIGINAL_ORDER"] = range(len(result))
    result = result.sort_values(
        [
            "_LINE_KEY",
            "_SOURCE_PRIORITY",
            "_ORIGINAL_ORDER",
        ],
        kind="stable",
    )

    remove_mask = result.duplicated("_LINE_KEY", keep="last")
    print(
        "GL03 duplicated BSIS/BSAS accounting lines removed: "
        f"{int(remove_mask.sum())}"
    )

    result = (
        result.loc[~remove_mask]
        .drop(columns=["_SOURCE_PRIORITY", "_ORIGINAL_ORDER"])
        .reset_index(drop=True)
    )

    if result.duplicated("_LINE_KEY", keep=False).any():
        raise RuntimeError(
            "GL03 line deduplication failed. Duplicate line keys remain."
        )

    return result


def add_journal_totals(dataframe):
    result = dataframe.copy()
    debit_cents = (
        pd.to_numeric(result["Debit"], errors="coerce")
        .fillna(0)
        .mul(100)
        .round()
        .astype("int64")
    )
    credit_cents = (
        pd.to_numeric(result["Credit"], errors="coerce")
        .fillna(0)
        .mul(100)
        .round()
        .astype("int64")
    )

    totals = pd.DataFrame(
        {
            "TransId": result["TransId"],
            "_DEBIT": debit_cents,
            "_CREDIT": credit_cents,
        }
    ).groupby("TransId", dropna=False)[["_DEBIT", "_CREDIT"]].sum()

    totals["_DIFFERENCE"] = totals["_DEBIT"] - totals["_CREDIT"]
    totals["_HEADER_TOTAL"] = totals[["_DEBIT", "_CREDIT"]].max(axis=1)

    result["_JOURNAL_DEBIT_CENTS"] = result["TransId"].map(
        totals["_DEBIT"]
    )
    result["_JOURNAL_CREDIT_CENTS"] = result["TransId"].map(
        totals["_CREDIT"]
    )
    result["_JOURNAL_DIFFERENCE_CENTS"] = result["TransId"].map(
        totals["_DIFFERENCE"]
    )
    result["Header Total Local"] = (
        result["TransId"].map(totals["_HEADER_TOTAL"]).div(100)
    )

    return result


def identify_trigger_lines(dataframe, suspicious_words):
    result = dataframe.copy()
    line_normalized = normalize_match_series(result["Line Memo"])
    journal_normalized = normalize_match_series(result["Journal Memo"])

    line_word = first_matching_word(
        line_normalized,
        suspicious_words,
    )
    journal_word = first_matching_word(
        journal_normalized,
        suspicious_words,
    )

    result["_MATCH_REASON"] = ""
    line_match = line_word != ""

    result.loc[line_match, "_MATCH_REASON"] = (
        "Line "
        + result.loc[line_match, "Line"].astype(str)
        + " | Line Memo: "
        + line_word.loc[line_match]
    )

    header_candidates = (~line_match) & (journal_word != "")

    if header_candidates.any():
        first_header_index = (
            result.loc[header_candidates]
            .groupby("TransId", sort=False)
            .head(1)
            .index
        )
        result.loc[first_header_index, "_MATCH_REASON"] = (
            "Line "
            + result.loc[first_header_index, "Line"].astype(str)
            + " | Journal Memo: "
            + journal_word.loc[first_header_index]
        )

    return result


def add_companion_match_reasons(dataframe, exception_trans_ids):
    result = dataframe.loc[
        dataframe["TransId"].isin(exception_trans_ids)
    ].copy()

    trigger_lines = (
        result.loc[result["_MATCH_REASON"] != ""]
        .groupby("TransId", sort=False)["Line"]
        .agg(
            lambda values: ", ".join(
                dict.fromkeys(str(value) for value in values)
            )
        )
    )

    companion = result["_MATCH_REASON"] == ""
    result.loc[companion, "_MATCH_REASON"] = (
        "Complete journal - matched on line(s) "
        + result.loc[companion, "TransId"].map(trigger_lines).fillna("")
    )

    return result


def validate_output_integrity(
    full_source_dataframe,
    output_dataframe,
    exception_trans_ids,
):
    errors = []

    for trans_id in sorted(exception_trans_ids):
        source = full_source_dataframe.loc[
            full_source_dataframe["TransId"] == trans_id
        ]
        output = output_dataframe.loc[
            output_dataframe["TransId"] == trans_id
        ]

        source_keys = set(source["_LINE_KEY"].astype(str))
        output_keys = set(output["_LINE_KEY"].astype(str))
        debit_cents = int(
            pd.to_numeric(output["Debit"], errors="coerce")
            .fillna(0)
            .mul(100)
            .round()
            .sum()
        )
        credit_cents = int(
            pd.to_numeric(output["Credit"], errors="coerce")
            .fillna(0)
            .mul(100)
            .round()
            .sum()
        )

        if source_keys != output_keys or debit_cents != credit_cents:
            errors.append(
                "TransId: "
                f"{trans_id} | Source keys: {sorted(source_keys)} | "
                f"Output keys: {sorted(output_keys)} | "
                f"Source lines: {len(source)} | Output lines: {len(output)} | "
                f"Debit: {debit_cents / 100:.2f} | "
                f"Credit: {credit_cents / 100:.2f} | "
                f"Difference: {(debit_cents - credit_cents) / 100:.2f}"
            )

    if errors:
        raise RuntimeError(
            "GL03 output integrity validation failed.\n"
            + "\n".join(errors[:20])
        )

    print("GL03 journal line-key integrity validation: OK")
    print("GL03 individual journal balance validation: OK")


def enrich_output(dataframe, master_dataframe):
    result = dataframe.copy()
    company_name_map = build_company_name_map(master_dataframe)
    currency_map = build_company_currency_map(master_dataframe)
    account_name_map = build_gl_account_name_map(master_dataframe)

    result["Company"] = result["CoCo"].map(company_name_map).fillna("")
    result["Company Main Currency"] = (
        result["CoCo"].map(currency_map).fillna("")
    )
    result["Company System Currency"] = ""
    result["Account Name"] = (
        result["Account Code"].map(account_name_map).fillna("")
    )

    reversal_document = clean_text_series(result["Reversal Document"])
    reversal_year = clean_text_series(result["Reversal Year"])
    result["Reverses TransId"] = (
        result["CoCo"].astype(str)
        + "|"
        + reversal_year.astype(str)
        + "|"
        + reversal_document.astype(str)
    ).mask(reversal_document == "", "")

    result["Journal Entry Status"] = "Normal Entry"
    result.loc[
        reversal_document != "",
        "Journal Entry Status",
    ] = "Reversed"
    result["Auto Reversal"] = "N"

    posting_date = pd.to_datetime(result["Posting Date"], errors="coerce")
    period_code = posting_date.dt.strftime("%Y-%m").fillna("")
    period_from = posting_date.dt.to_period("M").dt.start_time
    period_to = (
        posting_date.dt.to_period("M").dt.end_time.dt.normalize()
    )

    result["Line Amount USD"] = pd.NA
    result["USD Method"] = ""
    result["USD Rate"] = pd.NA
    result["USD Rate Date"] = pd.NaT
    result["Header Total USD"] = pd.NA
    result["Creator Name"] = ""
    result["Approver ID"] = ""
    result["Approver Name"] = ""
    result["Period Code"] = period_code
    result["Period Name"] = period_code
    result["Period From"] = period_from
    result["Period To"] = period_to
    result["Current Period Status"] = ""
    result["Latest Period Log Status"] = ""
    result["Latest Period Log Date"] = pd.NaT
    result["Period Open Date"] = pd.NaT
    result["Period Close Date"] = pd.NaT
    result["Latest Period Open Date"] = pd.NaT
    result["Latest Period Close Date"] = pd.NaT
    result["Days From Period End"] = (
        posting_date.dt.normalize() - period_to.dt.normalize()
    ).dt.days
    result["Posted Before Period Open"] = ""
    result["Posting Month"] = period_code
    result["Matched Word"] = result["_MATCH_REASON"]

    return result


def add_usd_fields_fast(dataframe, fx_dataframe):
    result = dataframe.copy()

    if result.empty or fx_dataframe.empty:
        return result

    normalized_fx = normalize_fx_rates(fx_dataframe)
    posting_date = pd.to_datetime(result["Posting Date"], errors="coerce")
    document_date = pd.to_datetime(result["Document Date"], errors="coerce")
    fx_date = posting_date.where(posting_date.notna(), document_date)
    currency = result["FC Currency"].map(
        lambda value: normalize_text(value).upper()
    )

    keys = pd.DataFrame(
        {
            "Currency": currency,
            "FX Date": fx_date.dt.strftime("%Y-%m-%d").fillna(""),
        },
        index=result.index,
    )
    lookup = {}

    for _, key in keys.drop_duplicates().iterrows():
        requested_date = pd.to_datetime(
            key["FX Date"],
            errors="coerce",
        )
        lookup[(key["Currency"], key["FX Date"])] = select_fx_rate_to_usd(
            normalized_fx_dataframe=normalized_fx,
            currency=key["Currency"],
            requested_date=requested_date,
        )

    methods = []
    rates = []
    rate_dates = []
    factors = []

    for key in zip(keys["Currency"], keys["FX Date"]):
        details = lookup.get(key)

        if details is None:
            methods.append("")
            rates.append(pd.NA)
            rate_dates.append(pd.NaT)
            factors.append(pd.NA)
        else:
            methods.append(details["method"])
            rates.append(details["usd_rate"])
            rate_dates.append(details["rate_date"])
            factors.append(details["fx_to_usd"])

    factor = pd.to_numeric(
        pd.Series(factors, index=result.index),
        errors="coerce",
    )
    result["Company System Currency"] = "USD"
    result["Line Amount USD"] = (
        pd.to_numeric(result["Line Amount Local"], errors="coerce")
        * factor
    )
    result["USD Method"] = methods
    result["USD Rate"] = rates
    result["USD Rate Date"] = rate_dates
    result["Header Total USD"] = (
        pd.to_numeric(result["Header Total Local"], errors="coerce")
        * factor
    )

    missing = int(result["Line Amount USD"].isna().sum())

    if missing:
        print(
            "WARNING: GL03 FX rates were not found for "
            f"{missing} output rows. USD fields remain blank."
        )

    return result


def create_gl03_suspicious_narration_journals(
    bsis_dataframe,
    bsas_dataframe,
    master_dataframe,
    fx_dataframe,
    context,
):
    if bsis_dataframe.empty and bsas_dataframe.empty:
        raise FileNotFoundError(
            "No GL input files were found. Expected BSIS and/or BSAS."
        )

    suspicious_words = get_suspicious_words(context)
    print(
        "GL03 suspicious words loaded from PARAM1: "
        + "; ".join(suspicious_words)
    )

    prepared_sources = []

    for source_name, source_dataframe in (
        ("BSIS", bsis_dataframe),
        ("BSAS", bsas_dataframe),
    ):
        prepared = prepare_source_dataframe(
            source_dataframe,
            context,
            source_name,
        )

        if not prepared.empty:
            prepared_sources.append(prepared)

    if not prepared_sources:
        return pd.DataFrame(columns=OUTPUT_COLUMNS)

    print("Consolidating complete BSIS and BSAS populations...")
    consolidated = consolidate_sources(prepared_sources)
    consolidated = add_journal_totals(consolidated)
    consolidated = identify_trigger_lines(
        consolidated,
        suspicious_words,
    )

    trigger_rows = consolidated.loc[
        consolidated["_MATCH_REASON"] != ""
    ]
    candidate_trans_ids = set(
        clean_text_series(trigger_rows["TransId"]).tolist()
    )

    balanced_mask = consolidated[
        "_JOURNAL_DIFFERENCE_CENTS"
    ] == 0
    balanced_trans_ids = set(
        clean_text_series(
            consolidated.loc[balanced_mask, "TransId"]
        ).tolist()
    )
    unbalanced_candidates = candidate_trans_ids - balanced_trans_ids

    for trans_id in sorted(unbalanced_candidates):
        journal = consolidated.loc[
            consolidated["TransId"] == trans_id
        ]
        debit = int(journal["_JOURNAL_DEBIT_CENTS"].iloc[0])
        credit = int(journal["_JOURNAL_CREDIT_CENTS"].iloc[0])
        print(
            "GL03 SOURCE INTEGRITY WARNING | "
            f"TransId: {trans_id} | Lines: {len(journal)} | "
            f"Debit: {debit / 100:.2f} | "
            f"Credit: {credit / 100:.2f} | "
            f"Difference: {(debit - credit) / 100:.2f}"
        )

    exception_trans_ids = candidate_trans_ids & balanced_trans_ids
    print(
        "GL03 balanced suspicious journals selected: "
        f"{len(exception_trans_ids)}"
    )

    if not exception_trans_ids:
        return pd.DataFrame(columns=OUTPUT_COLUMNS)

    output = add_companion_match_reasons(
        consolidated,
        exception_trans_ids,
    )
    validate_output_integrity(
        consolidated,
        output,
        exception_trans_ids,
    )

    output = enrich_output(output, master_dataframe)
    output = add_usd_fields_fast(output, fx_dataframe)
    output["_LINE_SORT"] = pd.to_numeric(
        output["Line"],
        errors="coerce",
    )
    output = (
        output.sort_values(
            [
                "Posting Date",
                "CoCo",
                "Journal Number",
                "_LINE_SORT",
                "Line",
            ],
            kind="stable",
            na_position="last",
        )
        .drop(columns=["_LINE_SORT"])
        .reset_index(drop=True)
    )

    return output[OUTPUT_COLUMNS].copy()


def run_gl_003(context):
    print_header(
        "Running GL_003 - General Journal Narrations "
        "With Suspicious Words"
    )

    bsis_dataframe = load_gl_bsis_data(context)
    print(f"BSIS rows loaded: {len(bsis_dataframe)}")

    bsas_dataframe = load_gl_bsas_data(context)
    print(f"BSAS rows loaded: {len(bsas_dataframe)}")

    master_dataframe = load_gl_master_data(context)
    print(f"GL master rows loaded: {len(master_dataframe)}")

    fx_dataframe = load_gl_fx_rates_data(context)
    print(f"GL FxRates rows loaded: {len(fx_dataframe)}")

    output_dataframe = create_gl03_suspicious_narration_journals(
        bsis_dataframe=bsis_dataframe,
        bsas_dataframe=bsas_dataframe,
        master_dataframe=master_dataframe,
        fx_dataframe=fx_dataframe,
        context=context,
    )

    print(f"GL03 output rows prepared: {len(output_dataframe)}")
    output_file = get_gl_output_file(context)
    print(f"Output workbook: {output_file}")

    if not output_file.exists():
        fast_written = write_single_sheet_workbook_fast(
            output_file=output_file,
            sheet_name=SHEET_NAME,
            dataframe=output_dataframe,
            date_columns=DATE_COLUMNS,
            amount_columns=AMOUNT_COLUMNS,
            integer_columns=INTEGER_COLUMNS,
        )

        if fast_written:
            print(f"GL03 rows written: {len(output_dataframe)}")
            print(f"GL output workbook: {output_file}")
            print()
            return output_dataframe

    workbook = open_or_create_gl_output_workbook(output_file)
    worksheet = recreate_gl_sheet(workbook, SHEET_NAME)

    write_dataframe_to_sheet(
        worksheet,
        output_dataframe,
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

    print(f"GL03 rows written: {len(output_dataframe)}")
    print(f"GL output workbook: {output_file}")
    print()

    return output_dataframe
