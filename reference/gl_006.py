"""GL_006 - Frequently Reversed General Journals."""

from __future__ import annotations

from collections import defaultdict, deque

import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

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
    normalize_code_keep_leading_zeroes,
    normalize_company_output,
    normalize_text,
    open_or_create_gl_output_workbook,
    recreate_gl_sheet,
    require_columns,
    save_gl_output_workbook,
    to_datetime_value,
    write_dataframe_to_sheet,
    write_single_sheet_workbook_fast,
)


SHEET_NAME = "GL06"
MINIMUM_REVERSAL_COUNT = 3


REQUIRED_COLUMNS = {
    "company_code": [
        "Empr", "BUKRS", "BKPF-BUKRS", "BSIS-BUKRS", "BSAS-BUKRS",
    ],
    "document_number": [
        "Nº doc.", "Nº doc", "BELNR", "BKPF-BELNR",
        "BSIS-BELNR", "BSAS-BELNR",
    ],
    "fiscal_year": [
        "Ano", "GJAHR", "BKPF-GJAHR", "BSIS-GJAHR", "BSAS-GJAHR",
    ],
    "posting_date": [
        "Dt.lçto.", "Dt.lçto", "Dt.lcto.", "Dt.lcto",
        "BUDAT", "BKPF-BUDAT",
    ],
    "user": [
        "Nome do usuário", "Nome do usuario", "USNAM", "BKPF-USNAM",
    ],
    "currency": [
        "Moeda", "WAERS", "BKPF-WAERS",
    ],
    "line_item": [
        "Itm", "BUZEI", "BSIS-BUZEI", "BSAS-BUZEI",
    ],
    "gl_account": [
        "Razão", "Razao", "HKONT", "BSIS-HKONT", "BSAS-HKONT",
    ],
    "debit_credit_indicator": [
        "D/C", "SHKZG", "BSIS-SHKZG", "BSAS-SHKZG",
    ],
    "amount_local_currency": [
        "Montante em MI", "DMBTR", "BSIS-DMBTR", "BSAS-DMBTR",
    ],
    "amount_document_currency": [
        "Montante", "WRBTR", "BSIS-WRBTR", "BSAS-WRBTR",
    ],
}


OPTIONAL_COLUMNS = {
    "reversal_document": [
        "BKPF-STBLG", "STBLG", "Estorno c/",
        "Estorno c/.1", "Estorno c/.2", "Estorno c/.3",
    ],
    "reversal_year": [
        "BKPF-STJAH", "STJAH", "Ano.2", "Ano.1", "Ano.3", "Ano.4",
    ],
}


OUTPUT_COLUMNS = [
    "Exception Group ID",
    "Original TransId",
    "Reversing TransId",
    "Reversal Level",
    "Reversal Count",
    "Journal Count",
    "CoCo",
    "Company",
    "TransId",
    "Journal Number",
    "Posting Date",
    "Reverses TransId",
    "Auto Reversal",
    "Line",
    "Account Code",
    "Account Name",
    "Create User ID",
    "Create User Name",
    "Debit",
    "Credit",
    "Line Amount Local",
    "Line Amount Abs",
    "Amount in Reporting Currency",
    "Report Currency",
    "Amount in Document Currency",
    "Document Currency",
    "Match Reason",
]


DATE_COLUMNS = {"Posting Date"}

AMOUNT_COLUMNS = {
    "Debit",
    "Credit",
    "Line Amount Local",
    "Line Amount Abs",
    "Amount in Reporting Currency",
    "Amount in Document Currency",
}

INTEGER_COLUMNS = {
    "Reversal Level",
    "Reversal Count",
    "Journal Count",
}


def print_header(title: str) -> None:
    print(title)
    print("-" * len(title))


def clean_text_series(series: pd.Series) -> pd.Series:
    result = series.where(series.notna(), "").astype(str).str.strip()
    result = result.mask(
        result.str.lower().isin(["nan", "nat", "none"]),
        "",
    )
    return result.str.replace(r"\.0$", "", regex=True)


def parse_date_series(series: pd.Series) -> pd.Series:
    if pd.api.types.is_datetime64_any_dtype(series):
        return pd.to_datetime(series, errors="coerce")

    text = clean_text_series(series)
    result = pd.Series(pd.NaT, index=series.index, dtype="datetime64[ns]")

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
            dayfirst=True,
            errors="coerce",
        )

    return result


def parse_number_series(series: pd.Series) -> pd.Series:
    if pd.api.types.is_numeric_dtype(series):
        return pd.to_numeric(series, errors="coerce")

    text = clean_text_series(series)
    text = text.str.replace("\u00a0", "", regex=False)
    text = text.str.replace(" ", "", regex=False)

    comma_decimal = text.str.contains(",", regex=False, na=False)
    dot_decimal = text.str.contains(r"\.\d{1,2}$", regex=True, na=False)

    normalized = pd.Series("", index=series.index, dtype="object")

    normalized.loc[comma_decimal] = (
        text.loc[comma_decimal]
        .str.replace(".", "", regex=False)
        .str.replace(",", ".", regex=False)
    )

    normalized.loc[~comma_decimal & dot_decimal] = (
        text.loc[~comma_decimal & dot_decimal]
        .str.replace(",", "", regex=False)
    )

    normalized.loc[~comma_decimal & ~dot_decimal] = (
        text.loc[~comma_decimal & ~dot_decimal]
        .str.replace(",", "", regex=False)
    )

    return pd.to_numeric(normalized, errors="coerce")


def normalize_company_series(series: pd.Series) -> pd.Series:
    return clean_text_series(series).map(normalize_company_output)


def normalize_code_series(series: pd.Series) -> pd.Series:
    return clean_text_series(series).map(
        normalize_code_keep_leading_zeroes
    )


def get_optional_series(
    dataframe: pd.DataFrame,
    column_name: str | None,
) -> pd.Series:
    if column_name is None:
        return pd.Series("", index=dataframe.index, dtype="object")

    return dataframe[column_name]


def build_trans_id_series(
    company_code: pd.Series,
    fiscal_year: pd.Series,
    document_number: pd.Series,
) -> pd.Series:
    return (
        company_code.astype(str)
        + "|"
        + fiscal_year.astype(str)
        + "|"
        + document_number.astype(str)
    )


def build_company_currency_map(
    master_dataframe: pd.DataFrame,
) -> dict[str, str]:
    if master_dataframe.empty:
        return {}

    company_column = get_optional_column(
        master_dataframe,
        ["BUKRS", "Empr", "BKPF-BUKRS"],
    )
    currency_column = get_optional_column(
        master_dataframe,
        ["WAERS", "Moeda", "Currency"],
    )

    if company_column is None or currency_column is None:
        return {}

    mapping = pd.DataFrame(
        {
            "company": normalize_company_series(
                master_dataframe[company_column]
            ),
            "currency": clean_text_series(
                master_dataframe[currency_column]
            ).str.upper(),
        }
    )

    mapping = mapping.loc[mapping["company"] != ""]
    mapping = mapping.drop_duplicates("company", keep="first")

    return dict(zip(mapping["company"], mapping["currency"]))


def resolve_optional_columns(
    dataframe: pd.DataFrame,
) -> dict[str, str | None]:
    return {
        name: get_optional_column(dataframe, aliases)
        for name, aliases in OPTIONAL_COLUMNS.items()
    }


def prepare_source_dataframe(
    source_dataframe: pd.DataFrame,
    context: dict,
    source_name: str,
) -> pd.DataFrame:
    if source_dataframe.empty:
        return pd.DataFrame()

    print(f"Resolving columns for {source_name}...")

    required = require_columns(
        source_dataframe,
        REQUIRED_COLUMNS,
        f"GL06 {source_name}",
    )
    optional = resolve_optional_columns(source_dataframe)

    module_context = context.get("module", {})
    company_filter = module_context.get(
        "companies",
        context.get("companies", ""),
    )

    filtered = filter_by_company(
        source_dataframe,
        required["company_code"],
        company_filter,
    ).copy()

    print(
        f"{source_name} rows after company filter: "
        f"{len(filtered)}"
    )

    if filtered.empty:
        return pd.DataFrame()

    posting_date = parse_date_series(
        filtered[required["posting_date"]]
    )

    from_date = to_datetime_value(
        module_context.get("from", context.get("from", ""))
    )
    to_date = to_datetime_value(
        module_context.get("to", context.get("to", ""))
    )

    period_mask = pd.Series(True, index=filtered.index, dtype="bool")

    if not pd.isna(from_date):
        period_mask &= posting_date >= from_date

    if not pd.isna(to_date):
        period_mask &= posting_date <= to_date

    filtered = filtered.loc[period_mask].copy()
    posting_date = posting_date.loc[filtered.index]

    print(
        f"{source_name} rows after posting date filter: "
        f"{len(filtered)}"
    )

    if filtered.empty:
        return pd.DataFrame()

    company = normalize_company_series(
        filtered[required["company_code"]]
    )
    fiscal_year = normalize_code_series(
        filtered[required["fiscal_year"]]
    )
    document = normalize_code_series(
        filtered[required["document_number"]]
    )
    line = normalize_code_series(
        filtered[required["line_item"]]
    )
    account = normalize_code_series(
        filtered[required["gl_account"]]
    )
    indicator = (
        clean_text_series(
            filtered[required["debit_credit_indicator"]]
        )
        .str.upper()
    )

    amount_abs = parse_number_series(
        filtered[required["amount_local_currency"]]
    ).abs()
    amount_document_abs = parse_number_series(
        filtered[required["amount_document_currency"]]
    ).abs()
    amount_cents = amount_abs.mul(100).round().astype("Int64")

    reversal_document = normalize_code_series(
        get_optional_series(
            filtered,
            optional.get("reversal_document"),
        )
    )
    reversal_year = normalize_code_series(
        get_optional_series(
            filtered,
            optional.get("reversal_year"),
        )
    )

    trans_id = build_trans_id_series(
        company,
        fiscal_year,
        document,
    )
    line_key = trans_id + "|" + line

    valid_identity = (
        company.ne("")
        & fiscal_year.ne("")
        & document.ne("")
        & line.ne("")
    )

    if not valid_identity.all():
        raise ValueError(
            f"GL06 found {int((~valid_identity).sum())} "
            f"{source_name} rows without a complete accounting "
            "line identity."
        )

    valid_indicator = indicator.isin(["S", "H"])

    if not valid_indicator.all():
        invalid_values = sorted(
            set(indicator.loc[~valid_indicator].tolist())
        )
        raise ValueError(
            "GL06 found unsupported debit/credit indicators "
            f"in {source_name}: {invalid_values}"
        )

    incomplete_reversal = (
        reversal_document.ne("")
        ^ reversal_year.ne("")
    )

    if incomplete_reversal.any():
        examples = pd.DataFrame(
            {
                "TransId": trans_id.loc[incomplete_reversal],
                "Reversal Year": reversal_year.loc[
                    incomplete_reversal
                ],
                "Reversal Document": reversal_document.loc[
                    incomplete_reversal
                ],
            }
        ).drop_duplicates().head(10)

        raise ValueError(
            "GL06 found incomplete reversal references. "
            "Both reversal year and reversal document are required.\n"
            + examples.to_string(index=False)
        )

    complete_reversal = (
        reversal_document.ne("")
        & reversal_year.ne("")
    )

    reverses_trans_id = pd.Series(
        "",
        index=filtered.index,
        dtype="object",
    )
    reverses_trans_id.loc[complete_reversal] = (
        build_trans_id_series(
            company.loc[complete_reversal],
            reversal_year.loc[complete_reversal],
            reversal_document.loc[complete_reversal],
        )
    )

    debit = amount_abs.where(indicator.eq("S"), pd.NA)
    credit = amount_abs.where(indicator.eq("H"), pd.NA)
    signed_amount = amount_abs.where(
        ~indicator.eq("H"),
        amount_abs * -1,
    )

    return pd.DataFrame(
        {
            "_COMPANY_CODE": company,
            "_FISCAL_YEAR": fiscal_year,
            "_DOCUMENT_NUMBER": document,
            "_TRANS_ID": trans_id,
            "_LINE_NUMBER": line,
            "_LINE_KEY": line_key,
            "_POSTING_DATE": posting_date,
            "_ACCOUNT_CODE": account,
            "_INDICATOR": indicator,
            "_AMOUNT_LOCAL_ABS": amount_abs,
            "_AMOUNT_LOCAL_CENTS": amount_cents,
            "_LINE_AMOUNT_LOCAL": signed_amount,
            "_DEBIT": debit,
            "_CREDIT": credit,
            "_AMOUNT_DOCUMENT_ABS": amount_document_abs,
            "_DOCUMENT_CURRENCY": clean_text_series(
                filtered[required["currency"]]
            ).str.upper(),
            "_CREATE_USER_ID": clean_text_series(
                filtered[required["user"]]
            ),
            "_REVERSES_TRANS_ID": reverses_trans_id,
            "_SOURCE": source_name,
            "_SOURCE_PRIORITY": 2 if source_name == "BSAS" else 1,
        }
    ).reset_index(drop=True)


def consolidate_source_population(
    frames: list[pd.DataFrame],
) -> pd.DataFrame:
    if not frames:
        return pd.DataFrame()

    combined = pd.concat(frames, ignore_index=True, sort=False)

    print(
        "GL06 source rows before BSIS/BSAS consolidation: "
        f"{len(combined)}"
    )

    duplicated = combined.loc[
        combined.duplicated("_LINE_KEY", keep=False)
    ].copy()

    comparison_columns = [
        "_ACCOUNT_CODE",
        "_INDICATOR",
        "_AMOUNT_LOCAL_CENTS",
        "_REVERSES_TRANS_ID",
    ]

    if not duplicated.empty:
        uniqueness = duplicated.groupby(
            "_LINE_KEY",
            dropna=False,
        )[comparison_columns].nunique(dropna=False)

        conflict_keys = uniqueness.index[
            uniqueness.gt(1).any(axis=1)
        ]

        if len(conflict_keys) > 0:
            details = duplicated.loc[
                duplicated["_LINE_KEY"].isin(conflict_keys),
                [
                    "_LINE_KEY",
                    "_SOURCE",
                    "_ACCOUNT_CODE",
                    "_INDICATOR",
                    "_AMOUNT_LOCAL_CENTS",
                    "_REVERSES_TRANS_ID",
                ],
            ].head(30)

            raise ValueError(
                "GL06 found incompatible BSIS/BSAS values "
                "for the same accounting Line Key.\n"
                + details.to_string(index=False)
            )

    consolidated = (
        combined
        .sort_values(
            ["_LINE_KEY", "_SOURCE_PRIORITY"],
            kind="stable",
        )
        .drop_duplicates("_LINE_KEY", keep="last")
        .reset_index(drop=True)
    )

    if consolidated["_LINE_KEY"].duplicated().any():
        raise ValueError(
            "GL06 internal error: duplicate Line Keys remain "
            "after source consolidation."
        )

    print(
        "GL06 source rows after BSIS/BSAS consolidation: "
        f"{len(consolidated)}"
    )
    print(
        "GL06 technical overlap rows removed: "
        f"{len(combined) - len(consolidated)}"
    )

    return consolidated


def canonical_edge(
    left: str,
    right: str,
) -> tuple[str, str]:
    return (left, right) if left <= right else (right, left)


def build_unique_reversal_relationships(
    population: pd.DataFrame,
) -> pd.DataFrame:
    relationships = population.loc[
        population["_REVERSES_TRANS_ID"].ne("")
        & population["_TRANS_ID"].ne(
            population["_REVERSES_TRANS_ID"]
        ),
        ["_TRANS_ID", "_REVERSES_TRANS_ID"],
    ].drop_duplicates()

    if relationships.empty:
        return pd.DataFrame(
            columns=[
                "_ORIGINAL_TRANS_ID",
                "_REVERSING_TRANS_ID",
                "_EDGE_LEFT",
                "_EDGE_RIGHT",
            ]
        )

    relationships = relationships.rename(
        columns={
            "_TRANS_ID": "_ORIGINAL_TRANS_ID",
            "_REVERSES_TRANS_ID": "_REVERSING_TRANS_ID",
        }
    )

    edges = [
        canonical_edge(str(original), str(reversing))
        for original, reversing in relationships[
            ["_ORIGINAL_TRANS_ID", "_REVERSING_TRANS_ID"]
        ].itertuples(index=False, name=None)
    ]

    relationships["_EDGE_LEFT"] = [edge[0] for edge in edges]
    relationships["_EDGE_RIGHT"] = [edge[1] for edge in edges]

    return (
        relationships
        .sort_values(
            [
                "_EDGE_LEFT",
                "_EDGE_RIGHT",
                "_ORIGINAL_TRANS_ID",
                "_REVERSING_TRANS_ID",
            ],
            kind="stable",
        )
        .drop_duplicates(
            ["_EDGE_LEFT", "_EDGE_RIGHT"],
            keep="first",
        )
        .reset_index(drop=True)
    )


def build_connected_components(
    relationships: pd.DataFrame,
) -> list[set[str]]:
    adjacency: dict[str, set[str]] = defaultdict(set)

    for left, right in relationships[
        ["_EDGE_LEFT", "_EDGE_RIGHT"]
    ].itertuples(index=False, name=None):
        left = str(left)
        right = str(right)
        adjacency[left].add(right)
        adjacency[right].add(left)

    components = []
    visited: set[str] = set()

    for start in sorted(adjacency):
        if start in visited:
            continue

        component: set[str] = set()
        pending = [start]
        visited.add(start)

        while pending:
            current = pending.pop()
            component.add(current)

            for neighbour in sorted(adjacency[current]):
                if neighbour in visited:
                    continue

                visited.add(neighbour)
                pending.append(neighbour)

        components.append(component)

    return components


def determine_root(
    nodes: set[str],
    relationships: pd.DataFrame,
) -> str:
    incoming = set(
        relationships["_REVERSING_TRANS_ID"].astype(str)
    )
    candidates = sorted(nodes - incoming)
    return candidates[0] if candidates else sorted(nodes)[0]


def calculate_levels(
    nodes: set[str],
    relationships: pd.DataFrame,
    root: str,
) -> dict[str, int]:
    directed: dict[str, set[str]] = defaultdict(set)
    undirected: dict[str, set[str]] = defaultdict(set)

    for original, reversing in relationships[
        ["_ORIGINAL_TRANS_ID", "_REVERSING_TRANS_ID"]
    ].itertuples(index=False, name=None):
        original = str(original)
        reversing = str(reversing)
        directed[original].add(reversing)
        undirected[original].add(reversing)
        undirected[reversing].add(original)

    levels = {root: 0}
    pending = deque([root])

    while pending:
        current = pending.popleft()

        for neighbour in sorted(directed.get(current, set())):
            proposed = levels[current] + 1

            if neighbour not in levels or proposed < levels[neighbour]:
                levels[neighbour] = proposed
                pending.append(neighbour)

    unresolved = nodes - set(levels)

    if unresolved:
        fallback_levels = {root: 0}
        pending = deque([root])

        while pending:
            current = pending.popleft()

            for neighbour in sorted(
                undirected.get(current, set())
            ):
                if neighbour in fallback_levels:
                    continue

                fallback_levels[neighbour] = (
                    fallback_levels[current] + 1
                )
                pending.append(neighbour)

        for node in unresolved:
            levels[node] = fallback_levels.get(node, 0)

    return levels


def build_exception_mapping(
    population: pd.DataFrame,
    relationships: pd.DataFrame,
) -> pd.DataFrame:
    available = set(population["_TRANS_ID"].astype(str))
    records = []

    component_records = []

    for nodes in build_connected_components(relationships):
        component_relationships = relationships.loc[
            relationships["_EDGE_LEFT"].isin(nodes)
            & relationships["_EDGE_RIGHT"].isin(nodes)
        ].copy()

        reversal_count = len(component_relationships)

        if reversal_count <= MINIMUM_REVERSAL_COUNT:
            continue

        missing = sorted(nodes - available)

        if missing:
            raise ValueError(
                "GL06 found a selected reversal set with "
                "journal entries unavailable in the consolidated "
                "source population. Missing TransIds: "
                + ", ".join(missing[:20])
            )

        root = determine_root(nodes, component_relationships)
        levels = calculate_levels(
            nodes,
            component_relationships,
            root,
        )

        component_records.append(
            {
                "nodes": nodes,
                "root": root,
                "levels": levels,
                "reversal_count": reversal_count,
                "journal_count": len(nodes),
            }
        )

    component_records.sort(
        key=lambda record: (
            record["root"],
            sorted(record["nodes"]),
        )
    )

    for group_number, record in enumerate(
        component_records,
        start=1,
    ):
        group_id = f"GL06-{group_number:06d}"

        for trans_id in sorted(record["nodes"]):
            level = int(record["levels"].get(trans_id, 0))

            records.append(
                {
                    "_TRANS_ID": trans_id,
                    "Exception Group ID": group_id,
                    "Original TransId": record["root"],
                    "Reversing TransId": (
                        trans_id if level > 0 else ""
                    ),
                    "Reversal Level": level,
                    "Reversal Count": record["reversal_count"],
                    "Journal Count": record["journal_count"],
                }
            )

    return pd.DataFrame(
        records,
        columns=[
            "_TRANS_ID",
            "Exception Group ID",
            "Original TransId",
            "Reversing TransId",
            "Reversal Level",
            "Reversal Count",
            "Journal Count",
        ],
    )


def validate_multiline_single_reversal_test() -> None:
    test_population = pd.DataFrame(
        {
            "_TRANS_ID": (
                ["0030|2026|100"] * 4
                + ["0030|2026|101"] * 4
            ),
            "_REVERSES_TRANS_ID": (
                ["0030|2026|101"] * 4
                + [""] * 4
            ),
        }
    )

    relationships = build_unique_reversal_relationships(
        test_population
    )
    components = build_connected_components(relationships)

    if len(relationships) != 1:
        raise AssertionError(
            "GL06 self-test failed: a multiline journal with "
            "one reversal must produce one relationship."
        )

    if len(components) != 1 or len(components[0]) != 2:
        raise AssertionError(
            "GL06 self-test failed: one reversal must form "
            "one connected set containing two journals."
        )

    print("GL06 multiline single-reversal self-test: OK")


def print_no_exception_summary(
    relationships: pd.DataFrame,
) -> str:
    message_lines = [
        "GL06 completed with no exception records.",
    ]

    if relationships.empty:
        message_lines.append(
            "No reversal relationships were identified "
            "in the analyzed population."
        )
    else:
        components = build_connected_components(
            relationships
        )

        node_to_component: dict[str, int] = {}

        for (
            component_index,
            component_nodes,
        ) in enumerate(
            components
        ):
            for node in component_nodes:
                node_to_component[
                    node
                ] = component_index

        relationship_counts = [
            0
            for _ in components
        ]

        for (
            left_value,
            right_value,
        ) in relationships[
            [
                "_EDGE_LEFT",
                "_EDGE_RIGHT",
            ]
        ].itertuples(
            index=False,
            name=None,
        ):
            left = str(
                left_value
            )

            right = str(
                right_value
            )

            component_index = (
                node_to_component.get(
                    left
                )
            )

            if component_index is None:
                component_index = (
                    node_to_component.get(
                        right
                    )
                )

            if component_index is not None:
                relationship_counts[
                    component_index
                ] += 1

        maximum_relationships = (
            max(
                relationship_counts
            )
            if relationship_counts
            else 0
        )

        maximum_journals = (
            max(
                len(
                    component_nodes
                )
                for component_nodes in components
            )
            if components
            else 0
        )

        journal_word = (
            "accounting journal entry"
            if maximum_journals == 1
            else "accounting journal entries"
        )

        relationship_word = (
            "relationship"
            if maximum_relationships == 1
            else "relationships"
        )

        message_lines.extend(
            [
                (
                    "Unique reversal relationships identified: "
                    f"{len(relationships):,}."
                ),
                (
                    "The largest connected set contained "
                    f"{maximum_journals:,} {journal_word} and "
                    f"{maximum_relationships:,} reversal "
                    f"{relationship_word}."
                ),
                (
                    "The selection rule requires more than "
                    f"{MINIMUM_REVERSAL_COUNT:,} reversal "
                    "relationships within the same connected set."
                ),
                (
                    "Therefore, no connected set of related "
                    "accounting journal entries met the "
                    "selection criteria."
                ),
            ]
        )

    message = "\n".join(
        message_lines
    )

    print()

    for message_line in message_lines:
        print(
            message_line
        )

    print()

    return message

def validate_line_integrity(
    source: pd.DataFrame,
    selected: pd.DataFrame,
) -> None:
    selected_ids = set(selected["_TRANS_ID"].astype(str))

    expected_keys = set(
        source.loc[
            source["_TRANS_ID"].isin(selected_ids),
            "_LINE_KEY",
        ].astype(str)
    )
    actual_keys = set(selected["_LINE_KEY"].astype(str))

    if expected_keys != actual_keys:
        missing = sorted(expected_keys - actual_keys)
        unexpected = sorted(actual_keys - expected_keys)

        raise ValueError(
            "GL06 Line Key integrity validation failed. "
            f"Missing examples: {missing[:10]}. "
            f"Unexpected examples: {unexpected[:10]}."
        )

    print("GL06 Line Key integrity validation: OK")


def validate_journal_balances(
    selected: pd.DataFrame,
) -> None:
    debit_cents = selected["_AMOUNT_LOCAL_CENTS"].where(
        selected["_INDICATOR"].eq("S"),
        0,
    ).fillna(0).astype("int64")

    credit_cents = selected["_AMOUNT_LOCAL_CENTS"].where(
        selected["_INDICATOR"].eq("H"),
        0,
    ).fillna(0).astype("int64")

    totals = pd.DataFrame(
        {
            "_TRANS_ID": selected["_TRANS_ID"],
            "Debit Cents": debit_cents,
            "Credit Cents": credit_cents,
        }
    ).groupby("_TRANS_ID")[
        ["Debit Cents", "Credit Cents"]
    ].sum()

    totals["Difference Cents"] = (
        totals["Debit Cents"] - totals["Credit Cents"]
    )

    unbalanced = totals.loc[totals["Difference Cents"].ne(0)]

    if not unbalanced.empty:
        display = unbalanced.head(20).copy()
        display["Debit"] = display["Debit Cents"] / 100
        display["Credit"] = display["Credit Cents"] / 100
        display["Difference"] = display["Difference Cents"] / 100

        raise ValueError(
            "GL06 found selected journal entries that do not "
            "balance individually in local currency.\n"
            + display[
                ["Debit", "Credit", "Difference"]
            ].to_string()
        )

    print("GL06 individual journal balance validation: OK")


def create_output_dataframe(
    selected: pd.DataFrame,
    master_dataframe: pd.DataFrame,
    fx_dataframe: pd.DataFrame,
) -> pd.DataFrame:
    if selected.empty:
        return pd.DataFrame(columns=OUTPUT_COLUMNS)

    company_names = build_company_name_map(master_dataframe)
    account_names = build_gl_account_name_map(master_dataframe)
    company_currencies = build_company_currency_map(
        master_dataframe
    )

    company_currency = (
        selected["_COMPANY_CODE"]
        .map(company_currencies)
        .fillna("")
        .astype(str)
        .str.upper()
    )

    reporting_amount = selected["_LINE_AMOUNT_LOCAL"].where(
        company_currency.eq("USD"),
        pd.NA,
    )
    reporting_currency = pd.Series(
        "",
        index=selected.index,
        dtype="object",
    )
    reporting_currency.loc[company_currency.eq("USD")] = "USD"

    if fx_dataframe.empty:
        print(
            "FxRates input was not found. GL06 continues; "
            "USD amounts remain blank for non-USD currencies."
        )

    output = pd.DataFrame(
        {
            "Exception Group ID": selected["Exception Group ID"],
            "Original TransId": selected["Original TransId"],
            "Reversing TransId": selected["Reversing TransId"],
            "Reversal Level": selected[
                "Reversal Level"
            ].astype("Int64"),
            "Reversal Count": selected[
                "Reversal Count"
            ].astype("Int64"),
            "Journal Count": selected[
                "Journal Count"
            ].astype("Int64"),
            "CoCo": selected["_COMPANY_CODE"],
            "Company": (
                selected["_COMPANY_CODE"]
                .map(company_names)
                .fillna("")
            ),
            "TransId": selected["_TRANS_ID"],
            "Journal Number": selected["_DOCUMENT_NUMBER"],
            "Posting Date": selected["_POSTING_DATE"],
            "Reverses TransId": selected[
                "_REVERSES_TRANS_ID"
            ],
            "Auto Reversal": "",
            "Line": selected["_LINE_NUMBER"],
            "Account Code": selected["_ACCOUNT_CODE"],
            "Account Name": (
                selected["_ACCOUNT_CODE"]
                .map(account_names)
                .fillna("")
            ),
            "Create User ID": selected["_CREATE_USER_ID"],
            "Create User Name": "",
            "Debit": selected["_DEBIT"],
            "Credit": selected["_CREDIT"],
            "Line Amount Local": selected[
                "_LINE_AMOUNT_LOCAL"
            ],
            "Line Amount Abs": selected["_AMOUNT_LOCAL_ABS"],
            "Amount in Reporting Currency": reporting_amount,
            "Report Currency": reporting_currency,
            "Amount in Document Currency": selected[
                "_AMOUNT_DOCUMENT_ABS"
            ],
            "Document Currency": selected[
                "_DOCUMENT_CURRENCY"
            ],
            "Match Reason": (
                "Complete journal line in frequently "
                "reversed journal set"
            ),
        }
    )

    direct_relationship = selected[
        "_REVERSES_TRANS_ID"
    ].ne("")

    output.loc[
        direct_relationship,
        "Match Reason",
    ] = (
        "Journal participates directly in a "
        "reversal relationship"
    )

    return output[OUTPUT_COLUMNS].copy()


def create_gl06_frequently_reversed_journals(
    bsis_dataframe: pd.DataFrame,
    bsas_dataframe: pd.DataFrame,
    master_dataframe: pd.DataFrame,
    fx_dataframe: pd.DataFrame,
    context: dict,
) -> pd.DataFrame:
    validate_multiline_single_reversal_test()

    frames = []

    for source_name, source_dataframe in (
        ("BSIS", bsis_dataframe),
        ("BSAS", bsas_dataframe),
    ):
        normalized = prepare_source_dataframe(
            source_dataframe,
            context,
            source_name,
        )

        if not normalized.empty:
            frames.append(normalized)

    if not frames:
        empty_relationships = pd.DataFrame(
            columns=[
                "_ORIGINAL_TRANS_ID",
                "_REVERSING_TRANS_ID",
                "_EDGE_LEFT",
                "_EDGE_RIGHT",
            ]
        )

        empty_output = pd.DataFrame(
            columns=OUTPUT_COLUMNS
        )

        empty_output.attrs[
            "no_exception_message"
        ] = print_no_exception_summary(
            empty_relationships
        )

        return empty_output

    population = consolidate_source_population(frames)
    relationships = build_unique_reversal_relationships(
        population
    )

    print(
        "GL06 unique reversal relationships found: "
        f"{len(relationships)}"
    )

    if relationships.empty:
        empty_output = pd.DataFrame(
            columns=OUTPUT_COLUMNS
        )

        empty_output.attrs[
            "no_exception_message"
        ] = print_no_exception_summary(
            relationships
        )

        return empty_output

    mapping = build_exception_mapping(
        population,
        relationships,
    )

    if mapping.empty:
        print(
            "GL06 frequently reversed groups found with "
            f"Reversal Count > {MINIMUM_REVERSAL_COUNT}: 0"
        )

        empty_output = pd.DataFrame(
            columns=OUTPUT_COLUMNS
        )

        empty_output.attrs[
            "no_exception_message"
        ] = print_no_exception_summary(
            relationships
        )

        return empty_output

    print(
        "GL06 frequently reversed groups found with "
        f"Reversal Count > {MINIMUM_REVERSAL_COUNT}: "
        f"{mapping['Exception Group ID'].nunique()}"
    )
    print(
        "GL06 distinct journal entries selected: "
        f"{mapping['_TRANS_ID'].nunique()}"
    )

    selected = population.merge(
        mapping,
        on="_TRANS_ID",
        how="inner",
        validate="many_to_one",
    )

    validate_line_integrity(population, selected)
    validate_journal_balances(selected)

    print(
        "GL06 complete journal lines selected: "
        f"{len(selected)}"
    )

    output = create_output_dataframe(
        selected,
        master_dataframe,
        fx_dataframe,
    )

    return (
        output
        .sort_values(
            [
                "Exception Group ID",
                "Reversal Level",
                "Posting Date",
                "CoCo",
                "TransId",
                "Line",
            ],
            kind="stable",
        )
        .reset_index(drop=True)
    )


def write_no_exception_message(
    worksheet,
    message: str,
    output_column_count: int,
) -> None:
    if normalize_text(
        message
    ) == "":
        return

    last_column_number = max(
        output_column_count,
        1,
    )

    last_column_letter = get_column_letter(
        last_column_number
    )

    merge_range = (
        f"A2:{last_column_letter}2"
    )

    worksheet.merge_cells(
        merge_range
    )

    message_cell = worksheet[
        "A2"
    ]

    message_cell.value = message

    message_cell.font = Font(
        bold=True,
        color="1F1F1F",
    )

    message_cell.fill = PatternFill(
        fill_type="solid",
        fgColor="FFF2CC",
    )

    message_cell.alignment = Alignment(
        horizontal="left",
        vertical="top",
        wrap_text=True,
    )

    worksheet.row_dimensions[
        2
    ].height = 82

    message_cell.number_format = "@"

    worksheet.freeze_panes = "A2"


def write_gl06_output(
    output_dataframe: pd.DataFrame,
    context: dict,
):
    output_file = get_gl_output_file(
        context
    )

    print(
        f"Output workbook: {output_file}"
    )

    no_exception_message = normalize_text(
        output_dataframe.attrs.get(
            "no_exception_message",
            "",
        )
    )

    can_use_fast_writer = (
        not output_file.exists()
        and no_exception_message == ""
    )

    if can_use_fast_writer:
        fast_written = (
            write_single_sheet_workbook_fast(
                output_file,
                SHEET_NAME,
                output_dataframe,
                DATE_COLUMNS,
                AMOUNT_COLUMNS,
                INTEGER_COLUMNS,
            )
        )

        if fast_written:
            print(
                f"GL06 rows written: "
                f"{len(output_dataframe)}"
            )

            return output_file

    workbook = (
        open_or_create_gl_output_workbook(
            output_file
        )
    )

    worksheet = recreate_gl_sheet(
        workbook,
        SHEET_NAME,
    )

    write_dataframe_to_sheet(
        worksheet,
        output_dataframe,
    )

    apply_standard_gl_formatting(
        worksheet,
        output_dataframe,
        DATE_COLUMNS,
        AMOUNT_COLUMNS,
        INTEGER_COLUMNS,
    )

    if (
        output_dataframe.empty
        and no_exception_message != ""
    ):
        write_no_exception_message(
            worksheet=worksheet,
            message=no_exception_message,
            output_column_count=len(
                OUTPUT_COLUMNS
            ),
        )

        print(
            "GL06 no-exception explanation "
            "written to cell A2."
        )

    save_gl_output_workbook(
        workbook,
        output_file,
    )

    print(
        f"GL06 rows written: "
        f"{len(output_dataframe)}"
    )

    return output_file

def run_gl_006(context: dict):
    print_header(
        "Running GL_006 - Frequently Reversed General Journals"
    )

    bsis_dataframe = load_gl_bsis_data(context)
    bsas_dataframe = load_gl_bsas_data(context)
    master_dataframe = load_gl_master_data(context)
    fx_dataframe = load_gl_fx_rates_data(context)

    if bsis_dataframe.empty and bsas_dataframe.empty:
        raise FileNotFoundError(
            "GL06 requires BSIS or BSAS GL journal input files."
        )

    output_dataframe = (
        create_gl06_frequently_reversed_journals(
            bsis_dataframe,
            bsas_dataframe,
            master_dataframe,
            fx_dataframe,
            context,
        )
    )

    write_gl06_output(
        output_dataframe,
        context,
    )

    return output_dataframe

