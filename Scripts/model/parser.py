from eda.parser import (
    build_variable_mapping,
    resolve_metadata_variable,
)

def get_model_columns(ws):
    variable_col = None
    start_col = None
    end_col = None

    current_section = None

    for col in range(1, ws.max_column + 1):
        row1 = ws.cell(1, col).value
        row2 = ws.cell(2, col).value

        # Track section headers in row 1
        if row1 is not None:
            current_section = str(row1).strip().lower()

        header = (
            str(row2).strip().lower()
            if row2 is not None
            else ""
        )

        # Find VARIABLE column
        if header == "variable":
            variable_col = col

        # Find Aggregated under Volume
        elif (
            current_section == "volume"
            and header == "aggregated"
        ):
            start_col = col

        # Find Aggregated under Volume_Rollback
        elif (
            current_section == "volume_rollback"
            and header == "aggregated"
        ):
            end_col = col
            break

    if variable_col is None:
        raise ValueError(
            "Variable column not found in row 2."
        )

    if start_col is None:
        raise ValueError(
            "'Aggregated' column under 'Volume' not found."
        )

    if end_col is None:
        raise ValueError(
            "'Aggregated' column under 'Volume_Rollback' not found."
        )

    # Extract periods between the two Aggregated columns
    period_cols = {}

    for col in range(start_col + 1, end_col):
        period = ws.cell(2, col).value

        if period is None or not str(period).strip():
            raise ValueError(
                f"Missing period label in column {col}."
            )

        period = str(period).strip()

        if period in period_cols:
            raise ValueError(
                f"Duplicate period label: {period}"
            )

        period_cols[period] = col

    return variable_col, period_cols


def build_results(
    model_wb,
    variables_df,
    target_brand,
    competitor_brands,
):
    variable_mapping = build_variable_mapping(
        variables_df, report_column="model_report"
    )

    ws = model_wb["Model Result"]

    variable_col, period_cols = get_model_columns(ws)

    period_labels = list(period_cols.keys())

    all_brands = [
        target_brand,
        *competitor_brands,
    ]

    results = {
        brand: {
            variable: {
                period: 0
                for period in period_labels
            }
            for variable in variable_mapping.values()
        }
        for brand in all_brands
    }

    for row in range(3, ws.max_row + 1):
        predictor_variable = ws.cell(
            row,
            variable_col,
        ).value

        if predictor_variable is None:
            continue

        values = {
            period: (
                0
                if ws.cell(row, col).value is None
                else ws.cell(row, col).value
            )
            for period, col in period_cols.items()
        }

        for brand in all_brands:
            summary_variable = resolve_metadata_variable(
                predictor_variable=predictor_variable,
                brand=brand,
                variable_mapping=variable_mapping,
            )

            if summary_variable is None:
                continue

            results[brand][summary_variable] = values.copy()

    return results
