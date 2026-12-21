# model/duetos_parser.py

from eda.parser import (
    normalize_name,
)


from eda.parser import (
    build_variable_mapping,
    resolve_metadata_variable,
)

def get_duetos_columns(ws):
    variable_col = None
    duetos_cols = {}
    inside_duetos = False

    for col in range(1, ws.max_column + 1):
        row1 = ws.cell(1, col).value
        row2 = ws.cell(2, col).value

        header1 = (
            str(row1).strip().lower()
            if row1 is not None
            else ""
        )

        header2 = (
            str(row2).strip()
            if row2 is not None
            else ""
        )

        # Find VARIABLE column
        if header2.lower() == "variable":
            variable_col = col

        # Start Due_tos_Volume section
        if header1 == "due_tos_volume":
            inside_duetos = True

        # Stop at the next section
        elif inside_duetos and header1:
            break

        # Capture period columns
        if inside_duetos and header2:
            if header2 in duetos_cols:
                raise ValueError(
                    f"Duplicate Due_tos_Volume period: {header2}"
                )

            duetos_cols[header2] = col

    if variable_col is None:
        raise ValueError(
            "Variable column not found in row 2."
        )

    if not duetos_cols:
        raise ValueError(
            "Due_tos_Volume columns not found."
        )

    return variable_col, duetos_cols


def build_duetos_results(
    model_wb,
    target_brand,
    competitor_brands,
    variables_df,
):

    ws = model_wb[
        "Model Result"
    ]

    variable_col, duetos_cols = (
        get_duetos_columns(ws)
    )

    variable_mapping = (
        build_variable_mapping(
            variables_df,
            report_column="model_report"
        )
    )

    all_brands = (
        [target_brand]
        + competitor_brands
    )

    results = {
        brand: {}
        for brand in all_brands
    }

    for row in range(
        3,
        ws.max_row + 1,
    ):

        predictor_variable = ws.cell(
            row,
            variable_col,
        ).value

        if predictor_variable is None:
            continue

        predictor_variable = (
            normalize_name(
                predictor_variable
            )
        )

        period_values = {}

        for (
            period_name,
            col
        ) in duetos_cols.items():

            period_values[
                period_name
            ] = (
                ws.cell(
                    row,
                    col,
                ).value
                or 0
            )


        for brand in all_brands:

            summary_variable = (
                resolve_metadata_variable(
                    predictor_variable=
                        predictor_variable,
                    brand=brand,
                    variable_mapping=
                        variable_mapping,
                )
            )

            if summary_variable is None:
                continue

            results[
                brand
            ][
                summary_variable
            ] = period_values.copy()

            break

    return results