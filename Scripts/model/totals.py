def add_total_metric_model(
    model_wb,
    results,
):
    """
    Add TOTAL metric from 'Model Summary by Type'.

    Logic:
    - Find the first two 'Aggregated' columns in row 2.
    - Extract periods between those columns.
    - TOTAL(period) = Row 4(period) + Row 5(period).
    - Apply TOTAL to every brand.
    """

    ws = model_wb["Model Summary by Type"]

    aggregated_cols = []

    # Find the first two Aggregated columns
    for col in range(1, ws.max_column + 1):
        header = ws.cell(2, col).value

        if header is None:
            continue

        header = str(header).strip().lower()

        if header == "aggregated":
            aggregated_cols.append(col)

            if len(aggregated_cols) == 2:
                break

    if len(aggregated_cols) < 2:
        raise ValueError(
            "Two 'Aggregated' columns must be present in row 2."
        )

    start_col = aggregated_cols[0] + 1
    end_col = aggregated_cols[1]

    # Extract periods dynamically
    period_cols = {}

    for col in range(start_col, end_col):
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

    # Calculate TOTAL for each period
    total_values = {}

    for period, col in period_cols.items():
        row4_value = ws.cell(4, col).value
        row5_value = ws.cell(5, col).value

        total_values[period] = (
            (0 if row4_value is None else row4_value)
            + (0 if row5_value is None else row5_value)
        )

    # Apply TOTAL to every brand
    for brand in results:
        results[brand]["TOTAL"] = total_values.copy()

    return results