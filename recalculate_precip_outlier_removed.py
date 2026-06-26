from pathlib import Path

import pandas as pd


PRECIP_THRESHOLD_MM = 20
START_YEAR = 2010
END_YEAR = 2025


def main() -> None:
    base = Path(__file__).resolve().parent
    input_path = base / (
        "\u0032\u0030\u0031\u0030\u5e74\u81f3\u0032\u0030\u0032\u0035\u5e74"
        "\u6570\u636e\u6c14\u8c61\u6570\u636e.xlsx"
    )
    old_result_path = base / (
        "\u0032\u0030\u0031\u0030-\u0032\u0030\u0032\u0035"
        "\u5404\u7701\u9010\u5e74\u6c14\u8c61\u5e73\u5747\u503c.xlsx"
    )
    output_path = base / (
        "\u0032\u0030\u0031\u0030-\u0032\u0030\u0032\u0035"
        "\u5404\u7701\u9010\u5e74\u6c14\u8c61\u5e73\u5747\u503c_"
        "\u964d\u6c34\u5254\u9664\u5f02\u5e38\u503c.xlsx"
    )

    df = pd.read_excel(input_path, engine="openpyxl")
    df.columns = (
        df.columns.astype(str)
        .str.strip()
        .str.replace("\n", "", regex=False)
        .str.replace("\r", "", regex=False)
    )

    province_col = df.columns[0]
    station_col = df.columns[2]
    year_col = df.columns[3]
    value_columns = list(df.columns[4:8])
    temp_columns = value_columns[:3]
    precip_col = value_columns[3]

    df[province_col] = df[province_col].astype(str).str.strip()
    df[year_col] = pd.to_numeric(df[year_col], errors="coerce")
    for column in value_columns:
        df[column] = pd.to_numeric(df[column], errors="coerce")

    province_order = (
        pd.read_excel(old_result_path, engine="openpyxl", usecols=[0])
        .iloc[:, 0]
        .dropna()
        .astype(str)
        .drop_duplicates()
        .tolist()
    )

    df = df[
        df[province_col].isin(province_order)
        & df[year_col].between(START_YEAR, END_YEAR)
    ].copy()
    df[year_col] = df[year_col].astype(int)

    precip_numeric = df[precip_col]
    df["_precip_valid"] = precip_numeric.where(
        precip_numeric.between(0, PRECIP_THRESHOLD_MM)
    )
    df["_precip_outlier"] = precip_numeric.notna() & df["_precip_valid"].isna()

    grouped = df.groupby([province_col, year_col], as_index=False)

    station_mean = grouped.agg(
        **{
            "\u7ad9\u70b9\u6570": (station_col, "nunique"),
            temp_columns[0]: (temp_columns[0], "mean"),
            temp_columns[1]: (temp_columns[1], "mean"),
            temp_columns[2]: (temp_columns[2], "mean"),
            precip_col: ("_precip_valid", "mean"),
        }
    )

    precip_summary = grouped.agg(
        **{
            "\u7ad9\u70b9\u6570": (station_col, "nunique"),
            "\u964d\u6c34\u6709\u6548\u503c\u6570": ("_precip_valid", "count"),
            "\u964d\u6c34\u5f02\u5e38\u503c\u6570": ("_precip_outlier", "sum"),
        }
    )
    precip_summary["\u5f02\u5e38\u5224\u5b9a\u9608\u503c"] = (
        f">{PRECIP_THRESHOLD_MM} mm"
    )

    full_index = pd.MultiIndex.from_product(
        [province_order, range(START_YEAR, END_YEAR + 1)],
        names=[province_col, year_col],
    ).to_frame(index=False)

    result = full_index.merge(station_mean, on=[province_col, year_col], how="left")
    result["\u7ad9\u70b9\u6570"] = result["\u7ad9\u70b9\u6570"].fillna(0).astype(int)
    result[value_columns] = result[value_columns].round(2)

    summary = full_index.merge(
        precip_summary, on=[province_col, year_col], how="left"
    )
    for column in ["\u7ad9\u70b9\u6570", "\u964d\u6c34\u6709\u6548\u503c\u6570", "\u964d\u6c34\u5f02\u5e38\u503c\u6570"]:
        summary[column] = summary[column].fillna(0).astype(int)
    summary["\u5f02\u5e38\u5224\u5b9a\u9608\u503c"] = summary[
        "\u5f02\u5e38\u5224\u5b9a\u9608\u503c"
    ].fillna(f">{PRECIP_THRESHOLD_MM} mm")

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        result.to_excel(
            writer,
            index=False,
            sheet_name="\u7701\u7ea7\u5e74\u5ea6\u5e73\u5747",
        )
        summary.to_excel(
            writer,
            index=False,
            sheet_name="\u964d\u6c34\u5254\u9664\u6c47\u603b",
        )

        for worksheet in writer.book.worksheets:
            worksheet.freeze_panes = "A2"
            worksheet.auto_filter.ref = worksheet.dimensions
            for column_cells in worksheet.columns:
                max_length = max(
                    len(str(cell.value)) if cell.value is not None else 0
                    for cell in column_cells
                )
                worksheet.column_dimensions[column_cells[0].column_letter].width = min(
                    max(max_length + 2, 10), 35
                )

    print(output_path)
    print(result.shape[0], summary["\u964d\u6c34\u5f02\u5e38\u503c\u6570"].sum())


if __name__ == "__main__":
    main()
