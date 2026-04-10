from pathlib import Path
import pandas as pd
import win32com.client as win32


BASE_FOLDER = Path(r"C:\Users\rehan\Desktop\Seeking Alpha Daily")
INPUT_FOLDER = BASE_FOLDER / "INPUT_FOLDER"
OUTPUT_FOLDER = BASE_FOLDER / "OUTPUT_FOLDER"


def get_latest_excel(folder: Path) -> Path:
    files = list(folder.glob("*.xlsx")) + list(folder.glob("*.xlsm")) + list(folder.glob("*.xls"))

    if not files:
        raise FileNotFoundError(f"No Excel files found in {folder}")

    return max(files, key=lambda f: f.stat().st_mtime)


def load_excel_with_excel_app(file_path: Path) -> pd.DataFrame:
    excel = win32.Dispatch("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False

    workbook = None

    try:
        workbook = excel.Workbooks.Open(str(file_path))
        worksheet = workbook.Worksheets(1)
        used_range = worksheet.UsedRange.Value

        if not used_range:
            raise ValueError("Excel file appears to be empty.")

        rows = list(used_range)

        if len(rows) < 2:
            raise ValueError("Excel file does not contain enough rows.")

        header = list(rows[0])
        data = [list(row) for row in rows[1:]]

        df = pd.DataFrame(data, columns=header)
        return df

    finally:
        if workbook is not None:
            workbook.Close(False)
        excel.Quit()


def clean_sa_screen(df: pd.DataFrame) -> pd.DataFrame:
    df.columns = [str(col).strip() if col is not None else "" for col in df.columns]
    df = df.replace("-", pd.NA)

    if "Change %" in df.columns:
        df = df.drop(columns=["Change %"])

    for col in ["Symbol", "Company Name", "Country"]:
        if col in df.columns:
            df[col] = df[col].astype("string").str.strip()

    numeric_cols = [
        "Rank",
        "Price",
        "Market Cap",
        "SA Analyst Ratings",
        "Wall Street Ratings",
        "Quant Ranking",
        "Quant Rating",
        "Days At Quant Rating",
        "# SA Analysts Covering",
    ]

    for col in numeric_cols:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors="coerce")

    if "Price" not in df.columns:
        raise ValueError("Missing required column: Price")

    df = df[df["Price"] >= 1.00].copy()

    if "Symbol" in df.columns:
        df = df.dropna(subset=["Symbol"])
        df = df.drop_duplicates(subset="Symbol", keep="first")

    df = df.reset_index(drop=True)

    if "Rank" in df.columns:
        df["Rank"] = range(1, len(df) + 1)

    return df


def main():
    OUTPUT_FOLDER.mkdir(parents=True, exist_ok=True)

    latest_file = get_latest_excel(INPUT_FOLDER)
    print(f"Using latest file: {latest_file.name}")

    df = load_excel_with_excel_app(latest_file)
    cleaned_df = clean_sa_screen(df)

    output_file = OUTPUT_FOLDER / f"{latest_file.stem}_cleaned.xlsx"
    cleaned_df.to_excel(output_file, index=False, engine="openpyxl")

    print("Cleaning complete.")
    print(f"Input rows:  {len(df):,}")
    print(f"Output rows: {len(cleaned_df):,}")
    print(f"Saved to:    {output_file}")


if __name__ == "__main__":
    main()