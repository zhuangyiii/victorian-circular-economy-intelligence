
from pathlib import Path
import pandas as pd

# Define the project directory.
ROOT = Path(__file__).resolve().parents[1]
RAW = ROOT / "data" / "raw"

# Explicitly select the correct release versions.
SOURCES = {
    "Council waste": {
        "file": "victorian-local-government-waste-data-release-notes-2025.03.xlsx",
        "sheet": "VLGAS v2025.03",
        "keys": ["financial_year", "council"],
    },
    "Statewide waste": {
        "file": "victorias-waste-performance-and-projection-model-release-notes-2025.02.xlsx",
        "sheet": "VWP&PM release notes v2025.02",
        "keys": [
            "Financial Year",
            "Material Type",
            "Material Name",
            "Source Sector",
        ],
    },
}


def profile_dataset(name, source):

    path = RAW / source["file"]

    print("\n" + "=" * 70)
    print(name.upper())
    print("=" * 70)

    with pd.ExcelFile(path, engine="openpyxl") as workbook:
        print("\nAvailable worksheets:")
        for sheet in workbook.sheet_names:
            print(f"  - {sheet}")

        df = pd.read_excel(
            workbook,
            sheet_name=source["sheet"]
        )

    print(f"\nSelected worksheet: {source['sheet']}")
    print(f"Rows: {df.shape[0]}")
    print(f"Columns: {df.shape[1]}")

    print("\nColumn names and data types:")
    print(df.dtypes.to_string())

    print("\nFirst five records:")
    print(df.head().to_string(index=False))

    print("\nExact duplicate rows:")
    print(df.duplicated().sum())

    print("\nDuplicate candidate keys:")
    print(df.duplicated(subset=source["keys"]).sum())

    # Missing-value summary.
    missing = pd.DataFrame({
        "missing_count": df.isna().sum(),
        "missing_percent": df.isna().mean() * 100,
    })

    missing = missing.sort_values(
        "missing_percent",
        ascending=False
    )

    print("\nMissing-value summary:")
    print(missing.round(2).to_string())

    # Check financial-year coverage.
    year_column = source["keys"][0]

    print("\nRecords by financial year:")
    print(
        df.groupby(year_column)
        .size()
        .to_string()
    )

    return df


def main():
    for name, source in SOURCES.items():
        profile_dataset(name, source)


if __name__ == "__main__":
    main()
