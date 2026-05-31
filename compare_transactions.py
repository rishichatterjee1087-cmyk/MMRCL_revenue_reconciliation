import argparse
import os
import re
from pathlib import Path

import pandas as pd


DEFAULT_BOOK1 = "Book1.xlsx"
DEFAULT_MQR = "MQR_General_Sale_Report_2026-05-11 (1).xlsx"
DEFAULT_BOOK1_ID_COLUMN = "ticket_no"
DEFAULT_MQR_ID_COLUMN = "Order ID"


def normalize_sql_name(name: str) -> str:
    name = re.sub(r"[^0-9a-zA-Z]+", "_", str(name).strip().lower())
    name = re.sub(r"_+", "_", name).strip("_")
    return name or "column"


def normalize_transaction_id(value) -> str:
    if pd.isna(value):
        return ""
    value = str(value).strip()
    if value.endswith(".0"):
        value = value[:-2]
    return value.upper()


def read_excel_file(path: str, sheet_name=0) -> pd.DataFrame:
    try:
        return pd.read_excel(path, sheet_name=sheet_name, dtype=str)
    except ImportError as exc:
        raise SystemExit(
            "Missing Excel dependency. Install it with:\n"
            "  python -m pip install openpyxl\n"
            "Then run this script again."
        ) from exc


def prepare_dataframe(df: pd.DataFrame, id_column: str, source_name: str) -> pd.DataFrame:
    if id_column not in df.columns:
        available = ", ".join(map(str, df.columns))
        raise SystemExit(
            f"Column '{id_column}' was not found in {source_name}.\n"
            f"Available columns are: {available}"
        )

    df = df.copy()
    df["transaction_id"] = df[id_column].map(normalize_transaction_id)
    df = df[df["transaction_id"] != ""]
    return df


def export_excel(common: pd.DataFrame, different: pd.DataFrame, output_dir: Path) -> None:
    output_dir.mkdir(parents=True, exist_ok=True)
    common_path = output_dir / "common_transactions.xlsx"
    different_path = output_dir / "different_transactions.xlsx"

    with pd.ExcelWriter(common_path, engine="openpyxl") as writer:
        common.to_excel(writer, sheet_name="Common", index=False)

    with pd.ExcelWriter(different_path, engine="openpyxl") as writer:
        different.to_excel(writer, sheet_name="Different", index=False)

    print(f"Common transactions saved to: {common_path}")
    print(f"Different transactions saved to: {different_path}")


def compare_with_pandas(book1: pd.DataFrame, mqr: pd.DataFrame):
    common = book1.merge(
        mqr,
        on="transaction_id",
        how="inner",
        suffixes=("_book1", "_mqr"),
    )

    different = book1.merge(
        mqr,
        on="transaction_id",
        how="outer",
        indicator=True,
        suffixes=("_book1", "_mqr"),
    )
    different = different[different["_merge"] != "both"].copy()

    return common, different


def compare_with_database(book1: pd.DataFrame, mqr: pd.DataFrame, database_url: str):
    try:
        from sqlalchemy import create_engine, text
    except ImportError as exc:
        raise SystemExit(
            "Missing database dependency. Install it with:\n"
            "  python -m pip install sqlalchemy psycopg2-binary\n"
            "For MySQL, install:\n"
            "  python -m pip install sqlalchemy pymysql"
        ) from exc

    engine = create_engine(database_url)

    book1_sql = book1.rename(columns={col: normalize_sql_name(col) for col in book1.columns})
    mqr_sql = mqr.rename(columns={col: normalize_sql_name(col) for col in mqr.columns})

    book1_sql.to_sql("book1_transactions", engine, if_exists="replace", index=False)
    mqr_sql.to_sql("mqr_transactions", engine, if_exists="replace", index=False)

    common_query = text(
        """
        SELECT *
        FROM book1_transactions b
        INNER JOIN mqr_transactions m
            ON b.transaction_id = m.transaction_id
        """
    )
    different_query = text(
        """
        SELECT *
        FROM book1_transactions b
        FULL OUTER JOIN mqr_transactions m
            ON b.transaction_id = m.transaction_id
        WHERE b.transaction_id IS NULL OR m.transaction_id IS NULL
        """
    )

    if database_url.startswith("mysql"):
        different_query = text(
            """
            SELECT *
            FROM book1_transactions b
            LEFT JOIN mqr_transactions m
                ON b.transaction_id = m.transaction_id
            WHERE m.transaction_id IS NULL
            UNION ALL
            SELECT *
            FROM book1_transactions b
            RIGHT JOIN mqr_transactions m
                ON b.transaction_id = m.transaction_id
            WHERE b.transaction_id IS NULL
            """
        )

    common = pd.read_sql(common_query, engine)
    different = pd.read_sql(different_query, engine)
    return common, different


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Find common and different transaction IDs between Book1 and MQR Excel files."
    )
    parser.add_argument("--book1", default=DEFAULT_BOOK1)
    parser.add_argument("--mqr", default=DEFAULT_MQR)
    parser.add_argument("--book1-id-column", default=DEFAULT_BOOK1_ID_COLUMN)
    parser.add_argument("--mqr-id-column", default=DEFAULT_MQR_ID_COLUMN)
    parser.add_argument("--book1-sheet", default=0)
    parser.add_argument("--mqr-sheet", default=0)
    parser.add_argument("--output-dir", default="transaction_comparison_output")
    parser.add_argument(
        "--database-url",
        default=os.getenv("DATABASE_URL"),
        help=(
            "Optional SQLAlchemy URL. Examples: "
            "postgresql+psycopg2://user:password@localhost:5432/dbname "
            "or mysql+pymysql://user:password@localhost:3306/dbname"
        ),
    )
    args = parser.parse_args()

    book1 = read_excel_file(args.book1, args.book1_sheet)
    mqr = read_excel_file(args.mqr, args.mqr_sheet)

    book1 = prepare_dataframe(book1, args.book1_id_column, args.book1)
    mqr = prepare_dataframe(mqr, args.mqr_id_column, args.mqr)

    if args.database_url:
        common, different = compare_with_database(book1, mqr, args.database_url)
    else:
        common, different = compare_with_pandas(book1, mqr)

    export_excel(common, different, Path(args.output_dir))
    print(f"Common rows: {len(common)}")
    print(f"Different rows: {len(different)}")


if __name__ == "__main__":
    main()
