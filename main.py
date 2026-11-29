"""
Python Data Cleaner & Automated Excel Reporter
==============================================
Ingests messy CSV/Excel sales or operations exports, normalizes schemas,
removes duplicates, flags data quality anomalies, and generates a formatted
multi-sheet Excel report.
"""

from __future__ import annotations

import argparse
import logging
from pathlib import Path

import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)s | %(message)s",
    datefmt="%H:%M:%S",
)
logger = logging.getLogger(__name__)


def load_dataset(input_path: Path) -> pd.DataFrame:
    """Load a CSV or Excel file into a DataFrame."""
    suffix = input_path.suffix.lower()
    if suffix == ".csv":
        return pd.read_csv(input_path, dtype=str)
    if suffix in {".xlsx", ".xls"}:
        return pd.read_excel(input_path, dtype=str)
    raise ValueError(f"Unsupported file format: {suffix}. Use .csv or .xlsx")


def normalize_columns(df: pd.DataFrame) -> pd.DataFrame:
    """Standardize column names to snake_case."""
    cleaned = df.copy()
    cleaned.columns = [
        col.strip().lower().replace(" ", "_").replace("-", "_")
        for col in cleaned.columns
    ]
    return cleaned


def clean_currency(series: pd.Series) -> pd.Series:
    """Convert currency strings like '$1,250.50' or '1250 USD' into floats."""
    stripped = (
        series.astype(str)
        .str.replace(r"[^0-9.\-]", "", regex=True)
        .replace({"": None, "nan": None, "None": None})
    )
    return pd.to_numeric(stripped, errors="coerce")


def clean_dataset(raw_df: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame, dict]:
    """Clean raw records, separate quality flags, and compute summary metrics."""
    df = normalize_columns(raw_df)
    total_raw_rows = len(df)

    # Trim whitespace from all string cells
    for col in df.select_dtypes(include="object").columns:
        df[col] = df[col].apply(lambda x: x.strip() if isinstance(x, str) else x)

    # Standardize email casing if present
    if "email" in df.columns:
        df["email"] = df["email"].str.lower()

    # Parse dates cleanly
    if "order_date" in df.columns:
        df["order_date"] = pd.to_datetime(
            df["order_date"], errors="coerce", format="mixed"
        ).dt.strftime("%Y-%m-%d")

    # Parse numeric amount
    if "amount" in df.columns:
        df["amount"] = clean_currency(df["amount"])

    # Remove exact duplicates
    deduped = df.drop_duplicates().copy()
    duplicates_removed = total_raw_rows - len(deduped)

    # Flag rows with missing critical values or invalid amounts
    flag_reasons: list[str] = []
    for _, row in deduped.iterrows():
        reasons = []
        if "customer_name" in deduped.columns and (
            pd.isna(row.get("customer_name")) or not str(row.get("customer_name")).strip()
        ):
            reasons.append("Missing customer_name")
        if "email" in deduped.columns and (
            pd.isna(row.get("email")) or "@" not in str(row.get("email"))
        ):
            reasons.append("Invalid or missing email")
        if "order_date" in deduped.columns and pd.isna(row.get("order_date")):
            reasons.append("Unparseable order_date")
        if "amount" in deduped.columns and (
            pd.isna(row.get("amount")) or float(row.get("amount")) <= 0
        ):
            reasons.append("Missing or non-positive amount")
        flag_reasons.append("; ".join(reasons))

    deduped["quality_flag"] = flag_reasons
    flagged_df = deduped[deduped["quality_flag"] != ""].copy()
    clean_df = deduped[deduped["quality_flag"] == ""].drop(columns=["quality_flag"]).copy()

    total_revenue = float(clean_df["amount"].sum()) if "amount" in clean_df.columns else 0.0
    avg_order = float(clean_df["amount"].mean()) if "amount" in clean_df.columns and len(clean_df) else 0.0

    metrics = {
        "Total Raw Rows": total_raw_rows,
        "Duplicates Removed": duplicates_removed,
        "Clean Valid Rows": len(clean_df),
        "Flagged Rows (Needs Review)": len(flagged_df),
        "Total Clean Revenue ($)": round(total_revenue, 2),
        "Average Order Value ($)": round(avg_order, 2),
    }
    return clean_df, flagged_df, metrics


def style_worksheet(ws, header_fill_hex: str = "065F46") -> None:
    """Apply clean header styling and auto-fit column widths."""
    header_fill = PatternFill(start_color=header_fill_hex, end_color=header_fill_hex, fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True, size=11)

    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="left", vertical="center")

    ws.freeze_panes = "A2"

    for col_idx, col in enumerate(ws.columns, start=1):
        max_len = max((len(str(c.value)) if c.value is not None else 0) for c in col)
        ws.column_dimensions[get_column_letter(col_idx)].width = min(max(max_len + 4, 14), 45)


def export_excel_report(
    clean_df: pd.DataFrame,
    flagged_df: pd.DataFrame,
    metrics: dict,
    output_path: Path,
) -> None:
    """Write cleaned data, summary KPIs, and flagged rows to a formatted Excel workbook."""
    output_path.parent.mkdir(parents=True, exist_ok=True)
    summary_df = pd.DataFrame(
        [{"Metric": k, "Value": v} for k, v in metrics.items()]
    )

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        summary_df.to_excel(writer, sheet_name="Summary_KPIs", index=False)
        clean_df.to_excel(writer, sheet_name="Cleaned_Data", index=False)
        flagged_df.to_excel(writer, sheet_name="Data_Quality_Flags", index=False)

        wb = writer.book
        style_worksheet(wb["Summary_KPIs"], header_fill_hex="0F172A")
        style_worksheet(wb["Cleaned_Data"], header_fill_hex="065F46")
        style_worksheet(wb["Data_Quality_Flags"], header_fill_hex="991B1B")


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Clean messy CSV/Excel files and generate an executive Excel report."
    )
    parser.add_argument(
        "--input", "-i",
        type=Path,
        default=Path("sample_data.csv"),
        help="Path to input .csv or .xlsx file (default: sample_data.csv)",
    )
    parser.add_argument(
        "--output", "-o",
        type=Path,
        default=Path("output/cleaned_report.xlsx"),
        help="Path for generated .xlsx report (default: output/cleaned_report.xlsx)",
    )
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    logger.info("Loading input file: %s", args.input)
    raw_df = load_dataset(args.input)

    clean_df, flagged_df, metrics = clean_dataset(raw_df)
    export_excel_report(clean_df, flagged_df, metrics, args.output)

    logger.info("Report generated successfully: %s", args.output)
    for key, val in metrics.items():
        logger.info("  - %s: %s", key, val)


if __name__ == "__main__":
    main()