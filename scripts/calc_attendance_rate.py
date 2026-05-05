from __future__ import annotations

import argparse
import re
from pathlib import Path
from typing import Iterable

import pandas as pd


SESSION_COLUMN_PATTERN = re.compile(r"^\d+\uC8FC\uCC28\d+\uCC28\uC2DC$")
MAJOR_COLUMN = "\uD559\uACFC"
ATTENDANCE_RATE_COLUMN = "\uCD9C\uC11D\uB960"
ABSENCE_RATE_COLUMN = "absence_rate"
RISK_COLUMN = "F\uC704\uD5D8\uB3C4"

# Current workbook values and requested logical values are both supported.
VALUE_ALIASES = {
    "O": "O",
    "\u25CB": "O",
    "\u25B3": "\u25B3",
    "X": "X",
    "\uACB0\uC11D": "X",
    "NA": "NA",
    "\uBBF8\uACB0": "NA",
}


def find_session_columns(columns: Iterable[str]) -> list[str]:
    return [column for column in columns if SESSION_COLUMN_PATTERN.match(str(column))]


def normalize_attendance_value(value: object) -> str:
    if pd.isna(value):
        return "NA"
    return VALUE_ALIASES.get(str(value).strip(), str(value).strip())


def calculate_attendance_metrics(
    df: pd.DataFrame,
    session_columns: list[str] | None = None,
    attendance_rate_column: str = ATTENDANCE_RATE_COLUMN,
    absence_rate_column: str = ABSENCE_RATE_COLUMN,
    risk_column: str = RISK_COLUMN,
) -> pd.DataFrame:
    result = df.copy()

    if session_columns is None:
        session_columns = find_session_columns(result.columns)

    if not session_columns:
        raise ValueError("No session columns were found.")

    normalized = result[session_columns].applymap(normalize_attendance_value)

    o_count = normalized.eq("O").sum(axis=1)
    late_count = normalized.eq("\u25B3").sum(axis=1)
    x_count = normalized.eq("X").sum(axis=1)
    na_count = normalized.eq("NA").sum(axis=1)

    total_sessions = len(session_columns) - na_count

    late_to_absent = late_count // 3
    remaining_late = late_count % 3

    attended = o_count + remaining_late
    absent = x_count + late_to_absent

    attendance_rate = pd.Series(0.0, index=result.index)
    absence_rate = pd.Series(0.0, index=result.index)

    valid_mask = total_sessions > 0
    attendance_rate.loc[valid_mask] = (
        attended.loc[valid_mask] / total_sessions.loc[valid_mask]
    ).round(4)
    absence_rate.loc[valid_mask] = (
        absent.loc[valid_mask] / total_sessions.loc[valid_mask]
    ).round(4)

    risk_values = pd.Series("", index=result.index)
    risk_values.loc[absence_rate >= (1 / 3)] = "F\uC704\uD5D8"

    for column_name in [attendance_rate_column, absence_rate_column, risk_column]:
        if column_name in result.columns:
            result = result.drop(columns=[column_name])

    insert_at = result.columns.get_loc(MAJOR_COLUMN) + 1 if MAJOR_COLUMN in result.columns else len(result.columns)
    result.insert(insert_at, attendance_rate_column, attendance_rate)
    result.insert(insert_at + 1, risk_column, risk_values)
    result.insert(insert_at + 2, absence_rate_column, absence_rate)

    return result


def process_excel_file(
    input_path: str | Path,
    output_path: str | Path | None = None,
    sheet_name: str | int = 0,
) -> Path:
    input_path = Path(input_path)
    if output_path is None:
        output_path = input_path.with_name(f"{input_path.stem}_attendance_rate.xlsx")
    else:
        output_path = Path(output_path)

    df = pd.read_excel(input_path, sheet_name=sheet_name)
    result = calculate_attendance_metrics(df)
    result.to_excel(output_path, index=False)
    return output_path


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Calculate attendance and absence metrics for attendance workbook.")
    parser.add_argument("input_path", help="Input xlsx path")
    parser.add_argument(
        "--output-path",
        help="Optional output xlsx path. Default: <input>_attendance_rate.xlsx",
    )
    parser.add_argument(
        "--sheet-name",
        default=0,
        help="Sheet name or zero-based sheet index. Default: 0",
    )
    args = parser.parse_args()

    sheet_name: str | int
    if isinstance(args.sheet_name, str) and args.sheet_name.isdigit():
        sheet_name = int(args.sheet_name)
    else:
        sheet_name = args.sheet_name

    saved_path = process_excel_file(
        input_path=args.input_path,
        output_path=args.output_path,
        sheet_name=sheet_name,
    )
    print(saved_path)
