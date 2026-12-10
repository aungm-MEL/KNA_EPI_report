"""
build_kna_clean.py
------------------
Reads  : KNA Child vaccination.xlsx  (same folder as this script)
Writes : KNA_clean.xlsx              (same folder)

Changes applied
---------------
  1. Keeps    ChNa  column.
  2. Adds     children_code column (= Reg_ + "_" + Site).
  3. Adds     Full Dose quarter columns for Q1 2025 – Q4 2026.
  4. Adds     completion_status_2023 column (annual formula, Jan–Dec 2023).

completion_status_2023 differences from quarterly formula
---------------------------------------------------------
  Age column         : M1A  (col AI = age when Measles1 was given)
                       NOT FSDA. The 2023 formula was written for a file where
                       column AI maps to M1A in the source data.
  Dose-in-year check : 2023-01-01 – 2023-12-21
  MAX boundary       : 2023-12-31  (different from dose-check end)
  1-5 age group      : M1A 12-59 months OR M1A == 111 (special age code)
----------------------------------------------------------
  "U1 Completed in Qx YYYY"  -> FSDA 0-11 months (0 is valid month age)
    AND BCG+Pe1-3+OPV1-3+MM1 all given (status 1/2/5)
    AND at least one dose date falls within the quarter AND status 2/5
    AND MAX(Pe3D, OP3D, MM1D) <= quarter end date

  "1-5 Completed in Qx YYYY" -> FSDA 12-59 months
    AND Pe1-3+OPV1-3+MM1 all given (status 1/2/5)
    AND at least one dose date falls within the quarter AND status 2/5
    AND MAX(Pe3D, OP3D, MM1D) <= quarter end date

  ""  -> all other cases

Quarter date boundaries
-----------------------
  Q1 2025 : 2024-12-21 – 2025-03-20
  Q2 2025 : 2025-03-21 – 2025-06-20
  Q3 2025 : 2025-06-21 – 2025-09-20
  Q4 2025 : 2025-09-21 – 2025-12-20
  Q1 2026 : 2025-12-21 – 2026-03-20
  Q2 2026 : 2026-03-21 – 2026-06-20
  Q3 2026 : 2026-06-21 – 2026-09-20
  Q4 2026 : 2026-09-21 – 2026-12-20
"""

import os
import json
from pathlib import Path
import pandas as pd
from openpyxl.styles import PatternFill

VALID_STATUS  = {1, 2, 5}  # vaccine was given (any period)
PERIOD_STATUS = {2, 5}     # vaccine was given specifically in the measured period

# Quarter definitions: (output column name, start date, end date)
QUARTERS = [
  ("Full Dose in Q1 2024", pd.Timestamp("2023-12-21"), pd.Timestamp("2024-03-20")),
  ("Full Dose in Q2 2024", pd.Timestamp("2024-03-21"), pd.Timestamp("2024-06-20")),
  ("Full Dose in Q3 2024", pd.Timestamp("2024-06-21"), pd.Timestamp("2024-09-20")),
  ("Full Dose in Q4 2024", pd.Timestamp("2024-09-21"), pd.Timestamp("2024-12-20")),
  ("Full Dose in Q1 2025", pd.Timestamp("2024-12-21"), pd.Timestamp("2025-03-20")),
  ("Full Dose in Q2 2025", pd.Timestamp("2025-03-21"), pd.Timestamp("2025-06-20")),
  ("Full Dose in Q3 2025", pd.Timestamp("2025-06-21"), pd.Timestamp("2025-09-20")),
  ("Full Dose in Q4 2025", pd.Timestamp("2025-09-21"), pd.Timestamp("2025-12-20")),
  ("Full Dose in Q1 2026", pd.Timestamp("2025-12-21"), pd.Timestamp("2026-03-20")),
  ("Full Dose in Q2 2026", pd.Timestamp("2026-03-21"), pd.Timestamp("2026-06-20")),
  ("Full Dose in Q3 2026", pd.Timestamp("2026-06-21"), pd.Timestamp("2026-09-20")),
  ("Full Dose in Q4 2026", pd.Timestamp("2026-09-21"), pd.Timestamp("2026-12-20")),
]


def _status_ok(val) -> bool:
  """True if the status value indicates the vaccine was given."""
  try:
    if isinstance(val, str):
      val = val.strip()
    return int(float(val)) in VALID_STATUS
  except (TypeError, ValueError):
    return False


def _in_period(date_val, status_val, start: pd.Timestamp, end: pd.Timestamp) -> bool:
  """True if the dose date falls within [start, end] AND status is 2 or 5."""
  try:
    if pd.isna(date_val) or pd.isna(status_val):
      return False
    if isinstance(status_val, str):
      status_val = status_val.strip()
    status_num = int(float(status_val))

    # Handle Excel serial dates if present as numbers.
    if isinstance(date_val, (int, float)):
      dt = pd.Timestamp("1899-12-30") + pd.to_timedelta(float(date_val), unit="D")
    else:
      dt = pd.Timestamp(date_val)

    return start <= dt <= end and status_num in PERIOD_STATUS
  except (TypeError, ValueError):
    return False


def _max_date(*date_vals) -> pd.Timestamp:
  """Return the maximum of the given date values, ignoring NaT/NaN."""
  dates = []
  for d in date_vals:
    try:
      if pd.notna(d):
        dates.append(pd.Timestamp(d))
    except (TypeError, ValueError):
      pass
  return max(dates) if dates else pd.NaT


def _to_timestamp(value):
  """Convert mixed Excel date representations into Timestamp; return NaT when invalid."""
  try:
    if pd.isna(value):
      return pd.NaT
    if isinstance(value, (int, float)):
      return pd.Timestamp("1899-12-30") + pd.to_timedelta(float(value), unit="D")
    return pd.Timestamp(value)
  except (TypeError, ValueError):
    return pd.NaT


def _fmt_ts(value):
  ts = _to_timestamp(value)
  if pd.isna(ts):
    return None
  return ts.strftime("%Y-%m-%d")


def _datedif_months(dob_val, fsd_val):
  """Replicate Excel DATEDIF(...,"M") completed-month behavior."""
  dob_ts = _to_timestamp(dob_val)
  fsd_ts = _to_timestamp(fsd_val)
  if pd.isna(dob_ts) or pd.isna(fsd_ts):
    return pd.NA
  if fsd_ts < dob_ts:
    return pd.NA

  months = (fsd_ts.year - dob_ts.year) * 12 + (fsd_ts.month - dob_ts.month)
  if fsd_ts.day < dob_ts.day:
    months -= 1
  return months


def _derive_fsd_fsda(df: pd.DataFrame) -> pd.DataFrame:
  """Ensure FSD/FSDA exist. FSD=min dose date; FSDA=DATEDIF months between DOB and FSD."""
  out = df.copy()

  dose_cols = [
    "BCGD", "Pe1D", "Pe2D", "Pe3D", "OP1D", "OP2D", "OP3D", "MM1D", "MM2D",
    "JaED", "IP1D",
  ]
  available_dose_cols = [c for c in dose_cols if c in out.columns]

  fsd_missing_or_blank = ("FSD" not in out.columns)
  if not fsd_missing_or_blank:
    fsd_missing_or_blank = out["FSD"].isna().all() or (out["FSD"].astype(str).str.strip() == "").all()

  if fsd_missing_or_blank:
    if not available_dose_cols:
      raise ValueError(
        "Cannot derive FSD: no dose date columns were found in the child source file."
      )
    print(f"Deriving FSD from earliest dose date across: {available_dose_cols}")
    dose_ts = out[available_dose_cols].apply(lambda col: col.map(_to_timestamp))
    out["FSD"] = dose_ts.min(axis=1, skipna=True)

  fsda_missing_or_blank = ("FSDA" not in out.columns)
  if not fsda_missing_or_blank:
    fsda_missing_or_blank = out["FSDA"].isna().all() or (out["FSDA"].astype(str).str.strip() == "").all()

  if fsda_missing_or_blank:
    dob_col = "DOB_" if "DOB_" in out.columns else ("DOB" if "DOB" in out.columns else None)
    if not dob_col:
      raise ValueError(
        "Cannot derive FSDA: neither DOB_ nor DOB exists in the child source file."
      )
    print(f"Deriving FSDA as completed months between {dob_col} and FSD")
    out["FSDA"] = out.apply(lambda r: _datedif_months(r.get(dob_col), r.get("FSD")), axis=1)

  return out


def _derive_dose_age_columns(df: pd.DataFrame) -> pd.DataFrame:
  """Derive dose-age columns using Excel-equivalent IF/ISBLANK/DATEDIF logic."""
  out = df.copy()
  dob_col = "DOB_" if "DOB_" in out.columns else ("DOB" if "DOB" in out.columns else None)
  if not dob_col:
    raise ValueError(
      "Cannot derive dose-age columns: neither DOB_ nor DOB exists in the child source file."
    )

  age_specs = {
    "BCA": ("BCGD", "BC_C"),
    "Pe1A": ("Pe1D", "PE1C"),
    "Pe2A": ("Pe2D", "PE2C"),
    "Pe3A": ("Pe3D", "PE3C"),
    "OP1A": ("OP1D", "OP1C"),
    "OP2A": ("OP2D", "OP2C"),
    "OP3A": ("OP3D", "OP3C"),
    "IPA": ("IP1D", "IP1C"),
    "M1A": ("MM1D", "MM1C"),
    "M2A": ("MM2D", "MM2C"),
    "JeA": ("JaED", "JaEC"),
  }

  def _status_num(val):
    try:
      if isinstance(val, str):
        val = val.strip()
      if pd.isna(val) or val == "":
        return None
      return int(float(val))
    except (TypeError, ValueError):
      return None

  def _calc_age_cell(row, date_col: str, code_col: str):
    dose_dt = _to_timestamp(row.get(date_col))
    code_num = _status_num(row.get(code_col))

    # IF(ISBLANK(date), IF(code=1,111, IF(code in {0,3,4},999,"")), DATEDIF(DOB,date,"M"))
    if pd.isna(dose_dt):
      if code_num == 1:
        return 111
      if code_num in {0, 3, 4}:
        return 999
      return pd.NA

    return _datedif_months(row.get(dob_col), dose_dt)

  for age_col, (date_col, code_col) in age_specs.items():
    if date_col not in out.columns or code_col not in out.columns:
      continue

    if age_col not in out.columns:
      out[age_col] = pd.NA

    calc_vals = out.apply(lambda r, d=date_col, c=code_col: _calc_age_cell(r, d, c), axis=1)
    empty_existing = out[age_col].isna() | (out[age_col].astype(str).str.strip() == "")
    out.loc[empty_existing, age_col] = calc_vals.loc[empty_existing]

  return out


def _dose_received(row, status_col: str, date_col: str) -> bool:
  return _status_ok(row.get(status_col)) or pd.notna(_to_timestamp(row.get(date_col)))


def run_child_verification(child_df: pd.DataFrame) -> tuple[pd.Series, dict, pd.Series]:
  """Run requested pre-clean checks and return (error_mask, report, verification_status)."""
  max_details = 1000
  report = {
    "summary": {},
    "issues": {
      "duplicate_child_codes": [],
      "dob_later_than_fsd": [],
      "dob_later_than_dose_date": [],
      "later_dose_earlier_date": [],
      "later_dose_without_primary": [],
    },
  }

  error_mask = pd.Series(False, index=child_df.index)
  issue_labels = {idx: [] for idx in child_df.index}
  code_col = "children_code" if "children_code" in child_df.columns else None

  # 1) Duplicate child codes.
  duplicate_mask = pd.Series(False, index=child_df.index)
  if code_col:
    duplicate_mask = (
      child_df[code_col].notna()
      & (child_df[code_col].astype(str).str.strip() != "")
      & child_df[code_col].duplicated(keep=False)
    )
    for idx in child_df.index[duplicate_mask][:max_details]:
      report["issues"]["duplicate_child_codes"].append(
        {
          "row": int(idx) + 2,
          "children_code": str(child_df.at[idx, code_col]),
        }
      )
  error_mask = error_mask | duplicate_mask
  for idx in child_df.index[duplicate_mask]:
    issue_labels[idx].append("Duplicate child code")

  # 2) DOB later than FSD.
  dob_col = "DOB_" if "DOB_" in child_df.columns else ("DOB" if "DOB" in child_df.columns else None)
  fsd_col = "FSD" if "FSD" in child_df.columns else None
  dob_fsd_mask = pd.Series(False, index=child_df.index)
  if dob_col and fsd_col:
    dob_ts = child_df[dob_col].apply(_to_timestamp)
    fsd_ts = child_df[fsd_col].apply(_to_timestamp)
    dob_fsd_mask = dob_ts.notna() & fsd_ts.notna() & (dob_ts > fsd_ts)
    for idx in child_df.index[dob_fsd_mask][:max_details]:
      report["issues"]["dob_later_than_fsd"].append(
        {
          "row": int(idx) + 2,
          "children_code": str(child_df.at[idx, code_col]) if code_col else None,
          "DOB": _fmt_ts(child_df.at[idx, dob_col]),
          "FSD": _fmt_ts(child_df.at[idx, fsd_col]),
        }
      )
  error_mask = error_mask | dob_fsd_mask
  for idx in child_df.index[dob_fsd_mask]:
    issue_labels[idx].append("DOB later than FSD")

  # 3) DOB later than any dose date.
  dose_date_cols = ["BCGD", "Pe1D", "Pe2D", "Pe3D", "OP1D", "OP2D", "OP3D", "MM1D", "MM2D"]
  dob_dose_mask = pd.Series(False, index=child_df.index)
  if dob_col:
    dob_ts = child_df[dob_col].apply(_to_timestamp)
    for idx in child_df.index:
      dob_val = dob_ts.at[idx]
      if pd.isna(dob_val):
        continue
      for dose_col in dose_date_cols:
        if dose_col not in child_df.columns:
          continue
        dose_ts = _to_timestamp(child_df.at[idx, dose_col])
        if pd.notna(dose_ts) and dob_val > dose_ts:
          dob_dose_mask.at[idx] = True
          if len(report["issues"]["dob_later_than_dose_date"]) < max_details:
            report["issues"]["dob_later_than_dose_date"].append(
              {
                "row": int(idx) + 2,
                "children_code": str(child_df.at[idx, code_col]) if code_col else None,
                "DOB": dob_val.strftime("%Y-%m-%d"),
                "dose_column": dose_col,
                "dose_date": dose_ts.strftime("%Y-%m-%d"),
              }
            )
  error_mask = error_mask | dob_dose_mask
  for idx in child_df.index[dob_dose_mask]:
    issue_labels[idx].append("DOB later than dose date")

  # 4a) Later dose date earlier than previous dose date.
  sequence_pairs = [
    ("Pe1D", "Pe2D", "Penta2 earlier than Penta1"),
    ("Pe2D", "Pe3D", "Penta3 earlier than Penta2"),
    ("Pe1D", "Pe3D", "Penta3 earlier than Penta1"),
    ("OP1D", "OP2D", "OPV2 earlier than OPV1"),
    ("OP2D", "OP3D", "OPV3 earlier than OPV2"),
    ("OP1D", "OP3D", "OPV3 earlier than OPV1"),
    ("MM1D", "MM2D", "MMR2 earlier than MMR1"),
  ]
  sequence_mask = pd.Series(False, index=child_df.index)
  for idx in child_df.index:
    for first_col, later_col, issue in sequence_pairs:
      if first_col not in child_df.columns or later_col not in child_df.columns:
        continue
      first_ts = _to_timestamp(child_df.at[idx, first_col])
      later_ts = _to_timestamp(child_df.at[idx, later_col])
      if pd.notna(first_ts) and pd.notna(later_ts) and later_ts < first_ts:
        sequence_mask.at[idx] = True
        if len(report["issues"]["later_dose_earlier_date"]) < max_details:
          report["issues"]["later_dose_earlier_date"].append(
            {
              "row": int(idx) + 2,
              "children_code": str(child_df.at[idx, code_col]) if code_col else None,
              "issue": issue,
              "first_dose_date": first_ts.strftime("%Y-%m-%d"),
              "later_dose_date": later_ts.strftime("%Y-%m-%d"),
            }
          )
  error_mask = error_mask | sequence_mask
  for idx in child_df.index[sequence_mask]:
    issue_labels[idx].append("Later dose earlier than previous dose")

  # 4a-2) Interval between consecutive doses must be at least 28 days.
  # Negative gaps are already reported by check 4a.
  min_interval_days = 28
  interval_pairs = [
    ("Pe1D", "Pe2D", "Penta1-Penta2 interval < 28 days"),
    ("Pe2D", "Pe3D", "Penta2-Penta3 interval < 28 days"),
    ("OP1D", "OP2D", "OPV1-OPV2 interval < 28 days"),
    ("OP2D", "OP3D", "OPV2-OPV3 interval < 28 days"),
    ("MM1D", "MM2D", "MMR1-MMR2 interval < 28 days"),
  ]
  interval_mask = pd.Series(False, index=child_df.index)
  report["issues"]["dose_interval_under_28_days"] = []
  for idx in child_df.index:
    for first_col, later_col, issue in interval_pairs:
      if first_col not in child_df.columns or later_col not in child_df.columns:
        continue
      first_ts = _to_timestamp(child_df.at[idx, first_col])
      later_ts = _to_timestamp(child_df.at[idx, later_col])
      if pd.isna(first_ts) or pd.isna(later_ts):
        continue
      gap = (later_ts - first_ts).days
      if 0 <= gap < min_interval_days:
        interval_mask.at[idx] = True
        issue_labels[idx].append(issue)
        if len(report["issues"]["dose_interval_under_28_days"]) < max_details:
          report["issues"]["dose_interval_under_28_days"].append(
            {
              "row": int(idx) + 2,
              "children_code": str(child_df.at[idx, code_col]) if code_col else None,
              "issue": issue,
              "first_dose_date": first_ts.strftime("%Y-%m-%d"),
              "later_dose_date": later_ts.strftime("%Y-%m-%d"),
              "days_between": int(gap),
            }
          )
  error_mask = error_mask | interval_mask

  # 4b) Primary dose not received but later dose received.
  missing_primary_mask = pd.Series(False, index=child_df.index)
  dependency_checks = [
    ("PE1C", "Pe1D", "PE2C", "Pe2D", "Penta2 received without Penta1"),
    ("PE2C", "Pe2D", "PE3C", "Pe3D", "Penta3 received without Penta2"),
    ("OP1C", "OP1D", "OP2C", "OP2D", "OPV2 received without OPV1"),
    ("OP2C", "OP2D", "OP3C", "OP3D", "OPV3 received without OPV2"),
    ("MM1C", "MM1D", "MM2C", "MM2D", "MMR2 received without MMR1"),
  ]
  for idx in child_df.index:
    row = child_df.loc[idx]
    for pri_stat, pri_date, later_stat, later_date, issue in dependency_checks:
      if not ({pri_stat, pri_date, later_stat, later_date} <= set(child_df.columns)):
        continue
      primary_received = _dose_received(row, pri_stat, pri_date)
      later_received = _dose_received(row, later_stat, later_date)
      if (not primary_received) and later_received:
        missing_primary_mask.at[idx] = True
        if len(report["issues"]["later_dose_without_primary"]) < max_details:
          report["issues"]["later_dose_without_primary"].append(
            {
              "row": int(idx) + 2,
              "children_code": str(child_df.at[idx, code_col]) if code_col else None,
              "issue": issue,
            }
          )
  error_mask = error_mask | missing_primary_mask
  for idx in child_df.index[missing_primary_mask]:
    issue_labels[idx].append("Later dose received without primary dose")

  report["summary"] = {
    "child_rows": int(len(child_df)),
    "duplicate_child_code_rows": int(duplicate_mask.sum()),
    "dob_later_than_fsd_rows": int(dob_fsd_mask.sum()),
    "dob_later_than_dose_rows": int(dob_dose_mask.sum()),
    "later_dose_earlier_date_rows": int(sequence_mask.sum()),
    "dose_interval_under_28_days_rows": int(interval_mask.sum()),
    "later_dose_without_primary_rows": int(missing_primary_mask.sum()),
    "child_rows_with_any_error": int(error_mask.sum()),
  }
  verification_status = pd.Series("OK", index=child_df.index, dtype="object")
  for idx, labels in issue_labels.items():
    if labels:
      # Keep unique labels while preserving check order.
      verification_status.at[idx] = " | ".join(list(dict.fromkeys(labels)))

  return error_mask, report, verification_status


def build_indicators_2025() -> "pd.DataFrame":
    """
    Build the 2025_indicators summary sheet.

    Structure: 30 rows (3 years × 10 indicators), 24 columns.
    Targets are taken from the pre-defined programme plan.
    Achievement counts (U1 Male/Female, 1-5 Male/Female) are left blank (NaN)
    and will be filled in a later stage.
    """
    INDICATORS = [
        "Penta3 under 1-yr-old",
        "MMR1 under 1-yr-old",
        "Penta1 under 5-yr-old",
        "Penta3 under 5-yr-old",
        "MMR1 under 5-yr-old",
        "MMR2 under 5-yr-old",
        "Full dose under 5-yr-old",
        "At least one dose under 5-yr-old",
        "Td ALOD",
        "Td Two Doses",
    ]

    # Quarterly targets [Q1, Q2, Q3, Q4] — None means no target set for that quarter
    TARGETS = {
        2024: {
            "Penta3 under 1-yr-old":           [2240 / 4] * 4,
            "MMR1 under 1-yr-old":             [2240 / 4] * 4,
            "Penta1 under 5-yr-old":           [4600 / 4] * 4,
            "Penta3 under 5-yr-old":           [3680 / 4] * 4,
            "MMR1 under 5-yr-old":             [3800 / 4] * 4,
            "MMR2 under 5-yr-old":             [3040 / 4] * 4,
            "Full dose under 5-yr-old":        [4000 / 4] * 4,
            "At least one dose under 5-yr-old":[10000 / 4] * 4,
            "Td ALOD":                         [3000 / 4] * 4,
            "Td Two Doses":                    [None] * 4,
        },
        2025: {
            "Penta3 under 1-yr-old":           [3200 * 0.7 / 4] * 4,
            "MMR1 under 1-yr-old":             [2800 * 0.7 / 4] * 4,
            "Penta1 under 5-yr-old":           [8500 * 0.7 / 4] * 4,
            "Penta3 under 5-yr-old":           [6800 * 0.7 / 4] * 4,
            "MMR1 under 5-yr-old":             [7650 * 0.7 / 4] * 4,
            "MMR2 under 5-yr-old":             [6120 * 0.7 / 4] * 4,
            "Full dose under 5-yr-old":        [6025 * 0.7 / 4] * 4,
            "At least one dose under 5-yr-old":[14000 * 0.7 / 4] * 4,
            "Td ALOD":                         [4000 * 0.7 / 4] * 4,
            "Td Two Doses":                    [2725 * 0.7 / 4] * 4,
        },
        2026: {
            "Penta3 under 1-yr-old":           [1359 * 0.7 / 2] * 2 + [1700 * 0.7 / 2] * 2,
            "MMR1 under 1-yr-old":             [1062 * 0.7 / 2] * 2 + [1912 * 0.7 / 2] * 2,
            "Penta1 under 5-yr-old":           [3245 * 0.7 / 2] * 2 + [1089 * 0.7 / 2] * 2,
            "Penta3 under 5-yr-old":           [2921 * 0.7 / 2] * 2 + [980 * 0.7 / 2] * 2,
            "MMR1 under 5-yr-old":             [3123 * 0.7 / 2] * 2 + [786 * 0.7 / 2] * 2,
            "MMR2 under 5-yr-old":             [2811 * 0.7 / 2] * 2 + [707 * 0.7 / 2] * 2,
            "Full dose under 5-yr-old":        [4146 * 0.7 / 2] * 2 + [40 * 0.7 / 2] * 2,
            "At least one dose under 5-yr-old":[7276 * 0.7 / 2] * 2 + [1921 * 0.7 / 2] * 2,
            "Td ALOD":                         [2072 * 0.7 / 2] * 2 + [1928 * 0.7 / 2] * 2,
            "Td Two Doses":                    [1450 * 0.7 / 2] * 2 + [1550 * 0.7 / 2] * 2,
        },
    }

    rows = []
    for year in (2024, 2025, 2026):
        year_targets = TARGETS[year]
        for ind in INDICATORS:
            q = year_targets[ind]
            rows.append({
                "Period":        year,
                "Organization":  "KNA",
                "Project Name":  "REACH-KK",
                "indicator":     ind,
                "Q1 Target":     q[0],
                "Q1 U1 Male":    None,
                "Q1 U1 Female":  None,
                "Q1 1-5 Male":   None,
                "Q1 1-5 Female": None,
              "Q1 Total":      None,
                "Q2 Target":     q[1],
                "Q2 U1 Male":    None,
                "Q2 U1 Female":  None,
                "Q2 1-5 Male":   None,
                "Q2 1-5 Female": None,
              "Q2 Total":      None,
                "Q3 Target":     q[2],
                "Q3 U1 Male":    None,
                "Q3 U1 Female":  None,
                "Q3 1-5 Male":   None,
                "Q3 1-5 Female": None,
              "Q3 Total":      None,
                "Q4 Target":     q[3],
                "Q4 U1 Male":    None,
                "Q4 U1 Female":  None,
                "Q4 1-5 Male":   None,
                "Q4 1-5 Female": None,
              "Q4 Total":      None,
            })

    return pd.DataFrame(rows)


def full_dose_quarter(
    row,
    start: pd.Timestamp,
    end: pd.Timestamp,
    label: str,
    max_end: pd.Timestamp = None,
    extra_ages_15: frozenset = frozenset(),
    age_col: str = "FSDA",
) -> str:
  """
  Evaluate Full Dose completion for a given period.

  Parameters
  ----------
  start / end     : dose-in-period date window (inclusive).
  label           : text embedded in the result string.
  max_end         : upper bound for MAX(Pe3D, OP3D, MM1D) check.
                    Defaults to `end` when None.
  extra_ages_15   : additional age values (besides 12-59) that qualify
                    for the 1-5 age group (e.g. frozenset({111})).
  age_col         : column to use for the age check (default: FSDA).
                    Use 'M1A' for formulas written against column AI.
  """
  age = row[age_col]
  if pd.isna(age):
    return ""
  try:
    age = float(age)
  except (TypeError, ValueError):
    return ""

  # Match Excel: MAX(blank,blank,blank)=0 which is always <= any target date.
  _max_end = end if max_end is None else max_end
  max_d    = _max_date(row["Pe3D"], row["OP3D"], row["MM1D"])
  max_ok   = pd.isna(max_d) or max_d <= _max_end

  # Condition 1: U1 (FSDA 0-11 months; 0 is valid month age)
  if 0 <= age <= 11:
    status_u1 = (
      _status_ok(row["BC_C"]) and _status_ok(row["PE1C"]) and
      _status_ok(row["PE2C"]) and _status_ok(row["PE3C"]) and
      _status_ok(row["OP1C"]) and _status_ok(row["OP2C"]) and
      _status_ok(row["OP3C"]) and _status_ok(row["MM1C"])
    )
    any_period_u1 = (
      _in_period(row["BCGD"], row["BC_C"], start, end) or
      _in_period(row["Pe1D"], row["PE1C"], start, end) or
      _in_period(row["Pe2D"], row["PE2C"], start, end) or
      _in_period(row["Pe3D"], row["PE3C"], start, end) or
      _in_period(row["OP1D"], row["OP1C"], start, end) or
      _in_period(row["OP2D"], row["OP2C"], start, end) or
      _in_period(row["OP3D"], row["OP3C"], start, end) or
      _in_period(row["MM1D"], row["MM1C"], start, end) or
      _in_period(row["MM2D"], row["MM2C"], start, end)
    )
    if status_u1 and any_period_u1 and max_ok:
      return f"U1 Completed in {label}"

  # Condition 2: 1-5 years (FSDA 12-59 months, or any extra_ages_15 code)
  elif (11 < age <= 59) or (age in extra_ages_15):
    status_15 = (
      _status_ok(row["PE1C"]) and _status_ok(row["PE2C"]) and
      _status_ok(row["PE3C"]) and _status_ok(row["OP1C"]) and
      _status_ok(row["OP2C"]) and _status_ok(row["OP3C"]) and
      _status_ok(row["MM1C"])
    )
    any_period_15 = (
      _in_period(row["Pe1D"], row["PE1C"], start, end) or
      _in_period(row["Pe2D"], row["PE2C"], start, end) or
      _in_period(row["Pe3D"], row["PE3C"], start, end) or
      _in_period(row["OP1D"], row["OP1C"], start, end) or
      _in_period(row["OP2D"], row["OP2C"], start, end) or
      _in_period(row["OP3D"], row["OP3C"], start, end) or
      _in_period(row["MM1D"], row["MM1C"], start, end) or
      _in_period(row["MM2D"], row["MM2C"], start, end)
    )
    if status_15 and any_period_15 and max_ok:
      return f"1-5 Completed in {label}"

  return ""

# ── Paths ──────────────────────────────────────────────────────────────────────
BASE_DIR = Path(__file__).resolve().parent


def _path_from_env(env_name: str, default_path: Path) -> Path:
  raw = os.getenv(env_name, "").strip()
  if not raw:
    return default_path
  return Path(raw).expanduser().resolve()


SRC    = _path_from_env("KNA_CHILD_SRC", BASE_DIR / "KNA Child vaccination.xlsx")
TD_SRC = _path_from_env("KNA_TD_SRC", BASE_DIR / "KNA Td Vaccination.xlsx")
DST    = _path_from_env("KNA_CLEAN_DST", BASE_DIR / "KNA_clean.xlsx")
VERIFY_REPORT_PATH = _path_from_env("KNA_VERIFY_REPORT", DST.with_name("KNA_verification_report.json"))

# Fallback to current working directory when no env override is provided.
if not SRC.exists() and SRC.name == "KNA Child vaccination.xlsx":
  cwd_src = Path.cwd() / SRC.name
  if cwd_src.exists():
    SRC = cwd_src

if not TD_SRC.exists() and TD_SRC.name == "KNA Td Vaccination.xlsx":
  cwd_td = Path.cwd() / TD_SRC.name
  if cwd_td.exists():
    TD_SRC = cwd_td

if not SRC.exists():
  raise FileNotFoundError(f"Child source file not found: {SRC}")
if not TD_SRC.exists():
  raise FileNotFoundError(f"Td source file not found: {TD_SRC}")

DST.parent.mkdir(parents=True, exist_ok=True)

# ── Read ───────────────────────────────────────────────────────────────────────
print(f"Reading  : {SRC}")
df = pd.read_excel(SRC, engine="openpyxl")
print(f"  Rows   : {len(df)}")
print(f"  Columns: {len(df.columns)}")

df = _derive_fsd_fsda(df)
df = _derive_dose_age_columns(df)

print(f"Reading  : {TD_SRC} [AN Td]")
td_df = pd.read_excel(TD_SRC, sheet_name="AN Td", engine="openpyxl")
print(f"  Td rows   : {len(td_df)}")
print(f"  Td columns: {len(td_df.columns)}")

def _combine_pw_code_td(row, reg_col: str, site_col: str):
  reg = str(row[reg_col]).strip() if pd.notna(row[reg_col]) else ""
  site = str(row[site_col]).strip() if pd.notna(row[site_col]) else ""
  if reg and site:
    return f"{reg}_{site}"
  return reg or site or None


td_reg_col = None
for candidate in ["Reg_", "Regn", "Reg", "Reg No", "RegNo"]:
  if candidate in td_df.columns:
    td_reg_col = candidate
    break

td_site_col = "Site" if "Site" in td_df.columns else None

if td_reg_col and td_site_col:
  print(f"Building 'pw_code' from {td_reg_col} + {td_site_col}...")
  td_df["pw_code"] = td_df.apply(lambda r: _combine_pw_code_td(r, td_reg_col, td_site_col), axis=1)

  # Insert pw_code right after site column for readability.
  site_pos_td = td_df.columns.get_loc(td_site_col)
  td_cols = td_df.columns.tolist()
  td_cols.remove("pw_code")
  td_cols.insert(site_pos_td + 1, "pw_code")
  td_df = td_df[td_cols]

td_code_col = "pw_code" if "pw_code" in td_df.columns else None
if td_code_col is None:
  for candidate in ["PW_code"]:
    if candidate in td_df.columns:
      td_code_col = candidate
      break

if td_code_col is None:
  print("pw_code duplicate highlight skipped: pw_code/PW_code column not found in Td sheet.")
  td_dup_mask = pd.Series(False, index=td_df.index)
else:
  td_dup_mask = (
    td_df[td_code_col].notna()
    & (td_df[td_code_col].astype(str).str.strip() != "")
    & td_df[td_code_col].duplicated(keep=False)
  )
  print(f"{td_code_col} duplicates: {int(td_dup_mask.sum())}")

td_dup_rows = []
if td_code_col is not None:
  for idx in td_df.index[td_dup_mask][:1000]:
    td_dup_rows.append({
      "row": int(idx) + 2,
      "pw_code": str(td_df.at[idx, td_code_col]),
    })

# ── Validate required columns ──────────────────────────────────────────────────
required = [
  "Reg_", "Site", "FSDA", "M1A",
  "BCGD", "BC_C",
  "Pe1D", "PE1C", "Pe2D", "PE2C", "Pe3D", "PE3C",
  "OP1D", "OP1C", "OP2D", "OP2C", "OP3D", "OP3C",
  "MM1D", "MM1C", "MM2D", "MM2C",
]
missing  = [c for c in required if c not in df.columns]
if missing:
    raise ValueError(f"Required columns not found in source file: {missing}\n"
                     f"Available columns: {df.columns.tolist()}")

# ── Build children_code (Reg_ + Site) ────────────────────────────────────────
def _combine_children_code(row):
  reg = str(row["Reg_"]).strip() if pd.notna(row["Reg_"]) else ""
  site = str(row["Site"]).strip() if pd.notna(row["Site"]) else ""
  if reg and site:
    return f"{reg}_{site}"
  return reg or site or None


df["children_code"] = df.apply(_combine_children_code, axis=1)

# Insert children_code right after Site for readability.
site_pos = df.columns.get_loc("Site")
cols = df.columns.tolist()
cols.remove("children_code")
cols.insert(site_pos + 1, "children_code")
df = df[cols]

dup_mask = (
  df["children_code"].notna()
  & (df["children_code"].astype(str).str.strip() != "")
  & df["children_code"].duplicated(keep=False)
)
print(f"children_code duplicates: {int(dup_mask.sum())}")

# ── Pre-clean verification ────────────────────────────────────────────────────
print("\nRunning verification checks before cleaning...")
child_error_mask, verification_report, child_verification_status = run_child_verification(df)
verification_report["summary"]["td_rows"] = int(len(td_df))
verification_report["summary"]["duplicate_pw_code_rows"] = int(td_dup_mask.sum())
verification_report["issues"]["duplicate_pw_codes"] = td_dup_rows
verification_report["summary"]["total_issue_rows"] = (
  int(verification_report["summary"]["child_rows_with_any_error"])
  + int(verification_report["summary"]["duplicate_pw_code_rows"])
)

df["verification_status"] = child_verification_status

td_verification_status = pd.Series("OK", index=td_df.index, dtype="object")
for idx in td_df.index[td_dup_mask]:
  td_verification_status.at[idx] = "Duplicate pw_code"
td_df["verification_status"] = td_verification_status

print("Verification summary:")
for k, v in verification_report["summary"].items():
  print(f"  {k}: {v}")

VERIFY_REPORT_PATH.parent.mkdir(parents=True, exist_ok=True)
with open(VERIFY_REPORT_PATH, "w", encoding="utf-8") as f:
  json.dump(verification_report, f, indent=2, ensure_ascii=False)
print(f"Verification report saved: {VERIFY_REPORT_PATH}")

# -- Add Full Dose columns for 2025 and 2026 quarters only ---------------------
for col_name, q_start, q_end in QUARTERS:
    # Only add quarterly columns for 2025 and 2026
    if q_start >= pd.Timestamp("2024-12-21"):
        print(f"\nCalculating '{col_name}'...")
        q_label = col_name.replace("Full Dose in ", "")
        df[col_name] = df.apply(
            lambda r, s=q_start, e=q_end, l=q_label: full_dose_quarter(r, s, e, l),
            axis=1,
        )
        counts = df[col_name].value_counts(dropna=False)
        print(counts.to_string())

# -- Add completion_status_2023 ------------------------------------------------
# Dose-in-year window : 2023-01-01 – 2023-12-21
# MAX boundary        : 2023-12-31  (different from dose-check end)
# Extra 1-5 age code  : FSDA == 111
print("\nCalculating 'completion_status_2023'...")
df["completion_status_2023"] = df.apply(
    lambda r: full_dose_quarter(
        r,
        start=pd.Timestamp("2023-01-01"),
        end=pd.Timestamp("2023-12-21"),
        label="2023",
        max_end=pd.Timestamp("2023-12-31"),
        extra_ages_15=frozenset({111}),
        age_col="M1A",  # Excel col AI = M1A in source data
    ),
    axis=1,
)
counts = df["completion_status_2023"].value_counts(dropna=False)
print(counts.to_string())

# -- Add completion_status_2024 (annual) --------------------------------------
# Dose-in-year window : 2024-01-01 - 2024-12-21
# MAX boundary        : 2024-12-31  (different from dose-check end)
# Extra 1-5 age code  : M1A == 111
print("\nCalculating 'completion_status_2024' (annual)...")
df["completion_status_2024"] = df.apply(
  lambda r: full_dose_quarter(
    r,
    start=pd.Timestamp("2024-01-01"),
    end=pd.Timestamp("2024-12-21"),
    label="2024",
    max_end=pd.Timestamp("2024-12-31"),
    extra_ages_15=frozenset({111}),
    age_col="M1A",  # Excel col AI = M1A in source data
  ),
  axis=1,
)
counts = df["completion_status_2024"].value_counts(dropna=False)
print(counts.to_string())

# -- Add completion_status_2024_Q1 to Q4 (quarterlies, same formula as annual) --
quarterly_2024 = [
  ("completion_status_2024_Q1", pd.Timestamp("2023-12-21"), pd.Timestamp("2024-03-20"), "Q1 2024"),
  ("completion_status_2024_Q2", pd.Timestamp("2024-03-21"), pd.Timestamp("2024-06-20"), "Q2 2024"),
  ("completion_status_2024_Q3", pd.Timestamp("2024-06-21"), pd.Timestamp("2024-09-20"), "Q3 2024"),
  ("completion_status_2024_Q4", pd.Timestamp("2024-09-21"), pd.Timestamp("2024-12-20"), "Q4 2024"),
]
for col, q_start, q_end, q_label in quarterly_2024:
  print(f"\nCalculating '{col}'...")
  df[col] = df.apply(
    lambda r, s=q_start, e=q_end, l=q_label: full_dose_quarter(
      r,
      start=s,
      end=e,
      label=l,
      max_end=pd.Timestamp("2024-12-31"),
      extra_ages_15=frozenset({111}),
      age_col="M1A",
    ),
    axis=1,
  )
  counts = df[col].value_counts(dropna=False)
  print(counts.to_string())

def build_td_alod() -> "pd.DataFrame":
    """
    Td_alod sheet: annual Td ALOD target + achievement (blank).
    3 data rows (2024, 2025, 2026).
    """
    rows = [
        {"Period": 2024, "Organization": "KNA", "Project Name": "REACH-KK",
         "Indicators": "Td ALOD", "Annual Target": None, "Annual Achievement": None},
        {"Period": 2025, "Organization": "KNA", "Project Name": "REACH-KK",
         "Indicators": "Td ALOD", "Annual Target": 2666.0, "Annual Achievement": None},
        {"Period": 2026, "Organization": "KNA", "Project Name": "REACH-KK",
         "Indicators": "Td ALOD", "Annual Target": 5800 / 3, "Annual Achievement": None},
    ]
    return pd.DataFrame(rows)


def build_alod_cummu() -> "pd.DataFrame":
    """
    ALOD_cummu sheet: annual At-least-one-dose target + gender/age breakdown (blank).
    3 data rows (2024, 2025, 2026).
    """
    rows = [
        {"Period": 2024, "Organization": "KNA", "Project Name": "REACH-KK",
         "indicator": "At least one dose under 5-yr-old",
         "Annual Target": 9000.0,
         "Annual U1 Male": None, "Annaul U1 Female": None,
         "Annual 1-5 Male": None, "Annual 1-5 Female": None},
        {"Period": 2025, "Organization": "KNA", "Project Name": "REACH-KK",
         "indicator": "At least one dose under 5-yr-old",
         "Annual Target": 9334.0,
         "Annual U1 Male": None, "Annaul U1 Female": None,
         "Annual 1-5 Male": None, "Annual 1-5 Female": None},
        {"Period": 2026, "Organization": "KNA", "Project Name": "REACH-KK",
         "indicator": "At least one dose under 5-yr-old",
         "Annual Target": 35144 / 3,
         "Annual U1 Male": None, "Annaul U1 Female": None,
         "Annual 1-5 Male": None, "Annual 1-5 Female": None},
    ]
    return pd.DataFrame(rows)


def build_idp() -> "pd.DataFrame":
    """
    IDP sheet: quarterly IDP/non-IDP Male/Female breakdown (all blank achievements).
    3 data rows (2024, 2025, 2026). Indicator: Penta1 under 5-yr-old.
    """
    quarters = ["Q1", "Q2", "Q3", "Q4"]
    cols_order = ["Period", "Organization", "Project Name", "indicator"]
    for q in quarters:
        cols_order += [f"{q} IDP Male", f"{q} IDP Female",
                       f"{q} non-IDP Male", f"{q} non-IDP Female"]

    rows = []
    for year in (2024, 2025, 2026):
        row = {"Period": year, "Organization": "KNA", "Project Name": "REACH_KK",
               "indicator": "Penta1 under 5-yr-old"}
        for q in quarters:
            for col in [f"{q} IDP Male", f"{q} IDP Female",
                        f"{q} non-IDP Male", f"{q} non-IDP Female"]:
                row[col] = None
        rows.append(row)
    return pd.DataFrame(rows, columns=cols_order)


def build_td2_indicator() -> "pd.DataFrame":
    """
    Td2_indicator sheet: quarterly Td Two Doses target + achievement (blank).
    4 data rows (2023, 2024, 2025, 2026).
    2025: Q1-Q4 target = 2725 * 0.7 / 4 each.
    2026: Q1-Q2 target = 1450 * 0.7 / 2; Q3-Q4 = 1550 * 0.7 / 2.
    """
    rows = [
        {"Period": 2023, "Organization": "KNA", "Project Name": "REACH-KK",
         "Indicators": "Td Two Doses",
         "Q1 Target": None, "Q1 Achievement": None,
         "Q2 Target": None, "Q2 Achievement": None,
         "Q3 Target": None, "Q3 Achievement": None,
         "Q4 Target": None, "Q4 Achievement": None},
        {"Period": 2024, "Organization": "KNA", "Project Name": "REACH-KK",
         "Indicators": "Td Two Doses",
         "Q1 Target": None, "Q1 Achievement": None,
         "Q2 Target": None, "Q2 Achievement": None,
         "Q3 Target": None, "Q3 Achievement": None,
         "Q4 Target": None, "Q4 Achievement": None},
        {"Period": 2025, "Organization": "KNA", "Project Name": "REACH-KK",
         "Indicators": "Td Two Doses",
         "Q1 Target": 2725 * 0.7 / 4, "Q1 Achievement": None,
         "Q2 Target": 2725 * 0.7 / 4, "Q2 Achievement": None,
         "Q3 Target": 2725 * 0.7 / 4, "Q3 Achievement": None,
         "Q4 Target": 2725 * 0.7 / 4, "Q4 Achievement": None},
        {"Period": 2026, "Organization": "KNA", "Project Name": "REACH-KK",
         "Indicators": "Td Two Doses",
         "Q1 Target": 1450 * 0.7 / 2, "Q1 Achievement": None,
         "Q2 Target": 1450 * 0.7 / 2, "Q2 Achievement": None,
         "Q3 Target": 1550 * 0.7 / 2, "Q3 Achievement": None,
         "Q4 Target": 1550 * 0.7 / 2, "Q4 Achievement": None},
    ]
    return pd.DataFrame(rows)


# ── Write ──────────────────────────────────────────────────────────────────────
print(f"\nBuilding : 2025_indicators sheet...")
indicators_df = build_indicators_2025()
print(f"  Rows   : {len(indicators_df)}")

print(f"Building : Td_alod sheet...")
td_alod_df = build_td_alod()

print(f"Building : ALOD_cummu sheet...")
alod_cummu_df = build_alod_cummu()

print(f"Building : IDP sheet...")
idp_df = build_idp()

print(f"Building : Td2_indicator sheet...")
td2_df = build_td2_indicator()

print(f"\nWriting  : {DST}")
with pd.ExcelWriter(DST, engine="openpyxl") as writer:
  df.to_excel(writer, sheet_name="Child", index=False)
  td_df.to_excel(writer, sheet_name="Td", index=False)
  indicators_df.to_excel(writer, sheet_name="2025_indicators", index=False)
  td_alod_df.rename(columns={"Period": "Year"}).to_excel(writer, sheet_name="Td_alod", index=False)
  alod_cummu_df.rename(columns={"Period": "Year"}).to_excel(writer, sheet_name="ALOD_cummu", index=False)
  idp_df.rename(columns={"Period": "Year"}).to_excel(writer, sheet_name="IDP", index=False)
  td2_df.rename(columns={"Period": "Year"}).to_excel(writer, sheet_name="Td2_indicator", index=False)

  # Highlight children_code rows with any verification error on the Child sheet.
  child_ws = writer.book["Child"]
  yellow_fill = PatternFill(fill_type="solid", fgColor="FFFF00")
  red_fill = PatternFill(fill_type="solid", fgColor="FFC7CE")
  cc_col_idx = df.columns.get_loc("children_code") + 1  # openpyxl is 1-based

  for row_idx in df.index[child_error_mask]:
      child_ws.cell(row=int(row_idx) + 2, column=cc_col_idx).fill = red_fill

  # Highlight the later dose date cell in orange when the gap from the previous dose is < 28 days.
  orange_fill = PatternFill(fill_type="solid", fgColor="FFC000")
  for first_col, later_col in [("Pe1D", "Pe2D"), ("Pe2D", "Pe3D"), ("OP1D", "OP2D"),
                               ("OP2D", "OP3D"), ("MM1D", "MM2D")]:
      if first_col not in df.columns or later_col not in df.columns:
          continue
      later_idx = df.columns.get_loc(later_col) + 1
      for row_idx in df.index:
          f_ts = _to_timestamp(df.at[row_idx, first_col])
          l_ts = _to_timestamp(df.at[row_idx, later_col])
          if pd.notna(f_ts) and pd.notna(l_ts) and 0 <= (l_ts - f_ts).days < 28:
              child_ws.cell(row=int(row_idx) + 2, column=later_idx).fill = orange_fill

  # Highlight duplicate pw_code/PW_code values in yellow on the Td sheet.
  if td_code_col is not None:
      td_ws = writer.book["Td"]
      td_col_idx = td_df.columns.get_loc(td_code_col) + 1  # openpyxl is 1-based
      for row_idx in td_df.index[td_dup_mask]:
          td_ws.cell(row=int(row_idx) + 2, column=td_col_idx).fill = yellow_fill

print("Done.")
print(f"  Sheets written: Child, Td, 2025_indicators, Td_alod, ALOD_cummu, IDP, Td2_indicator")
print(f"  Child columns ({len(df.columns)}): {df.columns.tolist()}")
