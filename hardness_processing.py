"""
hardness_processing.py
======================
Standalone script for processing Qness hardness data.
Run directly from the terminal — no web interface needed.

Sections:
  1. Configuration
  2. Data loading
  3. Calculations  (CHD, surface / core hardness, statistics)
  4. Output        (Excel report, optional charts)
  5. Main
"""

import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from datetime import date

# =============================================================================
# 1. CONFIGURATION
# =============================================================================

CONFIG = {
    "input_file":    Path("data/qness_output.xlsx"),
    "output_file":   Path("results/report.xlsx"),
    "CHD_threshold": 550,   # HV value that defines the hardened/core boundary

    # Set to False to skip a location
    "locations": {
        "representative_bar": True,
        "tip":                True,
        "right_flank":        True,
        "right_root":         True,
        "left_flank":         True,
        "left_root":          True,
        "cone":               False,
    },
}

# Qness export: column index → internal name (files have no header row)
# Adjust these indices if your Qness export uses a different column order.
COLUMN_INDEX = {
    "depth":      3,   # Distance from edge (mm)
    "hardness":   1,   # Hardness (HV)
    "sequence":   0,   # Sequence / indent number
}

# Sheet names in your Qness export file.
# Adjust these to match the actual tab names in your file.
SHEET_NAMES = {
    "representative_bar": "Representative Test Bar",
    "tip":                "Tip",
    "right_flank":        "Right Flank",
    "right_root":         "Right Root",
    "left_flank":         "Left Flank",
    "left_root":          "Left Root",
    "cone":               "Cone",
}


# =============================================================================
# 2. DATA LOADING
# =============================================================================

def load_sheet(file: Path, sheet_name: str) -> pd.DataFrame:
    """
    Load one measurement sheet from a Qness export file.

    The file has no column headers, so we read raw and rename by index.
    Scans for the first row where the sequence column equals 1 to find the
    data start; drops everything above it.
    """
    df_raw = pd.read_excel(file, sheet_name=sheet_name, header=None)

    # Find the first row where sequence number == 1
    start = None
    for i, row in df_raw.iterrows():
        try:
            if float(row.iloc[COLUMN_INDEX["sequence"]]) == 1.0:
                start = i
                break
        except (TypeError, ValueError):
            continue

    if start is None:
        raise ValueError(f"Could not find data start in sheet '{sheet_name}'.")

    df = df_raw.iloc[start:].reset_index(drop=True)

    # Rename relevant columns
    df = df.rename(columns={
        df.columns[COLUMN_INDEX["depth"]]:    "Depth",
        df.columns[COLUMN_INDEX["hardness"]]: "Hardness_HV",
    })

    df["Depth"]      = pd.to_numeric(df["Depth"],      errors="coerce")
    df["Hardness_HV"] = pd.to_numeric(df["Hardness_HV"], errors="coerce")
    df = df.dropna(subset=["Depth", "Hardness_HV"])
    return df.sort_values("Depth").reset_index(drop=True)


def load_all(config: dict) -> dict[str, pd.DataFrame]:
    """Load all active locations and return {location_name: DataFrame}."""
    data: dict[str, pd.DataFrame] = {}
    for location, active in config["locations"].items():
        if not active:
            continue
        sheet = SHEET_NAMES[location]
        try:
            data[location] = load_sheet(config["input_file"], sheet)
            print(f"  Loaded: {location} ({len(data[location])} measurements)")
        except Exception as err:
            print(f"  WARNING: {location} could not be loaded — {err}")
    return data


# =============================================================================
# 3. CALCULATIONS
# =============================================================================

def calculate_CHD(df: pd.DataFrame, threshold: float) -> float:
    """
    Case Hardening Depth via linear interpolation.

    Returns the depth (mm) at which hardness crosses the threshold,
    or NaN if it cannot be determined.
    """
    clean = df[["Depth", "Hardness_HV"]].dropna().sort_values("Depth").reset_index(drop=True)
    if clean.empty:
        return float("nan")

    below = clean[clean["Hardness_HV"] < threshold]
    if below.empty:
        return float(clean["Depth"].max())  # Hardness stays above threshold throughout

    idx = below.index[0]
    if idx == 0:
        return float("nan")  # First measurement already below threshold

    d1, h1 = clean.loc[idx - 1, "Depth"], clean.loc[idx - 1, "Hardness_HV"]
    d2, h2 = clean.loc[idx,     "Depth"], clean.loc[idx,     "Hardness_HV"]
    if h2 == h1:
        return float("nan")
    return round(d1 + (threshold - h1) * (d2 - d1) / (h2 - h1), 3)


def calculate_stats(df: pd.DataFrame) -> dict:
    """
    Surface hardness (avg. of first 3 points), core hardness (avg. of last 3),
    and spread statistics.
    Adjust the slice indices if your measurement setup differs.
    """
    w = df["Hardness_HV"].dropna()
    if w.empty:
        return {}
    return {
        "Surface hardness (HV)": round(w.iloc[:3].mean(), 1),
        "Core hardness (HV)":    round(w.iloc[-3:].mean(), 1),
        "Spread (HV)":           round(w.max() - w.min(), 1),
        "StDev (HV)":            round(w.std(), 2),
        "Measurements":          len(w),
    }


def process_all(data: dict, config: dict) -> pd.DataFrame:
    """Run calculations for every location and return a summary DataFrame."""
    rows = []
    for location, df in data.items():
        stats = calculate_stats(df)
        chd   = calculate_CHD(df, config["CHD_threshold"])
        rows.append({"Location": location, "CHD (mm)": chd, **stats})
    return pd.DataFrame(rows)


# =============================================================================
# 4. OUTPUT
# =============================================================================

def save_report(summary: pd.DataFrame, data: dict, output_path: Path) -> None:
    """Write summary + raw data sheets to an Excel file."""
    output_path.parent.mkdir(parents=True, exist_ok=True)

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        summary.to_excel(writer, sheet_name="Summary", index=False)
        for location, df in data.items():
            df.to_excel(writer, sheet_name=location[:31], index=False)

    _format_summary(output_path)
    print(f"\nReport saved: {output_path}")


def _format_summary(path: Path) -> None:
    """Apply header formatting to the Summary sheet."""
    wb = load_workbook(path)
    ws = wb["Summary"]
    fill = PatternFill("solid", fgColor="1F4E79")
    font = Font(bold=True, color="FFFFFF")
    for cell in ws[1]:
        cell.fill = fill
        cell.font = font
        cell.alignment = Alignment(horizontal="center")
    for column in ws.columns:
        width = max(len(str(c.value or "")) for c in column) + 4
        ws.column_dimensions[column[0].column_letter].width = min(width, 40)
    wb.save(path)


def plot_profiles(data: dict, output_dir: Path, threshold: float) -> None:
    """
    Save one PNG chart per location showing hardness vs. depth.
    Set generate_charts = True in main() to activate.
    """
    output_dir.mkdir(parents=True, exist_ok=True)
    for location, df in data.items():
        fig, ax = plt.subplots(figsize=(8, 5))
        ax.plot(df["Depth"], df["Hardness_HV"], marker="o", linewidth=2, color="#1F4E79")
        ax.axhline(threshold, color="red", linestyle="--", linewidth=1, label=f"CHD threshold ({threshold} HV)")
        ax.set_xlabel("Depth (mm)")
        ax.set_ylabel("Hardness (HV)")
        ax.set_title(f"Hardness profile — {location.replace('_', ' ').title()}")
        ax.legend()
        ax.grid(True, alpha=0.3)
        path = output_dir / f"profile_{location}.png"
        fig.savefig(path, dpi=150, bbox_inches="tight")
        plt.close(fig)
        print(f"  Chart saved: {path}")


# =============================================================================
# 5. MAIN
# =============================================================================

def main() -> None:
    print(f"=== Hardness data processing — {date.today()} ===\n")

    print("Step 1: Loading data...")
    data = load_all(CONFIG)
    if not data:
        print("No data loaded. Check file paths and sheet names in CONFIG.")
        return

    print("\nStep 2: Running calculations...")
    summary = process_all(data, CONFIG)
    print(summary.to_string(index=False))

    print("\nStep 3: Saving report...")
    save_report(summary, data, CONFIG["output_file"])

    # Step 4: Charts — set to True to generate PNG files
    generate_charts = False
    if generate_charts:
        print("\nStep 4: Generating charts...")
        plot_profiles(data, Path("results/charts"), CONFIG["CHD_threshold"])

    print("\nDone.")


if __name__ == "__main__":
    main()
