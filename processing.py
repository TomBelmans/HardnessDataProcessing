"""
processing.py
=============
Pure data-processing logic — no Streamlit.

Sections:
  1. Constants & configuration
  2. Data model  (HardnessMode dataclass + mode instances)
  3. Data loading
  4. Calculations  (CHD / SHD / NHD depth, stats, core hardness)
  5. NHD-specific  (ISO / DIN threshold)
  6. Excel export
  7. Helpers
"""

import io
from dataclasses import dataclass

import numpy as np
import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

# =============================================================================
# 1. CONSTANTS
# =============================================================================

# Sentinel strings used in UI dropdowns
NO_SHEET   = "— not selected —"
NO_FILE    = "— select file —"
CHOOSE_OWN = "— custom name —"

SAMPLE_LOCATIONS = [
    "Representative test bar",
    "Tip",
    "Right flank",
    "Right root",
    "Left flank",
    "Left root",
    "Cone",
    "Other",
]

# Locations that use CHD × 5 for core hardness (instead of × 3)
ROOT_LOCATIONS = {"right root", "left root"}

# Qness export: column index → internal name (files have no header row)
COLUMN_NAMES = {
    0: "Iteration",
    1: "Hardness_HV",
    2: "Indent_load",
    3: "Depth",
    4: "Indent_spacing",
    5: "X",
    6: "Y",
}

# Human-readable labels shown in the UI
COLUMN_LABELS = {
    "Iteration":     "Sequence number",
    "Hardness_HV":   "Hardness (HV)",
    "Indent_load":   "Indent load",
    "Depth":         "Distance from edge (mm)",
    "Indent_spacing":"X distance from reference",
    "X":             "Relative X position",
    "Y":             "Relative Y position",
    "Sample_count":  "Number of measurements",
}

# NHD norm constants
NHD_NORM_ISO        = "ISO"
NHD_NORM_DIN        = "DIN"
NHD_ISO_THRESHOLD   = 400.0
NHD_DIN_CORE_DEPTHS = (2.0, 2.5, 3.0)   # mm
NHD_DIN_CORE_OFFSET = 50.0              # HV added to core hardness
NHD_CORE_LABELS     = {2.0: "HV @ 2 mm", 2.5: "HV @ 2.5 mm", 3.0: "HV @ 3 mm"}


# =============================================================================
# 2. DATA MODEL
# =============================================================================

@dataclass(frozen=True)
class HardnessMode:
    """Defines the behaviour for one hardness measurement type."""
    key: str              # Short identifier, used as Streamlit session-state prefix
    title: str
    threshold_label: str  # Label shown next to the threshold input
    depth_column: str     # Column name used for the depth result in the summary table
    show_root: bool       # Show the root checkbox (CHD only)
    include_core: bool    # Calculate and display core hardness
    export_filename: str
    description: str


CHD_MODE = HardnessMode(
    key="chd",
    title="CHD — Case Hardening Depth",
    threshold_label="CHD threshold (HV)",
    depth_column="CHD (mm)",
    show_root=True,
    include_core=True,
    export_filename="report_chd.xlsx",
    description="Calculate CHD, surface hardness, and core hardness for carburised samples.",
)

SHD_MODE = HardnessMode(
    key="shd",
    title="SHD — Surface Hardening Depth",
    threshold_label="SHD threshold (HV)",
    depth_column="SHD (mm)",
    show_root=False,
    include_core=False,
    export_filename="report_shd.xlsx",
    description="Calculate SHD and surface hardness for induction-hardened samples.",
)

NHD_MODE = HardnessMode(
    key="nhd",
    title="NHD — Nitriding Hardness Depth",
    threshold_label="NHD threshold (HV)",
    depth_column="NHD (mm)",
    show_root=False,
    include_core=False,
    export_filename="report_nhd.xlsx",
    description=(
        "NHD per ISO (400 HV fixed) or DIN (core hardness at 2 / 2.5 / 3 mm + 50 HV). "
        "Each sample requires a surface file (3 indents) and a profile file."
    ),
)


# =============================================================================
# 3. DATA LOADING
# =============================================================================

def load_uploaded_files(uploaded_files) -> tuple[dict[str, bytes], dict[str, list[str]]]:
    """Read all Streamlit-uploaded files into memory and list their sheet names."""
    file_bytes:  dict[str, bytes]      = {}
    file_sheets: dict[str, list[str]]  = {}
    for f in uploaded_files:
        data = f.read()
        file_bytes[f.name]  = data
        file_sheets[f.name] = pd.ExcelFile(io.BytesIO(data)).sheet_names
    return file_bytes, file_sheets


def find_data_start(df_raw: pd.DataFrame, auto: bool, fallback_row: int) -> tuple[int, str]:
    """
    Return the 0-based row index where measurement data begins.

    Auto mode  : scans column 0 for the first value equal to 1 (sequence number).
    Manual mode: uses fallback_row (1-based Excel row number).
    Returns (index, human-readable description).
    """
    if auto:
        for i, row in df_raw.iterrows():
            try:
                if float(row.iloc[0]) == 1.0:
                    return i, f"auto-detected at Excel row {i + 1} (sequence nr. = 1)"
            except (TypeError, ValueError):
                continue

    idx = fallback_row - 1
    reason = (
        "manually set"
        if not auto
        else f"sequence nr. 1 not found — falling back to row {fallback_row}"
    )
    return idx, reason


def read_raw_sheet(excel_bytes, sheet_name: str) -> pd.DataFrame:
    """Read a full sheet without assuming a header row. Index = Excel row numbers."""
    df = pd.read_excel(excel_bytes, sheet_name=sheet_name, header=None)
    df.index = pd.Index(range(1, len(df) + 1), name="Excel row")
    rename = {df.columns[i]: COLUMN_NAMES[i] for i in range(min(len(df.columns), len(COLUMN_NAMES)))}
    return df.rename(columns=rename)


def process_sheet(
    excel_bytes,
    sheet_name: str,
    auto_start: bool,
    fallback_row: int,
) -> tuple[pd.DataFrame, pd.DataFrame, int, str]:
    """
    Load and process one measurement sheet.

    Returns:
        df_measurements  All individual indent rows, sorted by depth then sequence.
        df_per_depth     Measurements averaged per unique depth value.
        excel_start_row  1-based Excel row where data begins.
        detection_note   Description of how the start row was determined.
    """
    df_raw = pd.read_excel(excel_bytes, sheet_name=sheet_name, header=None)
    start_idx, note = find_data_start(df_raw, auto_start, fallback_row)

    if not (0 <= start_idx < len(df_raw)):
        raise ValueError(f"Start row {start_idx + 1} is out of range (sheet has {len(df_raw)} rows).")

    df = df_raw.iloc[start_idx:].reset_index(drop=True)
    rename = {df.columns[i]: name for i, name in COLUMN_NAMES.items() if i < len(df.columns)}
    df = df.rename(columns=rename)

    for col in ("Depth", "Hardness_HV", "X", "Y", "Indent_spacing", "Iteration"):
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors="coerce")

    df = df.dropna(subset=["Depth", "Hardness_HV"])
    if df.empty:
        raise ValueError("No valid measurement rows found after loading.")

    df_measurements = df.sort_values(["Depth", "Iteration"], na_position="last").reset_index(drop=True)
    df_per_depth    = _average_per_depth(df_measurements)
    return df_measurements, df_per_depth, start_idx + 1, note


def _average_per_depth(df: pd.DataFrame) -> pd.DataFrame:
    """Average hardness (and positions) across all indents at the same depth."""
    agg: dict = {
        "Hardness_HV":  ("Hardness_HV", "mean"),
        "Sample_count": ("Hardness_HV", "count"),
    }
    for col in ("X", "Y", "Indent_spacing"):
        if col in df.columns:
            agg[col] = (col, "mean")
    if "Indent_load" in df.columns:
        agg["Indent_load"] = ("Indent_load", "first")

    result = df.groupby("Depth", as_index=False).agg(**agg)
    result["Hardness_HV"] = result["Hardness_HV"].round(1)
    for col in ("X", "Y", "Indent_spacing"):
        if col in result.columns:
            result[col] = result[col].round(2)
    return result.sort_values("Depth").reset_index(drop=True)


# =============================================================================
# 4. CALCULATIONS
# =============================================================================

def calculate_hardness_depth(df: pd.DataFrame, threshold: float) -> float:
    """
    Calculate CHD / SHD / NHD via linear interpolation.

    Finds the deepest point where hardness is still above the threshold.
    Returns the depth in mm, or NaN if it cannot be determined.
    """
    clean = df[["Depth", "Hardness_HV"]].dropna().sort_values("Depth").reset_index(drop=True)
    if clean.empty:
        return float("nan")

    below = clean[clean["Hardness_HV"] < threshold]
    if below.empty:
        # Hardness never drops below threshold — return the maximum measured depth
        return float(clean["Depth"].max())

    idx = below.index[0]
    if idx == 0:
        return float("nan")  # First indent already below threshold

    d1, h1 = clean.loc[idx - 1, "Depth"], clean.loc[idx - 1, "Hardness_HV"]
    d2, h2 = clean.loc[idx,     "Depth"], clean.loc[idx,     "Hardness_HV"]
    if h2 == h1:
        return float("nan")
    return round(d1 + (threshold - h1) * (d2 - d1) / (h2 - h1), 3)


def _interpolate_at_depth(df: pd.DataFrame, target: float) -> float:
    """Linearly interpolate hardness at a specific depth."""
    clean = df[["Depth", "Hardness_HV"]].dropna().sort_values("Depth").reset_index(drop=True)
    if clean.empty:
        return float("nan")
    if target <= clean["Depth"].iloc[0]:
        return float(clean["Hardness_HV"].iloc[0])
    if target >= clean["Depth"].iloc[-1]:
        return float(clean["Hardness_HV"].iloc[-1])
    for i in range(1, len(clean)):
        d1, h1 = clean.loc[i - 1, "Depth"], clean.loc[i - 1, "Hardness_HV"]
        d2, h2 = clean.loc[i,     "Depth"], clean.loc[i,     "Hardness_HV"]
        if d1 <= target <= d2:
            return float(h1) if d2 == d1 else float(h1 + (target - d1) * (h2 - h1) / (d2 - d1))
    return float("nan")


def _core_factor(is_root: bool) -> int:
    """Root samples: core depth = CHD × 5. All others: CHD × 3."""
    return 5 if is_root else 3


def calculate_core_hardness(
    df_per_depth: pd.DataFrame,
    df_measurements: pd.DataFrame,
    chd: float,
    is_root: bool,
) -> dict:
    """
    Calculate core hardness at CHD × factor.

    If the measured profile is too short, falls back to the average hardness
    at the deepest measured depth level.
    """
    factor = _core_factor(is_root)
    empty = {
        "Root":                     "Yes" if is_root else "No",
        "Core factor":              factor,
        "Required core depth (mm)": None,
        "Max measured depth (mm)":  None,
        "Core hardness (HV)":       None,
        "Profile reaches core":     None,
        "Core hardness note":       None,
    }

    if np.isnan(chd):
        return empty

    required = round(chd * factor, 3)
    clean = df_per_depth[["Depth", "Hardness_HV"]].dropna().sort_values("Depth")
    if clean.empty:
        return {**empty, "Required core depth (mm)": required}

    max_depth = float(clean["Depth"].max())
    result = {**empty, "Required core depth (mm)": required, "Max measured depth (mm)": round(max_depth, 3)}

    if max_depth >= required:
        hv = _interpolate_at_depth(clean, required)
        result["Core hardness (HV)"]   = round(hv, 1) if not np.isnan(hv) else None
        result["Profile reaches core"] = "Yes"
        result["Core hardness note"]   = f"Interpolated at {required} mm (CHD × {factor})"
    else:
        deepest = df_measurements.loc[
            df_measurements["Depth"] == float(df_measurements["Depth"].max()), "Hardness_HV"
        ].dropna()
        if not deepest.empty:
            n = len(deepest)
            result["Core hardness (HV)"]   = round(float(deepest.mean()), 1)
            result["Profile reaches core"] = "No"
            result["Core hardness note"]   = (
                f"Profile too short: required {required} mm, measured to {max_depth} mm — "
                f"average of {n} measurement{'s' if n != 1 else ''} at deepest level"
            )

    return result


def calculate_stats(
    df_per_depth: pd.DataFrame,
    df_measurements: pd.DataFrame,
    hardness_depth: float,
    is_root: bool,
    include_core: bool = True,
) -> dict:
    """Surface hardness, spread, and optionally core hardness."""
    w = df_per_depth["Hardness_HV"].dropna()
    stats: dict = {}

    if not w.empty:
        stats = {
            "Surface hardness (HV)": round(w.iloc[:3].mean(), 1),
            "Spread (HV)":           round(w.max() - w.min(), 1),
            "StDev (HV)":            round(w.std(), 2),
            "Measurement points":    len(w),
        }

    if include_core:
        stats.update(calculate_core_hardness(df_per_depth, df_measurements, hardness_depth, is_root))

    return stats


# =============================================================================
# 5. NHD-SPECIFIC CALCULATIONS
# =============================================================================

def _nhd_core_din(df_per_depth: pd.DataFrame) -> dict:
    """DIN core hardness: average of HV interpolated at 2, 2.5 and 3 mm."""
    clean = df_per_depth[["Depth", "Hardness_HV"]].dropna().sort_values("Depth")
    per_depth: dict = {}
    values: list[float] = []

    for depth in NHD_DIN_CORE_DEPTHS:
        hv = _interpolate_at_depth(clean, depth)
        label = NHD_CORE_LABELS[depth]
        per_depth[label] = None if np.isnan(hv) else round(hv, 1)
        if not np.isnan(hv):
            values.append(hv)

    core = round(sum(values) / len(values), 1) if values else float("nan")
    return {
        "Core hardness (HV)": None if np.isnan(core) else core,
        **per_depth,
        "Core measurements":  len(values),
    }


def calculate_nhd_threshold(norm: str, df_profile: pd.DataFrame) -> dict:
    """Return the NHD threshold value and metadata for ISO or DIN."""
    if norm == NHD_NORM_ISO:
        return {
            "Norm":               NHD_NORM_ISO,
            "NHD threshold (HV)": NHD_ISO_THRESHOLD,
            "Core hardness (HV)": None,
            "Threshold note":     f"Fixed ISO value: {NHD_ISO_THRESHOLD:.0f} HV",
        }

    core_info = _nhd_core_din(df_profile)
    core = core_info.get("Core hardness (HV)")

    if core is None:
        return {
            "Norm":               NHD_NORM_DIN,
            "NHD threshold (HV)": None,
            "Core hardness (HV)": None,
            "Threshold note":     "Core hardness could not be determined at 2 / 2.5 / 3 mm",
            **{k: v for k, v in core_info.items() if k != "Core hardness (HV)"},
        }

    threshold = round(core + NHD_DIN_CORE_OFFSET, 1)
    return {
        "Norm":               NHD_NORM_DIN,
        "NHD threshold (HV)": threshold,
        "Core hardness (HV)": core,
        "Threshold note":     (
            f"DIN: core hardness ({core} HV) + {NHD_DIN_CORE_OFFSET:.0f} HV "
            f"(avg. at 2, 2.5 and 3 mm)"
        ),
        **{k: v for k, v in core_info.items() if k != "Core hardness (HV)"},
    }


def calculate_surface_hardness(df_measurements: pd.DataFrame) -> dict:
    """Average surface hardness from a surface file (typically 3 indents)."""
    w = df_measurements["Hardness_HV"].dropna() if not df_measurements.empty else pd.Series([], dtype=float)
    if w.empty:
        return {"Surface hardness (HV)": None, "Surface measurement count": 0}
    return {
        "Surface hardness (HV)":     round(float(w.mean()), 1),
        "Surface measurement count": int(len(w)),
        "Surface min (HV)":          round(float(w.min()), 1),
        "Surface max (HV)":          round(float(w.max()), 1),
    }


# =============================================================================
# 6. EXCEL EXPORT
# =============================================================================

@dataclass
class ProfileChartOptions:
    """Chart settings for embedding a hardness profile next to the data table."""
    threshold: float
    threshold_label: str = "Threshold"
    result_depth: float | None = None
    result_label: str = "Depth"
    depth_min: float | None = None
    depth_max: float | None = None
    core_depth: float | None = None
    title: str = ""


def build_profile_chart_png(df: pd.DataFrame, options: ProfileChartOptions) -> bytes:
    """Render a hardness profile chart as PNG bytes (for Excel embedding)."""
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt

    clean = df[["Depth", "Hardness_HV"]].dropna().sort_values("Depth")
    fig, ax = plt.subplots(figsize=(7.5, 3.8), dpi=120)

    ax.plot(
        clean["Depth"], clean["Hardness_HV"],
        color="#1F4E79", marker="o", markersize=4, linewidth=2,
        label=COLUMN_LABELS["Hardness_HV"],
    )
    ax.axhline(
        options.threshold, color="red", linestyle="--", linewidth=1.5,
        label=f"{options.threshold_label} ({options.threshold:g} HV)",
    )

    if options.depth_min is not None and options.depth_max is not None:
        ax.axvspan(options.depth_min, options.depth_max, color="#4CAF50", alpha=0.12)
        ax.axvline(
            options.depth_min, color="#F57C00", linestyle="--", linewidth=1.2,
            label=f"min ({options.depth_min:g} mm)",
        )
        ax.axvline(
            options.depth_max, color="#F57C00", linestyle="--", linewidth=1.2,
            label=f"max ({options.depth_max:g} mm)",
        )

    if options.core_depth is not None and not np.isnan(options.core_depth):
        ax.axvline(
            options.core_depth, color="#2E7D32", linestyle=":", linewidth=1.5,
            label=f"Core ({options.core_depth:g} mm)",
        )

    if options.result_depth is not None and not np.isnan(options.result_depth):
        in_spec = (
            options.depth_min is None
            or options.depth_max is None
            or check_depth_within_limits(options.result_depth, options.depth_min, options.depth_max) == "Yes"
        )
        color = "#2E7D32" if in_spec else "#C62828"
        ax.axvline(
            options.result_depth, color=color, linestyle="-", linewidth=2.2,
            label=f"{options.result_label} ({options.result_depth:g} mm)",
        )

    ax.set_title(options.title or "Hardness profile")
    ax.set_xlabel(COLUMN_LABELS["Depth"])
    ax.set_ylabel(COLUMN_LABELS["Hardness_HV"])
    ax.grid(True, alpha=0.3)
    ax.legend(loc="best", fontsize=8)

    buffer = io.BytesIO()
    fig.savefig(buffer, format="png", bbox_inches="tight")
    plt.close(fig)
    return buffer.getvalue()


def _embed_profile_chart(ws, df: pd.DataFrame, options: ProfileChartOptions) -> None:
    """Place a profile chart image to the right of the data table on a worksheet."""
    from openpyxl.drawing.image import Image as XLImage

    img = XLImage(io.BytesIO(build_profile_chart_png(df, options)))
    img.width = 540
    img.height = 285
    anchor_col = get_column_letter(len(df.columns) + 2)
    ws.add_image(img, f"{anchor_col}1")


def make_excel_report(
    data: dict[str, pd.DataFrame],
    summary: pd.DataFrame,
    charts: dict[str, ProfileChartOptions] | None = None,
) -> bytes:
    """
    Build an Excel workbook in memory.
      Sheet 1 : summary table with formatted header.
      Sheet N : averaged-per-depth data for each sample, with optional profile chart.
    """
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        summary.to_excel(writer, sheet_name="Summary", index=False)
        for name, df in data.items():
            df.to_excel(writer, sheet_name=name[:31], index=False)

    buffer.seek(0)
    from openpyxl import load_workbook
    wb = load_workbook(buffer)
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

    if charts:
        for name, df in data.items():
            sheet_name = name[:31]
            if sheet_name in wb.sheetnames and name in charts:
                _embed_profile_chart(wb[sheet_name], df, charts[name])

    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


# =============================================================================
# 7. HELPERS
# =============================================================================

def with_display_labels(df: pd.DataFrame) -> pd.DataFrame:
    """Rename internal column names to human-readable display labels."""
    return df.rename(columns={k: v for k, v in COLUMN_LABELS.items() if k in df.columns})


def format_depth(value: float) -> float | None:
    """Round to 3 decimal places; return None for NaN."""
    return round(value, 3) if not np.isnan(value) else None


def check_depth_within_limits(depth: float, min_mm: float, max_mm: float) -> str:
    """Return whether a depth value falls within the configured min/max range."""
    if np.isnan(depth):
        return "—"
    if depth < min_mm or depth > max_mm:
        return "No"
    return "Yes"


def calculate_nhd_depths(df_profile: pd.DataFrame) -> dict[str, float]:
    """Return raw NHD depth (mm) for ISO and DIN on the same profile."""
    depths: dict[str, float] = {}
    for norm in (NHD_NORM_ISO, NHD_NORM_DIN):
        info = calculate_nhd_threshold(norm, df_profile)
        threshold = info.get("NHD threshold (HV)")
        depths[norm] = (
            calculate_hardness_depth(df_profile, threshold)
            if threshold is not None
            else float("nan")
        )
    return depths
