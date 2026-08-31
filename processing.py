"""
processing.py
=============
Pure calculations. No Streamlit, no Excel, no screen output.

Every function here takes DataFrames and numbers and returns DataFrames,
numbers, or small result objects. That keeps this file easy to read and lets
each calculation be checked on its own, without starting the web interface.

Where does what live?
  processing.py     calculations          <- you are here
  export.py         Excel report
  ui_components.py  everything on screen
  labels.py         all user-facing text

Sections:
  1. Configuration
  2. Measurement modes
  3. HV to HRC conversion
  4. Data loading
  5. Result objects
  6. Depth and hardness calculations
  7. NHD calculations (ISO / DIN)
"""

import math
from dataclasses import dataclass
from typing import NamedTuple

import numpy as np
import pandas as pd

# =============================================================================
# 1. CONFIGURATION
# =============================================================================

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

# Locations measured in the tooth root. These use a larger core factor.
ROOT_LOCATIONS = {"right root", "left root"}

# Core hardness is evaluated at CHD x factor.
CORE_FACTOR_ROOT = 5
CORE_FACTOR_OTHER = 3

# Qness export: column index -> internal name (the files have no header row).
# Adjust these indices if your Qness export uses a different column order.
COLUMN_NAMES = {
    0: "Iteration",
    1: "Hardness_HV",
    2: "Indent_load",
    3: "Depth",
    4: "Indent_spacing",
    5: "X",
    6: "Y",
}

# Columns that must be numeric before we can calculate anything
NUMERIC_COLUMNS = ("Depth", "Hardness_HV", "X", "Y", "Indent_spacing", "Iteration")

# --- NHD norms ---------------------------------------------------------------
NHD_NORM_ISO = "ISO"
NHD_NORM_DIN = "DIN"
NHD_ISO_THRESHOLD = 400.0               # HV, fixed by the ISO norm
NHD_DIN_CORE_DEPTHS = (2.0, 2.5, 3.0)   # mm, where DIN measures core hardness
NHD_DIN_CORE_OFFSET = 50.0              # HV added to the core hardness
NHD_DIN_THRESHOLD_STEP = 10.0           # HV, DIN threshold rounded to nearest 10

# ISO 18203:2016 Table 1 — recommended SHD hardness limit from min. surface hardness.
# Each row: (min HV inclusive, max HV inclusive, hardness limit HV).
ISO_18203_SHD_TABLE: tuple[tuple[int, int, int], ...] = (
    (300, 330, 250),
    (335, 355, 275),
    (360, 385, 300),
    (390, 420, 325),
    (425, 455, 350),
    (460, 480, 375),
    (485, 515, 400),
    (520, 545, 425),
    (550, 575, 450),
    (580, 605, 475),
    (610, 635, 500),
    (640, 665, 525),
    (670, 705, 550),
    (710, 730, 575),
    (735, 765, 600),
    (770, 795, 625),
    (800, 835, 650),
    (840, 865, 675),
)
ISO_18203_SHD_MIN_HV = ISO_18203_SHD_TABLE[0][0]
ISO_18203_SHD_MAX_HV = ISO_18203_SHD_TABLE[-1][1]
ISO_18203_SHD_DEFAULT_MIN_HV = 550


# =============================================================================
# 2. MEASUREMENT MODES
# =============================================================================

@dataclass(frozen=True)
class HardnessMode:
    """
    One measurement type. CHD and SHD run the same workflow and differ only in
    these values, so a similar new type means adding a HardnessMode here and
    nothing else.
    """
    key: str                 # short id, also used as the session-state prefix
    title: str
    threshold_label: str     # label next to the threshold input
    depth_column: str        # column name for the depth result in the summary
    show_root: bool          # show the root checkbox (CHD only)
    include_core: bool       # calculate and display core hardness
    export_filename: str
    description: str
    threshold_default: int = 550
    depth_min_default: float = 0.0
    depth_max_default: float = 5.0
    # When True the threshold is not typed in, but looked up in ISO 18203
    # Table 1 from a specified minimum surface hardness.
    use_iso_18203_limit: bool = False

    @property
    def label(self) -> str:
        """Short uppercase name used in headings and chart markers."""
        return self.key.upper()


CHD_MODE = HardnessMode(
    key="chd",
    title="CHD — Case Hardening Depth",
    threshold_label="CHD threshold (HV)",
    depth_column="CHD (mm)",
    show_root=True,
    include_core=True,
    export_filename="report_chd.xlsx",
    description="Calculate CHD, surface hardness, and core hardness for carburised samples.",
    threshold_default=550,
    depth_max_default=5.0,
)

SHD_MODE = HardnessMode(
    key="shd",
    title="SHD — Surface Hardening Depth",
    threshold_label="Hardness limit (HV)",
    depth_column="SHD (mm)",
    show_root=False,
    include_core=False,
    export_filename="report_shd.xlsx",
    description=(
        "Calculate SHD and surface hardness for induction-hardened samples. "
        "The hardness limit follows ISO 18203:2016 Table 1 from the minimum surface hardness."
    ),
    threshold_default=450,
    depth_max_default=5.0,
    use_iso_18203_limit=True,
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
        "NHD per ISO (400 HV fixed) or DIN (core hardness at 2 / 2.5 / 3 mm + 50 HV, "
        "rounded to the nearest 10 HV). "
        "Each sample requires a surface file (3 indents) and a profile file."
    ),
    depth_min_default=0.2,
    depth_max_default=0.4,
)


# =============================================================================
# 3. HV TO HRC CONVERSION
# =============================================================================
# Transcribed from the lab Excel workbook, kept here verbatim so the numbers
# below can be checked against their source:
#
#   =IF(AND(HV>80,5; HV<955,5);
#       -1,31031796403352E-15*HV^6 + 4,79578103159063E-12*HV^5
#       - 7,21935528323299E-09*HV^4 + 0,0000058011063950519*HV^3
#       - 0,00273422762327684*HV^2 + 0,811591942224873*HV - 76,533188311938;
#       NA())

HV_TO_HRC_COEFFICIENTS = (
    -1.31031796403352e-15,   # HV^6
     4.79578103159063e-12,   # HV^5
    -7.21935528323299e-09,   # HV^4
     5.80110639505190e-06,   # HV^3
    -2.73422762327684e-03,   # HV^2
     8.11591942224873e-01,   # HV
    -7.65331883119380e+01,   # constant
)

# The range the curve fit covers, straight from the formula.
HV_TO_HRC_MIN = 80.5
HV_TO_HRC_MAX = 955.5

# Rockwell C only exists from about 20 HRC up (ISO 18265 / ASTM E140). Below
# that the polynomial still returns a number, but a meaningless one that goes
# negative for soft material, so we report nothing instead.
HRC_MIN_REPORTABLE = 20.0

HRC_COLUMN = "Hardness_HRC"


def hv_to_hrc(hardness_hv) -> float | None:
    """
    Convert Vickers (HV) to Rockwell C (HRC), rounded to one decimal.

    Returns None -- an empty value -- outside 80.5 < HV < 955.5, and below
    20 HRC (about 237 HV). See the constants above for why.
    """
    if hardness_hv is None:
        return None
    value = float(hardness_hv)
    if np.isnan(value) or not (HV_TO_HRC_MIN < value < HV_TO_HRC_MAX):
        return None

    hrc = round(float(np.polyval(HV_TO_HRC_COEFFICIENTS, value)), 1)
    return hrc if hrc >= HRC_MIN_REPORTABLE else None


def add_hrc_column(df: pd.DataFrame) -> pd.DataFrame:
    """
    Add a Hardness_HRC column directly after Hardness_HV.

    Each row is converted from the HV on that same row. For the per-depth table
    that means the average is converted, not the average of conversions -- the
    two differ, because the conversion is not linear.
    """
    if "Hardness_HV" not in df.columns or HRC_COLUMN in df.columns:
        return df
    result = df.copy()
    converted = pd.to_numeric(result["Hardness_HV"].map(hv_to_hrc), errors="coerce")
    result.insert(result.columns.get_loc("Hardness_HV") + 1, HRC_COLUMN, converted)
    return result


# =============================================================================
# 4. DATA LOADING
# =============================================================================

class LoadedSheet(NamedTuple):
    """Result of reading one measurement sheet."""
    measurements: pd.DataFrame   # every individual indent, sorted by depth
    per_depth: pd.DataFrame      # measurements averaged per unique depth
    start_row: int               # 1-based Excel row where the data begins
    note: str                    # how that start row was determined


def find_data_start(df_raw: pd.DataFrame, auto: bool, fallback_row: int) -> tuple[int, str]:
    """
    Return the 0-based row index where measurement data begins, and how it was
    found.

    Auto mode scans column 0 for the first value equal to 1 (the sequence
    number). Manual mode uses fallback_row, a 1-based Excel row number.
    """
    if auto:
        for i, row in df_raw.iterrows():
            try:
                if float(row.iloc[0]) == 1.0:
                    return i, f"auto-detected at Excel row {i + 1} (sequence nr. = 1)"
            except (TypeError, ValueError):
                continue

    reason = (
        "manually set"
        if not auto
        else f"sequence nr. 1 not found — falling back to row {fallback_row}"
    )
    return fallback_row - 1, reason


def _rename_by_index(df: pd.DataFrame) -> pd.DataFrame:
    """Give the raw columns their internal names, based on column position."""
    rename = {df.columns[i]: name for i, name in COLUMN_NAMES.items() if i < len(df.columns)}
    return df.rename(columns=rename)


def read_raw_sheet(excel_bytes, sheet_name: str) -> pd.DataFrame:
    """Read a full sheet without assuming a header row. Index = Excel row numbers."""
    df = pd.read_excel(excel_bytes, sheet_name=sheet_name, header=None)
    df.index = pd.Index(range(1, len(df) + 1), name="Excel row")
    return _rename_by_index(df)


def process_sheet(excel_bytes, sheet_name: str, auto_start: bool, fallback_row: int) -> LoadedSheet:
    """Load one measurement sheet and prepare it for calculation."""
    df_raw = pd.read_excel(excel_bytes, sheet_name=sheet_name, header=None)
    start_idx, note = find_data_start(df_raw, auto_start, fallback_row)

    if not (0 <= start_idx < len(df_raw)):
        raise ValueError(f"Start row {start_idx + 1} is out of range (sheet has {len(df_raw)} rows).")

    df = _rename_by_index(df_raw.iloc[start_idx:].reset_index(drop=True))

    for col in NUMERIC_COLUMNS:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors="coerce")

    df = df.dropna(subset=["Depth", "Hardness_HV"])
    if df.empty:
        raise ValueError("No valid measurement rows found after loading.")

    measurements = df.sort_values(["Depth", "Iteration"], na_position="last").reset_index(drop=True)
    per_depth = average_per_depth(measurements)
    return LoadedSheet(add_hrc_column(measurements), per_depth, start_idx + 1, note)


def average_per_depth(df: pd.DataFrame) -> pd.DataFrame:
    """
    Collapse the indents measured at one depth into a single row.

    Hardness becomes their average, with the spread beside it: count, highest,
    lowest, standard deviation. A single indent has no spread, so those three
    stay empty rather than repeating the same number.

    The positions from the Qness file (X, Y, Indent_spacing) are dropped: they
    say where one indent sits, which means nothing once indents are combined.
    They remain per indent in the measurements table.
    """
    agg: dict = {
        "Hardness_HV":    ("Hardness_HV", "mean"),
        "Indent_count":   ("Hardness_HV", "count"),
        "Hardness_max":   ("Hardness_HV", "max"),
        "Hardness_min":   ("Hardness_HV", "min"),
        "Hardness_stdev": ("Hardness_HV", "std"),
    }
    if "Indent_load" in df.columns:
        agg["Indent_load"] = ("Indent_load", "first")

    result = df.groupby("Depth", as_index=False).agg(**agg)
    result["Hardness_HV"] = result["Hardness_HV"].round(1)

    single_indent = result["Indent_count"] <= 1
    for column, digits in (("Hardness_max", 1), ("Hardness_min", 1), ("Hardness_stdev", 2)):
        result[column] = result[column].astype(float).round(digits)
        result.loc[single_indent, column] = np.nan

    result = result.sort_values("Depth").reset_index(drop=True)
    return add_hrc_column(result)


# =============================================================================
# 5. RESULT OBJECTS
# =============================================================================
# Results are objects, not dictionaries: stats.core.hardness raises on a typo,
# where stats["core hardnes"] would quietly return None.

@dataclass(frozen=True)
class CoreHardness:
    """Core hardness for one sample, evaluated at CHD x factor."""
    is_root: bool
    factor: int
    required_depth: float | None = None
    max_measured_depth: float | None = None
    hardness: float | None = None
    reaches_core: bool | None = None
    note: str | None = None

    @property
    def hardness_hrc(self) -> float | None:
        """Core hardness converted to HRC, or None outside the valid range."""
        return hv_to_hrc(self.hardness)


@dataclass(frozen=True)
class SampleStats:
    """Summary statistics for one measured profile."""
    surface_hardness: float | None = None
    spread: float | None = None
    st_dev: float | None = None
    point_count: int = 0
    core: CoreHardness | None = None   # None when the mode has no core hardness

    @property
    def surface_hardness_hrc(self) -> float | None:
        """Surface hardness converted to HRC, or None outside the valid range."""
        return hv_to_hrc(self.surface_hardness)


@dataclass(frozen=True)
class SurfaceStats:
    """Surface hardness from a dedicated surface file (NHD)."""
    hardness: float | None = None
    count: int = 0
    minimum: float | None = None
    maximum: float | None = None

    @property
    def hardness_hrc(self) -> float | None:
        """Surface hardness converted to HRC, or None outside the valid range."""
        return hv_to_hrc(self.hardness)


@dataclass(frozen=True)
class NhdCoreHardness:
    """DIN core hardness: the interpolated values and their average."""
    hardness: float | None
    per_depth: dict[float, float | None]
    count: int


@dataclass(frozen=True)
class NhdThreshold:
    """The NHD threshold for one sample, plus how it was determined."""
    norm: str
    threshold: float | None
    core_hardness: float | None
    note: str
    core: NhdCoreHardness | None = None


# =============================================================================
# 6. DEPTH AND HARDNESS CALCULATIONS
# =============================================================================

def _clean_profile(df: pd.DataFrame) -> pd.DataFrame:
    """Depth/hardness pairs only, no gaps, sorted shallow to deep."""
    return (
        df[["Depth", "Hardness_HV"]]
        .dropna()
        .sort_values("Depth")
        .reset_index(drop=True)
    )


def _round_or_none(value, digits: int = 1) -> float | None:
    """Round a value, turning None and NaN into None."""
    if value is None:
        return None
    value = float(value)
    return None if np.isnan(value) else round(value, digits)


def _round_to_nearest(value: float, step: float) -> float:
    """Round a positive value to the nearest multiple of step (halves go up)."""
    return float(math.floor(value / step + 0.5) * step)


@dataclass(frozen=True)
class ShdHardnessLimit:
    """ISO 18203:2016 Table 1 lookup: min. surface hardness → SHD hardness limit."""
    min_surface_hardness: float
    hardness_limit: float | None
    band_low: int | None
    band_high: int | None
    note: str

    @property
    def band_label(self) -> str | None:
        """The table range, e.g. '550 to 575 HV', or None when out of range."""
        if self.band_low is None or self.band_high is None:
            return None
        return f"{self.band_low} to {self.band_high} HV"


def iso_18203_shd_hardness_limit(min_surface_hardness: float) -> ShdHardnessLimit:
    """
    Look up the SHD hardness limit in ISO 18203:2016 Table 1.

    The table's bands leave 5 HV gaps between them; a value landing in a gap is
    matched after rounding to the nearest 5 HV.
    """
    hv = float(min_surface_hardness)

    def _match(value: float) -> tuple[int, int, int] | None:
        for low, high, limit in ISO_18203_SHD_TABLE:
            if low <= value <= high:
                return low, high, limit
        return None

    row = _match(hv)
    if row is None:
        row = _match(_round_to_nearest(hv, 5.0))

    if row is None:
        return ShdHardnessLimit(
            min_surface_hardness=hv,
            hardness_limit=None,
            band_low=None,
            band_high=None,
            note=(
                f"{hv:g} HV is outside ISO 18203:2016 Table 1 "
                f"({ISO_18203_SHD_MIN_HV}–{ISO_18203_SHD_MAX_HV} HV)."
            ),
        )

    low, high, limit = row
    return ShdHardnessLimit(
        min_surface_hardness=hv,
        hardness_limit=float(limit),
        band_low=low,
        band_high=high,
        note=(
            f"ISO 18203:2016 Table 1: minimum surface hardness {low} to {high} HV "
            f"→ hardness limit {limit} HV."
        ),
    )


def calculate_hardness_depth(df: pd.DataFrame, threshold: float) -> float:
    """
    Calculate CHD / SHD / NHD by linear interpolation.

    Interpolates between the last point above the threshold and the first one
    below it. Returns mm, or NaN when it cannot be determined.
    """
    clean = _clean_profile(df)
    if clean.empty:
        return float("nan")

    below = clean[clean["Hardness_HV"] < threshold]
    if below.empty:
        # Hardness never drops below the threshold: report the deepest measurement
        return float(clean["Depth"].max())

    idx = below.index[0]
    if idx == 0:
        return float("nan")  # the very first indent is already below the threshold

    d1, h1 = clean.loc[idx - 1, "Depth"], clean.loc[idx - 1, "Hardness_HV"]
    d2, h2 = clean.loc[idx, "Depth"], clean.loc[idx, "Hardness_HV"]
    if h2 == h1:
        return float("nan")
    # float() keeps this a plain Python number: pandas hands back numpy values,
    # and those spread numpy types through every caller downstream.
    return round(float(d1 + (threshold - h1) * (d2 - d1) / (h2 - h1)), 3)


def interpolate_at_depth(df: pd.DataFrame, target: float) -> float:
    """
    Linearly interpolate the hardness at one specific depth.

    Outside the measured range the nearest measured value is returned.
    """
    clean = _clean_profile(df)
    if clean.empty:
        return float("nan")
    if target <= clean["Depth"].iloc[0]:
        return float(clean["Hardness_HV"].iloc[0])
    if target >= clean["Depth"].iloc[-1]:
        return float(clean["Hardness_HV"].iloc[-1])

    for i in range(1, len(clean)):
        d1, h1 = clean.loc[i - 1, "Depth"], clean.loc[i - 1, "Hardness_HV"]
        d2, h2 = clean.loc[i, "Depth"], clean.loc[i, "Hardness_HV"]
        if d1 <= target <= d2:
            return float(h1) if d2 == d1 else float(h1 + (target - d1) * (h2 - h1) / (d2 - d1))
    return float("nan")


def core_factor(is_root: bool) -> int:
    """Root samples evaluate core hardness at CHD x 5, all others at CHD x 3."""
    return CORE_FACTOR_ROOT if is_root else CORE_FACTOR_OTHER


def calculate_core_hardness(
    per_depth: pd.DataFrame,
    measurements: pd.DataFrame,
    chd: float,
    is_root: bool,
) -> CoreHardness:
    """
    Core hardness at CHD x factor.

    If the profile does not reach that depth, falls back to the average at the
    deepest measured level and says so in the note.
    """
    factor = core_factor(is_root)

    if np.isnan(chd):
        return CoreHardness(is_root=is_root, factor=factor)

    required = round(chd * factor, 3)
    clean = _clean_profile(per_depth)
    if clean.empty:
        return CoreHardness(is_root=is_root, factor=factor, required_depth=required)

    max_depth = float(clean["Depth"].max())

    if max_depth >= required:
        return CoreHardness(
            is_root=is_root,
            factor=factor,
            required_depth=required,
            max_measured_depth=round(max_depth, 3),
            hardness=_round_or_none(interpolate_at_depth(clean, required)),
            reaches_core=True,
            note=f"Interpolated at {required} mm (CHD × {factor})",
        )

    deepest = measurements.loc[
        measurements["Depth"] == float(measurements["Depth"].max()), "Hardness_HV"
    ].dropna()
    if deepest.empty:
        return CoreHardness(
            is_root=is_root,
            factor=factor,
            required_depth=required,
            max_measured_depth=round(max_depth, 3),
        )

    count = len(deepest)
    return CoreHardness(
        is_root=is_root,
        factor=factor,
        required_depth=required,
        max_measured_depth=round(max_depth, 3),
        hardness=_round_or_none(deepest.mean()),
        reaches_core=False,
        note=(
            f"Profile too short: required {required} mm, measured to {max_depth} mm — "
            f"average of {count} measurement{'s' if count != 1 else ''} at deepest level"
        ),
    )


def calculate_stats(
    per_depth: pd.DataFrame,
    measurements: pd.DataFrame,
    hardness_depth: float,
    is_root: bool,
    include_core: bool = True,
) -> SampleStats:
    """Surface hardness, spread, standard deviation, and optionally core hardness."""
    values = per_depth["Hardness_HV"].dropna()
    core = (
        calculate_core_hardness(per_depth, measurements, hardness_depth, is_root)
        if include_core
        else None
    )

    if values.empty:
        return SampleStats(core=core)

    return SampleStats(
        surface_hardness=_round_or_none(values.iloc[:3].mean()),
        spread=_round_or_none(values.max() - values.min()),
        st_dev=_round_or_none(values.std(), 2),
        point_count=len(values),
        core=core,
    )


def is_depth_within_limits(depth: float, min_mm: float, max_mm: float) -> bool | None:
    """
    True/False whether a depth is within limits; None when the depth is unknown.

    The bool() matters: comparing numpy values gives numpy.bool_, and
    `numpy.bool_(False) is False` is False. Callers use `is False` to tell
    "outside limits" from "unknown", so a numpy bool would slip past them all.
    """
    if depth is None or np.isnan(depth):
        return None
    return bool(min_mm <= depth <= max_mm)


def format_depth(value: float) -> float | None:
    """Round a depth to 3 decimals; None for NaN."""
    return _round_or_none(value, 3)


# =============================================================================
# 7. NHD CALCULATIONS (ISO / DIN)
# =============================================================================

def calculate_din_core_hardness(profile: pd.DataFrame) -> NhdCoreHardness:
    """DIN core hardness: the average of the hardness at 2, 2.5 and 3 mm."""
    clean = _clean_profile(profile)
    per_depth: dict[float, float | None] = {}
    values: list[float] = []

    for depth in NHD_DIN_CORE_DEPTHS:
        hv = interpolate_at_depth(clean, depth)
        per_depth[depth] = _round_or_none(hv)
        if not np.isnan(hv):
            values.append(hv)

    average = round(sum(values) / len(values), 1) if values else None
    return NhdCoreHardness(hardness=average, per_depth=per_depth, count=len(values))


def calculate_nhd_threshold(norm: str, profile: pd.DataFrame) -> NhdThreshold:
    """Return the NHD threshold and how it was determined, for ISO or DIN."""
    if norm == NHD_NORM_ISO:
        return NhdThreshold(
            norm=NHD_NORM_ISO,
            threshold=NHD_ISO_THRESHOLD,
            core_hardness=None,
            note=f"Fixed ISO value: {NHD_ISO_THRESHOLD:.0f} HV",
        )

    core = calculate_din_core_hardness(profile)
    if core.hardness is None:
        return NhdThreshold(
            norm=NHD_NORM_DIN,
            threshold=None,
            core_hardness=None,
            note="Core hardness could not be determined at 2 / 2.5 / 3 mm",
            core=core,
        )

    raw = core.hardness + NHD_DIN_CORE_OFFSET
    threshold = _round_to_nearest(raw, NHD_DIN_THRESHOLD_STEP)
    return NhdThreshold(
        norm=NHD_NORM_DIN,
        threshold=threshold,
        core_hardness=core.hardness,
        note=(
            f"DIN: core hardness ({core.hardness} HV) + {NHD_DIN_CORE_OFFSET:.0f} HV "
            f"= {raw:g} HV, rounded to {threshold:g} HV "
            f"(avg. at 2, 2.5 and 3 mm)"
        ),
        core=core,
    )


def calculate_nhd_depths(profile: pd.DataFrame) -> dict[str, float]:
    """NHD depth (mm) for both ISO and DIN on the same profile."""
    depths: dict[str, float] = {}
    for norm in (NHD_NORM_ISO, NHD_NORM_DIN):
        info = calculate_nhd_threshold(norm, profile)
        depths[norm] = (
            calculate_hardness_depth(profile, info.threshold)
            if info.threshold is not None
            else float("nan")
        )
    return depths


def calculate_surface_hardness(measurements: pd.DataFrame) -> SurfaceStats:
    """Average surface hardness from a surface file (typically 3 indents)."""
    if measurements.empty or "Hardness_HV" not in measurements.columns:
        return SurfaceStats()
    values = measurements["Hardness_HV"].dropna()
    if values.empty:
        return SurfaceStats()
    return SurfaceStats(
        hardness=_round_or_none(values.mean()),
        count=int(len(values)),
        minimum=_round_or_none(values.min()),
        maximum=_round_or_none(values.max()),
    )
