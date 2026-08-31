"""
labels.py
=========
All user-facing text in one place.

Change a label here and it changes everywhere at once: on screen, in the
charts, and in the Excel export. Nothing in this file does any calculation,
so it is safe to edit without understanding the rest of the code.
"""

# Shown wherever a value is unknown or not applicable
EMPTY = "—"
YES = "Yes"
NO = "No"

# Sentinel options in the dropdown menus
NO_SHEET = "— not selected —"
NO_FILE = "— select file —"
CHOOSE_OWN = "— custom name —"

# Internal column name -> label shown to the user.
# The internal names come from COLUMN_NAMES in processing.py.
COLUMN_LABELS = {
    "Iteration":      "Sequence number",
    "Hardness_HV":    "Hardness (HV)",
    "Hardness_HRC":   "Hardness (HRC)",
    "Indent_load":    "Indent load",
    "Depth":          "Distance from edge (mm)",
    # Indent positions, as read from the Qness file (measurements table only)
    "Indent_spacing": "X distance from reference",
    "X":              "Relative X position",
    "Y":              "Relative Y position",
    # Spread of the indents at one depth (per-depth table only)
    "Indent_count":   "Number of indents",
    "Hardness_max":   "Highest (HV)",
    "Hardness_min":   "Lowest (HV)",
    "Hardness_stdev": "St. dev (HV)",
}

# Axis titles for the hardness profile charts
AXIS_DEPTH = COLUMN_LABELS["Depth"]
AXIS_HARDNESS = COLUMN_LABELS["Hardness_HV"]


def yes_no(value: bool | None) -> str:
    """Format a tri-state flag: True -> 'Yes', False -> 'No', None -> '—'."""
    if value is None:
        return EMPTY
    return YES if value else NO


def format_hv(value: float | None) -> str:
    """Format a hardness value as '312 HV', or '—' when missing."""
    return EMPTY if value is None else f"{value:g} HV"


def format_hardness(hv: float | None, hrc: float | None) -> str:
    """
    Format a hardness as '312 HV · 31.2 HRC'.

    Falls back to HV alone when the value lies outside the range the HV-to-HRC
    conversion covers, so a missing HRC never reads as an error.
    """
    if hv is None:
        return EMPTY
    if hrc is None:
        return f"{hv:g} HV"
    return f"{hv:g} HV · {hrc:g} HRC"


def format_mm(value: float | None) -> str:
    """Format a depth value as '1.234 mm', or '—' when missing."""
    return EMPTY if value is None else f"{value:g} mm"


def nhd_core_depth_label(depth: float) -> str:
    """Label for a DIN core-hardness measuring depth, e.g. 'HV @ 2.5 mm'."""
    return f"HV @ {depth:g} mm"
