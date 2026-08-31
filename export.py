"""
export.py
=========
Building the Excel report: a formatted summary sheet, one data sheet per
sample, and an optional hardness profile chart next to each data table.

Charts here are rendered with matplotlib to a PNG and embedded as an image.
The charts you see on screen are separate and live in ui_components.py --
Plotly is interactive but cannot be embedded in a .xlsx file.
"""

import io
from dataclasses import dataclass

import numpy as np
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

import labels
from processing import is_depth_within_limits

# Colours shared by the Excel charts and the on-screen charts
COLOR_PROFILE = "#1F4E79"
COLOR_THRESHOLD = "red"
COLOR_LIMIT = "#F57C00"
COLOR_IN_SPEC = "#2E7D32"
COLOR_OUT_OF_SPEC = "#C62828"
COLOR_SPEC_BAND = "#4CAF50"

HEADER_FILL = PatternFill("solid", fgColor="1F4E79")
HEADER_FONT = Font(bold=True, color="FFFFFF")
MAX_COLUMN_WIDTH = 40

XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


@dataclass
class ProfileChartOptions:
    """Everything the profile chart needs to know, for one sample."""
    threshold: float
    threshold_label: str = "Threshold"
    result_depth: float | None = None
    result_label: str = "Depth"
    depth_min: float | None = None
    depth_max: float | None = None
    core_depth: float | None = None
    title: str = ""


def _is_set(value: float | None) -> bool:
    """True when a value is usable as a number (not None, not NaN)."""
    return value is not None and not np.isnan(value)


def build_profile_chart_png(df: pd.DataFrame, options: ProfileChartOptions) -> bytes:
    """Render a hardness profile chart as PNG bytes, for embedding in Excel."""
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt

    clean = df[["Depth", "Hardness_HV"]].dropna().sort_values("Depth")
    fig, ax = plt.subplots(figsize=(7.5, 3.8), dpi=120)

    ax.plot(
        clean["Depth"], clean["Hardness_HV"],
        color=COLOR_PROFILE, marker="o", markersize=4, linewidth=2,
        label=labels.AXIS_HARDNESS,
    )
    ax.axhline(
        options.threshold, color=COLOR_THRESHOLD, linestyle="--", linewidth=1.5,
        label=f"{options.threshold_label} ({options.threshold:g} HV)",
    )

    has_limits = options.depth_min is not None and options.depth_max is not None
    if has_limits:
        ax.axvspan(options.depth_min, options.depth_max, color=COLOR_SPEC_BAND, alpha=0.12)
        for value, name in ((options.depth_min, "min"), (options.depth_max, "max")):
            ax.axvline(
                value, color=COLOR_LIMIT, linestyle="--", linewidth=1.2,
                label=f"{name} ({value:g} mm)",
            )

    if _is_set(options.core_depth):
        ax.axvline(
            options.core_depth, color=COLOR_IN_SPEC, linestyle=":", linewidth=1.5,
            label=f"Core ({options.core_depth:g} mm)",
        )

    if _is_set(options.result_depth):
        within = (
            is_depth_within_limits(options.result_depth, options.depth_min, options.depth_max)
            if has_limits
            else None
        )
        color = COLOR_OUT_OF_SPEC if within is False else COLOR_IN_SPEC
        ax.axvline(
            options.result_depth, color=color, linestyle="-", linewidth=2.2,
            label=f"{options.result_label} ({options.result_depth:g} mm)",
        )

    ax.set_title(options.title or "Hardness profile")
    ax.set_xlabel(labels.AXIS_DEPTH)
    ax.set_ylabel(labels.AXIS_HARDNESS)
    ax.grid(True, alpha=0.3)
    ax.legend(loc="best", fontsize=8)

    buffer = io.BytesIO()
    fig.savefig(buffer, format="png", bbox_inches="tight")
    plt.close(fig)
    return buffer.getvalue()


def _embed_profile_chart(worksheet, df: pd.DataFrame, options: ProfileChartOptions) -> None:
    """Place a profile chart image to the right of the data table."""
    from openpyxl.drawing.image import Image as XLImage

    image = XLImage(io.BytesIO(build_profile_chart_png(df, options)))
    image.width = 540
    image.height = 285
    anchor_column = get_column_letter(len(df.columns) + 2)
    worksheet.add_image(image, f"{anchor_column}1")


def _format_header(worksheet) -> None:
    """Style the first row and size all columns to fit their content."""
    for cell in worksheet[1]:
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center")
    for column in worksheet.columns:
        width = max(len(str(cell.value or "")) for cell in column) + 4
        worksheet.column_dimensions[column[0].column_letter].width = min(width, MAX_COLUMN_WIDTH)


def make_excel_report(
    data: dict[str, pd.DataFrame],
    summary: pd.DataFrame,
    charts: dict[str, ProfileChartOptions] | None = None,
) -> bytes:
    """
    Build the workbook in memory and return its bytes.

      Sheet 1 : the summary table, with a formatted header.
      Sheet N : the averaged-per-depth data of one sample, plus its chart.
    """
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        summary.to_excel(writer, sheet_name="Summary", index=False)
        for name, df in data.items():
            df.to_excel(writer, sheet_name=name[:31], index=False)

    buffer.seek(0)
    workbook = load_workbook(buffer)
    _format_header(workbook["Summary"])

    for name, df in data.items():
        sheet_name = name[:31]
        if charts and sheet_name in workbook.sheetnames and name in charts:
            _embed_profile_chart(workbook[sheet_name], df, charts[name])

    output = io.BytesIO()
    workbook.save(output)
    return output.getvalue()


def safe_filename(name: str, default: str) -> str:
    """Clean up a user-typed export filename and make sure it ends in .xlsx."""
    name = (name or "").strip()
    if not name:
        return default
    for char in '\\/:*?"<>|':
        name = name.replace(char, "_")
    if not name.lower().endswith(".xlsx"):
        name = f"{name}.xlsx"
    return name
