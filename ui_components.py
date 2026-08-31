"""
ui_components.py
================
Everything that appears on screen. All calculations live in processing.py,
all Excel handling in export.py, all user-facing text in labels.py.

CHD and SHD share one workflow (render_hardness_workflow); their differences
are described by the HardnessMode objects in processing.py. NHD has its own
workflow because each sample there needs two files instead of one.

Sections:
  1. Session-state keys
  2. Loading uploaded files
  3. Sidebars
  4. Sample mapping
  5. On-screen charts
  6. CHD / SHD workflow
  7. NHD workflow
"""

import io
from collections import Counter
from dataclasses import dataclass
from typing import NamedTuple

import numpy as np
import pandas as pd
import plotly.graph_objects as go
import streamlit as st

import database
import labels
from export import (
    COLOR_IN_SPEC, COLOR_LIMIT, COLOR_OUT_OF_SPEC, COLOR_PROFILE, COLOR_SPEC_BAND,
    COLOR_THRESHOLD, XLSX_MIME, ProfileChartOptions, make_excel_report, safe_filename,
)
from processing import (
    ISO_18203_SHD_DEFAULT_MIN_HV, ISO_18203_SHD_MAX_HV, ISO_18203_SHD_MIN_HV,
    NHD_NORM_DIN, NHD_NORM_ISO, ROOT_LOCATIONS, SAMPLE_LOCATIONS,
    HardnessMode, LoadedSheet, NhdThreshold, SampleStats, SurfaceStats,
    calculate_hardness_depth, calculate_nhd_depths, calculate_nhd_threshold,
    calculate_stats, calculate_surface_hardness, format_depth,
    hv_to_hrc, is_depth_within_limits, iso_18203_shd_hardness_limit,
    process_sheet, read_raw_sheet,
)

UPLOAD_PROMPT = "Upload Qness export file(s) (.xlsx)"
UPLOAD_HINT = "Upload at least one file to get started."
NO_DATA_ERROR = "No data loaded. Check the start row setting or the sheet selection."


# =============================================================================
# 1. SESSION-STATE KEYS
# =============================================================================
# Streamlit identifies widgets by a string key. A typo does not raise -- it
# silently creates a second widget that forgets its value. Always use _key().

def _key(prefix: str, *parts) -> str:
    """Build a session-state key, e.g. _key('chd', 'sheet', 3) -> 'chd_sheet_3'."""
    return "_".join([prefix, *(str(part) for part in parts)])


def _row_ids(prefix: str) -> list[int]:
    """The ids of the sample rows currently shown, creating the first one if needed."""
    key = _key(prefix, "rows")
    if key not in st.session_state:
        st.session_state[key] = [0]
    return st.session_state[key]


def _reset_rows_on_new_upload(prefix: str, file_names: list[str]) -> None:
    """Start over with a single empty row whenever the set of uploaded files changes."""
    signature = tuple(sorted(file_names))
    signature_key = _key(prefix, "upload_signature")
    if st.session_state.get(signature_key) != signature:
        st.session_state[signature_key] = signature
        st.session_state[_key(prefix, "rows")] = [0]


def _finish_rows(prefix: str, delete_id: int | None) -> None:
    """Apply a pending row deletion, then draw the 'Add sample' button."""
    if delete_id is not None:
        st.session_state[_key(prefix, "rows")] = [i for i in _row_ids(prefix) if i != delete_id]
        st.rerun()

    if st.button("➕ Add sample", key=_key(prefix, "add")):
        st.session_state[_key(prefix, "rows")].append(max(_row_ids(prefix), default=0) + 1)
        st.rerun()


def _delete_button(column, prefix: str, row_id: int) -> bool:
    """A row's delete button. Hidden while only one row is left."""
    column.write("")
    if len(_row_ids(prefix)) <= 1:
        return False
    return column.button("🗑", key=_key(prefix, "delete", row_id))


# =============================================================================
# 2. LOADING UPLOADED FILES
# =============================================================================

def load_uploaded_files(uploaded_files) -> tuple[dict[str, bytes], dict[str, list[str]]]:
    """
    Read every uploaded file into memory and list its sheet names.

    getvalue(), not read(): Streamlit reuses the same file object across
    reruns, so read() returns empty bytes the second time.
    """
    file_bytes: dict[str, bytes] = {}
    file_sheets: dict[str, list[str]] = {}
    for uploaded in uploaded_files:
        content = uploaded.getvalue()
        file_bytes[uploaded.name] = content
        file_sheets[uploaded.name] = pd.ExcelFile(io.BytesIO(content)).sheet_names
    return file_bytes, file_sheets


# Streamlit reruns the whole script on every click, so cache the parsing. The
# key is the file content, so re-uploading an edited file re-reads it.
@st.cache_data(show_spinner=False)
def load_sheet(file_bytes: bytes, sheet_name: str, auto_start: bool, fallback_row: int) -> LoadedSheet:
    """Cached wrapper around processing.process_sheet."""
    return process_sheet(io.BytesIO(file_bytes), sheet_name, auto_start, fallback_row)


@st.cache_data(show_spinner=False)
def load_raw_sheet(file_bytes: bytes, sheet_name: str) -> pd.DataFrame:
    """Cached wrapper around processing.read_raw_sheet, for the preview."""
    return read_raw_sheet(io.BytesIO(file_bytes), sheet_name)


def with_display_labels(df: pd.DataFrame) -> pd.DataFrame:
    """Rename internal column names to the labels shown to the user."""
    return df.rename(columns={k: v for k, v in labels.COLUMN_LABELS.items() if k in df.columns})


def as_text(df: pd.DataFrame) -> pd.DataFrame:
    """
    Render every cell as text, for the raw sheet preview.

    A Qness sheet mixes header text and numbers in one column, which Streamlit
    cannot display without logging an error. Strings avoid that.
    """
    return df.astype(object).where(df.notna(), "").astype(str)


def _upload_section(prefix: str) -> tuple[dict[str, bytes], dict[str, list[str]]] | None:
    """Render the file uploader. Returns None when nothing has been uploaded yet."""
    uploaded = st.file_uploader(
        UPLOAD_PROMPT, type=["xlsx"], accept_multiple_files=True, key=_key(prefix, "uploader"),
    )
    if not uploaded:
        st.info(UPLOAD_HINT)
        return None
    return load_uploaded_files(uploaded)


# =============================================================================
# 3. SIDEBARS
# =============================================================================

class HardnessSettings(NamedTuple):
    """Everything the CHD / SHD sidebar collects."""
    threshold: float | None       # None when the ISO 18203 lookup found no limit
    depth_min: float
    depth_max: float
    auto_start: bool
    fallback_row: int
    min_surface_hardness: float | None = None   # only set for ISO 18203 modes


class NhdSettings(NamedTuple):
    """Everything the NHD sidebar collects."""
    norm: str
    depth_min: float
    depth_max: float
    auto_start: bool
    fallback_row: int


# Whatever the sidebar of the current page returned. The parts shared by both
# (depth_min, depth_max, auto_start, fallback_row) are all the export and
# archiving code touches.
Settings = HardnessSettings | NhdSettings


def _render_depth_limits(prefix: str, label: str, min_default: float, max_default: float) -> tuple[float, float]:
    """The min/max depth inputs, shared by all three pages."""
    st.subheader("Depth limits")
    left, right = st.columns(2)
    depth_min = left.number_input(
        f"{label} min (mm)", value=min_default, min_value=0.0, step=0.01, format="%.3f",
        key=_key(prefix, "depth_min"),
    )
    depth_max = right.number_input(
        f"{label} max (mm)", value=max_default, min_value=0.0, step=0.01, format="%.3f",
        key=_key(prefix, "depth_max"),
    )
    return depth_min, depth_max


def _render_import_settings(prefix: str) -> tuple[bool, int]:
    """The start-row detection settings, shared by all three pages."""
    st.divider()
    st.subheader("Data import")
    auto_start = st.checkbox(
        "Auto-detect start row", value=True, key=_key(prefix, "auto"),
        help="Scans column A for the first row where the sequence number equals 1.",
    )
    fallback_row = st.number_input(
        "Start row (Excel row number)", value=5, min_value=1, step=1,
        disabled=auto_start, key=_key(prefix, "fallback"),
        help="Used when auto-detect is turned off or fails.",
    )
    return auto_start, fallback_row


def _render_iso_18203_limit(prefix: str) -> tuple[float, float | None]:
    """
    Minimum surface hardness input; the limit comes from ISO 18203 Table 1.

    Returns (minimum surface hardness, hardness limit). The limit is None when
    the value falls outside the table; the workflow reports that in the main
    area rather than blanking the page from here.

    The float() around the default is required: st.number_input rejects a mix
    of int and float across value/min_value/max_value/step.
    """
    st.subheader("ISO 18203")
    min_surface = st.number_input(
        "Minimum surface hardness (HV)",
        value=float(ISO_18203_SHD_DEFAULT_MIN_HV),
        min_value=float(ISO_18203_SHD_MIN_HV),
        max_value=float(ISO_18203_SHD_MAX_HV),
        step=5.0,
        key=_key(prefix, "min_surface_hv"),
        help=(
            "ISO 18203:2016 Table 1: the SHD hardness limit is looked up from "
            "this specified minimum surface hardness."
        ),
    )
    lookup = iso_18203_shd_hardness_limit(min_surface)
    if lookup.hardness_limit is None:
        st.warning(lookup.note)
    else:
        st.caption(f"Hardness limit: **{lookup.hardness_limit:g} HV** ({lookup.band_label})")
    return float(min_surface), lookup.hardness_limit


def render_hardness_sidebar(mode: HardnessMode) -> HardnessSettings:
    """Sidebar for the CHD and SHD pages."""
    with st.sidebar:
        st.header("⚙️ Settings")
        min_surface: float | None = None
        if mode.use_iso_18203_limit:
            min_surface, threshold = _render_iso_18203_limit(mode.key)
        else:
            threshold = st.number_input(
                mode.threshold_label, value=mode.threshold_default, step=10,
                key=_key(mode.key, "threshold"),
            )
        depth_min, depth_max = _render_depth_limits(
            mode.key, mode.label, mode.depth_min_default, mode.depth_max_default,
        )
        auto_start, fallback_row = _render_import_settings(mode.key)
    return HardnessSettings(
        threshold, depth_min, depth_max, auto_start, fallback_row, min_surface,
    )


def render_nhd_sidebar(mode: HardnessMode) -> NhdSettings:
    """Sidebar for the NHD page. The threshold follows from the chosen norm."""
    with st.sidebar:
        st.header("⚙️ Settings")
        st.subheader("Standard")
        norm = st.radio(
            "NHD according to", [NHD_NORM_DIN, NHD_NORM_ISO], index=0, key=_key(mode.key, "norm"),
            help=(
                "DIN: threshold = core hardness (avg. at 2, 2.5, 3 mm) + 50 HV, "
                "rounded to the nearest 10 HV.\n"
                "ISO: fixed threshold of 400 HV."
            ),
        )
        st.caption(
            "Threshold: **400 HV** (ISO)"
            if norm == NHD_NORM_ISO
            else "Threshold: **core hardness + 50 HV**, rounded to nearest 10 HV (DIN)"
        )
        depth_min, depth_max = _render_depth_limits(
            mode.key, mode.label, mode.depth_min_default, mode.depth_max_default,
        )
        auto_start, fallback_row = _render_import_settings(mode.key)
    return NhdSettings(norm, depth_min, depth_max, auto_start, fallback_row)


# =============================================================================
# 4. SAMPLE MAPPING
# =============================================================================

@dataclass(frozen=True)
class SampleLink:
    """Which file and sheet one CHD / SHD sample comes from."""
    location: str
    is_root: bool
    file: str
    sheet: str


@dataclass(frozen=True)
class NhdSampleLink:
    """An NHD sample needs two sources: surface indents and a depth profile."""
    surface_file: str
    surface_sheet: str
    profile_file: str
    profile_sheet: str


def _on_location_selected(prefix: str, row_id: int) -> None:
    """Pre-fill the sample name and root flag when a standard location is chosen."""
    location = st.session_state.get(_key(prefix, "location", row_id), labels.CHOOSE_OWN)
    if location != labels.CHOOSE_OWN:
        st.session_state[_key(prefix, "name", row_id)] = location
        st.session_state[_key(prefix, "root", row_id)] = location.lower() in ROOT_LOCATIONS


def _on_file_changed(prefix: str, role: str, row_id: int) -> None:
    """A different file means the previously chosen sheet may not exist any more."""
    st.session_state[_key(prefix, role, "sheet", row_id)] = labels.NO_SHEET


def _file_selectbox(column, prefix: str, role: str, row_id: int,
                    file_names: list[str], label: str) -> str:
    """A file dropdown. Pre-selects the file when only one was uploaded."""
    key = _key(prefix, role, "file", row_id)
    default_file = file_names[0] if len(file_names) == 1 else labels.NO_FILE
    if key not in st.session_state and default_file != labels.NO_FILE:
        st.session_state[key] = default_file
    return column.selectbox(
        label, [labels.NO_FILE, *file_names], key=key,
        on_change=_on_file_changed, args=(prefix, role, row_id),
        label_visibility="collapsed",
    )


def _sheet_selectbox(column, prefix: str, role: str, row_id: int,
                     chosen_file: str, file_sheets: dict[str, list[str]], label: str) -> str:
    """A sheet dropdown, listing the sheets of the file chosen on this row."""
    options = (
        [labels.NO_SHEET, *file_sheets[chosen_file]]
        if chosen_file != labels.NO_FILE
        else [labels.NO_SHEET]
    )
    key = _key(prefix, role, "sheet", row_id)
    if st.session_state.get(key) not in options:
        st.session_state[key] = labels.NO_SHEET
    return column.selectbox(label, options, key=key, label_visibility="collapsed")


def _warn_duplicate_files(files: list[str], context: str = "File") -> None:
    """Warn when the same uploaded file is used on more than one row."""
    counts = Counter(name for name in files if name != labels.NO_FILE)
    duplicates = [name for name, count in counts.items() if count > 1]
    if duplicates:
        listed = ", ".join(f"**{name}**" for name in duplicates)
        st.warning(f"{context} selected more than once: {listed}")


def _sample_rows(prefix: str, file_names: list[str], file_sheets: dict[str, list[str]],
                 show_root: bool) -> dict[str, SampleLink]:
    """Render the CHD / SHD sample rows and return the completed mapping."""
    if show_root:
        widths = [2, 1.8, 0.4, 2, 1.5, 0.35]
        headers = ["**Location**", "**Sample name**", "**Root**", "**File**", "**Sheet**", ""]
    else:
        widths = [2.2, 2, 2.2, 1.8, 0.35]
        headers = ["**Location**", "**Sample name**", "**File**", "**Sheet**", ""]

    for column, header in zip(st.columns(widths), headers):
        column.markdown(header)

    mapping: dict[str, SampleLink] = {}
    delete_id: int | None = None

    for row_id in list(_row_ids(prefix)):
        columns = st.columns(widths)

        columns[0].selectbox(
            "Location", [labels.CHOOSE_OWN, *SAMPLE_LOCATIONS],
            key=_key(prefix, "location", row_id),
            on_change=_on_location_selected, args=(prefix, row_id),
            label_visibility="collapsed",
        )
        name = columns[1].text_input(
            "Sample name", key=_key(prefix, "name", row_id),
            label_visibility="collapsed", placeholder="Sample name",
        )

        is_root = False
        if show_root:
            is_root = columns[2].checkbox(
                "Root", key=_key(prefix, "root", row_id), label_visibility="collapsed",
                help="Root: core hardness at CHD × 5.  Other: CHD × 3.",
            )
            file_col, sheet_col, delete_col = 3, 4, 5
        else:
            file_col, sheet_col, delete_col = 2, 3, 4

        chosen_file = _file_selectbox(columns[file_col], prefix, "main", row_id, file_names, "File")
        chosen_sheet = _sheet_selectbox(
            columns[sheet_col], prefix, "main", row_id, chosen_file, file_sheets, "Sheet",
        )

        if _delete_button(columns[delete_col], prefix, row_id):
            delete_id = row_id

        name = name.strip()
        if name and chosen_file != labels.NO_FILE and chosen_sheet != labels.NO_SHEET:
            if name in mapping:
                st.warning(f"Duplicate sample name: **{name}**")
            else:
                location = st.session_state.get(_key(prefix, "location", row_id), labels.CHOOSE_OWN)
                mapping[name] = SampleLink(
                    location=location if location != labels.CHOOSE_OWN else name,
                    is_root=is_root,
                    file=chosen_file,
                    sheet=chosen_sheet,
                )

    _warn_duplicate_files([
        st.session_state.get(_key(prefix, "main", "file", row_id), labels.NO_FILE)
        for row_id in _row_ids(prefix)
    ])
    _finish_rows(prefix, delete_id)
    return mapping


def _nhd_sample_rows(prefix: str, file_names: list[str],
                     file_sheets: dict[str, list[str]]) -> dict[str, NhdSampleLink]:
    """Render the NHD sample rows (a surface file and a profile file per sample)."""
    widths = [1.8, 1.6, 1.1, 1.6, 1.1, 0.3]
    headers = [
        "**Sample name**", "**Surface file**", "**Surface sheet**",
        "**Profile file**", "**Profile sheet**", "",
    ]
    for column, header in zip(st.columns(widths), headers):
        column.markdown(header)

    mapping: dict[str, NhdSampleLink] = {}
    delete_id: int | None = None

    for row_id in list(_row_ids(prefix)):
        columns = st.columns(widths)

        name = columns[0].text_input(
            "Sample name", key=_key(prefix, "name", row_id),
            label_visibility="collapsed", placeholder="e.g. B2614-1",
        )

        chosen: dict[str, tuple[str, str]] = {}
        for column_index, role, role_label in ((1, "surface", "Surface"), (3, "profile", "Profile")):
            file_name = _file_selectbox(
                columns[column_index], prefix, role, row_id, file_names, f"{role_label} file",
            )
            sheet_name = _sheet_selectbox(
                columns[column_index + 1], prefix, role, row_id, file_name, file_sheets,
                f"{role_label} sheet",
            )
            chosen[role] = (file_name, sheet_name)

        if _delete_button(columns[5], prefix, row_id):
            delete_id = row_id

        name = name.strip()
        complete = all(
            file_name != labels.NO_FILE and sheet_name != labels.NO_SHEET
            for file_name, sheet_name in chosen.values()
        )
        if name and complete:
            if name in mapping:
                st.warning(f"Duplicate sample name: **{name}**")
            else:
                mapping[name] = NhdSampleLink(
                    surface_file=chosen["surface"][0], surface_sheet=chosen["surface"][1],
                    profile_file=chosen["profile"][0], profile_sheet=chosen["profile"][1],
                )

    for role, context in (("surface", "Surface file"), ("profile", "Profile file")):
        _warn_duplicate_files(
            [
                st.session_state.get(_key(prefix, role, "file", row_id), labels.NO_FILE)
                for row_id in _row_ids(prefix)
            ],
            context=context,
        )
    _finish_rows(prefix, delete_id)
    return mapping


def _render_uploaded_caption(file_names: list[str]) -> None:
    """List the uploaded filenames above the mapping table."""
    listed = ", ".join(f"`{name}`" for name in file_names)
    st.caption(f"**Uploaded:** {listed}")


def render_sample_mapping(prefix: str, file_names: list[str], file_sheets: dict[str, list[str]],
                          show_root: bool) -> dict[str, SampleLink]:
    """The CHD / SHD sample mapping section, plus a preview of the current mapping."""
    with st.expander("📋 Map samples", expanded=True):
        st.caption(
            "Map each sample: location, name, root flag, file, and sheet."
            if show_root
            else "Map each sample: location, name, file, and sheet."
        )
        _render_uploaded_caption(file_names)
        _reset_rows_on_new_upload(prefix, file_names)
        mapping = _sample_rows(prefix, file_names, file_sheets, show_root)

        if mapping:
            st.markdown("**Current mapping:**")
            st.dataframe(
                pd.DataFrame([
                    {
                        "Sample": name,
                        "Location": link.location,
                        **({"Root": labels.yes_no(link.is_root)} if show_root else {}),
                        "File": link.file,
                        "Sheet": link.sheet,
                    }
                    for name, link in mapping.items()
                ]),
                width="stretch", hide_index=True,
            )
    return mapping


def render_nhd_sample_mapping(prefix: str, file_names: list[str],
                              file_sheets: dict[str, list[str]]) -> dict[str, NhdSampleLink]:
    """The NHD sample mapping section, plus a preview of the current mapping."""
    with st.expander("📋 Map samples", expanded=True):
        st.caption("Per sample: a **surface file** (3 indents) and a **profile file** (hardness vs. depth).")
        _render_uploaded_caption(file_names)
        _reset_rows_on_new_upload(prefix, file_names)
        mapping = _nhd_sample_rows(prefix, file_names, file_sheets)

        if mapping:
            st.markdown("**Current mapping:**")
            st.dataframe(
                pd.DataFrame([
                    {
                        "Sample": name,
                        "Surface file": link.surface_file, "Surface sheet": link.surface_sheet,
                        "Profile file": link.profile_file, "Profile sheet": link.profile_sheet,
                    }
                    for name, link in mapping.items()
                ]),
                width="stretch", hide_index=True,
            )
    return mapping


# =============================================================================
# 5. ON-SCREEN CHARTS
# =============================================================================

def make_hardness_chart(
    df: pd.DataFrame,
    threshold: float,
    title: str,
    threshold_label: str = "Threshold",
    core_depth: float | None = None,
    result_depth: float | None = None,
    result_label: str = "Depth",
    depth_min: float | None = None,
    depth_max: float | None = None,
) -> go.Figure:
    """Interactive hardness profile with the threshold, the limits, and the result."""
    clean = df[["Depth", "Hardness_HV"]].dropna()
    figure = go.Figure()
    figure.add_trace(go.Scatter(
        x=clean["Depth"], y=clean["Hardness_HV"],
        mode="lines+markers", name=labels.AXIS_HARDNESS,
        line=dict(color=COLOR_PROFILE, width=2), marker=dict(size=6),
    ))
    figure.add_hline(
        y=threshold, line_dash="dash", line_color=COLOR_THRESHOLD,
        annotation_text=f"{threshold_label} ({threshold:g} HV)",
        annotation_position="top right",
    )

    if core_depth is not None and not np.isnan(core_depth):
        figure.add_vline(
            x=core_depth, line_dash="dot", line_color=COLOR_IN_SPEC,
            annotation_text=f"Core ({core_depth:g} mm)", annotation_position="top",
        )

    has_limits = depth_min is not None and depth_max is not None
    if has_limits:
        figure.add_vrect(
            x0=depth_min, x1=depth_max, fillcolor=COLOR_SPEC_BAND,
            opacity=0.1, line_width=0, layer="below",
        )
        for value, name, position in (
            (depth_min, "min", "bottom left"),
            (depth_max, "max", "bottom right"),
        ):
            figure.add_vline(
                x=value, line_dash="dash", line_color=COLOR_LIMIT, line_width=1.5,
                annotation_text=f"{name} ({value:g} mm)", annotation_position=position,
            )

    if result_depth is not None and not np.isnan(result_depth):
        within = is_depth_within_limits(result_depth, depth_min, depth_max) if has_limits else None
        figure.add_vline(
            x=result_depth, line_dash="solid",
            line_color=COLOR_OUT_OF_SPEC if within is False else COLOR_IN_SPEC, line_width=2.5,
            annotation_text=f"{result_label} ({result_depth:g} mm)", annotation_position="top",
        )

    figure.update_layout(
        title=title, xaxis_title=labels.AXIS_DEPTH, yaxis_title=labels.AXIS_HARDNESS,
        hovermode="x unified", height=400,
    )
    return figure


def _render_depth_metric(label: str, depth: float, depth_min: float | None = None,
                         depth_max: float | None = None) -> None:
    """A depth metric, red when outside the configured limits."""
    if depth is None or np.isnan(depth):
        st.metric(label, labels.EMPTY)
        return

    value = f"{depth:.3f} mm"
    within = (
        is_depth_within_limits(depth, depth_min, depth_max)
        if depth_min is not None and depth_max is not None
        else None
    )
    if within is False:
        st.markdown(
            f'<p style="margin:0;font-size:0.875rem;color:rgb(49,51,63);">{label}</p>'
            f'<p style="margin:0;font-size:1.75rem;font-weight:600;color:{COLOR_OUT_OF_SPEC};">{value}</p>',
            unsafe_allow_html=True,
        )
    else:
        st.metric(label, value)


def _style_summary_depths(summary: pd.DataFrame, depth_columns: list[str],
                          min_column: str, max_column: str):
    """Colour depth values red where they fall outside their min/max."""
    highlight = f"color: {COLOR_OUT_OF_SPEC}; font-weight: 600"

    def style_row(row: pd.Series) -> list[str]:
        styles = [""] * len(row)
        if min_column not in row.index or max_column not in row.index:
            return styles
        minimum, maximum = row[min_column], row[max_column]
        for i, column in enumerate(row.index):
            if column not in depth_columns:
                if column == "Within limits" and row[column] == labels.NO:
                    styles[i] = highlight
                continue
            value = row[column]
            if pd.notna(value) and not (minimum <= value <= maximum):
                styles[i] = highlight
        return styles

    return summary.style.apply(style_row, axis=1)


def _render_summary(summary: pd.DataFrame, depth_columns: list[str], label: str,
                    has_limits: bool) -> None:
    """Draw the summary table, styled when depth limits are in play."""
    st.subheader("📊 Summary")
    if has_limits:
        st.dataframe(
            _style_summary_depths(summary, depth_columns, f"{label} min (mm)", f"{label} max (mm)"),
            width="stretch", hide_index=True,
        )
    else:
        st.dataframe(summary, width="stretch", hide_index=True)


def _render_export(prefix: str, mode: HardnessMode, data: dict[str, pd.DataFrame],
                   summary: pd.DataFrame, charts: dict[str, ProfileChartOptions],
                   settings: Settings, records: list[database.SampleRecord]) -> None:
    """
    The filename input and the download button, shared by all three pages.

    st.download_button gives the browser the file at render time and returns
    True on the rerun the click causes. So by the time we archive, the user
    already has their copy and nothing here can take it away.
    """
    st.divider()
    export_name = st.text_input(
        "Excel filename", value=mode.export_filename, key=_key(prefix, "export_filename"),
        help="Name for the downloaded .xlsx file (.xlsx is added automatically if omitted).",
    )
    file_name = safe_filename(export_name, mode.export_filename)
    report_bytes = make_excel_report(data, summary, charts)

    downloaded = st.download_button(
        label="⬇️ Download Excel report (.xlsx)",
        data=report_bytes,
        file_name=file_name,
        mime=XLSX_MIME,
        key=_key(prefix, "download"),
    )

    if downloaded:
        _archive_report(mode, file_name, settings, records, report_bytes)


def _archive_report(mode: HardnessMode, file_name: str, settings: Settings,
                    records: list[database.SampleRecord], report_bytes: bytes) -> None:
    """
    Store the downloaded report in the background.

    Silent when it works, and silent when no archive is configured. Deleting
    old chart images to make room is normal and stays silent too. Only two
    things are worth interrupting for, because both need someone to act.
    """
    if not database.is_configured():
        return

    with st.spinner("Archiving report..."):
        try:
            result = database.save_report(
                mode_key=mode.key,
                file_name=file_name,
                settings=settings._asdict(),
                samples=records,
                report_bytes=report_bytes,
            )
        except Exception as error:
            st.warning(f"The report was downloaded, but archiving it failed: {error}")
            return

    if result.charts_skipped:
        st.warning(
            f"The report was archived, but {result.charts_skipped} chart image(s) did not "
            "fit in image storage even after clearing space. All measurements were stored, "
            "and the charts can be regenerated from them."
        )


def _render_load_errors(errors: list[str]) -> None:
    """Collapse any per-sample load failures into one expander."""
    if errors:
        with st.expander("⚠️ Failed to load"):
            for error in errors:
                st.warning(error)


# =============================================================================
# 6. CHD / SHD WORKFLOW
# =============================================================================

@dataclass
class SampleResult:
    """One processed sample. Calculated once, then reused by table, chart and export."""
    name: str
    link: SampleLink
    measurements: pd.DataFrame
    per_depth: pd.DataFrame
    depth: float
    stats: SampleStats


def _load_samples(mapping: dict[str, SampleLink], file_bytes: dict[str, bytes],
                  settings: HardnessSettings, mode: HardnessMode) -> tuple[list[SampleResult], list[str]]:
    """Load and calculate every mapped sample. Returns the results and any errors."""
    results: list[SampleResult] = []
    errors: list[str] = []

    for name, link in mapping.items():
        try:
            sheet = load_sheet(
                file_bytes[link.file], link.sheet, settings.auto_start, settings.fallback_row,
            )
        except Exception as error:
            errors.append(f"**{name}** (`{link.file}` / `{link.sheet}`): {error}")
            continue

        depth = calculate_hardness_depth(sheet.per_depth, settings.threshold)
        results.append(SampleResult(
            name=name,
            link=link,
            measurements=sheet.measurements,
            per_depth=sheet.per_depth,
            depth=depth,
            stats=calculate_stats(
                sheet.per_depth, sheet.measurements, depth, link.is_root, mode.include_core,
            ),
        ))

    return results, errors


def _render_preview(prefix: str, mapping: dict[str, SampleLink], file_bytes: dict[str, bytes],
                    settings: HardnessSettings, mode: HardnessMode) -> None:
    """Show the raw sheet and the processed data for one chosen sample."""
    with st.expander("👁️ Raw data preview", expanded=True):
        chosen = st.selectbox("Sample", list(mapping.keys()), key=_key(prefix, "preview"))
        link = mapping[chosen]
        try:
            sheet = load_sheet(
                file_bytes[link.file], link.sheet, settings.auto_start, settings.fallback_row,
            )
            root_text = f"**Root:** {labels.yes_no(link.is_root)} — " if mode.show_root else ""
            st.caption(
                f"**Location:** {link.location} — {root_text}"
                f"**File:** `{link.file}` — **Sheet:** `{link.sheet}` — **Start row:** {sheet.note}"
            )
            st.markdown("**Full sheet (first 25 rows):**")
            st.dataframe(
                as_text(with_display_labels(load_raw_sheet(file_bytes[link.file], link.sheet).head(25))),
                width="stretch",
            )
            st.markdown(f"**Individual measurements (from row {sheet.start_row}):**")
            st.dataframe(with_display_labels(sheet.measurements.head(30)), width="stretch")
            st.markdown(f"**Averaged per depth (input for the {mode.label} calculation):**")
            st.dataframe(with_display_labels(sheet.per_depth), width="stretch")
        except Exception as error:
            st.error(f"Preview failed: {error}")


def _summary_row(result: SampleResult, mode: HardnessMode, settings: HardnessSettings) -> dict:
    """One row of the summary table. This is the only place these labels appear."""
    row: dict = {"Sample": result.name, "Location": result.link.location}
    if mode.show_root:
        row["Root"] = labels.yes_no(result.link.is_root)

    row.update({
        "File": result.link.file,
        "Sheet": result.link.sheet,
        mode.depth_column: format_depth(result.depth),
        f"{mode.label} min (mm)": settings.depth_min,
        f"{mode.label} max (mm)": settings.depth_max,
        "Within limits": labels.yes_no(
            is_depth_within_limits(result.depth, settings.depth_min, settings.depth_max)
        ),
    })
    if settings.min_surface_hardness is not None:
        row["Min. surface hardness (HV)"] = settings.min_surface_hardness
        row["Hardness limit (HV)"] = settings.threshold
    row.update({
        "Surface hardness (HV)": result.stats.surface_hardness,
        "Surface hardness (HRC)": result.stats.surface_hardness_hrc,
        "Spread (HV)": result.stats.spread,
        "StDev (HV)": result.stats.st_dev,
    })

    core = result.stats.core
    if core is not None:
        row.update({
            "Required core depth (mm)": core.required_depth,
            "Max measured depth (mm)": core.max_measured_depth,
            "Profile reaches core": labels.yes_no(core.reaches_core),
            "Core hardness (HV)": core.hardness,
            "Core hardness (HRC)": core.hardness_hrc,
            "Core hardness note": core.note,
        })
    return row


def _render_sample_tab(result: SampleResult, mode: HardnessMode, settings: HardnessSettings) -> None:
    """Chart, metrics, warnings, and raw tables for one sample."""
    core = result.stats.core
    core_depth = core.required_depth if core else None

    st.plotly_chart(
        make_hardness_chart(
            result.per_depth, settings.threshold, result.name,
            threshold_label=mode.threshold_label,
            core_depth=core_depth,
            result_depth=result.depth,
            result_label=mode.label,
            depth_min=settings.depth_min,
            depth_max=settings.depth_max,
        ),
        width="stretch",
    )

    root_text = (
        f" ({'Root' if result.link.is_root else 'Flank/other'})" if mode.show_root else ""
    )
    st.caption(f"Source: `{result.link.file}` → `{result.link.sheet}` — {result.link.location}{root_text}")

    if core is not None:
        first, second, third, fourth = st.columns(4)
        with first:
            _render_depth_metric(mode.label, result.depth, settings.depth_min, settings.depth_max)
        second.metric(
            "Surface hardness",
            labels.format_hardness(result.stats.surface_hardness, result.stats.surface_hardness_hrc),
        )
        third.metric("Core hardness", labels.format_hardness(core.hardness, core.hardness_hrc))
        fourth.metric("Required core depth", labels.format_mm(core.required_depth))

        if core.reaches_core is False:
            st.warning(
                f"Profile does not reach the required core depth. "
                f"Required: **{labels.format_mm(core.required_depth)}** "
                f"({mode.label} × {core.factor}), "
                f"measured to **{labels.format_mm(core.max_measured_depth)}**."
            )
        elif core.note:
            st.info(core.note)
    else:
        first, second, third = st.columns(3)
        with first:
            _render_depth_metric(mode.label, result.depth, settings.depth_min, settings.depth_max)
        second.metric(
            "Surface hardness",
            labels.format_hardness(result.stats.surface_hardness, result.stats.surface_hardness_hrc),
        )
        third.metric("Spread", labels.format_hv(result.stats.spread))
        if settings.min_surface_hardness is not None:
            st.caption(
                f"Hardness limit **{labels.format_hv(settings.threshold)}** from "
                f"minimum surface hardness **{labels.format_hv(settings.min_surface_hardness)}** "
                f"(ISO 18203:2016 Table 1)."
            )

    if is_depth_within_limits(result.depth, settings.depth_min, settings.depth_max) is False:
        st.warning(
            f"{mode.label} **{result.depth:.3f} mm** is outside the limits "
            f"({settings.depth_min:.3f}–{settings.depth_max:.3f} mm)."
        )

    with st.expander("Individual measurements"):
        st.dataframe(with_display_labels(result.measurements), width="stretch", hide_index=True)
    with st.expander("Averaged per depth"):
        st.dataframe(with_display_labels(result.per_depth), width="stretch", hide_index=True)


def _build_export_charts(results: list[SampleResult], mode: HardnessMode,
                         settings: HardnessSettings) -> dict[str, ProfileChartOptions]:
    """Chart settings per sample for the Excel export, reusing the calculated results."""
    return {
        result.name: ProfileChartOptions(
            threshold=settings.threshold,
            threshold_label=mode.threshold_label,
            result_depth=result.depth,
            result_label=mode.label,
            depth_min=settings.depth_min,
            depth_max=settings.depth_max,
            core_depth=result.stats.core.required_depth if result.stats.core else None,
            title=result.name,
        )
        for result in results
    }


def _sample_records(results: list[SampleResult], summary: pd.DataFrame,
                    charts: dict[str, ProfileChartOptions], mode: HardnessMode,
                    settings: HardnessSettings) -> list[database.SampleRecord]:
    """Translate CHD / SHD results into the shape database.py stores."""
    summary_rows = {row["Sample"]: row for row in summary.to_dict("records")}
    return [
        database.SampleRecord(
            name=result.name,
            source_file=result.link.file,
            source_sheet=result.link.sheet,
            summary=summary_rows.get(result.name, {}),
            profile=result.per_depth,
            indents=result.measurements,
            location=result.link.location,
            is_root=result.link.is_root if mode.show_root else None,
            depth_mm=format_depth(result.depth),
            within_limits=is_depth_within_limits(
                result.depth, settings.depth_min, settings.depth_max,
            ),
            chart=charts.get(result.name),
        )
        for result in results
    ]


def render_hardness_workflow(mode: HardnessMode, settings: HardnessSettings) -> None:
    """
    The complete CHD / SHD page: upload → map → preview → results → export.

    CHD and SHD share this one function; everything that differs comes from the
    HardnessMode passed in.
    """
    prefix = mode.key

    if settings.threshold is None:
        st.error(
            "No hardness limit could be determined. Choose a minimum surface hardness "
            "that falls inside ISO 18203:2016 Table 1 in the sidebar."
        )
        return

    uploaded = _upload_section(prefix)
    if uploaded is None:
        return
    file_bytes, file_sheets = uploaded

    mapping = render_sample_mapping(prefix, list(file_bytes), file_sheets, mode.show_root)
    if not mapping:
        st.warning("Name at least one sample and link it to a file and sheet.")
        return

    _render_preview(prefix, mapping, file_bytes, settings, mode)

    with st.spinner("Loading data..."):
        results, errors = _load_samples(mapping, file_bytes, settings, mode)

    _render_load_errors(errors)
    if not results:
        st.error(NO_DATA_ERROR)
        return

    summary = pd.DataFrame([_summary_row(result, mode, settings) for result in results])
    _render_summary(summary, [mode.depth_column], mode.label, has_limits=True)

    st.subheader("📈 Hardness profiles")
    for tab, result in zip(st.tabs([result.name for result in results]), results):
        with tab:
            _render_sample_tab(result, mode, settings)

    charts = _build_export_charts(results, mode, settings)
    _render_export(
        prefix, mode,
        {result.name: result.per_depth for result in results},
        summary,
        charts,
        settings,
        _sample_records(results, summary, charts, mode, settings),
    )


# =============================================================================
# 7. NHD WORKFLOW
# =============================================================================

@dataclass
class NhdResult:
    """One fully processed NHD sample: surface file plus depth profile."""
    name: str
    link: NhdSampleLink
    surface: pd.DataFrame           # the surface file's individual indents
    profile: pd.DataFrame           # the profile file, averaged per depth
    profile_indents: pd.DataFrame   # the profile file's individual indents
    surface_stats: SurfaceStats
    threshold: NhdThreshold
    depths: dict[str, float]   # NHD depth per norm (ISO and DIN)


def _load_nhd_samples(mapping: dict[str, NhdSampleLink], file_bytes: dict[str, bytes],
                      settings: NhdSettings) -> tuple[list[NhdResult], list[str]]:
    """Load both files for every mapped NHD sample and calculate the results."""
    results: list[NhdResult] = []
    errors: list[str] = []

    for name, link in mapping.items():
        try:
            surface = load_sheet(
                file_bytes[link.surface_file], link.surface_sheet,
                settings.auto_start, settings.fallback_row,
            )
            profile = load_sheet(
                file_bytes[link.profile_file], link.profile_sheet,
                settings.auto_start, settings.fallback_row,
            )
        except Exception as error:
            errors.append(f"**{name}**: {error}")
            continue

        results.append(NhdResult(
            name=name,
            link=link,
            surface=surface.measurements,
            profile=profile.per_depth,
            profile_indents=profile.measurements,
            surface_stats=calculate_surface_hardness(surface.measurements),
            threshold=calculate_nhd_threshold(settings.norm, profile.per_depth),
            depths=calculate_nhd_depths(profile.per_depth),
        ))

    return results, errors


def _render_nhd_preview(prefix: str, mapping: dict[str, NhdSampleLink],
                        file_bytes: dict[str, bytes], settings: NhdSettings) -> None:
    """Show the surface data and the profile data for one chosen sample."""
    with st.expander("👁️ Raw data preview", expanded=True):
        chosen = st.selectbox("Sample", list(mapping.keys()), key=_key(prefix, "preview"))
        link = mapping[chosen]
        surface_tab, profile_tab = st.tabs(["Surface", "Profile"])

        with surface_tab:
            try:
                sheet = load_sheet(
                    file_bytes[link.surface_file], link.surface_sheet,
                    settings.auto_start, settings.fallback_row,
                )
                st.caption(f"`{link.surface_file}` / `{link.surface_sheet}` — {sheet.note}")
                st.dataframe(with_display_labels(sheet.measurements), width="stretch")
            except Exception as error:
                st.error(f"Surface preview failed: {error}")

        with profile_tab:
            try:
                sheet = load_sheet(
                    file_bytes[link.profile_file], link.profile_sheet,
                    settings.auto_start, settings.fallback_row,
                )
                st.caption(f"`{link.profile_file}` / `{link.profile_sheet}` — {sheet.note}")
                st.markdown("**Averaged per depth:**")
                st.dataframe(with_display_labels(sheet.per_depth), width="stretch")
            except Exception as error:
                st.error(f"Profile preview failed: {error}")


def _nhd_summary_row(result: NhdResult, settings: NhdSettings) -> dict:
    """One row of the NHD summary table. Both norms are always reported."""
    profile_values = result.profile["Hardness_HV"].dropna()
    active_depth = result.depths[settings.norm]
    return {
        "Sample": result.name,
        "Surface file": result.link.surface_file,
        "Profile file": result.link.profile_file,
        "Surface hardness (HV)": result.surface_stats.hardness,
        "Surface hardness (HRC)": result.surface_stats.hardness_hrc,
        "Surface measurement count": result.surface_stats.count,
        "NHD DIN (mm)": format_depth(result.depths[NHD_NORM_DIN]),
        "NHD ISO (mm)": format_depth(result.depths[NHD_NORM_ISO]),
        "NHD min (mm)": settings.depth_min,
        "NHD max (mm)": settings.depth_max,
        "Within limits": labels.yes_no(
            is_depth_within_limits(active_depth, settings.depth_min, settings.depth_max)
        ),
        "Profile spread (HV)": (
            round(profile_values.max() - profile_values.min(), 1)
            if len(profile_values) > 1
            else None
        ),
    }


def _render_nhd_sample_tab(result: NhdResult, settings: NhdSettings) -> None:
    """Chart, metrics, warnings, and raw tables for one NHD sample."""
    depth = result.depths[settings.norm]
    threshold = result.threshold.threshold

    if threshold is not None:
        st.plotly_chart(
            make_hardness_chart(
                result.profile, threshold, result.name,
                threshold_label="NHD threshold",
                result_depth=depth,
                result_label="NHD",
                depth_min=settings.depth_min,
                depth_max=settings.depth_max,
            ),
            width="stretch",
        )
    else:
        st.warning(result.threshold.note)

    st.caption(f"Surface: `{result.link.surface_file}` — Profile: `{result.link.profile_file}`")

    first, second, third, fourth = st.columns(4)
    with first:
        _render_depth_metric("NHD", depth, settings.depth_min, settings.depth_max)
    second.metric(
        "Surface hardness",
        labels.format_hardness(result.surface_stats.hardness, result.surface_stats.hardness_hrc),
    )
    third.metric("NHD threshold", labels.format_hv(threshold))
    if settings.norm == NHD_NORM_DIN:
        fourth.metric(
            "Core hardness",
            labels.format_hardness(
                result.threshold.core_hardness, hv_to_hrc(result.threshold.core_hardness),
            ),
        )
    else:
        fourth.metric("Standard", settings.norm)

    if result.threshold.core is not None:
        st.caption(
            " — ".join(
                f"{labels.nhd_core_depth_label(core_depth)}: {labels.format_hv(value)}"
                for core_depth, value in result.threshold.core.per_depth.items()
            )
        )

    if is_depth_within_limits(depth, settings.depth_min, settings.depth_max) is False:
        st.warning(
            f"NHD **{depth:.3f} mm** is outside the limits "
            f"({settings.depth_min:.3f}–{settings.depth_max:.3f} mm)."
        )

    with st.expander("Surface measurements"):
        st.dataframe(with_display_labels(result.surface), width="stretch", hide_index=True)
    with st.expander("Profile — averaged per depth"):
        st.dataframe(with_display_labels(result.profile), width="stretch", hide_index=True)


def _build_nhd_export_charts(results: list[NhdResult],
                             settings: NhdSettings) -> dict[str, ProfileChartOptions]:
    """Chart settings per sample for the NHD Excel export."""
    return {
        result.name: ProfileChartOptions(
            threshold=result.threshold.threshold,
            threshold_label="NHD threshold",
            result_depth=result.depths[settings.norm],
            result_label="NHD",
            depth_min=settings.depth_min,
            depth_max=settings.depth_max,
            title=result.name,
        )
        for result in results
        if result.threshold.threshold is not None
    }


def _nhd_sample_records(results: list[NhdResult], summary: pd.DataFrame,
                        charts: dict[str, ProfileChartOptions],
                        settings: NhdSettings) -> list[database.SampleRecord]:
    """
    Translate NHD results into the shape database.py stores.

    An NHD sample has two source files. The profile is the measurement series,
    so source_file names that one; the surface indents go in beside them,
    marked with their own source.
    """
    summary_rows = {row["Sample"]: row for row in summary.to_dict("records")}
    return [
        database.SampleRecord(
            name=result.name,
            source_file=result.link.profile_file,
            source_sheet=result.link.profile_sheet,
            summary=summary_rows.get(result.name, {}),
            profile=result.profile,
            indents=result.profile_indents,
            depth_mm=format_depth(result.depths[settings.norm]),
            within_limits=is_depth_within_limits(
                result.depths[settings.norm], settings.depth_min, settings.depth_max,
            ),
            surface_indents=result.surface,
            chart=charts.get(result.name),
        )
        for result in results
    ]


def render_nhd_workflow(mode: HardnessMode, settings: NhdSettings) -> None:
    """The complete NHD page: a surface file and a profile file per sample."""
    prefix = mode.key

    uploaded = _upload_section(prefix)
    if uploaded is None:
        return
    file_bytes, file_sheets = uploaded

    mapping = render_nhd_sample_mapping(prefix, list(file_bytes), file_sheets)
    if not mapping:
        st.warning("Link at least one sample to a surface and profile file.")
        return

    _render_nhd_preview(prefix, mapping, file_bytes, settings)

    with st.spinner("Loading data..."):
        results, errors = _load_nhd_samples(mapping, file_bytes, settings)

    _render_load_errors(errors)
    if not results:
        st.error(NO_DATA_ERROR)
        return

    summary = pd.DataFrame([_nhd_summary_row(result, settings) for result in results])
    _render_summary(summary, ["NHD DIN (mm)", "NHD ISO (mm)"], mode.label, has_limits=True)

    st.subheader("📈 Profiles per sample")
    for tab, result in zip(st.tabs([result.name for result in results]), results):
        with tab:
            _render_nhd_sample_tab(result, settings)

    charts = _build_nhd_export_charts(results, settings)
    _render_export(
        prefix, mode,
        {result.name: result.profile for result in results},
        summary,
        charts,
        settings,
        _nhd_sample_records(results, summary, charts, settings),
    )
