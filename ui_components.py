"""
ui_components.py
================
Streamlit UI components — sidebar, sample mapping, charts, and page workflows.

Sections:
  1. Sidebar renderers
  2. Sample mapping UI
  3. Charts
  4. CHD / SHD workflow
  5. NHD workflow
"""

import io
from collections import Counter

import numpy as np
import pandas as pd
import plotly.graph_objects as go
import streamlit as st

from processing import (
    CHOOSE_OWN, NHD_NORM_DIN,
    NHD_NORM_ISO, NO_FILE, NO_SHEET, ROOT_LOCATIONS, SAMPLE_LOCATIONS,
    HardnessMode, NHD_MODE, ProfileChartOptions,
    calculate_hardness_depth, calculate_nhd_depths, calculate_nhd_threshold,
    calculate_stats, calculate_surface_hardness, check_depth_within_limits,
    format_depth, load_uploaded_files,
    make_excel_report, process_sheet, read_raw_sheet, with_display_labels,
)


# =============================================================================
# 1. SIDEBAR
# =============================================================================

def render_sidebar(
    threshold_label: str,
    threshold_default: int,
    threshold_key: str,
    depth_limits_prefix: str | None = None,
) -> tuple[float, float | None, float | None, bool, int]:
    """
    Sidebar for CHD / SHD pages.
    Returns (threshold, depth_min, depth_max, auto_start, fallback_row).
    depth_min / depth_max are None when depth_limits_prefix is not set.
    """
    with st.sidebar:
        st.header("⚙️ Settings")
        threshold = st.number_input(threshold_label, value=threshold_default, step=10, key=threshold_key)
        depth_min: float | None = None
        depth_max: float | None = None
        if depth_limits_prefix:
            st.subheader("Depth limits")
            c1, c2 = st.columns(2)
            depth_min = c1.number_input(
                f"{depth_limits_prefix} min (mm)",
                value=0.0, min_value=0.0, step=0.01, format="%.3f",
                key=f"{threshold_key}_depth_min",
            )
            depth_max = c2.number_input(
                f"{depth_limits_prefix} max (mm)",
                value=5.0, min_value=0.0, step=0.01, format="%.3f",
                key=f"{threshold_key}_depth_max",
            )
        st.divider()
        st.subheader("Data import")
        auto_start = st.checkbox(
            "Auto-detect start row",
            value=True,
            key=f"{threshold_key}_auto",
            help="Scans column A for the first row where the sequence number equals 1.",
        )
        fallback_row = st.number_input(
            "Start row (Excel row number)",
            value=5, min_value=1, step=1,
            disabled=auto_start,
            key=f"{threshold_key}_fallback",
            help="Used when auto-detect is turned off or fails.",
        )
    return threshold, depth_min, depth_max, auto_start, fallback_row


def render_nhd_sidebar() -> tuple[str, float, float, bool, int]:
    """
    Sidebar for the NHD page.
    Returns (norm, depth_min, depth_max, auto_start, fallback_row).
    """
    with st.sidebar:
        st.header("⚙️ Settings")
        st.subheader("Standard")
        norm = st.radio(
            "NHD according to",
            [NHD_NORM_DIN, NHD_NORM_ISO],
            index=0,
            key="nhd_norm",
            help=(
                "DIN: threshold = core hardness (avg. at 2, 2.5, 3 mm) + 50 HV.\n"
                "ISO: fixed threshold of 400 HV."
            ),
        )
        st.caption(
            f"Threshold: **{400:.0f} HV** (ISO)"
            if norm == NHD_NORM_ISO
            else "Threshold: **core hardness + 50 HV** (DIN)"
        )
        st.subheader("Depth limits")
        c1, c2 = st.columns(2)
        depth_min = c1.number_input(
            "NHD min (mm)",
            value=0.0, min_value=0.0, step=0.01, format="%.3f",
            key="nhd_depth_min",
        )
        depth_max = c2.number_input(
            "NHD max (mm)",
            value=2.0, min_value=0.0, step=0.01, format="%.3f",
            key="nhd_depth_max",
        )
        st.divider()
        st.subheader("Data import")
        auto_start = st.checkbox(
            "Auto-detect start row",
            value=True,
            key="nhd_auto",
            help="Scans column A for the first row where the sequence number equals 1.",
        )
        fallback_row = st.number_input(
            "Start row (Excel row number)",
            value=5, min_value=1, step=1,
            disabled=auto_start,
            key="nhd_fallback",
        )
    return norm, depth_min, depth_max, auto_start, fallback_row


# =============================================================================
# 2. SAMPLE MAPPING UI
# =============================================================================

def _on_location_selected(prefix: str, row_id: int) -> None:
    """Pre-fill sample name and root flag when a standard location is chosen."""
    location = st.session_state.get(f"{prefix}_loc_{row_id}", CHOOSE_OWN)
    if location != CHOOSE_OWN:
        st.session_state[f"{prefix}_name_{row_id}"] = location
        st.session_state[f"{prefix}_root_{row_id}"] = location.lower() in ROOT_LOCATIONS


def _on_file_changed(prefix: str, row_id: int) -> None:
    """Reset the sheet dropdown when the source file changes."""
    st.session_state[f"{prefix}_sheet_{row_id}"] = NO_SHEET


def _on_nhd_file_changed(prefix: str, row_id: int, role: str) -> None:
    """Reset the sheet dropdown for NHD surface / profile file changes."""
    st.session_state[f"{prefix}_{role}_sheet_{row_id}"] = NO_SHEET


def _warn_duplicate_file_selection(files: list[str], *, context: str = "File") -> None:
    """Show a warning when the same uploaded file is chosen on multiple rows."""
    counts = Counter(f for f in files if f != NO_FILE)
    duplicates = [name for name, count in counts.items() if count > 1]
    if duplicates:
        listed = ", ".join(f"**{name}**" for name in duplicates)
        st.warning(f"{context} selected more than once: {listed}")


def _export_filename(name: str, default: str) -> str:
    """Normalize user-chosen export filename; fall back to default if empty."""
    name = (name or "").strip()
    if not name:
        return default
    for char in '\\/:*?"<>|':
        name = name.replace(char, "_")
    if not name.lower().endswith(".xlsx"):
        name = f"{name}.xlsx"
    return name


def _build_hardness_export_charts(
    data_per_depth: dict[str, pd.DataFrame],
    mapping: dict[str, dict],
    data_measurements: dict[str, pd.DataFrame],
    threshold: float,
    threshold_label: str,
    result_label: str,
    depth_min: float | None = None,
    depth_max: float | None = None,
    include_core: bool = False,
) -> dict[str, ProfileChartOptions]:
    """Build per-sample chart options for CHD / SHD Excel export."""
    charts: dict[str, ProfileChartOptions] = {}
    for name, df in data_per_depth.items():
        link = mapping[name]
        depth = calculate_hardness_depth(df, threshold)
        core_d = None
        if include_core:
            stats = calculate_stats(
                df, data_measurements[name], depth,
                bool(link.get("is_root", False)), True,
            )
            core_d = stats.get("Required core depth (mm)")
        charts[name] = ProfileChartOptions(
            threshold=threshold,
            threshold_label=threshold_label,
            result_depth=depth,
            result_label=result_label,
            depth_min=depth_min,
            depth_max=depth_max,
            core_depth=core_d,
            title=name,
        )
    return charts


def _build_nhd_export_charts(
    profile_data: dict[str, pd.DataFrame],
    norm: str,
    depth_min: float,
    depth_max: float,
) -> dict[str, ProfileChartOptions]:
    """Build per-sample chart options for NHD Excel export."""
    charts: dict[str, ProfileChartOptions] = {}
    for name, df in profile_data.items():
        info = calculate_nhd_threshold(norm, df)
        threshold = info.get("NHD threshold (HV)")
        if threshold is None:
            continue
        nhd_val = calculate_nhd_depths(df)[norm]
        charts[name] = ProfileChartOptions(
            threshold=threshold,
            threshold_label="NHD threshold",
            result_depth=nhd_val,
            result_label="NHD",
            depth_min=depth_min,
            depth_max=depth_max,
            title=name,
        )
    return charts


def _sample_rows(
    prefix: str,
    file_names: list[str],
    file_sheets: dict[str, list[str]],
    show_root: bool,
) -> dict[str, dict]:
    """
    Render the per-sample input rows and return the completed mapping.
    Each row = sample name, location, optional root flag, file, sheet.
    """
    rows_key   = f"{prefix}_rows"
    default_file = file_names[0] if len(file_names) == 1 else NO_FILE

    if rows_key not in st.session_state:
        st.session_state[rows_key] = [0]

    if show_root:
        widths  = [2, 1.8, 0.4, 2, 1.5, 0.35]
        headers = ["**Location**", "**Sample name**", "**Root**", "**File**", "**Sheet**", ""]
    else:
        widths  = [2.2, 2, 2.2, 1.8, 0.35]
        headers = ["**Location**", "**Sample name**", "**File**", "**Sheet**", ""]

    for col, label in zip(st.columns(widths), headers):
        col.markdown(label)

    mapping: dict[str, dict] = {}
    delete_id: int | None = None

    for row_id in st.session_state[rows_key]:
        file_key = f"{prefix}_file_{row_id}"
        if file_key not in st.session_state and default_file != NO_FILE:
            st.session_state[file_key] = default_file
        if show_root and f"{prefix}_root_{row_id}" not in st.session_state:
            st.session_state[f"{prefix}_root_{row_id}"] = False

        cols = st.columns(widths)

        cols[0].selectbox(
            "Location", [CHOOSE_OWN, *SAMPLE_LOCATIONS],
            key=f"{prefix}_loc_{row_id}",
            on_change=_on_location_selected, args=(prefix, row_id),
            label_visibility="collapsed",
        )
        name = cols[1].text_input(
            "Sample name", key=f"{prefix}_name_{row_id}",
            label_visibility="collapsed", placeholder="Sample name",
        )

        is_root = False
        if show_root:
            is_root = cols[2].checkbox(
                "Root", key=f"{prefix}_root_{row_id}",
                label_visibility="collapsed",
                help="Root: core hardness at CHD × 5.  Other: CHD × 3.",
            )
            col_file, col_sheet, col_del = 3, 4, 5
        else:
            col_file, col_sheet, col_del = 2, 3, 4

        chosen_file = cols[col_file].selectbox(
            "File", [NO_FILE, *file_names], key=file_key,
            on_change=_on_file_changed, args=(prefix, row_id),
            label_visibility="collapsed",
        )

        sheet_opts = [NO_SHEET, *file_sheets[chosen_file]] if chosen_file != NO_FILE else [NO_SHEET]
        sheet_key  = f"{prefix}_sheet_{row_id}"
        if st.session_state.get(sheet_key) not in sheet_opts:
            st.session_state[sheet_key] = NO_SHEET
        chosen_sheet = cols[col_sheet].selectbox("Sheet", sheet_opts, key=sheet_key, label_visibility="collapsed")

        cols[col_del].write("")
        if len(st.session_state[rows_key]) > 1 and cols[col_del].button("🗑", key=f"{prefix}_del_{row_id}"):
            delete_id = row_id

        name = name.strip()
        if name and chosen_file != NO_FILE and chosen_sheet != NO_SHEET:
            if name in mapping:
                st.warning(f"Duplicate sample name: **{name}**")
            else:
                location = st.session_state.get(f"{prefix}_loc_{row_id}", CHOOSE_OWN)
                mapping[name] = {
                    "location": location if location != CHOOSE_OWN else name,
                    "is_root":  is_root,
                    "file":     chosen_file,
                    "sheet":    chosen_sheet,
                }

    selected_files = [
        st.session_state.get(f"{prefix}_file_{row_id}", NO_FILE)
        for row_id in st.session_state[rows_key]
    ]
    _warn_duplicate_file_selection(selected_files)

    if delete_id is not None:
        st.session_state[rows_key] = [i for i in st.session_state[rows_key] if i != delete_id]
        st.rerun()

    if st.button("➕ Add sample", key=f"{prefix}_add"):
        st.session_state[rows_key].append(max(st.session_state[rows_key], default=0) + 1)
        st.rerun()

    return mapping


def render_sample_mapping(
    prefix: str,
    file_names: list[str],
    file_sheets: dict[str, list[str]],
    show_root: bool,
) -> dict[str, dict]:
    """Sample mapping section: header, rows table, and current-mapping preview."""
    with st.expander("📋 Map samples", expanded=True):
        st.caption(
            "Map each sample: location, name, root flag, file, and sheet."
            if show_root
            else "Map each sample: location, name, file, and sheet."
        )
        files_label = f"`{file_names[0]}`" if len(file_names) == 1 else ", ".join(f"`{n}`" for n in file_names)
        st.caption(f"**Uploaded:** {files_label}")

        # Reset rows when the uploaded file set changes
        sig_key = f"{prefix}_upload_sig"
        if st.session_state.get(sig_key) != tuple(sorted(file_names)):
            st.session_state[sig_key]           = tuple(sorted(file_names))
            st.session_state[f"{prefix}_rows"]  = [0]

        mapping = _sample_rows(prefix, file_names, file_sheets, show_root)

        if mapping:
            rows = [
                {
                    "Sample":   name,
                    "Location": info["location"],
                    "File":     info["file"],
                    "Sheet":    info["sheet"],
                    **({"Root": "Yes" if info["is_root"] else "No"} if show_root else {}),
                }
                for name, info in mapping.items()
            ]
            st.markdown("**Current mapping:**")
            st.dataframe(pd.DataFrame(rows), use_container_width=True, hide_index=True)

    return mapping


# =============================================================================
# 3. CHARTS
# =============================================================================

def _result_depth_color(
    depth: float,
    depth_min: float | None,
    depth_max: float | None,
) -> str:
    if depth_min is not None and depth_max is not None:
        if check_depth_within_limits(depth, depth_min, depth_max) == "No":
            return "#C62828"
    return "#2E7D32"


def _add_depth_limit_markers(
    fig: go.Figure,
    depth_min: float | None,
    depth_max: float | None,
    result_depth: float | None = None,
    result_label: str = "Depth",
) -> None:
    """Shade the acceptable depth range and mark min, max, and result depth."""
    if depth_min is not None and depth_max is not None:
        fig.add_vrect(
            x0=depth_min, x1=depth_max,
            fillcolor="#4CAF50", opacity=0.1,
            line_width=0, layer="below",
        )
        fig.add_vline(
            x=depth_min, line_dash="dash", line_color="#F57C00", line_width=1.5,
            annotation_text=f"min ({depth_min:g} mm)", annotation_position="bottom left",
        )
        fig.add_vline(
            x=depth_max, line_dash="dash", line_color="#F57C00", line_width=1.5,
            annotation_text=f"max ({depth_max:g} mm)", annotation_position="bottom right",
        )

    if result_depth is not None and not np.isnan(result_depth):
        color = _result_depth_color(result_depth, depth_min, depth_max)
        fig.add_vline(
            x=result_depth, line_dash="solid", line_color=color, line_width=2.5,
            annotation_text=f"{result_label} ({result_depth:g} mm)",
            annotation_position="top",
        )


def _render_depth_metric(
    label: str,
    depth: float,
    depth_min: float | None = None,
    depth_max: float | None = None,
) -> None:
    """Render a depth metric; value turns red when outside the configured limits."""
    if np.isnan(depth):
        st.metric(label, "—")
        return
    value = f"{depth:.3f} mm"
    out_of_spec = (
        depth_min is not None
        and depth_max is not None
        and check_depth_within_limits(depth, depth_min, depth_max) == "No"
    )
    if out_of_spec:
        st.markdown(
            f'<p style="margin:0;font-size:0.875rem;color:rgb(49,51,63);">{label}</p>'
            f'<p style="margin:0;font-size:1.75rem;font-weight:600;color:#C62828;">{value}</p>',
            unsafe_allow_html=True,
        )
    else:
        st.metric(label, value)


def _style_summary_depths(
    summary: pd.DataFrame,
    depth_columns: list[str],
    min_col: str,
    max_col: str,
):
    """Highlight depth values in red when they fall outside min/max."""
    def _row_style(row: pd.Series) -> list[str]:
        styles = [""] * len(row)
        if min_col not in row.index or max_col not in row.index:
            return styles
        min_v, max_v = row[min_col], row[max_col]
        for i, col in enumerate(row.index):
            if col not in depth_columns:
                if col == "Within limits" and row[col] == "No":
                    styles[i] = "color: #C62828; font-weight: 600"
                continue
            val = row[col]
            if pd.notna(val) and (val < min_v or val > max_v):
                styles[i] = "color: #C62828; font-weight: 600"
        return styles

    return summary.style.apply(_row_style, axis=1)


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
    """Hardness profile chart with threshold, limits, and optional depth markers."""
    clean = df[["Depth", "Hardness_HV"]].dropna()
    fig = go.Figure()
    fig.add_trace(go.Scatter(
        x=clean["Depth"], y=clean["Hardness_HV"],
        mode="lines+markers",
        name="Hardness (HV)",
        line=dict(color="#1F4E79", width=2),
        marker=dict(size=6),
    ))
    fig.add_hline(
        y=threshold, line_dash="dash", line_color="red",
        annotation_text=f"{threshold_label} ({threshold} HV)",
        annotation_position="top right",
    )
    if core_depth is not None and not np.isnan(core_depth):
        fig.add_vline(
            x=core_depth, line_dash="dot", line_color="#2E7D32",
            annotation_text=f"Core ({core_depth} mm)",
            annotation_position="top",
        )
    _add_depth_limit_markers(fig, depth_min, depth_max, result_depth, result_label)
    fig.update_layout(
        title=title,
        xaxis_title="Depth (mm)",
        yaxis_title="Hardness (HV)",
        hovermode="x unified",
        height=400,
    )
    return fig


def make_nhd_chart(
    df: pd.DataFrame,
    threshold: float,
    title: str,
    nhd_depth: float | None = None,
    depth_min: float | None = None,
    depth_max: float | None = None,
) -> go.Figure:
    """NHD profile chart with threshold line, limits, and NHD depth marker."""
    return make_hardness_chart(
        df, threshold, title,
        threshold_label="NHD threshold",
        result_depth=nhd_depth,
        result_label="NHD",
        depth_min=depth_min,
        depth_max=depth_max,
    )


# =============================================================================
# 4. CHD WORKFLOW
# =============================================================================

def render_chd_sidebar() -> tuple[float, float, float, bool, int]:
    """
    Sidebar for the CHD page.
    Returns (threshold, depth_min, depth_max, auto_start, fallback_row).
    """
    with st.sidebar:
        st.header("⚙️ Settings")
        threshold = st.number_input("CHD threshold (HV)", value=550, step=10, key="chd_threshold")
        st.subheader("Depth limits")
        c1, c2 = st.columns(2)
        depth_min = c1.number_input(
            "CHD min (mm)", value=0.0, min_value=0.0, step=0.01, format="%.3f",
            key="chd_depth_min",
        )
        depth_max = c2.number_input(
            "CHD max (mm)", value=5.0, min_value=0.0, step=0.01, format="%.3f",
            key="chd_depth_max",
        )
        st.divider()
        st.subheader("Data import")
        auto_start = st.checkbox(
            "Auto-detect start row", value=True, key="chd_auto",
            help="Scans column A for the first row where the sequence number equals 1.",
        )
        fallback_row = st.number_input(
            "Start row (Excel row number)", value=5, min_value=1, step=1,
            disabled=auto_start, key="chd_fallback",
            help="Used when auto-detect is turned off or fails.",
        )
    return threshold, depth_min, depth_max, auto_start, fallback_row


def render_chd_workflow(
    threshold: float,
    depth_min: float,
    depth_max: float,
    auto_start: bool,
    fallback_row: int,
) -> None:
    """CHD workflow: upload → map samples (with root flag) → preview → results → export."""
    from processing import CHD_MODE
    prefix = "chd"

    uploaded = st.file_uploader(
        "Upload Qness export file(s) (.xlsx)",
        type=["xlsx"], accept_multiple_files=True,
        key=f"{prefix}_uploader",
    )
    if not uploaded:
        st.info("Upload at least one file to get started.")
        return

    file_bytes, file_sheets = load_uploaded_files(uploaded)
    file_names = list(file_bytes.keys())

    mapping = render_sample_mapping(prefix, file_names, file_sheets, show_root=True)
    if not mapping:
        st.warning("Name at least one sample and link it to a file and sheet.")
        return

    # ── Raw data preview ─────────────────────────────────────────────────────
    with st.expander("👁️ Raw data preview", expanded=True):
        preview = st.selectbox("Sample", list(mapping.keys()), key=f"{prefix}_preview")
        link = mapping[preview]
        try:
            df_m, df_d, start_row, note = process_sheet(
                io.BytesIO(file_bytes[link["file"]]), link["sheet"], auto_start, fallback_row,
            )
            st.caption(
                f"**Location:** {link['location']} — **Root:** {'Yes' if link['is_root'] else 'No'} — "
                f"**File:** `{link['file']}` — **Sheet:** `{link['sheet']}` — **Start row:** {note}"
            )
            st.markdown("**Full sheet (first 25 rows):**")
            st.dataframe(with_display_labels(read_raw_sheet(io.BytesIO(file_bytes[link["file"]]), link["sheet"]).head(25)), use_container_width=True)
            st.markdown(f"**Individual measurements (from row {start_row}):**")
            st.dataframe(with_display_labels(df_m.head(30)), use_container_width=True)
            st.markdown("**Averaged per depth (input for CHD calculation):**")
            st.dataframe(with_display_labels(df_d), use_container_width=True)
        except Exception as e:
            st.error(f"Preview failed: {e}")

    # ── Load all samples ──────────────────────────────────────────────────────
    data_per_depth:    dict[str, pd.DataFrame] = {}
    data_measurements: dict[str, pd.DataFrame] = {}
    errors: list[str] = []

    with st.spinner("Loading data..."):
        for name, link in mapping.items():
            try:
                df_m, df_d, _, _ = process_sheet(
                    io.BytesIO(file_bytes[link["file"]]), link["sheet"], auto_start, fallback_row,
                )
                data_measurements[name] = df_m
                data_per_depth[name]    = df_d
            except Exception as e:
                errors.append(f"**{name}** (`{link['file']}` / `{link['sheet']}`): {e}")

    if errors:
        with st.expander("⚠️ Failed to load"):
            for err in errors:
                st.warning(err)
    if not data_per_depth:
        st.error("No data loaded. Check the start row setting or the sheet selection.")
        return

    # ── Summary table ─────────────────────────────────────────────────────────
    rows = []
    for name, df in data_per_depth.items():
        link  = mapping[name]
        chd   = calculate_hardness_depth(df, threshold)
        stats = calculate_stats(df, data_measurements[name], chd, bool(link["is_root"]), include_core=True)
        rows.append({
            "Sample":                    name,
            "Location":                  link["location"],
            "Root":                      "Yes" if link["is_root"] else "No",
            "File":                      link["file"],
            "Sheet":                     link["sheet"],
            "CHD (mm)":                  format_depth(chd),
            "CHD min (mm)":              depth_min,
            "CHD max (mm)":              depth_max,
            "Within limits":             check_depth_within_limits(chd, depth_min, depth_max),
            "Surface hardness (HV)":     stats.get("Surface hardness (HV)"),
            "Spread (HV)":               stats.get("Spread (HV)"),
            "Required core depth (mm)":  stats.get("Required core depth (mm)"),
            "Max measured depth (mm)":   stats.get("Max measured depth (mm)"),
            "Profile reaches core":      stats.get("Profile reaches core"),
            "Core hardness (HV)":        stats.get("Core hardness (HV)"),
            "Core hardness note":        stats.get("Core hardness note"),
        })

    summary = pd.DataFrame(rows)
    st.subheader("📊 Summary")
    st.dataframe(
        _style_summary_depths(summary, ["CHD (mm)"], "CHD min (mm)", "CHD max (mm)"),
        use_container_width=True, hide_index=True,
    )

    # ── Per-sample charts ─────────────────────────────────────────────────────
    st.subheader("📈 Hardness profiles")
    for tab, (name, df) in zip(st.tabs(list(data_per_depth.keys())), data_per_depth.items()):
        with tab:
            link  = mapping[name]
            chd   = calculate_hardness_depth(df, threshold)
            stats = calculate_stats(df, data_measurements[name], chd, bool(link["is_root"]), include_core=True)
            core_d = stats.get("Required core depth (mm)")

            st.plotly_chart(
                make_hardness_chart(
                    df, threshold, name,
                    threshold_label="CHD threshold",
                    core_depth=core_d,
                    result_depth=chd,
                    result_label="CHD",
                    depth_min=depth_min,
                    depth_max=depth_max,
                ),
                use_container_width=True,
            )
            st.caption(f"Source: `{link['file']}` → `{link['sheet']}` — {link['location']} ({'Root' if link['is_root'] else 'Flank/other'})")

            c1, c2, c3, c4 = st.columns(4)
            with c1:
                _render_depth_metric("CHD", chd, depth_min, depth_max)
            c2.metric("Surface hardness",    f"{stats.get('Surface hardness (HV)', '—')} HV")
            c3.metric("Core hardness",       f"{stats.get('Core hardness (HV)', '—')} HV")
            c4.metric("Required core depth", f"{core_d} mm" if core_d is not None else "—")

            if stats.get("Profile reaches core") == "No":
                st.warning(
                    f"Profile does not reach the required core depth. "
                    f"Required: **{core_d} mm** (CHD × {stats.get('Core factor')}), "
                    f"measured to **{stats.get('Max measured depth (mm)')} mm**."
                )
            elif stats.get("Core hardness note"):
                st.info(stats["Core hardness note"])

            if not np.isnan(chd) and check_depth_within_limits(chd, depth_min, depth_max) == "No":
                st.warning(f"CHD **{chd:.3f} mm** is outside the limits ({depth_min:.3f}–{depth_max:.3f} mm).")

            with st.expander("Individual measurements"):
                st.dataframe(with_display_labels(data_measurements[name]), use_container_width=True, hide_index=True)
            with st.expander("Averaged per depth"):
                st.dataframe(with_display_labels(df), use_container_width=True, hide_index=True)

    # ── Export ────────────────────────────────────────────────────────────────
    st.divider()
    export_name = st.text_input(
        "Excel filename",
        value=CHD_MODE.export_filename,
        key=f"{prefix}_export_filename",
        help="Name for the downloaded .xlsx file (.xlsx is added automatically if omitted).",
    )
    export_charts = _build_hardness_export_charts(
        data_per_depth, mapping, data_measurements, threshold,
        threshold_label="CHD threshold", result_label="CHD",
        depth_min=depth_min, depth_max=depth_max, include_core=True,
    )
    st.download_button(
        label="⬇️ Download Excel report (.xlsx)",
        data=make_excel_report(data_per_depth, summary, export_charts),
        file_name=_export_filename(export_name, CHD_MODE.export_filename),
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key=f"{prefix}_download",
    )


# =============================================================================
# 4b. SHD WORKFLOW
# =============================================================================

def render_shd_sidebar() -> tuple[float, bool, int]:
    """
    Sidebar for the SHD page.
    Returns (threshold, auto_start, fallback_row).
    """
    with st.sidebar:
        st.header("⚙️ Settings")
        threshold = st.number_input("SHD threshold (HV)", value=550, step=10, key="shd_threshold")
        st.divider()
        st.subheader("Data import")
        auto_start = st.checkbox(
            "Auto-detect start row", value=True, key="shd_auto",
            help="Scans column A for the first row where the sequence number equals 1.",
        )
        fallback_row = st.number_input(
            "Start row (Excel row number)", value=5, min_value=1, step=1,
            disabled=auto_start, key="shd_fallback",
        )
    return threshold, auto_start, fallback_row


def render_shd_workflow(threshold: float, auto_start: bool, fallback_row: int) -> None:
    """SHD workflow: upload → map samples → preview → results → export. No root flag or core hardness."""
    from processing import SHD_MODE
    prefix = "shd"

    uploaded = st.file_uploader(
        "Upload Qness export file(s) (.xlsx)",
        type=["xlsx"], accept_multiple_files=True,
        key=f"{prefix}_uploader",
    )
    if not uploaded:
        st.info("Upload at least one file to get started.")
        return

    file_bytes, file_sheets = load_uploaded_files(uploaded)
    file_names = list(file_bytes.keys())

    mapping = render_sample_mapping(prefix, file_names, file_sheets, show_root=False)
    if not mapping:
        st.warning("Name at least one sample and link it to a file and sheet.")
        return

    # ── Raw data preview ─────────────────────────────────────────────────────
    with st.expander("👁️ Raw data preview", expanded=True):
        preview = st.selectbox("Sample", list(mapping.keys()), key=f"{prefix}_preview")
        link = mapping[preview]
        try:
            df_m, df_d, start_row, note = process_sheet(
                io.BytesIO(file_bytes[link["file"]]), link["sheet"], auto_start, fallback_row,
            )
            st.caption(
                f"**Location:** {link['location']} — "
                f"**File:** `{link['file']}` — **Sheet:** `{link['sheet']}` — **Start row:** {note}"
            )
            st.markdown("**Full sheet (first 25 rows):**")
            st.dataframe(with_display_labels(read_raw_sheet(io.BytesIO(file_bytes[link["file"]]), link["sheet"]).head(25)), use_container_width=True)
            st.markdown(f"**Individual measurements (from row {start_row}):**")
            st.dataframe(with_display_labels(df_m.head(30)), use_container_width=True)
            st.markdown("**Averaged per depth (input for SHD calculation):**")
            st.dataframe(with_display_labels(df_d), use_container_width=True)
        except Exception as e:
            st.error(f"Preview failed: {e}")

    # ── Load all samples ──────────────────────────────────────────────────────
    data_per_depth:    dict[str, pd.DataFrame] = {}
    data_measurements: dict[str, pd.DataFrame] = {}
    errors: list[str] = []

    with st.spinner("Loading data..."):
        for name, link in mapping.items():
            try:
                df_m, df_d, _, _ = process_sheet(
                    io.BytesIO(file_bytes[link["file"]]), link["sheet"], auto_start, fallback_row,
                )
                data_measurements[name] = df_m
                data_per_depth[name]    = df_d
            except Exception as e:
                errors.append(f"**{name}** (`{link['file']}` / `{link['sheet']}`): {e}")

    if errors:
        with st.expander("⚠️ Failed to load"):
            for err in errors:
                st.warning(err)
    if not data_per_depth:
        st.error("No data loaded. Check the start row setting or the sheet selection.")
        return

    # ── Summary table ─────────────────────────────────────────────────────────
    rows = []
    for name, df in data_per_depth.items():
        link  = mapping[name]
        shd   = calculate_hardness_depth(df, threshold)
        stats = calculate_stats(df, data_measurements[name], shd, is_root=False, include_core=False)
        rows.append({
            "Sample":                name,
            "Location":              link["location"],
            "File":                  link["file"],
            "Sheet":                 link["sheet"],
            "SHD (mm)":              format_depth(shd),
            "Surface hardness (HV)": stats.get("Surface hardness (HV)"),
            "Spread (HV)":           stats.get("Spread (HV)"),
            "StDev (HV)":            stats.get("StDev (HV)"),
        })

    summary = pd.DataFrame(rows)
    st.subheader("📊 Summary")
    st.dataframe(summary, use_container_width=True, hide_index=True)

    # ── Per-sample charts ─────────────────────────────────────────────────────
    st.subheader("📈 Hardness profiles")
    for tab, (name, df) in zip(st.tabs(list(data_per_depth.keys())), data_per_depth.items()):
        with tab:
            link  = mapping[name]
            shd   = calculate_hardness_depth(df, threshold)
            stats = calculate_stats(df, data_measurements[name], shd, is_root=False, include_core=False)

            st.plotly_chart(
                make_hardness_chart(
                    df, threshold, name,
                    threshold_label="SHD threshold",
                    result_depth=shd,
                    result_label="SHD",
                ),
                use_container_width=True,
            )
            st.caption(f"Source: `{link['file']}` → `{link['sheet']}` — {link['location']}")

            c1, c2, c3 = st.columns(3)
            c1.metric("SHD",              f"{shd:.3f} mm" if not np.isnan(shd) else "—")
            c2.metric("Surface hardness", f"{stats.get('Surface hardness (HV)', '—')} HV")
            c3.metric("Spread",           f"{stats.get('Spread (HV)', '—')} HV")

            with st.expander("Individual measurements"):
                st.dataframe(with_display_labels(data_measurements[name]), use_container_width=True, hide_index=True)
            with st.expander("Averaged per depth"):
                st.dataframe(with_display_labels(df), use_container_width=True, hide_index=True)

    # ── Export ────────────────────────────────────────────────────────────────
    st.divider()
    export_name = st.text_input(
        "Excel filename",
        value=SHD_MODE.export_filename,
        key=f"{prefix}_export_filename",
        help="Name for the downloaded .xlsx file (.xlsx is added automatically if omitted).",
    )
    export_charts = _build_hardness_export_charts(
        data_per_depth, mapping, data_measurements, threshold,
        threshold_label="SHD threshold", result_label="SHD",
    )
    st.download_button(
        label="⬇️ Download Excel report (.xlsx)",
        data=make_excel_report(data_per_depth, summary, export_charts),
        file_name=_export_filename(export_name, SHD_MODE.export_filename),
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key=f"{prefix}_download",
    )


# =============================================================================
# 4c. GENERIC CHD / SHD WORKFLOW (kept for reference)
# =============================================================================

def render_hardness_workflow(
    mode: HardnessMode,
    threshold: float,
    auto_start: bool,
    fallback_row: int,
    depth_min: float | None = None,
    depth_max: float | None = None,
) -> None:
    """Full CHD / SHD workflow: upload → map → preview → results → export."""
    prefix = mode.key

    uploaded = st.file_uploader(
        "Upload Qness export file(s) (.xlsx)",
        type=["xlsx"], accept_multiple_files=True,
        key=f"{prefix}_uploader",
    )
    if not uploaded:
        st.info("Upload at least one file to get started.")
        return

    file_bytes, file_sheets = load_uploaded_files(uploaded)
    file_names = list(file_bytes.keys())

    mapping = render_sample_mapping(prefix, file_names, file_sheets, mode.show_root)
    if not mapping:
        st.warning("Name at least one sample and link it to a file and sheet.")
        return

    # ── Raw data preview ────────────────────────────────────────────────────
    with st.expander("👁️ Raw data preview", expanded=True):
        preview = st.selectbox("Sample", list(mapping.keys()), key=f"{prefix}_preview")
        link = mapping[preview]
        try:
            df_m, df_d, start_row, note = process_sheet(
                io.BytesIO(file_bytes[link["file"]]), link["sheet"], auto_start, fallback_row,
            )
            root_txt = f"**Root:** {'Yes' if link['is_root'] else 'No'} — " if mode.show_root else ""
            st.caption(
                f"**Location:** {link['location']} — {root_txt}"
                f"**File:** `{link['file']}` — **Sheet:** `{link['sheet']}` — "
                f"**Start row:** {note}"
            )
            st.markdown("**Full sheet (first 25 rows):**")
            st.dataframe(
                with_display_labels(read_raw_sheet(io.BytesIO(file_bytes[link["file"]]), link["sheet"]).head(25)),
                use_container_width=True,
            )
            st.markdown(f"**Individual measurements (from row {start_row}):**")
            st.dataframe(with_display_labels(df_m.head(30)), use_container_width=True)
            st.markdown(f"**Averaged per depth (input for {mode.key.upper()} calculation):**")
            st.dataframe(with_display_labels(df_d), use_container_width=True)
        except Exception as e:
            st.error(f"Preview failed: {e}")

    # ── Load all samples ─────────────────────────────────────────────────────
    data_per_depth:    dict[str, pd.DataFrame] = {}
    data_measurements: dict[str, pd.DataFrame] = {}
    errors: list[str] = []

    with st.spinner("Loading data..."):
        for name, link in mapping.items():
            try:
                df_m, df_d, _, _ = process_sheet(
                    io.BytesIO(file_bytes[link["file"]]), link["sheet"], auto_start, fallback_row,
                )
                data_measurements[name] = df_m
                data_per_depth[name]    = df_d
            except Exception as e:
                errors.append(f"**{name}** (`{link['file']}` / `{link['sheet']}`): {e}")

    if errors:
        with st.expander("⚠️ Failed to load"):
            for err in errors:
                st.warning(err)
    if not data_per_depth:
        st.error("No data loaded. Check the start row setting or the sheet selection.")
        return

    # ── Summary table ────────────────────────────────────────────────────────
    rows = []
    for name, df in data_per_depth.items():
        link  = mapping[name]
        depth = calculate_hardness_depth(df, threshold)
        stats = calculate_stats(df, data_measurements[name], depth, bool(link["is_root"]), mode.include_core)
        row: dict = {
            "Sample":                name,
            "Location":              link["location"],
            "File":                  link["file"],
            "Sheet":                 link["sheet"],
            mode.depth_column:       format_depth(depth),
            "Surface hardness (HV)": stats.get("Surface hardness (HV)"),
            "Spread (HV)":           stats.get("Spread (HV)"),
        }
        if mode.show_root:
            row["Root"] = "Yes" if link["is_root"] else "No"
        if mode.include_core:
            row.update({
                "Required core depth (mm)": stats.get("Required core depth (mm)"),
                "Max measured depth (mm)":  stats.get("Max measured depth (mm)"),
                "Profile reaches core":     stats.get("Profile reaches core"),
                "Core hardness (HV)":       stats.get("Core hardness (HV)"),
                "Core hardness note":       stats.get("Core hardness note"),
            })
        if depth_min is not None and depth_max is not None:
            limit_prefix = mode.key.upper()
            row[f"{limit_prefix} min (mm)"] = depth_min
            row[f"{limit_prefix} max (mm)"] = depth_max
            row["Within limits"] = check_depth_within_limits(depth, depth_min, depth_max)
        rows.append(row)

    summary = pd.DataFrame(rows)
    st.subheader("📊 Summary")
    if depth_min is not None and depth_max is not None:
        depth_col = mode.depth_column
        st.dataframe(
            _style_summary_depths(summary, [depth_col], f"{mode.key.upper()} min (mm)", f"{mode.key.upper()} max (mm)"),
            use_container_width=True,
            hide_index=True,
        )
    else:
        st.dataframe(summary, use_container_width=True, hide_index=True)

    # ── Per-sample charts ────────────────────────────────────────────────────
    st.subheader("📈 Hardness profiles")
    for tab, (name, df) in zip(st.tabs(list(data_per_depth.keys())), data_per_depth.items()):
        with tab:
            link      = mapping[name]
            depth_val = calculate_hardness_depth(df, threshold)
            stats     = calculate_stats(df, data_measurements[name], depth_val, bool(link["is_root"]), mode.include_core)
            core_d    = stats.get("Required core depth (mm)") if mode.include_core else None

            st.plotly_chart(
                make_hardness_chart(
                    df, threshold, name,
                    threshold_label=mode.threshold_label,
                    core_depth=core_d,
                    result_depth=depth_val,
                    result_label=mode.key.upper(),
                    depth_min=depth_min,
                    depth_max=depth_max,
                ),
                use_container_width=True,
            )
            loc_txt = f" ({'Root' if link['is_root'] else 'Flank/other'})" if mode.show_root else ""
            st.caption(f"Source: `{link['file']}` → `{link['sheet']}` — {link['location']}{loc_txt}")

            if mode.include_core:
                c1, c2, c3, c4 = st.columns(4)
                with c1:
                    _render_depth_metric(mode.key.upper(), depth_val, depth_min, depth_max)
                c2.metric("Surface hardness",      f"{stats.get('Surface hardness (HV)', '—')} HV")
                c3.metric("Core hardness",         f"{stats.get('Core hardness (HV)', '—')} HV")
                c4.metric("Required core depth",   f"{core_d} mm" if core_d is not None else "—")

                if stats.get("Profile reaches core") == "No":
                    st.warning(
                        f"Profile does not reach the required core depth. "
                        f"Required: **{core_d} mm** (CHD × {stats.get('Core factor')}), "
                        f"measured to **{stats.get('Max measured depth (mm)')} mm**."
                    )
                elif stats.get("Core hardness note"):
                    st.info(stats["Core hardness note"])
                if depth_min is not None and depth_max is not None and not np.isnan(depth_val):
                    if check_depth_within_limits(depth_val, depth_min, depth_max) == "No":
                        st.warning(
                            f"{mode.key.upper()} **{depth_val:.3f} mm** is outside the limits "
                            f"({depth_min:.3f}–{depth_max:.3f} mm)."
                        )
            else:
                c1, c2, c3 = st.columns(3)
                with c1:
                    _render_depth_metric(mode.key.upper(), depth_val, depth_min, depth_max)
                c2.metric("Surface hardness", f"{stats.get('Surface hardness (HV)', '—')} HV")
                c3.metric("Spread",           f"{stats.get('Spread (HV)', '—')} HV")

            with st.expander("Individual measurements"):
                st.dataframe(with_display_labels(data_measurements[name]), use_container_width=True, hide_index=True)
            with st.expander("Averaged per depth"):
                st.dataframe(with_display_labels(df), use_container_width=True, hide_index=True)

    # ── Export ───────────────────────────────────────────────────────────────
    st.divider()
    export_name = st.text_input(
        "Excel filename",
        value=mode.export_filename,
        key=f"{prefix}_export_filename",
        help="Name for the downloaded .xlsx file (.xlsx is added automatically if omitted).",
    )
    export_charts = _build_hardness_export_charts(
        data_per_depth, mapping, data_measurements, threshold,
        threshold_label=mode.threshold_label,
        result_label=mode.key.upper(),
        depth_min=depth_min,
        depth_max=depth_max,
        include_core=mode.include_core,
    )
    st.download_button(
        label="⬇️ Download Excel report (.xlsx)",
        data=make_excel_report(data_per_depth, summary, export_charts),
        file_name=_export_filename(export_name, mode.export_filename),
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key=f"{prefix}_download",
    )


# =============================================================================
# 5. NHD WORKFLOW
# =============================================================================

def _nhd_sample_rows(
    prefix: str,
    file_names: list[str],
    file_sheets: dict[str, list[str]],
) -> dict[str, dict]:
    """Render the NHD sample rows (two files each: surface + profile)."""
    rows_key     = f"{prefix}_rows"
    default_file = file_names[0] if len(file_names) == 1 else NO_FILE

    if rows_key not in st.session_state:
        st.session_state[rows_key] = [0]

    widths  = [1.8, 1.6, 1.1, 1.6, 1.1, 0.3]
    headers = ["**Sample name**", "**Surface file**", "**Surface sheet**", "**Profile file**", "**Profile sheet**", ""]
    for col, label in zip(st.columns(widths), headers):
        col.markdown(label)

    mapping: dict[str, dict] = {}
    delete_id: int | None = None

    for row_id in st.session_state[rows_key]:
        for role in ("surf", "prof"):
            key = f"{prefix}_{role}_file_{row_id}"
            if key not in st.session_state and default_file != NO_FILE:
                st.session_state[key] = default_file

        cols = st.columns(widths)

        name = cols[0].text_input(
            "Sample name", key=f"{prefix}_name_{row_id}",
            label_visibility="collapsed", placeholder="e.g. B2614-1",
        )

        for col_idx, role, label in ((1, "surf", "Surface file"), (3, "prof", "Profile file")):
            file_key = f"{prefix}_{role}_file_{row_id}"
            chosen   = cols[col_idx].selectbox(
                label, [NO_FILE, *file_names], key=file_key,
                on_change=_on_nhd_file_changed, args=(prefix, row_id, role),
                label_visibility="collapsed",
            )
            sheet_opts = [NO_SHEET, *file_sheets[chosen]] if chosen != NO_FILE else [NO_SHEET]
            sheet_key  = f"{prefix}_{role}_sheet_{row_id}"
            if st.session_state.get(sheet_key) not in sheet_opts:
                st.session_state[sheet_key] = NO_SHEET
            cols[col_idx + 1].selectbox(
                f"{label} sheet", sheet_opts, key=sheet_key, label_visibility="collapsed",
            )

        cols[5].write("")
        if len(st.session_state[rows_key]) > 1 and cols[5].button("🗑", key=f"{prefix}_del_{row_id}"):
            delete_id = row_id

        name = name.strip()
        surf_file  = st.session_state.get(f"{prefix}_surf_file_{row_id}",  NO_FILE)
        surf_sheet = st.session_state.get(f"{prefix}_surf_sheet_{row_id}", NO_SHEET)
        prof_file  = st.session_state.get(f"{prefix}_prof_file_{row_id}",  NO_FILE)
        prof_sheet = st.session_state.get(f"{prefix}_prof_sheet_{row_id}", NO_SHEET)

        if name and surf_file != NO_FILE and surf_sheet != NO_SHEET and prof_file != NO_FILE and prof_sheet != NO_SHEET:
            if name in mapping:
                st.warning(f"Duplicate sample name: **{name}**")
            else:
                mapping[name] = {
                    "surf_file": surf_file, "surf_sheet": surf_sheet,
                    "prof_file": prof_file, "prof_sheet": prof_sheet,
                }

    row_ids = st.session_state[rows_key]
    _warn_duplicate_file_selection(
        [st.session_state.get(f"{prefix}_surf_file_{row_id}", NO_FILE) for row_id in row_ids],
        context="Surface file",
    )
    _warn_duplicate_file_selection(
        [st.session_state.get(f"{prefix}_prof_file_{row_id}", NO_FILE) for row_id in row_ids],
        context="Profile file",
    )

    if delete_id is not None:
        st.session_state[rows_key] = [i for i in st.session_state[rows_key] if i != delete_id]
        st.rerun()

    if st.button("➕ Add sample", key=f"{prefix}_add"):
        st.session_state[rows_key].append(max(st.session_state[rows_key], default=0) + 1)
        st.rerun()

    return mapping


def render_nhd_workflow(
    norm: str,
    auto_start: bool,
    fallback_row: int,
    depth_min: float,
    depth_max: float,
) -> None:
    """NHD workflow: surface + profile file per sample, ISO or DIN threshold."""
    prefix = "nhd"

    uploaded = st.file_uploader(
        "Upload Qness export file(s) (.xlsx)",
        type=["xlsx"], accept_multiple_files=True,
        key=f"{prefix}_uploader",
    )
    if not uploaded:
        st.info("Upload at least one file to get started.")
        return

    file_bytes, file_sheets = load_uploaded_files(uploaded)
    file_names = list(file_bytes.keys())

    # ── Sample mapping ───────────────────────────────────────────────────────
    with st.expander("📋 Map samples", expanded=True):
        st.caption("Per sample: a **surface file** (3 indents) and a **profile file** (hardness vs. depth).")
        files_label = f"`{file_names[0]}`" if len(file_names) == 1 else ", ".join(f"`{n}`" for n in file_names)
        st.caption(f"**Uploaded:** {files_label}")

        sig_key = f"{prefix}_upload_sig"
        if st.session_state.get(sig_key) != tuple(sorted(file_names)):
            st.session_state[sig_key]          = tuple(sorted(file_names))
            st.session_state[f"{prefix}_rows"] = [0]

        mapping = _nhd_sample_rows(prefix, file_names, file_sheets)

        if mapping:
            st.markdown("**Current mapping:**")
            st.dataframe(
                pd.DataFrame([
                    {"Sample": n, "Surface file": v["surf_file"], "Surface sheet": v["surf_sheet"],
                     "Profile file": v["prof_file"], "Profile sheet": v["prof_sheet"]}
                    for n, v in mapping.items()
                ]),
                use_container_width=True, hide_index=True,
            )

    if not mapping:
        st.warning("Link at least one sample to a surface and profile file.")
        return

    # ── Raw data preview ─────────────────────────────────────────────────────
    with st.expander("👁️ Raw data preview", expanded=True):
        preview = st.selectbox("Sample", list(mapping.keys()), key=f"{prefix}_preview")
        link = mapping[preview]
        tab_surf, tab_prof = st.tabs(["Surface", "Profile"])
        with tab_surf:
            try:
                df_s, _, _, note_s = process_sheet(
                    io.BytesIO(file_bytes[link["surf_file"]]), link["surf_sheet"], auto_start, fallback_row,
                )
                st.caption(f"`{link['surf_file']}` / `{link['surf_sheet']}` — {note_s}")
                st.dataframe(with_display_labels(df_s), use_container_width=True)
            except Exception as e:
                st.error(f"Surface preview failed: {e}")
        with tab_prof:
            try:
                _, df_pd, _, note_p = process_sheet(
                    io.BytesIO(file_bytes[link["prof_file"]]), link["prof_sheet"], auto_start, fallback_row,
                )
                st.caption(f"`{link['prof_file']}` / `{link['prof_sheet']}` — {note_p}")
                st.markdown("**Averaged per depth:**")
                st.dataframe(with_display_labels(df_pd), use_container_width=True)
            except Exception as e:
                st.error(f"Profile preview failed: {e}")

    # ── Load all samples ─────────────────────────────────────────────────────
    profile_data: dict[str, pd.DataFrame] = {}
    surface_data: dict[str, pd.DataFrame] = {}
    errors: list[str] = []

    with st.spinner("Loading data..."):
        for name, link in mapping.items():
            try:
                df_sm, _, _, _ = process_sheet(
                    io.BytesIO(file_bytes[link["surf_file"]]), link["surf_sheet"], auto_start, fallback_row,
                )
                surface_data[name] = df_sm
                _, df_pd, _, _  = process_sheet(
                    io.BytesIO(file_bytes[link["prof_file"]]), link["prof_sheet"], auto_start, fallback_row,
                )
                profile_data[name] = df_pd
            except Exception as e:
                errors.append(f"**{name}**: {e}")

    if errors:
        with st.expander("⚠️ Failed to load"):
            for err in errors:
                st.warning(err)
    if not profile_data:
        st.error("No profile data loaded.")
        return

    # ── Summary table ────────────────────────────────────────────────────────
    rows = []
    for name, df_prof in profile_data.items():
        link       = mapping[name]
        surf_stats = calculate_surface_hardness(surface_data.get(name, pd.DataFrame()))
        nhd_depths = calculate_nhd_depths(df_prof)
        nhd_din    = nhd_depths[NHD_NORM_DIN]
        nhd_iso    = nhd_depths[NHD_NORM_ISO]
        nhd_active = nhd_depths[norm]
        prof_w     = df_prof["Hardness_HV"].dropna()

        rows.append({
            "Sample":                    name,
            "Surface file":              link["surf_file"],
            "Profile file":              link["prof_file"],
            "Surface hardness (HV)":   surf_stats.get("Surface hardness (HV)"),
            "Surface measurement count": surf_stats.get("Surface measurement count"),
            "NHD DIN (mm)":              format_depth(nhd_din),
            "NHD ISO (mm)":              format_depth(nhd_iso),
            "NHD min (mm)":              depth_min,
            "NHD max (mm)":              depth_max,
            "Within limits":             check_depth_within_limits(nhd_active, depth_min, depth_max),
            "Profile spread (HV)":       round(prof_w.max() - prof_w.min(), 1) if len(prof_w) > 1 else None,
        })

    summary = pd.DataFrame(rows)
    st.subheader("📊 Summary")
    st.dataframe(
        _style_summary_depths(summary, ["NHD DIN (mm)", "NHD ISO (mm)"], "NHD min (mm)", "NHD max (mm)"),
        use_container_width=True,
        hide_index=True,
    )

    # ── Per-sample charts ────────────────────────────────────────────────────
    st.subheader("📈 Profiles per sample")
    for tab, (name, df_prof) in zip(st.tabs(list(profile_data.keys())), profile_data.items()):
        with tab:
            link           = mapping[name]
            surf_stats     = calculate_surface_hardness(surface_data.get(name, pd.DataFrame()))
            threshold_info = calculate_nhd_threshold(norm, df_prof)
            threshold      = threshold_info.get("NHD threshold (HV)")
            nhd_depths     = calculate_nhd_depths(df_prof)
            nhd_val        = nhd_depths[norm]

            if threshold is not None:
                st.plotly_chart(
                    make_nhd_chart(df_prof, threshold, name, nhd_val, depth_min, depth_max),
                    use_container_width=True,
                )
            st.caption(f"Surface: `{link['surf_file']}` — Profile: `{link['prof_file']}`")

            c1, c2, c3, c4 = st.columns(4)
            with c1:
                _render_depth_metric("NHD", nhd_val, depth_min, depth_max)
            c2.metric("Surface hardness", f"{surf_stats.get('Surface hardness (HV)', '—')} HV")
            c3.metric("NHD threshold",    f"{threshold} HV" if threshold is not None else "—")
            if norm == NHD_NORM_DIN:
                c4.metric("Core hardness", f"{threshold_info.get('Core hardness (HV)', '—')} HV")
            else:
                c4.metric("Standard", norm)

            if not np.isnan(nhd_val) and check_depth_within_limits(nhd_val, depth_min, depth_max) == "No":
                st.warning(
                    f"NHD **{nhd_val:.3f} mm** is outside the limits "
                    f"({depth_min:.3f}–{depth_max:.3f} mm)."
                )

            with st.expander("Surface measurements"):
                st.dataframe(with_display_labels(surface_data.get(name, pd.DataFrame())), use_container_width=True, hide_index=True)
            with st.expander("Profile — averaged per depth"):
                st.dataframe(with_display_labels(df_prof), use_container_width=True, hide_index=True)

    # ── Export ───────────────────────────────────────────────────────────────
    st.divider()
    export_name = st.text_input(
        "Excel filename",
        value=NHD_MODE.export_filename,
        key=f"{prefix}_export_filename",
        help="Name for the downloaded .xlsx file (.xlsx is added automatically if omitted).",
    )
    export_charts = _build_nhd_export_charts(profile_data, norm, depth_min, depth_max)
    st.download_button(
        label="⬇️ Download Excel report (.xlsx)",
        data=make_excel_report(profile_data, summary, export_charts),
        file_name=_export_filename(export_name, NHD_MODE.export_filename),
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key=f"{prefix}_download",
    )