# Hardness Data Processing

A Streamlit app that turns Qness hardness-tester exports into CHD, SHD and NHD
reports: hardening depth, surface hardness, core hardness, profile charts, and a
formatted Excel report.

## Quick start

```bash
pip install -r requirements.txt
streamlit run app.py
```

The app opens in a browser with three pages in the sidebar. Upload one or more
`.xlsx` files exported from the Qness tester, link each sample to a file and a
sheet, and the results appear immediately.

## The three measurement types

| Page | Stands for | Threshold comes from | Extras |
|------|-----------|----------------------|--------|
| **CHD** | Case Hardening Depth (carburised) | typed in, default 550 HV | core hardness at CHD × 3, or × 5 for tooth-root samples |
| **SHD** | Surface Hardening Depth (induction) | ISO 18203:2016 Table 1, looked up from the specified minimum surface hardness | — |
| **NHD** | Nitriding Hardness Depth | ISO: fixed 400 HV · DIN: core hardness + 50 HV | needs two files per sample: surface indents and a depth profile |

All three share the same idea: find the depth at which hardness crosses a
threshold, by linear interpolation between the two surrounding measurements.

## Project structure

| File | Lines | Responsibility |
|------|------:|----------------|
| [`app.py`](app.py) | 20 | Entry point. Registers the three pages, nothing else. |
| [`pages/chd.py`](pages/chd.py) · [`nhd.py`](pages/nhd.py) · [`shd.py`](pages/shd.py) | 11 each | Title, caption, sidebar, workflow. Two lines of real logic per page. |
| [`ui_components.py`](ui_components.py) | ~1180 | Everything that appears on screen: sidebars, sample mapping, charts, workflows. |
| [`processing.py`](processing.py) | ~740 | All calculations. No Streamlit, no Excel — pure data in, data out. |
| [`export.py`](export.py) | ~180 | The Excel report: formatted summary sheet, one data sheet per sample, embedded chart images. |
| [`labels.py`](labels.py) | ~75 | Every piece of user-facing text: column labels, formatting helpers, dropdown placeholders. |
| [`database.py`](database.py) | ~230 | Archiving a downloaded report. Optional: without credentials the app behaves exactly as before. |
| [`supabase/schema.sql`](supabase/schema.sql) | ~230 | The whole database in one file. Safe to re-run: it creates what is missing and corrects what is out of date. |

### How the modules depend on each other

```mermaid
flowchart BT
    PAGES["<b>pages/</b><br/>chd.py · nhd.py · shd.py"]
    UI["<b>ui_components.py</b><br/>everything on screen"]
    EXP["<b>export.py</b><br/>Excel report"]
    PROC["<b>processing.py</b><br/>calculations"]
    LAB["<b>labels.py</b><br/>user-facing text"]

    DB["<b>database.py</b><br/>archiving (optional)"]

    PAGES --> UI
    PAGES --> PROC
    UI --> EXP
    UI --> PROC
    UI --> LAB
    UI --> DB
    EXP --> PROC
    EXP --> LAB
    DB --> EXP

    style PROC fill:#1F4E79,color:#fff
    style LAB fill:#1F4E79,color:#fff
```

Arrows point from a module to what it depends on. Two rules follow from this
picture, and they are worth keeping:

- **`processing.py` imports no Streamlit.** Every calculation can be run and
  checked from a plain Python prompt, without starting the web interface.
- **`labels.py` depends on nothing.** Changing a label can never break a
  calculation.

## Data flow

What happens to one sample, from uploaded file to finished report:

```mermaid
flowchart TD
    XLSX["<b>Qness .xlsx</b><br/>no header row, junk rows on top"]
    MAPPING["<b>Sample mapping</b> — SampleLink<br/>name · location · root flag · file · sheet"]

    LOAD["<b>process_sheet()</b> — cached<br/>find_data_start(): scan column A for sequence nr. 1<br/>name columns by position (COLUMN_NAMES)<br/>to numeric, drop unusable rows"]

    MEAS["<b>measurements</b><br/>one row per indent<br/>+ Hardness_HRC"]
    PERDEPTH["<b>per_depth</b><br/>one row per unique depth<br/>indents at the same depth averaged<br/>+ Hardness_HRC"]

    DEPTH["<b>calculate_hardness_depth()</b><br/>interpolate where the profile<br/>crosses the threshold → mm"]
    STATS["<b>calculate_stats()</b><br/>surface hardness · spread · st.dev<br/>core hardness at CHD × factor"]

    RESULT["<b>SampleResult</b><br/>calculated once, reused everywhere"]

    TABLE["Summary table"]
    CHART["Interactive chart"]
    EXCEL["Excel report"]

    XLSX --> MAPPING --> LOAD --> MEAS
    MEAS -->|"average_per_depth()"| PERDEPTH
    PERDEPTH --> DEPTH --> STATS
    MEAS -.->|"fallback when the<br/>profile is too short"| STATS
    STATS --> RESULT
    RESULT --> TABLE
    RESULT --> CHART
    RESULT --> EXCEL

    style RESULT fill:#1F4E79,color:#fff
    style XLSX fill:#4CAF50,color:#fff
    style EXCEL fill:#4CAF50,color:#fff
```

Three things in that picture are easy to get wrong, so they are worth spelling out:

1. **Averaging happens before the calculation.** Several indents at the same
   depth become one point. The depth calculation runs on `per_depth`, never on
   the raw indents.
2. **HRC is converted per row, from the HV on that row.** For `per_depth` that
   means the *average* HV is converted — not the average of the HRC values. The
   conversion is not linear, so the two differ.
3. **Everything is calculated once** into a `SampleResult`. The table, the chart
   and the export all read from it. Change a calculation in one place and all
   three follow.

## Archiving reports (optional)

Every time someone downloads an Excel report, a copy of what it contained is
stored: the Summary rows, the per-depth table, the raw indents, and the profile
chart images. It runs in the background and says nothing when it works.

**This is entirely optional.** With no credentials configured the app behaves
exactly as it always has — nothing is stored, and nothing is said about it.

To switch it on:

1. Create a database project, run [`supabase/schema.sql`](supabase/schema.sql)
   in the SQL editor, and create a **private** storage bucket named
   `hardness-charts`. Run that file again whenever it changes — it is written
   to be safe to re-apply to a database that already holds data.
2. Create a `.env` file in the project root with the settings below. It is
   gitignored and must stay that way — the key it holds bypasses row-level
   security, so it belongs on the server and nowhere else.

```
SUPABASE_URL=https://your-project.supabase.co
SUPABASE_SERVICE_KEY=your-service-role-or-secret-key
SUPABASE_BUCKET=hardness-charts
SUPABASE_BUCKET_MAX_MB=50
```

Plain `KEY=value` lines only. `#` starts a comment, but section headers like
`[supabase]` and `key: value` are TOML, not .env, and will not parse.

Two things are deliberate about the design:

- **A failure never costs you the report.** The browser already has the file
  before any of this runs. If archiving fails, you are told, and that is all.
- **Chart images are a rolling window.** The bucket is held at 50 MB: when a
  new image does not fit, the oldest images are deleted to make room.
  Measurements are never evicted — the numbers are what you cannot regenerate,
  the pictures can be rebuilt from them. Change the ceiling with
  `SUPABASE_BUCKET_MAX_MB`.

[`database.py`](database.py) is the only module that knows where reports go.
The rest of the app calls `save_report()` and never names a provider.

## Key rules in the calculations

| Rule | Where | Detail |
|------|-------|--------|
| Start-row detection | `find_data_start()` | Auto mode scans column A for sequence number 1; otherwise a manual Excel row number is used. |
| Column positions | `COLUMN_NAMES` | Qness files have no header, so columns are named by position. Change this dict if your export order differs. |
| Hardening depth | `calculate_hardness_depth()` | Linear interpolation between the last point above and the first point below the threshold. Returns NaN when the very first indent is already below it. |
| Core hardness | `calculate_core_hardness()` | Evaluated at CHD × 3, or CHD × 5 for tooth-root samples. If the profile does not reach that depth, falls back to the average at the deepest measured level and says so. |
| HV → HRC | `hv_to_hrc()` | 6th-order polynomial from the lab workbook. Empty outside 80.5 < HV < 955.5, and empty below 20 HRC (≈ 237 HV) where Rockwell C is not a defined scale. |
| SHD threshold | `iso_18203_shd_hardness_limit()` | ISO 18203:2016 Table 1. Minimum surface hardness 300–865 HV maps to a hardness limit of 250–675 HV. Values in the gaps between bands round to the nearest 5 HV. |
| NHD threshold | `calculate_nhd_threshold()` | ISO: fixed 400 HV. DIN: average hardness at 2 / 2.5 / 3 mm, + 50 HV, rounded to the nearest 10 HV. |

## Making common changes

**Change a label, anywhere on screen or in the export**
→ [`labels.py`](labels.py). Nothing else needs touching; no calculation reads a
label.

**Your Qness export has a different column order**
→ `COLUMN_NAMES` in [`processing.py`](processing.py). It maps column *position*
to internal name.

**Add a fourth measurement type that works like CHD or SHD**
→ Add a `HardnessMode` in [`processing.py`](processing.py) and a page in
`pages/` modelled on the existing ones. CHD and SHD run through the same
`render_hardness_workflow()`;
everything that differs between them lives in their `HardnessMode`. No new
workflow code is needed unless the new type needs two files per sample, the way
NHD does.

**Adjust a threshold rule**
→ The relevant function in section 6 or 7 of [`processing.py`](processing.py).
Since nothing there imports Streamlit, you can check the result straight away:

```bash
python -c "import processing as p; print(p.hv_to_hrc(605))"
```

## Conventions worth knowing

- **Session-state keys go through `_key()`.** Streamlit identifies widgets by a
  string key, and a typo silently creates a *second* widget that forgets its
  value instead of raising an error. Never build these strings by hand.
- **Sheet loading is cached** with `@st.cache_data`, keyed on the file content.
  Streamlit reruns the whole script on every click, so without this every
  interaction would re-parse all Excel files.
- **Results are objects, not dictionaries.** `SampleStats`, `CoreHardness` and
  friends use attributes (`stats.core.hardness`), so a typo raises an error
  instead of quietly returning `None` the way a dictionary lookup would.
- **`.getvalue()`, never `.read()`, on uploaded files.** Streamlit reuses the
  same file object across reruns; `read()` returns empty bytes the second time.
