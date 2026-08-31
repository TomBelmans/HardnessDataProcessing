"""
database.py
===========
Archiving a downloaded report. Optional: with no credentials configured the
app skips all of this and behaves exactly as it did before.

Called once, when the user clicks download. Runs in the background and stays
silent when it works. Every download is stored, so the tables are an audit
trail.

A failure here can never cost the user their report -- the browser already has
the file before any of this runs.

This is the only module that knows where reports go; everything else just calls
save_report(). Credentials come from the environment (SUPABASE_URL,
SUPABASE_SERVICE_KEY, see the README). The tables live in supabase/schema.sql.
"""

import hashlib
import json
import os
import re
from dataclasses import dataclass
from functools import lru_cache

import pandas as pd

from export import ProfileChartOptions, build_profile_chart_png

DEFAULT_BUCKET = "hardness-charts"

# Chart images are a rolling window: when a new one does not fit, the oldest
# are deleted. Only images are ever evicted -- they can be redrawn from the
# measurements, the measurements cannot be recovered from anything.
DEFAULT_BUCKET_MAX_MB = 50.0

# How many old images to ask about at once when making room.
OLDEST_OBJECTS_FETCHED = 200

# DataFrame column -> database column, per table
PROFILE_COLUMNS = {
    "Depth":          "depth_mm",
    "Hardness_HV":    "hardness_hv",
    "Hardness_HRC":   "hardness_hrc",
    "Indent_count":   "indent_count",
    "Hardness_max":   "hardness_max",
    "Hardness_min":   "hardness_min",
    "Hardness_stdev": "hardness_stdev",
    "Indent_load":    "indent_load",
}

INDENT_COLUMNS = {
    "Iteration":      "iteration",
    "Depth":          "depth_mm",
    "Hardness_HV":    "hardness_hv",
    "Hardness_HRC":   "hardness_hrc",
    "Indent_load":    "indent_load",
    "X":              "x",
    "Y":              "y",
    "Indent_spacing": "indent_spacing",
}

# Supabase rejects very large request bodies; insert long tables in chunks.
INSERT_BATCH_SIZE = 500


@dataclass
class SampleRecord:
    """
    Everything worth storing about one sample.

    Built by the caller, which knows whether it is dealing with a CHD/SHD
    result or an NHD one. Keeping that translation outside this module means
    the database code does not need to know about either shape.
    """
    name: str
    source_file: str
    source_sheet: str
    summary: dict                       # the Summary row exactly as exported
    profile: pd.DataFrame               # averaged per depth
    indents: pd.DataFrame               # the raw indents behind that profile
    location: str | None = None
    is_root: bool | None = None
    depth_mm: float | None = None
    within_limits: bool | None = None
    surface_indents: pd.DataFrame | None = None   # NHD only
    chart: ProfileChartOptions | None = None


@dataclass
class SaveResult:
    """What one save actually managed to store."""
    run_id: str
    charts_stored: int = 0
    charts_evicted: int = 0   # older images removed to make room; normal operation
    charts_skipped: int = 0   # images that would not fit even after evicting


class NotConfigured(RuntimeError):
    """Raised when the storage credentials are missing from the environment."""


@lru_cache(maxsize=1)
def _load_env() -> None:
    """Read .env into the environment, once. Plain environment variables work too."""
    try:
        from dotenv import load_dotenv
        load_dotenv()
    except ImportError:
        pass   # python-dotenv is optional


def _bucket() -> str:
    """The bucket holding chart images. Read on demand -- at import time .env is not loaded yet."""
    _load_env()
    return os.environ.get("SUPABASE_BUCKET", "").strip() or DEFAULT_BUCKET


def _bucket_limit_bytes() -> int:
    """The size at which the bucket counts as full, in bytes."""
    _load_env()
    raw = os.environ.get("SUPABASE_BUCKET_MAX_MB", "").strip()
    try:
        megabytes = float(raw) if raw else DEFAULT_BUCKET_MAX_MB
    except ValueError:
        megabytes = DEFAULT_BUCKET_MAX_MB
    return int(megabytes * 1024 * 1024)


def _bucket_size(client, bucket: str) -> int | None:
    """
    Bytes currently in the bucket, or None if that cannot be determined.

    None means "no limit known", and callers then upload without evicting: a
    broken size check must not silently stop charts from being stored.
    """
    try:
        used = client.rpc("bucket_size_bytes", {"bucket": bucket}).execute().data
    except Exception:
        return None
    if isinstance(used, bool) or not isinstance(used, (int, float)):
        return None
    return int(used)


def _oldest_objects(client, bucket: str) -> list[tuple[str, int]]:
    """The bucket's contents, oldest first, as (path, size) pairs."""
    try:
        rows = client.rpc(
            "bucket_oldest_objects", {"bucket": bucket, "wanted": OLDEST_OBJECTS_FETCHED},
        ).execute().data
    except Exception:
        return []
    if not isinstance(rows, list):
        return []
    return [
        (row["object_name"], int(row.get("object_size") or 0))
        for row in rows
        if isinstance(row, dict) and row.get("object_name")
    ]


@dataclass
class _ChartStore:
    """
    Uploads chart images, deleting the oldest ones when the bucket is full.

    `evictable` is filled once at the start of a report, so a report can never
    evict its own charts. `used_bytes` is tracked here instead of re-queried,
    so the bucket size is asked for once per report, not once per image.
    """
    client: object      # storage client; typed loosely so a stub can be passed in
    bucket: str
    limit_bytes: int
    used_bytes: int
    evictable: list[tuple[str, int]]   # (path, size), oldest first
    limit_known: bool
    evicted: int = 0
    skipped: int = 0

    def upload(self, path: str, png: bytes) -> str | None:
        """Store one image, making room first. Returns its path, or None."""
        if not self._make_room(len(png)):
            self.skipped += 1
            return None
        try:
            self.client.storage.from_(self.bucket).upload(
                path, png, {"content-type": "image/png", "upsert": "true"},
            )
        except Exception:
            return None
        self.used_bytes += len(png)
        return path

    def _make_room(self, needed: int) -> bool:
        """Delete oldest images until `needed` bytes fit. False if it cannot."""
        if not self.limit_known:
            return True
        while self._over_limit(needed) and self.evictable:
            path, size = self.evictable.pop(0)
            try:
                self.client.storage.from_(self.bucket).remove([path])
            except Exception:
                continue   # already gone, or not ours to delete; try the next one
            self.used_bytes = max(0, self.used_bytes - size)
            self.evicted += 1
        return not self._over_limit(needed)

    def _over_limit(self, needed: int) -> bool:
        return self.used_bytes + needed > self.limit_bytes


def _open_chart_store(client) -> _ChartStore:
    """Look up how full the bucket is and what may be evicted from it."""
    bucket = _bucket()
    used = _bucket_size(client, bucket)
    return _ChartStore(
        client=client,
        bucket=bucket,
        limit_bytes=_bucket_limit_bytes(),
        used_bytes=used or 0,
        evictable=_oldest_objects(client, bucket) if used is not None else [],
        limit_known=used is not None,
    )


def _credentials() -> tuple[str, str]:
    """The project URL and service key. Raises NotConfigured when either is missing."""
    _load_env()

    url = os.environ.get("SUPABASE_URL", "").strip()
    key = os.environ.get("SUPABASE_SERVICE_KEY", "").strip()
    if not url or not key:
        raise NotConfigured(
            "SUPABASE_URL and SUPABASE_SERVICE_KEY are not set. "
            "Add them to a .env file in the project root; see the README."
        )
    return url, key


def is_configured() -> bool:
    """True when saving is possible, so the UI can stay quiet when it is not."""
    try:
        _credentials()
    except NotConfigured:
        return False
    return True


def _client():
    """Create a Supabase client. Imported lazily so the app runs without it."""
    url, key = _credentials()
    try:
        from supabase import create_client
    except ImportError as error:
        raise NotConfigured(
            "The 'supabase' package is not installed. Run: pip install -r requirements.txt"
        ) from error
    return create_client(url, key)


def _records(df: pd.DataFrame, columns: dict[str, str], **extra) -> list[dict]:
    """
    Turn a DataFrame into rows ready to insert.

    Goes via JSON on purpose: it turns NaN into null and numpy numbers into
    plain Python ones. The client rejects both.
    """
    present = {source: target for source, target in columns.items() if source in df.columns}
    if df.empty or not present:
        return []
    frame = df[list(present)].rename(columns=present)
    rows = json.loads(frame.to_json(orient="records"))
    return [{**extra, **row} for row in rows]


def _clean(value):
    """Make one value safe to put in JSON (NaN and numpy types are not)."""
    return json.loads(pd.Series([value]).to_json(orient="values"))[0]


def _storage_name(sample_name: str) -> str:
    """Turn a sample name into something usable as a file name."""
    cleaned = re.sub(r"[^A-Za-z0-9._-]+", "_", sample_name).strip("_")
    return f"{cleaned or 'sample'}.png"


def _insert(client, table: str, rows: list[dict]) -> None:
    """Insert rows in batches, skipping the call entirely when there are none."""
    for start in range(0, len(rows), INSERT_BATCH_SIZE):
        client.table(table).insert(rows[start:start + INSERT_BATCH_SIZE]).execute()


def _upload_chart(store: _ChartStore, run_id: str, record: SampleRecord) -> str | None:
    """
    Render the sample's profile chart and hand it to the chart store.

    Returns None on any failure. The sample row is still written, just without
    a chart path -- an image is never worth losing measurements over.
    """
    if record.chart is None:
        return None
    try:
        png = build_profile_chart_png(record.profile, record.chart)
    except Exception:
        return None
    return store.upload(f"{run_id}/{_storage_name(record.name)}", png)


def save_report(
    mode_key: str,
    file_name: str,
    settings: dict,
    samples: list[SampleRecord],
    report_bytes: bytes,
) -> SaveResult:
    """
    Store one downloaded report. Returns what was actually written.

    Raises NotConfigured without credentials, and whatever the client raises on
    a failed call. The caller catches both.
    """
    client = _client()
    store = _open_chart_store(client)

    run = client.table("report_runs").insert({
        "mode": mode_key,
        "file_name": file_name,
        "settings": settings,
        "content_hash": hashlib.sha256(report_bytes).hexdigest(),
    }).execute()
    run_id = run.data[0]["id"]

    charts_stored = 0
    for record in samples:
        chart_path = _upload_chart(store, run_id, record)
        charts_stored += chart_path is not None

        sample = client.table("report_samples").insert({
            "run_id": run_id,
            "sample_name": record.name,
            "location": record.location,
            "is_root": record.is_root,
            "source_file": record.source_file,
            "source_sheet": record.source_sheet,
            "depth_mm": _clean(record.depth_mm),
            "within_limits": record.within_limits,
            "summary": {key: _clean(value) for key, value in record.summary.items()},
            "chart_path": chart_path,
        }).execute()
        sample_id = sample.data[0]["id"]

        _insert(client, "profile_points", _records(
            record.profile, PROFILE_COLUMNS, sample_id=sample_id,
        ))
        _insert(client, "indents", _records(
            record.indents, INDENT_COLUMNS, sample_id=sample_id, source="profile",
        ))
        if record.surface_indents is not None:
            _insert(client, "indents", _records(
                record.surface_indents, INDENT_COLUMNS, sample_id=sample_id, source="surface",
            ))

    return SaveResult(
        run_id=run_id,
        charts_stored=charts_stored,
        charts_evicted=store.evicted,
        charts_skipped=store.skipped,
    )
