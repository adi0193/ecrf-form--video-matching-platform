#!/usr/bin/env python3
"""
match_videos_to_ecrf.py

Matches subject video recordings to their corresponding eCRF (.xlsx) forms
using timestamps and a measurement-window-based assignment strategy.

This script improves on the original by:
- extracting Pre/Post BP measurement windows from Measurement (Visit 1),
- preferring native local timestamps from ffprobe metadata,
- using a hard calendar-date filter for candidate matching,
- scoring matches by whether a video falls inside a plausible session window,
- detecting ambiguous overlapping candidate windows,
- optionally partitioning by operator/site if supported by the data.
"""

import argparse
import csv
import json
import re
import shutil
import subprocess
import sys
from collections import defaultdict
from dataclasses import dataclass, field
from datetime import datetime, date, time, timedelta, timezone
from pathlib import Path

import openpyxl

try:
    from scipy.optimize import linear_sum_assignment
except ModuleNotFoundError:
    linear_sum_assignment = None

LOCAL_TZ_OFFSET = timedelta(hours=5, minutes=30)  # IST fallback for generic UTC metadata
VIDEO_EXTENSIONS = {".mp4", ".mov", ".m4v", ".avi", ".mkv"}
SCREEN_SHEET_CANDIDATES = ["Screen (Visit 1)", "Screen", "Screen Visit 1"]
MEASUREMENT_SHEET_CANDIDATES = ["Measurement (Visit 1)", "Measurement", "Measurement Visit 1"]

SCREEN_FIELD_LABELS = {
    "subject_id": ["subject study id", "subject id", "study id"],
    "session": ["session number", "session"],
    "screen_date": ["date of screening", "screening date", "date informed consent signed"],
    "screen_time": ["time of screening", "screening time", "time informed consent signed"],
    "operator": ["operator name", "operator id", "field operator", "enroller name", "enroller id", "researcher"],
    "site": ["site", "hospital", "study site", "center", "centre", "location"],
}
EXCLUDE_FIELD_LABELS = ["recorder app", "rppg device", "recorder app"]
MEASUREMENT_SECTION_LABELS = {
    "pre_bp": ["pre-measurement blood pressure", "pre measurement blood pressure"],
    "post_bp": ["post-measurement blood pressure", "post measurement blood pressure"],
}
MEASUREMENT_TIME_LABEL = "measurement time"
VIDEO_TIMESTAMP_TAGS = [
    "com.apple.quicktime.creationdate",
    "creation_date",
    "com.google.quicktime.creationdate",
    "creation_time_local",
    "creation_time",
]

FILENAME_DT_PATTERNS = [
    re.compile(r"(\d{2})(\d{2})(\d{4})[-_](\d{2})(\d{2})"),
    re.compile(r"(\d{4})(\d{2})(\d{2})[-_](\d{2})(\d{2})"),
]

@dataclass
class CrfRecord:
    path: Path
    subject_id: str
    session: str
    screen_date: date
    screen_time: time
    window_start: datetime
    window_end: datetime
    window_source: str
    operator: str | None = None
    site: str | None = None
    screen_anchor: str | None = None
    measurement_times: dict[str, list[time]] = field(default_factory=lambda: {"pre_bp": [], "post_bp": []})

    @property
    def date(self) -> date:
        return self.screen_date

    @property
    def screen_datetime(self) -> datetime:
        return datetime.combine(self.screen_date, self.screen_time)


@dataclass
class VideoRecord:
    path: Path
    dt_local: datetime
    dt_source: str
    metadata_key: str | None = None


def normalize_label(value: str | None) -> str:
    if value is None:
        return ""
    text = str(value).strip().lower()
    text = re.sub(r"[\u200b\u200c\u200d]+", "", text)
    text = re.sub(r"[^a-z0-9]+", " ", text)
    return " ".join(text.split())


def _label_matches(value: str | None, fragment: str) -> bool:
    return normalize_label(fragment) in normalize_label(value)


def _find_rows(ws, fragment: str, max_row: int = 200, cols: tuple[int, ...] = (1,)) -> list[int]:
    fragment = normalize_label(fragment)
    rows: list[int] = []
    for row in range(1, max_row + 1):
        for col in cols:
            cell = ws.cell(row=row, column=col).value
            if cell and fragment in normalize_label(cell):
                rows.append(row)
                break
    return rows


def _find_value_in_row(ws, row: int, cols: tuple[int, ...] = (2, 3, 4)) -> str | None:
    for col in cols:
        value = ws.cell(row=row, column=col).value
        if value is not None and str(value).strip() != "":
            return str(value).strip()
    return None


def _parse_date_value(v) -> date | None:
    if v is None:
        return None
    if isinstance(v, datetime):
        return v.date()
    text = str(v).strip()
    for fmt in ("%d.%m.%Y", "%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y"):
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            continue
    return None


def _parse_time_value(v) -> time | None:
    if v is None:
        return None
    if isinstance(v, datetime):
        return v.time()
    text = str(v).strip()
    for fmt in ("%H:%M", "%H:%M:%S", "%I:%M %p"):
        try:
            return datetime.strptime(text, fmt).time()
        except ValueError:
            continue
    return None


def _parse_filename_dt(name: str) -> datetime | None:
    for pattern in FILENAME_DT_PATTERNS:
        match = pattern.search(name)
        if not match:
            continue
        groups = match.groups()
        try:
            if len(groups) == 5:
                if len(groups[0]) == 2:
                    dd, mm, yyyy, HH, MM = groups
                else:
                    yyyy, mm, dd, HH, MM = groups
                return datetime(int(yyyy), int(mm), int(dd), int(HH), int(MM))
        except ValueError:
            continue
    return None


def _parse_video_timestamp(value: str, tag_name: str) -> datetime | None:
    if not value:
        return None
    text = str(value).strip()
    if not text:
        return None

    if text.endswith("Z") and "+" not in text and "-" not in text[-6:]:
        text = text[:-1] + "+00:00"

    parse_attempts = [text]
    if " " in text and "T" not in text:
        parse_attempts.append(text.replace(" ", "T"))

    for text_value in parse_attempts:
        try:
            dt = datetime.fromisoformat(text_value)
        except ValueError:
            dt = None
        if dt is not None:
            if dt.tzinfo is not None:
                if tag_name == "creation_time" and dt.utcoffset() == timedelta(0):
                    return (dt + LOCAL_TZ_OFFSET).replace(tzinfo=None)
                return dt.replace(tzinfo=None)
            if tag_name == "creation_time":
                return dt + LOCAL_TZ_OFFSET
            return dt

    # Additional fallback formats
    for fmt in ("%Y:%m:%d %H:%M:%S", "%Y/%m/%d %H:%M:%S", "%d.%m.%Y %H:%M", "%d/%m/%Y %H:%M"):
        try:
            dt = datetime.strptime(text, fmt)
            return dt
        except ValueError:
            continue

    return None


def _ffprobe_metadata(path: Path) -> dict[str, str]:
    try:
        result = subprocess.run(
            ["ffprobe", "-v", "quiet", "-print_format", "json", "-show_format", "-show_streams", str(path)],
            capture_output=True,
            text=True,
            timeout=60,
        )
        if result.returncode != 0 or not result.stdout:
            return {}
        return json.loads(result.stdout or "{}")
    except Exception:
        return {}


def _extract_video_timestamp_from_metadata(path: Path) -> tuple[datetime | None, str | None]:
    info = _ffprobe_metadata(path)
    tags: dict[str, str] = {}
    for stream in info.get("streams", []):
        tags.update({k: v for k, v in stream.get("tags", {}).items() if isinstance(v, str)})
    tags.update({k: v for k, v in info.get("format", {}).get("tags", {}).items() if isinstance(v, str)})

    for tag_name in VIDEO_TIMESTAMP_TAGS:
        if tag_name in tags:
            dt = _parse_video_timestamp(tags[tag_name], tag_name)
            if dt is not None:
                return dt, tag_name
    return None, None


def extract_video_record(path: Path) -> VideoRecord | None:
    if path.suffix.lower() not in VIDEO_EXTENSIONS:
        return None
    dt_local, key = _extract_video_timestamp_from_metadata(path)
    if dt_local is not None:
        return VideoRecord(path=path, dt_local=dt_local, dt_source="ffprobe", metadata_key=key)

    dt_name = _parse_filename_dt(path.stem)
    if dt_name is not None:
        return VideoRecord(path=path, dt_local=dt_name, dt_source="filename", metadata_key=None)

    print(f"  [WARN] {path.name}: no ffprobe timestamp and no parseable filename timestamp", file=sys.stderr)
    return None


def _find_sheet(workbook, candidates: list[str]):
    for name in workbook.sheetnames:
        normalized = normalize_label(name)
        for candidate in candidates:
            if normalize_label(candidate) == normalized:
                return workbook[name]
    for candidate in candidates:
        for name in workbook.sheetnames:
            if candidate.lower() in name.lower():
                return workbook[name]
    return None


def _find_first_matching_label(ws, fragments: list[str], max_row: int = 200) -> tuple[str | None, int | None]:
    for fragment in fragments:
        rows = _find_rows(ws, fragment, max_row=max_row, cols=(1,))
        if rows:
            return fragment, rows[0]
    return None, None


def _find_screen_value(ws, fragments: list[str]) -> tuple[str | None, str | None]:
    for fragment in fragments:
        rows = _find_rows(ws, fragment, max_row=300, cols=(1,))
        # Column B is often a format hint; the recorded response is normally in C.
        values = [(_find_value_in_row(ws, row, cols=(3, 4, 2)), row) for row in rows]
        values = [(value, row) for value, row in values if value is not None]
        if not values:
            continue
        distinct_values = {normalize_label(value) for value, _ in values}
        if len(distinct_values) > 1:
            locations = ", ".join(str(row) for _, row in values)
            raise ValueError(
                f"ambiguous '{fragment}' values on rows {locations}"
            )
        return values[0][0], fragment
    return None, None


def _row_has_excluded_label(ws, row: int) -> bool:
    for col in (1, 2, 3, 4):
        if _label_matches(ws.cell(row=row, column=col).value, "recorder app"):
            return True
        if _label_matches(ws.cell(row=row, column=col).value, "rppg device"):
            return True
    return False


def _find_measurement_section_type(ws, measurement_row: int) -> str | None:
    for row in range(measurement_row - 1, max(measurement_row - 8, 0), -1):
        value = ws.cell(row=row, column=1).value
        if value is None:
            continue
        text = normalize_label(value)
        for section, fragments in MEASUREMENT_SECTION_LABELS.items():
            for fragment in fragments:
                if fragment in text:
                    return section
    return None


def extract_crf_record(path: Path, fallback_window_min: int) -> CrfRecord | None:
    if path.name.startswith("~$"):
        return None
    try:
        wb = openpyxl.load_workbook(path, data_only=True)
    except Exception as exc:
        print(f"  [WARN] Could not open {path.name}: {exc}", file=sys.stderr)
        return None

    screen_ws = _find_sheet(wb, SCREEN_SHEET_CANDIDATES)
    if screen_ws is None:
        print(f"  [WARN] {path.name}: no Screen sheet found", file=sys.stderr)
        return None

    try:
        subject_id, _ = _find_screen_value(screen_ws, SCREEN_FIELD_LABELS["subject_id"])
        session, _ = _find_screen_value(screen_ws, SCREEN_FIELD_LABELS["session"])
        screen_date_raw, _ = _find_screen_value(screen_ws, SCREEN_FIELD_LABELS["screen_date"])
        screen_time_raw, _ = _find_screen_value(screen_ws, SCREEN_FIELD_LABELS["screen_time"])
        operator, _ = _find_screen_value(screen_ws, SCREEN_FIELD_LABELS["operator"])
        site, _ = _find_screen_value(screen_ws, SCREEN_FIELD_LABELS["site"])
    except ValueError as exc:
        print(f"  [WARN] {path.name}: {exc}; skipping workbook", file=sys.stderr)
        return None

    screen_date = _parse_date_value(screen_date_raw)
    screen_time = _parse_time_value(screen_time_raw)
    if screen_date is None or screen_time is None:
        print(f"  [WARN] {path.name}: missing screening date/time", file=sys.stderr)
        return None

    if subject_id is None:
        subject_id = path.stem
        print(f"  [WARN] {path.name}: no subject id found, using filename placeholder", file=sys.stderr)

    if session is None:
        session = ""

    measurement_ws = _find_sheet(wb, MEASUREMENT_SHEET_CANDIDATES)
    measurement_times: dict[str, list[time]] = {"pre_bp": [], "post_bp": []}
    if measurement_ws is not None:
        for row in range(1, 301):
            if not _label_matches(measurement_ws.cell(row=row, column=1).value, MEASUREMENT_TIME_LABEL):
                continue
            if _row_has_excluded_label(measurement_ws, row):
                continue
            time_raw = _find_value_in_row(measurement_ws, row, cols=(2, 3, 4))
            parsed_time = _parse_time_value(time_raw)
            if parsed_time is None:
                continue
            section = _find_measurement_section_type(measurement_ws, row)
            if section is None:
                continue
            measurement_times[section].append(parsed_time)

    start_time = None
    if measurement_times["pre_bp"]:
        start_time = min(measurement_times["pre_bp"])
    else:
        start_time = screen_time

    if measurement_times["post_bp"]:
        end_time = max(measurement_times["post_bp"])
        window_source = "measurement"
    else:
        fallback_start = measurement_times["pre_bp"] and max(measurement_times["pre_bp"]) or screen_time
        end_time = (datetime.combine(screen_date, fallback_start) + timedelta(minutes=fallback_window_min)).time()
        window_source = "fallback_post_bp"

    window_start = datetime.combine(screen_date, start_time)
    window_end = datetime.combine(screen_date, end_time)
    if window_end < window_start:
        window_end = window_start + timedelta(minutes=fallback_window_min)

    return CrfRecord(
        path=path,
        subject_id=str(subject_id).strip(),
        session=str(session).strip(),
        screen_date=screen_date,
        screen_time=screen_time,
        window_start=window_start,
        window_end=window_end,
        window_source=window_source,
        operator=str(operator).strip() if operator else None,
        site=str(site).strip() if site else None,
        screen_anchor="date/time",
        measurement_times=measurement_times,
    )


def _normalize_partition_token(value: str | None) -> str | None:
    if not value:
        return None
    token = normalize_label(value)
    return token if token else None


def _infer_video_partition(video_path: Path, kr_keys: set[str]) -> str | None:
    text = normalize_label(str(video_path))
    for key in kr_keys:
        if key in text:
            return key
    return None


def _partition_key_for_crf(crf: CrfRecord) -> str | None:
    return _normalize_partition_token(crf.operator) or _normalize_partition_token(crf.site)


def _time_outside_window(crf: CrfRecord, video: VideoRecord, tolerance_min: int) -> float:
    start = crf.window_start - timedelta(minutes=tolerance_min)
    end = crf.window_end + timedelta(minutes=tolerance_min)
    if video.dt_local < start:
        return (start - video.dt_local).total_seconds() / 60
    if video.dt_local > end:
        return (video.dt_local - end).total_seconds() / 60
    return 0.0


def _video_inside_window(crf: CrfRecord, video: VideoRecord, tolerance_min: int) -> bool:
    return _time_outside_window(crf, video, tolerance_min) == 0.0


def match_day(
    crfs: list[CrfRecord],
    videos: list[VideoRecord],
    bracket_tolerance_min: int,
    crf_root: Path | None = None,
    video_root: Path | None = None,
) -> list[dict[str, str | float]]:
    results: list[dict[str, str | float]] = []
    if not crfs or not videos:
        for c in crfs:
            results.append(_unmatched_row(c, "NO_VIDEO_THIS_DAY", crf_root, video_root))
        for v in videos:
            results.append(_unmatched_row(v, "NO_CRF_THIS_DAY", crf_root, video_root))
        return results

    n, m = len(crfs), len(videos)
    size = max(n, m)
    INF = 10 ** 6
    cost = [[INF] * size for _ in range(size)]
    for i, c in enumerate(crfs):
        for j, v in enumerate(videos):
            if c.date == v.dt_local.date():
                cost[i][j] = _time_outside_window(c, v, bracket_tolerance_min)

    if linear_sum_assignment:
        row_ind, col_ind = linear_sum_assignment(cost)
    else:
        row_ind, col_ind = _greedy_assignment(cost, n, m)

    plausible_per_video: dict[int, list[int]] = {}
    for j, v in enumerate(videos):
        plausible = [
            i for i, c in enumerate(crfs)
            if c.date == v.dt_local.date() and _video_inside_window(c, v, bracket_tolerance_min)
        ]
        if plausible:
            plausible_per_video[j] = plausible

    ambiguous_video_subjects: dict[int, list[str]] = {
        j: [crfs[i].subject_id for i in indices]
        for j, indices in plausible_per_video.items()
        if len(indices) > 1
    }
    ambiguous_subjects_by_crf: dict[int, list[str]] = defaultdict(list)
    for video_subjects in ambiguous_video_subjects.values():
        for crf_index, crf in enumerate(crfs):
            if crf.subject_id in video_subjects:
                ambiguous_subjects_by_crf[crf_index].extend(video_subjects)

    matched_crf_idx: set[int] = set()
    matched_video_idx: set[int] = set()
    for i, j in zip(row_ind, col_ind):
        if i < n and j < m and cost[i][j] < INF:
            c = crfs[i]
            v = videos[j]
            outside_minutes = round(cost[i][j], 1)
            ambiguous_subjects = ambiguous_video_subjects.get(j)
            note_parts: list[str] = []
            if outside_minutes > 0:
                note_parts.append(f"{outside_minutes} min outside window")
            if c.window_source == "fallback_post_bp":
                note_parts.append("fallback window (no Post-BP data)")
            if ambiguous_subjects:
                note_parts.append(f"AMBIGUOUS plausible subjects: {', '.join(sorted(set(ambiguous_subjects)))}")
            note = "; ".join(note_parts)
            confidence = "HIGH" if outside_minutes == 0 and not ambiguous_subjects else "REVIEW"
            if i in ambiguous_subjects_by_crf:
                confidence = "REVIEW"
            results.append({
                "subject_id": c.subject_id,
                "session": c.session,
                "operator": c.operator or "",
                "site": c.site or "",
                "crf_file": _display_path(c.path, crf_root),
                "crf_datetime": c.screen_datetime.isoformat(sep=" "),
                "window_start": c.window_start.isoformat(sep=" "),
                "window_end": c.window_end.isoformat(sep=" "),
                "video_file": _display_path(v.path, video_root),
                "video_datetime": v.dt_local.isoformat(sep=" "),
                "video_dt_source": v.dt_source,
                "outside_window_min": outside_minutes if outside_minutes > 0 else "",
                "confidence": confidence,
                "note": note,
                "crf_path": str(c.path),
                "video_path": str(v.path),
            })
            matched_crf_idx.add(i)
            matched_video_idx.add(j)

    for i, c in enumerate(crfs):
        if i not in matched_crf_idx:
            note = "UNMATCHED_CRF_COUNT_MISMATCH"
            ambiguous_subjects = sorted(set(ambiguous_subjects_by_crf.get(i, [])))
            if ambiguous_subjects:
                note += f"; AMBIGUOUS plausible subjects: {', '.join(ambiguous_subjects)}"
            results.append(_unmatched_row(c, note, crf_root, video_root))
    for j, v in enumerate(videos):
        if j not in matched_video_idx:
            results.append(_unmatched_row(v, "UNMATCHED_VIDEO_COUNT_MISMATCH", crf_root, video_root))

    return results


def _greedy_assignment(cost, n, m):
    pairs: list[tuple[int, int]] = []
    used_rows: set[int] = set()
    used_cols: set[int] = set()
    candidates = sorted((cost[i][j], i, j) for i in range(n) for j in range(m))
    for _, i, j in candidates:
        if i in used_rows or j in used_cols:
            continue
        pairs.append((i, j))
        used_rows.add(i)
        used_cols.add(j)
    return [i for i, _ in pairs], [j for _, j in pairs]


def _unmatched_row(rec, note: str, crf_root: Path | None = None, video_root: Path | None = None) -> dict[str, str]:
    if isinstance(rec, CrfRecord):
        return {
            "subject_id": rec.subject_id,
            "session": rec.session,
            "operator": rec.operator or "",
            "site": rec.site or "",
            "crf_file": _display_path(rec.path, crf_root),
            "crf_datetime": rec.screen_datetime.isoformat(sep=" "),
            "window_start": rec.window_start.isoformat(sep=" "),
            "window_end": rec.window_end.isoformat(sep=" "),
            "video_file": "",
            "video_datetime": "",
            "video_dt_source": "",
            "outside_window_min": "",
            "confidence": "REVIEW",
            "note": note,
            "crf_path": str(rec.path),
        }
    return {
        "subject_id": "",
        "session": "",
        "operator": "",
        "site": "",
        "crf_file": "",
        "crf_datetime": "",
        "window_start": "",
        "window_end": "",
        "video_file": _display_path(rec.path, video_root),
        "video_datetime": rec.dt_local.isoformat(sep=" "),
        "video_dt_source": rec.dt_source,
        "outside_window_min": "",
        "confidence": "REVIEW",
        "note": note,
        "video_path": str(rec.path),
    }


def _display_path(path: Path, root: Path | None = None) -> str:
    if root is not None:
        try:
            return str(path.relative_to(root))
        except ValueError:
            pass
    return str(path.name)


def match_records(
    crf_records: list[CrfRecord],
    video_records: list[VideoRecord],
    bracket_tolerance_min: int,
    crf_root: Path | None = None,
    video_root: Path | None = None,
) -> list[dict[str, str | float]]:
    groups: dict[tuple[date, str | None], dict[str, list]] = defaultdict(lambda: {"crf": [], "video": []})
    partition_tokens = {token for token in (_partition_key_for_crf(crf) for crf in crf_records) if token}
    video_partitions: dict[int, str | None] = {}
    for idx, video in enumerate(video_records):
        video_partitions[idx] = _infer_video_partition(video.path, partition_tokens) if partition_tokens else None

    # A partition is useful only when the video source carries the same key.
    # Unknown video partitions must remain matchable against the unpartitioned pool.
    use_partitions = bool(partition_tokens) and bool(video_records) and all(
        video_partitions[idx] is not None for idx in range(len(video_records))
    )

    for crf in crf_records:
        key = _partition_key_for_crf(crf) if use_partitions else None
        groups[(crf.date, key)]["crf"].append(crf)
    for idx, video in enumerate(video_records):
        key = video_partitions[idx] if use_partitions else None
        groups[(video.dt_local.date(), key)]["video"].append(video)

    results: list[dict[str, str | float]] = []
    for (group_date, partition_key), group in sorted(groups.items()):
        results.extend(match_day(group["crf"], group["video"], bracket_tolerance_min, crf_root, video_root))
    return results


def _gather_xlsx_files(root: Path) -> list[Path]:
    return [p for p in sorted(root.rglob("*.xlsx")) if p.is_file() and not p.name.startswith("~$")]


def _result_status(result: dict[str, str | float]) -> str:
    has_crf = bool(result.get("crf_file"))
    has_video = bool(result.get("video_file"))
    if has_crf and has_video:
        return "MATCHED"
    if has_crf:
        return "UNMATCHED_CRF"
    return "UNMATCHED_VIDEO"


def _write_excel_report(path: Path, results: list[dict[str, str | float]]) -> None:
    from openpyxl.styles import Font, PatternFill
    from openpyxl.utils import get_column_letter

    columns = [
        "status", "subject_id", "session", "operator", "site", "crf_file",
        "crf_datetime", "window_start", "window_end", "video_file",
        "original_video_name", "video_datetime", "video_dt_source", "outside_window_min",
        "confidence", "note",
    ]
    rows = []
    for result in results:
        row = {column: result.get(column, "") for column in columns}
        row["status"] = _result_status(result)
        video_path = result.get("video_path") or result.get("video_file") or ""
        row["original_video_name"] = Path(str(video_path)).name if video_path else ""
        rows.append(row)

    workbook = openpyxl.Workbook()
    summary = workbook.active
    summary.title = "Summary"
    counts = {
        "Total output rows": len(rows),
        "Matched rows": sum(row["status"] == "MATCHED" for row in rows),
        "High-confidence matches": sum(row["confidence"] == "HIGH" for row in rows),
        "Review matches": sum(row["status"] == "MATCHED" and row["confidence"] == "REVIEW" for row in rows),
        "Unmatched CRFs": sum(row["status"] == "UNMATCHED_CRF" for row in rows),
        "Unmatched videos": sum(row["status"] == "UNMATCHED_VIDEO" for row in rows),
    }
    summary.append(["Metric", "Count"])
    for metric, count in counts.items():
        summary.append([metric, count])
    summary.append([])
    summary.append(["Meaning", "MATCHED means both a CRF and video are present. Check confidence and note before accepting."])

    def add_results_sheet(name: str, sheet_rows: list[dict[str, str | float]]) -> None:
        sheet = workbook.create_sheet(name)
        sheet.append(columns)
        for row in sheet_rows:
            sheet.append([row[column] for column in columns])
        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions
        for cell in sheet[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="1F4E78")
        for column_index, column in enumerate(columns, start=1):
            values = [str(sheet.cell(row, column_index).value or "") for row in range(1, sheet.max_row + 1)]
            sheet.column_dimensions[get_column_letter(column_index)].width = min(max(map(len, values), default=10) + 2, 55)

    add_results_sheet("All Results", rows)
    add_results_sheet("Matched", [row for row in rows if row["status"] == "MATCHED"])
    add_results_sheet("Review Matches", [row for row in rows if row["status"] == "MATCHED" and row["confidence"] == "REVIEW"])
    add_results_sheet("Unmatched CRFs", [row for row in rows if row["status"] == "UNMATCHED_CRF"])
    add_results_sheet("Unmatched Videos", [row for row in rows if row["status"] == "UNMATCHED_VIDEO"])
    summary.column_dimensions["A"].width = 30
    summary.column_dimensions["B"].width = 95
    workbook.save(path)


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--crf-dir", required=True, type=Path)
    parser.add_argument("--video-dir", required=True, type=Path)
    parser.add_argument(
        "--threshold-min",
        "--bracket-tolerance-min",
        type=int,
        default=15,
        dest="bracket_tolerance_min",
        help="Tolerance in minutes around the BP window for HIGH confidence matches.",
    )
    parser.add_argument("--fallback-window-min", type=int, default=15, help="Fallback window length when Post-BP data is missing.")
    parser.add_argument("--output-dir", type=Path, default=Path("./mapping_output"))
    parser.add_argument("--apply-rename", action="store_true", help="Copy+rename HIGH confidence videos into --output-dir")
    args = parser.parse_args()

    args.output_dir.mkdir(parents=True, exist_ok=True)
    crf_records: list[CrfRecord] = []
    print(f"Reading eCRF workbooks from {args.crf_dir} ...")
    for path in _gather_xlsx_files(args.crf_dir):
        record = extract_crf_record(path, args.fallback_window_min)
        if record is not None:
            crf_records.append(record)
    print(f"  -> {len(crf_records)} usable CRF records")

    video_records: list[VideoRecord] = []
    print(f"Reading videos from {args.video_dir} ...")
    for path in sorted(args.video_dir.rglob("*")):
        if not path.is_file() or path.suffix.lower() not in VIDEO_EXTENSIONS:
            continue
        record = extract_video_record(path)
        if record is not None:
            video_records.append(record)
    print(f"  -> {len(video_records)} usable video records")

    all_results = match_records(crf_records, video_records, args.bracket_tolerance_min, args.crf_dir, args.video_dir)

    mapping_path = args.output_dir / "mapping.csv"
    fieldnames = [
        "subject_id",
        "session",
        "operator",
        "site",
        "crf_file",
        "crf_datetime",
        "window_start",
        "window_end",
        "video_file",
                "original_video_name",
        "video_datetime",
        "video_dt_source",
        "outside_window_min",
        "confidence",
        "note",
    ]
    with open(mapping_path, "w", newline="", encoding="utf-8") as handle:
        writer = csv.DictWriter(handle, fieldnames=fieldnames, extrasaction="ignore")
        writer.writeheader()
        writer.writerows(all_results)

    excel_path = args.output_dir / "mapping_report.xlsx"
    _write_excel_report(excel_path, all_results)

    n_high = sum(1 for r in all_results if r["confidence"] == "HIGH")
    n_review = sum(1 for r in all_results if r["confidence"] == "REVIEW")
    print(f"\nWrote {mapping_path}")
    print(f"Wrote {excel_path}")
    print(f"  HIGH confidence matches: {n_high}")
    print(f"  Flagged for review:      {n_review}")

    if args.apply_rename:
        renamed_dir = args.output_dir / "renamed_videos"
        renamed_dir.mkdir(exist_ok=True)
        count = 0
        for r in all_results:
            if r["confidence"] == "HIGH" and r.get("video_path"):
                src = Path(r["video_path"])
                ext = src.suffix
                new_name = f"{sanitize(r['subject_id'])}_{sanitize(r['session'])}_{r['crf_datetime'][:16].replace(' ', '_').replace(':', '')}{ext}"
                shutil.copy2(src, renamed_dir / new_name)
                count += 1
        print(f"  Copied+renamed {count} videos into {renamed_dir}")


def sanitize(s: str) -> str:
    return re.sub(r"[^A-Za-z0-9_.-]+", "_", s).strip("_")


if __name__ == "__main__":
    main()
