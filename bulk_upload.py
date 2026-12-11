"""Safe multi-file intake helpers for CSV and Excel workbooks."""
from io import BytesIO
from pathlib import Path
import pandas as pd

SUPPORTED = {".csv", ".xlsx", ".xls"}

def read_upload(upload):
    """Read one uploaded file and return a DataFrame without mutating the upload."""
    name = getattr(upload, "name", "uploaded_file")
    suffix = Path(name).suffix.lower()
    if suffix not in SUPPORTED:
        raise ValueError(f"Unsupported file type: {suffix or 'unknown'}")
    upload.seek(0)
    if suffix == ".csv":
        frame = pd.read_csv(upload)
    else:
        frame = pd.read_excel(upload)
    if frame.empty:
        raise ValueError("The file contains no data rows.")
    frame.columns = make_unique_headers(frame.columns)
    return frame

def make_unique_headers(columns):
    """Return unique, stable headers even when names collide after trimming/case-folding."""
    seen, used, output = {}, set(), []
    for raw in columns:
        base = str(raw).strip() or "Unnamed"
        candidate = base
        count = seen.get(base.casefold(), 0)
        while candidate.casefold() in used:
            count += 1
            candidate = f"{base}_{count + 1}"
        seen[base.casefold()] = count
        used.add(candidate.casefold())
        output.append(candidate)
    return output


def combine_compatible(frames):
    """Combine frames with the same normalized fields, aligning case and column order safely."""
    if not frames:
        raise ValueError("No valid files are available to combine.")
    named_frames = [(item[0], item[1]) if isinstance(item, tuple) and len(item) == 2
                    else (f"file_{index + 1}", item) for index, item in enumerate(frames)]
    expected_columns = list(named_frames[0][1].columns)

    def normalized_map(frame, name):
        mapping = {}
        for column in frame.columns:
            key = str(column).strip().casefold()
            if key in mapping:
                raise ValueError(f"{name} contains duplicate field names after normalization: {column}")
            mapping[key] = column
        return mapping

    expected_map = normalized_map(named_frames[0][1], named_frames[0][0])
    expected_keys = set(expected_map)
    aligned = []
    for name, frame in named_frames:
        current_map = normalized_map(frame, name)
        if set(current_map) != expected_keys:
            raise ValueError("Files have different field sets and cannot be safely combined: " + name)
        renamed = frame.rename(columns={actual: key for key, actual in current_map.items()})
        renamed = renamed.reindex(columns=list(expected_map))
        renamed.columns = expected_columns
        aligned.append(renamed)
    return pd.concat(aligned, ignore_index=True, sort=False)

def profile_uploads(uploads):
    """Return per-file status and parsed frames; failures are isolated per file."""
    results = []
    for upload in uploads:
        name = getattr(upload, "name", "uploaded_file")
        try:
            frame = read_upload(upload)
            results.append({"name": name, "status": "Ready", "rows": len(frame),
                            "columns": len(frame.columns), "frame": frame, "error": None})
        except Exception as exc:
            results.append({"name": name, "status": "Failed", "rows": 0,
                            "columns": 0, "frame": None, "error": str(exc)})
    return results

def combine_compatible(frames):
    """Combine frames only when their normalized column sets match exactly."""
    if not frames:
        raise ValueError("No valid files are available to combine.")
    named_frames = [(item[0], item[1]) if isinstance(item, tuple) and len(item) == 2
                    else (f"file_{index + 1}", item) for index, item in enumerate(frames)]
    expected = list(named_frames[0][1].columns)
    expected_set = {str(c).strip().casefold() for c in expected}
    incompatible = [name for name, frame in named_frames[1:]
                    if {str(c).strip().casefold() for c in frame.columns} != expected_set]
    if incompatible:
        raise ValueError("Files have different field sets and cannot be safely combined: " + ", ".join(incompatible))
    aligned = [frame.reindex(columns=expected) for _, frame in named_frames]
    return pd.concat(aligned, ignore_index=True, sort=False)
