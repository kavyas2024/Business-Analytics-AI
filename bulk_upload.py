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
    seen, output = {}, []
    for raw in columns:
        name = str(raw).strip() or "Unnamed"
        count = seen.get(name, 0)
        seen[name] = count + 1
        output.append(name if count == 0 else f"{name}_{count + 1}")
    return output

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
