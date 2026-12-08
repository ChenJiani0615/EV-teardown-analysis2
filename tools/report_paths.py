"""Central formal CLI output policy. Library APIs remain usable in temporary test directories."""
from pathlib import Path
import shutil

REPORTS = Path(__file__).resolve().parents[1] / "reports"

def report_path(path):
    """Keep reports subfolders; map other requested output paths to reports/basename.
    No silent replacement of a different Markdown source, and no path escape.
    """
    p = Path(path)
    root = REPORTS.resolve()
    resolved = p.resolve()
    target = resolved if resolved.is_relative_to(root) else root / p.name
    if not target.resolve().is_relative_to(root):
        raise ValueError("report path outside reports")
    target.parent.mkdir(parents=True, exist_ok=True)
    if resolved != target:
        print(f"Formal report output: {target}")
    return target

def preserve_report_source(path):
    source=Path(path).resolve()
    target=report_path(source)
    if target!=source:
        if target.exists() and target.read_bytes()!=source.read_bytes():
            raise FileExistsError(f"Different Markdown already exists in reports: {target}; choose a unique report name")
        if not target.exists():
            shutil.copyfile(source,target)
    return target
