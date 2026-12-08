"""Central formal CLI output policy. Library APIs remain usable in temporary test directories."""
from pathlib import Path
import shutil
import os
import tempfile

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

def preserve_report_source(path, *, target=None, overwrite=False):
    source=Path(path).resolve()
    target=report_path(target if target is not None else source)
    if target!=source:
        if target.exists() and target.read_bytes()!=source.read_bytes() and not overwrite:
            raise FileExistsError(f"Different Markdown already exists in reports: {target}; choose a unique report name")
        if not target.exists() or overwrite:
            fd, temporary = tempfile.mkstemp(prefix=".pending-", suffix=target.suffix, dir=target.parent)
            os.close(fd)
            try:
                shutil.copyfile(source,temporary)
                os.replace(temporary,target)
            finally:
                Path(temporary).unlink(missing_ok=True)
    return target

def require_new_output(path, overwrite=False):
    path = Path(path)
    if path.exists() and not overwrite:
        raise FileExistsError(f"Existing report: {path}; choose a separate task folder or explicitly use --overwrite")
    return path


def save_workbook_atomic(wb, path):
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    fd, temporary = tempfile.mkstemp(prefix=".pending-", suffix=path.suffix, dir=path.parent)
    os.close(fd)
    try:
        wb.save(temporary)
        os.replace(temporary, path)
    finally:
        Path(temporary).unlink(missing_ok=True)
