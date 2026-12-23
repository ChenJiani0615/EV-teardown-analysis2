"""Recalculate a private staged copy only. Never save a recalculated book via openpyxl."""
import os
from pathlib import Path
import subprocess
import tempfile
import shutil
from build_benchmark_html import read_book


def check(path):
    warnings = read_book(path)["warnings"]
    if warnings:
        raise ValueError("Excel: " + " | ".join(warnings[:12]))


def rebuild(path):
    if os.name != "nt":
        raise ValueError("Use local Windows Excel or supply a manually recalculated workbook")
    path = Path(path).resolve()
    with tempfile.TemporaryDirectory(dir=path.parent) as tmp:
        copy = Path(tmp) / "rebuild.xlsx"
        shutil.copyfile(path, copy)
        subprocess.run(["powershell.exe", "-NoProfile", "-NonInteractive", "-Command", """
$ErrorActionPreference='Stop'
$app=$null
$book=$null
try {
  $app=New-Object -ComObject Excel.Application
  $app.AutomationSecurity=3
  $app.EnableEvents=$false
  $app.DisplayAlerts=$false
  $book=$app.Workbooks.Open($env:EV_REBUILD_PATH,0,$false)
  $app.CalculateFullRebuild()
  if ($app.CalculationState -ne 0) {throw 'Rebuild incomplete'}
  $book.Save()
} finally {
  try {if ($book) {$book.Close($false)}} finally {if ($app) {$app.Quit()}}
}
"""], env=dict(os.environ, EV_REBUILD_PATH=str(copy)), check=True, timeout=300)
        check(copy)
        os.replace(copy, path)
