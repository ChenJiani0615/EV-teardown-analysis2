"""Optional local PowerPoint page renders. Export only, no automatic visual pass."""
import os
from pathlib import Path
import subprocess
import tempfile


def render(ppt, pages):
    if os.name != "nt":
        raise ValueError("PowerPoint preview requires Windows and desktop PowerPoint")
    with tempfile.TemporaryDirectory(dir=ppt.parent) as tmp:
        subprocess.run(["powershell.exe", "-NoProfile", "-NonInteractive", "-Command", """
$ErrorActionPreference='Stop'
$deck=$null
try {
  $app=New-Object -ComObject PowerPoint.Application
  $deck=$app.Presentations.Open($env:EV_DECK,-1,0,0)
  foreach ($slide in $deck.Slides) {
    $name='page-{0:D4}.png' -f $slide.SlideIndex
    $slide.Export((Join-Path $env:EV_PAGES $name),'PNG',1920,1080)
  }
} finally {
  if ($deck) {$deck.Close()}
  if ($app) {[void][Runtime.InteropServices.Marshal]::ReleaseComObject($app)}
}
"""], env=dict(os.environ, EV_DECK=str(ppt), EV_PAGES=tmp), timeout=300, check=True)
        images = sorted(Path(tmp).glob("page-*.png"))
        if len(images) != pages or any(p.stat().st_size == 0 for p in images):
            raise ValueError("Incomplete PowerPoint export")
        for path in images:
            os.replace(path, ppt.parent/path.name)
