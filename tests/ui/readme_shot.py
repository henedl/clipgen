"""Regenerate the README screenshot: Studio on the UI fixture, fixed size and theme.

uv run --extra ui python tests/ui/readme_shot.py
"""

import sys
import tempfile
from pathlib import Path

from PIL import Image

sys.path.insert(0, str(Path(__file__).resolve().parent))

import shot

OUT = Path(__file__).resolve().parents[2] / "docs" / "readme" / "studio.webp"

# Queue three clips and two reel cells, then let thumbnails load.
_QUEUE_JS = """
function cell(row, pid) {
  return document.querySelector(
    '#sheetGrid .ts-cell.valid-ts[data-row="' + row + '"][data-participant="' + pid + '"]');
}
[[6, "P01"], [8, "P01"], [11, "P01"]].forEach(function (c) { cell(c[0], c[1]).click(); });
[[8, "P02"], [6, "P02"]].forEach(function (c) {
  cell(c[0], c[1]).dispatchEvent(new MouseEvent("click", { bubbles: true, shiftKey: true }));
});
return new Promise(function (done) { setTimeout(done, 2500); });
"""


def main() -> int:
    with tempfile.TemporaryDirectory() as tmp:
        png = Path(tmp) / "studio.png"
        args = ["studio", "--theme", "dark", "--viewport", "1440x900"]
        code = shot.main([*args, "--eval", _QUEUE_JS, "--out", str(png)])
        if code or not png.exists():
            return code or 1
        OUT.parent.mkdir(parents=True, exist_ok=True)
        with Image.open(png) as img:
            img.convert("RGB").save(OUT, "WEBP", quality=85, method=6)
    print(f"readme screenshot: {OUT} ({OUT.stat().st_size // 1024} KB)")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
