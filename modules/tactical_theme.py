"""Color-only skin and a decorative local vector. No navigation/layout changes."""
from functools import lru_cache
from pathlib import Path
import base64

ASSET_ROOT = Path(__file__).resolve().parent.parent / "assets" / "tactical"


@lru_cache(maxsize=1)
def tactical_styles() -> str:
    css = (ASSET_ROOT / "tactical.css").read_text(encoding="utf-8")
    svg = base64.b64encode((ASSET_ROOT / "outer_heaven.svg").read_bytes()).decode("ascii")
    return "<style>" + css.replace("__OUTER_HEAVEN_SVG__", svg) + "</style>"
