"""Embed the interactive county boundaries so the site also opens directly from disk."""
from pathlib import Path
import re

site = Path(__file__).resolve().parents[1] / "site"
layout = (site / "index.template.html").read_text(encoding="utf-8")
geometry = (site / "dist/map.svg").read_text(encoding="utf-8")
geometry = re.sub(r"^.*?(?=<svg\b)", "", geometry, count=1, flags=re.DOTALL)
assert "__COUNTY_MAP__" in layout and geometry.startswith("<svg")
(site / "dist/index.html").write_text(layout.replace("__COUNTY_MAP__",geometry), encoding="utf-8")
