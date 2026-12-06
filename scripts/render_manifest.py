"""Render the Office add-in manifest for a public origin.

Usage:
    python scripts/render_manifest.py https://excel.yoraito.ai
    python scripts/render_manifest.py https://example.up.railway.app manifest/manifest.xml

The template lives at ``manifest/manifest.template.xml``. The generated file is
what an admin or Partner Center uploads; the running service also serves it at
``/manifest.xml`` so the origin can never drift inside Excel.
"""

from __future__ import annotations

import sys
from pathlib import Path
from urllib.parse import urlparse

ROOT = Path(__file__).resolve().parent.parent
TEMPLATE = ROOT / "manifest" / "manifest.template.xml"


def render(base_url: str) -> str:
    base_url = base_url.rstrip("/")
    parsed = urlparse(base_url)
    if parsed.scheme != "https" or not parsed.netloc:
        raise SystemExit("The base URL must be a public https:// origin.")
    xml = TEMPLATE.read_text(encoding="utf-8")
    return xml.replace("__BASE_URL__", base_url).replace("__BASE_HOST__", parsed.netloc)


def main() -> None:
    if len(sys.argv) < 2:
        raise SystemExit(__doc__)
    base_url = sys.argv[1]
    out = Path(sys.argv[2]) if len(sys.argv) > 2 else ROOT / "manifest" / "manifest.xml"
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(render(base_url), encoding="utf-8")
    print(f"wrote {out} for {base_url}")


if __name__ == "__main__":
    main()
