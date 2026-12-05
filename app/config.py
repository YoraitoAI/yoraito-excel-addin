"""Configuration for the hosted Yoraito Excel add-in."""

from __future__ import annotations

import os
from dataclasses import dataclass
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
WEB_DIR = ROOT / "web"
SAMPLES_DIR = ROOT / "samples"
MANIFEST_TEMPLATE = ROOT / "manifest" / "manifest.template.xml"


def _int_env(name: str, default: int) -> int:
    raw = os.environ.get(name, "")
    try:
        value = int(raw)
    except ValueError:
        return default
    return value if value > 0 else default


@dataclass(frozen=True)
class Settings:
    tool_id: str = "yoraito-excel-addin"
    product_name: str = "Yoraito Model Diff for Excel"
    version: str = "0.1.0"
    max_file_mb: int = _int_env("YORAITO_MAX_FILE_MB", 40)
    max_request_mb: int = _int_env("YORAITO_MAX_REQUEST_MB", 90)
    max_changes: int = _int_env("YORAITO_MAX_CHANGES", 500)
    rate_limit_per_hour: int = _int_env("YORAITO_RATE_LIMIT_PER_HOUR", 120)
    max_concurrency: int = _int_env("YORAITO_MAX_CONCURRENCY", 2)
    public_base_url: str = os.environ.get("PUBLIC_BASE_URL", "").rstrip("/")

    @property
    def max_file_bytes(self) -> int:
        return self.max_file_mb * 1024 * 1024

    @property
    def max_request_bytes(self) -> int:
        return self.max_request_mb * 1024 * 1024


settings = Settings()
