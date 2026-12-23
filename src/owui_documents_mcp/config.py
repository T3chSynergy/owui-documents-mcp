"""Configuration, read once from environment variables."""

from __future__ import annotations

import os
import shutil
from dataclasses import dataclass
from pathlib import Path


def _bool(name: str, default: bool) -> bool:
    raw = os.getenv(name)
    if raw is None or not raw.strip():
        return default
    return raw.strip().lower() in {"1", "true", "yes", "on"}


def _int(name: str, default: int) -> int:
    raw = (os.getenv(name) or "").strip()
    try:
        value = int(raw) if raw else default
    except ValueError:
        raise SystemExit(f"{name} must be a whole number, got {raw!r}") from None
    if value <= 0:
        raise SystemExit(f"{name} must be greater than 0")
    return value


@dataclass(frozen=True)
class Config:
    owui_base_url: str
    owui_public_url: str = ""
    owui_api_key: str = ""
    mcp_api_key: str = ""
    templates_dir: Path = Path("/templates")
    host: str = "0.0.0.0"  # noqa: S104 - runs in a container
    port: int = 8000
    max_file_bytes: int = 50 * 1024 * 1024
    max_unpacked_bytes: int = 500 * 1024 * 1024
    max_output_chars: int = 40_000
    process_uploads: bool = False
    language: str = "de-DE"
    soffice: str | None = None
    recalc_timeout: int = 60

    @property
    def uses_service_account(self) -> bool:
        return bool(self.owui_api_key)

    @classmethod
    def from_env(cls) -> Config:
        base_url = (os.getenv("OWUI_BASE_URL") or "").strip().rstrip("/")
        if not base_url.startswith(("http://", "https://")):
            raise SystemExit(
                "OWUI_BASE_URL is required, for example http://open-webui:8080. "
                "The server loads and stores files through this address."
            )
        api_key = (os.getenv("OWUI_API_KEY") or "").strip()
        mcp_key = (os.getenv("MCP_API_KEY") or "").strip()
        if bool(api_key) != bool(mcp_key):
            raise SystemExit(
                "OWUI_API_KEY and MCP_API_KEY belong together. With a fixed Open WebUI key every caller acts as "
                "that account, so callers must prove themselves with MCP_API_KEY. Leave both empty to use each "
                "user's own session (recommended)."
            )
        soffice = (os.getenv("SOFFICE_PATH") or "").strip() or shutil.which("soffice")
        return cls(
            owui_base_url=base_url,
            owui_public_url=(os.getenv("OWUI_PUBLIC_URL") or "").strip().rstrip("/"),
            owui_api_key=api_key,
            mcp_api_key=mcp_key,
            templates_dir=Path(os.getenv("TEMPLATES_DIR") or "/templates"),
            host=os.getenv("HOST") or "0.0.0.0",  # noqa: S104
            port=_int("PORT", 8000),
            max_file_bytes=_int("MAX_FILE_MB", 50) * 1024 * 1024,
            max_unpacked_bytes=_int("MAX_UNPACKED_MB", 500) * 1024 * 1024,
            max_output_chars=_int("MAX_OUTPUT_CHARS", 40_000),
            process_uploads=_bool("OWUI_PROCESS_UPLOADS", False),
            language=os.getenv("DOCUMENT_LANGUAGE") or "de-DE",
            soffice=soffice if _bool("RECALCULATE", True) else None,
            recalc_timeout=_int("RECALC_TIMEOUT", 60),
        )
