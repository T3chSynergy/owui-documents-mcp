from __future__ import annotations

import logging
import sys

import uvicorn

from .config import Config
from .server import create_app


def main() -> None:
    if sys.argv[1:]:
        raise SystemExit(
            "owui-documents-mcp takes no arguments. It is configured with environment variables."
        )
    logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(name)s: %(message)s")
    # These log file names and search terms of the users at INFO.
    for name in ("httpx2", "mcp"):
        logging.getLogger(name).setLevel(logging.WARNING)
    config = Config.from_env()
    log = logging.getLogger("owui_documents_mcp")
    log.info("Open WebUI: %s, templates: %s", config.owui_base_url, config.templates_dir)
    log.info("Access: %s", "one service account" if config.uses_service_account else "session of each user")
    log.info("Formula calculation: %s", config.soffice or "off, LibreOffice not found")
    uvicorn.run(create_app(config), host=config.host, port=config.port, log_level="info", access_log=False)


if __name__ == "__main__":
    main()
