"""Application entry point."""
from __future__ import annotations

import logging
from pathlib import Path

from auth import AuthenticationManager
from config import AppConfig, build_argument_parser
from exporter import OutlookExporter
from graph import GraphClient
from utils import ensure_directory


def configure_logging(log_path: Path) -> logging.Logger:
    """Configure console and file logging."""

    ensure_directory(log_path.parent)
    logger = logging.getLogger("outlook_exporter")
    logger.setLevel(logging.INFO)
    logger.handlers.clear()

    formatter = logging.Formatter(
        fmt="%(asctime)s | %(levelname)s | %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
    )

    file_handler = logging.FileHandler(log_path, encoding="utf-8")
    file_handler.setFormatter(formatter)
    logger.addHandler(file_handler)

    console_handler = logging.StreamHandler()
    console_handler.setFormatter(formatter)
    logger.addHandler(console_handler)

    return logger


def main() -> int:
    """Run the exporter application."""

    parser = build_argument_parser()
    args = parser.parse_args()
    config = AppConfig.from_cli(args)

    ensure_directory(config.output_dir)
    ensure_directory(config.attachments_dir)

    logger = configure_logging(config.log_path)
    logger.info("Inicializando exportação para %s", config.excel_path)

    auth = AuthenticationManager(
        client_id=config.client_id,
        tenant_id=config.tenant_id,
        cache_path=config.token_cache_path,
        scopes=config.scopes,
    )
    graph = GraphClient(
        token_provider=auth.get_access_token,
        timeout=config.timeout,
        max_retries=config.max_retries,
    )
    exporter = OutlookExporter(config=config, graph=graph, logger=logger)
    summary = exporter.export()

    logger.info(
        "Resumo final: caixa=%s, pastas=%s, processados=%s, exportados=%s, erros=%s, arquivo=%s",
        summary.mailbox_name,
        summary.folders_processed,
        summary.messages_processed,
        summary.messages_exported,
        summary.messages_failed,
        summary.output_file,
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
