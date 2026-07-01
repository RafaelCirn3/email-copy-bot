"""Application configuration and CLI parsing."""
from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from typing import Literal

import argparse
import os

from dotenv import load_dotenv

from utils import parse_date

ExportMode = Literal["all", "inbox", "sent"]


@dataclass(slots=True)
class AppConfig:
    """Resolved runtime configuration for the exporter."""

    client_id: str
    tenant_id: str
    output_dir: Path
    attachments_dir: Path
    excel_path: Path
    log_path: Path
    token_cache_path: Path
    page_size: int
    attachment_page_size: int
    start_date: str | None
    end_date: str | None
    mode: ExportMode
    chunk_size: int
    timeout: int
    max_retries: int

    @property
    def scopes(self) -> list[str]:
        return ["Mail.Read", "offline_access"]

    @property
    def authority(self) -> str:
        return f"https://login.microsoftonline.com/{self.tenant_id}"

    @property
    def start_date_utc(self):
        return parse_date(self.start_date, is_end=False)

    @property
    def end_date_utc(self):
        return parse_date(self.end_date, is_end=True)

    @classmethod
    def from_cli(cls, arguments: argparse.Namespace) -> "AppConfig":
        """Build the application configuration from environment and CLI arguments."""

        load_dotenv()
        client_id = os.getenv("CLIENT_ID", "").strip()
        tenant_id = os.getenv("TENANT_ID", "").strip()
        if not client_id or not tenant_id:
            raise ValueError(
                "Defina CLIENT_ID e TENANT_ID no arquivo .env antes de executar."
            )

        output_dir = Path(arguments.output_dir or "output")
        attachments_dir = Path(arguments.attachments_dir or output_dir / "anexos")
        excel_path = Path(arguments.excel_path or output_dir / "emails.xlsx")
        log_path = Path(arguments.log_path or output_dir / "log.txt")
        token_cache_path = Path(arguments.token_cache or output_dir / "msal_cache.bin")

        return cls(
            client_id=client_id,
            tenant_id=tenant_id,
            output_dir=output_dir,
            attachments_dir=attachments_dir,
            excel_path=excel_path,
            log_path=log_path,
            token_cache_path=token_cache_path,
            page_size=arguments.page_size,
            attachment_page_size=arguments.attachment_page_size,
            start_date=arguments.start_date,
            end_date=arguments.end_date,
            mode=arguments.mode,
            chunk_size=arguments.chunk_size,
            timeout=arguments.timeout,
            max_retries=arguments.max_retries,
        )


def build_argument_parser() -> argparse.ArgumentParser:
    """Create the command-line parser."""

    parser = argparse.ArgumentParser(
        description="Exporta e-mails do Outlook/Microsoft 365 usando Microsoft Graph.",
    )
    parser.add_argument(
        "--start-date",
        help="Data inicial em formato YYYY-MM-DD ou ISO 8601.",
    )
    parser.add_argument(
        "--end-date",
        help="Data final em formato YYYY-MM-DD ou ISO 8601.",
    )
    parser.add_argument(
        "--mode",
        choices=("all", "inbox", "sent"),
        default="all",
        help="Define o escopo das pastas a exportar.",
    )
    parser.add_argument(
        "--output-dir",
        help="Diretório base para a saída.",
    )
    parser.add_argument(
        "--attachments-dir",
        help="Diretório dos anexos baixados.",
    )
    parser.add_argument(
        "--excel-path",
        help="Caminho do arquivo Excel final.",
    )
    parser.add_argument(
        "--log-path",
        help="Caminho do arquivo de log.",
    )
    parser.add_argument(
        "--token-cache",
        help="Caminho do cache de autenticação MSAL.",
    )
    parser.add_argument(
        "--page-size",
        type=int,
        default=100,
        help="Quantidade de mensagens por página da Graph.",
    )
    parser.add_argument(
        "--attachment-page-size",
        type=int,
        default=50,
        help="Quantidade de anexos por página da Graph.",
    )
    parser.add_argument(
        "--chunk-size",
        type=int,
        default=1000,
        help="Quantidade de linhas mantidas em memória antes de gravar no Excel.",
    )
    parser.add_argument(
        "--timeout",
        type=int,
        default=60,
        help="Timeout em segundos para requisições HTTP.",
    )
    parser.add_argument(
        "--max-retries",
        type=int,
        default=6,
        help="Quantidade máxima de tentativas para erros transitórios.",
    )
    return parser
