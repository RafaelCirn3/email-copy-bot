"""Core export orchestration for Outlook mailboxes."""
from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from typing import Any, Iterable

import logging

from tqdm import tqdm

from attachments import AttachmentDownloader
from config import AppConfig
from excel import ExcelWriter
from graph import GraphClient, GraphFolder
from utils import (
    ProgressState,
    ensure_directory,
    join_name_email,
    join_recipients,
    normalize_text,
    sanitize_filename,
    to_utc_iso,
    within_date_range,
)


@dataclass(slots=True)
class ExportSummary:
    """Final export counters."""

    mailbox_name: str
    folders_processed: int
    messages_processed: int
    messages_exported: int
    messages_failed: int
    output_file: Path


class OutlookExporter:
    """Export messages and attachments from Microsoft Graph."""

    def __init__(
        self,
        config: AppConfig,
        graph: GraphClient,
        logger: logging.Logger,
    ) -> None:
        self._config = config
        self._graph = graph
        self._logger = logger
        self._attachment_downloader = AttachmentDownloader(graph, config.attachments_dir)
        self._excel_writer = ExcelWriter(config.excel_path, chunk_size=config.chunk_size)
        self._progress = ProgressState()

    def export(self) -> ExportSummary:
        """Run the full mailbox export."""

        profile = self._graph.get_mailbox_profile()
        folders = self._resolve_folders()
        self._progress.total = self._estimate_total_messages(folders)

        processed = 0
        exported = 0
        failed = 0
        folders_processed = 0

        with tqdm(
            total=self._progress.total,
            desc="Exportando e-mails",
            unit="email",
            dynamic_ncols=True,
            leave=True,
        ) as bar:
            for folder in folders:
                folders_processed += 1
                self._logger.info("Processando pasta: %s (%s)", folder.display_name, folder.id)
                for message in self._graph.iter_folder_messages(folder.id, self._config.page_size):
                    processed += 1
                    self._progress.processed = processed
                    try:
                        if not within_date_range(
                            message,
                            self._config.start_date_utc,
                            self._config.end_date_utc,
                        ):
                            bar.update(1)
                            continue

                        row = self._build_row(profile.display_name, folder, message)
                        self._excel_writer.append(row)
                        exported += 1
                    except Exception as exc:
                        failed += 1
                        self._logger.exception(
                            "Erro ao processar mensagem %s da pasta %s: %s",
                            message.get("id"),
                            folder.display_name,
                            exc,
                        )
                    finally:
                        bar.update(1)
                        bar.set_postfix(
                            {
                                "processadas": processed,
                                "restantes": self._progress.remaining if self._progress.remaining is not None else "?",
                            }
                        )

        output_file = self._excel_writer.save()
        self._logger.info("Exportação concluída: %s", output_file)
        return ExportSummary(
            mailbox_name=profile.display_name or profile.user_principal_name,
            folders_processed=folders_processed,
            messages_processed=processed,
            messages_exported=exported,
            messages_failed=failed,
            output_file=output_file,
        )

    def _resolve_folders(self) -> list[GraphFolder]:
        """Resolve the folders to be exported based on the selected mode."""

        if self._config.mode == "inbox":
            root = self._graph.get_folder("inbox")
            return [root, *self._walk_children(root.id)]
        if self._config.mode == "sent":
            root = self._graph.get_folder("sentitems")
            return [root, *self._walk_children(root.id)]

        folders: list[GraphFolder] = []
        for folder in self._graph.list_top_folders():
            folders.append(folder)
            folders.extend(self._walk_children(folder.id))
        return folders

    def _walk_children(self, folder_id: str) -> list[GraphFolder]:
        """Collect all child folders without recursion to support deep trees."""

        folders: list[GraphFolder] = []
        pending_ids = [folder_id]
        seen_ids: set[str] = set()

        while pending_ids:
            current_id = pending_ids.pop()
            if current_id in seen_ids:
                continue
            seen_ids.add(current_id)

            children = self._graph.list_child_folders(current_id)
            for child in children:
                if child.id in seen_ids:
                    continue
                folders.append(child)
                pending_ids.append(child.id)

        return folders

    def _estimate_total_messages(self, folders: Iterable[GraphFolder]) -> int | None:
        """Estimate the total message volume for progress reporting."""

        total = 0
        known = False
        for folder in folders:
            try:
                count = self._graph.count_messages_in_folder(folder.id)
            except Exception as exc:
                self._logger.warning(
                    "Não foi possível contar mensagens da pasta %s: %s",
                    folder.display_name,
                    exc,
                )
                continue
            if count is None:
                continue
            total += count
            known = True
        return total if known else None

    def _build_row(self, account_name: str, folder: GraphFolder, message: dict[str, Any]) -> dict[str, Any]:
        """Transform a Graph message into a spreadsheet row."""

        attachment_result = None
        attachment_names = ""
        attachment_paths = ""
        attachment_count = int(message.get("attachments@odata.count", 0) or 0)
        if message.get("hasAttachments"):
            try:
                attachment_result = self._attachment_downloader.download_message_attachments(
                    str(message["id"])
                )
                attachment_count = attachment_result.count
                attachment_names = "; ".join(attachment_result.names)
                attachment_paths = "; ".join(attachment_result.paths)
            except Exception as exc:
                self._logger.exception(
                    "Erro ao baixar anexos da mensagem %s: %s",
                    message.get("id"),
                    exc,
                )

        sender = message.get("from") or {}
        sender_email = sender.get("emailAddress", {}) if isinstance(sender, dict) else {}

        flag = message.get("flag") or {}
        flag_value = normalize_text(flag.get("flagStatus") or flag.get("status") or flag.get("completedDateTime"))

        body = message.get("body") or {}
        body_type = normalize_text(body.get("contentType"))
        body_content = normalize_text(body.get("content"))
        if body_type.lower() == "html":
            body_html = body_content
            body_text = normalize_text(message.get("bodyPreview"))
        else:
            body_html = ""
            body_text = body_content or normalize_text(message.get("bodyPreview"))

        return {
            "Nome da conta": account_name,
            "Nome da pasta": folder.display_name,
            "ID da mensagem": normalize_text(message.get("id")),
            "Conversation ID": normalize_text(message.get("conversationId")),
            "Assunto": normalize_text(message.get("subject")),
            "Remetente": join_name_email(sender),
            "Nome do remetente": normalize_text(sender_email.get("name")),
            "Destinatários": join_recipients(message.get("toRecipients")),
            "CC": join_recipients(message.get("ccRecipients")),
            "CCO": join_recipients(message.get("bccRecipients")),
            "Data envio": to_utc_iso(message.get("sentDateTime")),
            "Data recebimento": to_utc_iso(message.get("receivedDateTime")),
            "Importância": normalize_text(message.get("importance")),
            "Categorias": "; ".join(message.get("categories", []) or []),
            "Lido (Sim/Não)": "Sim" if message.get("isRead") else "Não",
            "Flag": flag_value,
            "Tem anexos": "Sim" if message.get("hasAttachments") else "Não",
            "Quantidade de anexos": attachment_count,
            "Tamanho": normalize_text(message.get("size")),
            "Corpo em texto": body_text,
            "Corpo HTML": body_html,
            "Internet Message ID": normalize_text(message.get("internetMessageId")),
            "WebLink": normalize_text(message.get("webLink")),
            "Nomes dos anexos": attachment_names,
            "Caminhos completos dos anexos": attachment_paths,
        }
