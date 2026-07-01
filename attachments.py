"""Attachment download and metadata handling."""
from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from typing import Any

import base64
import json

from graph import GraphClient
from utils import ensure_directory, sanitize_filename


@dataclass(slots=True)
class AttachmentDownloadResult:
    """Summarize downloaded attachments for a single message."""

    count: int
    names: list[str]
    paths: list[str]


class AttachmentDownloader:
    """Persist all message attachments to the local filesystem."""

    def __init__(self, graph: GraphClient, attachments_dir: Path) -> None:
        self._graph = graph
        self._attachments_dir = attachments_dir

    def download_message_attachments(
        self,
        message_id: str,
        attachments_metadata: list[dict[str, Any]] | None = None,
    ) -> AttachmentDownloadResult:
        """Download and persist every attachment for a message."""

        message_dir = ensure_directory(self._attachments_dir / sanitize_filename(message_id))
        attachments = attachments_metadata or list(self._graph.iter_message_attachments(message_id))
        saved_names: list[str] = []
        saved_paths: list[str] = []

        for index, attachment in enumerate(attachments, start=1):
            saved_path = self._save_attachment(message_id, message_dir, attachment, index)
            if saved_path:
                saved_names.append(str(attachment.get("name", "")))
                saved_paths.append(str(saved_path))

        return AttachmentDownloadResult(
            count=len(saved_paths),
            names=saved_names,
            paths=saved_paths,
        )

    def _save_attachment(
        self,
        message_id: str,
        message_dir: Path,
        attachment: dict[str, Any],
        index: int,
    ) -> Path | None:
        attachment_id = str(attachment.get("id", ""))
        attachment_name = sanitize_filename(str(attachment.get("name", f"attachment_{index}")))
        attachment_type = str(attachment.get("@odata.type", ""))
        suffix = Path(attachment_name).suffix
        base_name = Path(attachment_name).stem if suffix else attachment_name
        output_path = message_dir / f"{index:03d}_{base_name}{suffix}"

        try:
            if attachment_type.endswith("fileAttachment"):
                content = self._graph.download_attachment_value(message_id, attachment_id)
                output_path.write_bytes(content)
                return output_path

            if attachment_type.endswith("itemAttachment"):
                payload = json.dumps(attachment, ensure_ascii=False, indent=2)
                output_path = output_path.with_suffix(".json")
                output_path.write_text(payload, encoding="utf-8")
                return output_path

            if attachment_type.endswith("referenceAttachment"):
                payload = json.dumps(attachment, ensure_ascii=False, indent=2)
                output_path = output_path.with_suffix(".json")
                output_path.write_text(payload, encoding="utf-8")
                return output_path

            content_bytes = attachment.get("contentBytes")
            if content_bytes:
                output_path.write_bytes(base64.b64decode(content_bytes))
                return output_path

            payload = json.dumps(attachment, ensure_ascii=False, indent=2)
            output_path = output_path.with_suffix(".json")
            output_path.write_text(payload, encoding="utf-8")
            return output_path
        except Exception as exc:
            fallback = output_path.with_suffix(".error.txt")
            fallback.write_text(
                f"Falha ao salvar anexo {attachment_id}: {exc}\n{json.dumps(attachment, ensure_ascii=False, indent=2)}",
                encoding="utf-8",
            )
            return fallback
