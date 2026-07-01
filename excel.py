"""Excel export helpers using pandas and openpyxl."""
from __future__ import annotations

from pathlib import Path
from typing import Any, Iterable

import pandas as pd
from openpyxl import Workbook

from utils import ensure_directory


class ExcelWriter:
    """Stream rows to a single Excel worksheet."""

    columns = [
        "Nome da conta",
        "Nome da pasta",
        "ID da mensagem",
        "Conversation ID",
        "Assunto",
        "Remetente",
        "Nome do remetente",
        "Destinatários",
        "CC",
        "CCO",
        "Data envio",
        "Data recebimento",
        "Importância",
        "Categorias",
        "Lido (Sim/Não)",
        "Flag",
        "Tem anexos",
        "Quantidade de anexos",
        "Tamanho",
        "Corpo em texto",
        "Corpo HTML",
        "Internet Message ID",
        "WebLink",
        "Nomes dos anexos",
        "Caminhos completos dos anexos",
    ]

    def __init__(self, excel_path: Path, chunk_size: int = 1000) -> None:
        self._excel_path = excel_path
        self._chunk_size = chunk_size
        self._buffer: list[dict[str, Any]] = []
        self._workbook = Workbook(write_only=True)
        self._worksheet = self._workbook.create_sheet(title="Emails")
        self._worksheet.append(self.columns)
        ensure_directory(self._excel_path.parent)

    def append(self, row: dict[str, Any]) -> None:
        """Add a row to the in-memory buffer and flush in chunks."""

        self._buffer.append(row)
        if len(self._buffer) >= self._chunk_size:
            self.flush()

    def flush(self) -> None:
        """Write buffered rows to the workbook."""

        if not self._buffer:
            return
        frame = pd.DataFrame.from_records(self._buffer, columns=self.columns)
        for row in frame.itertuples(index=False, name=None):
            self._worksheet.append(list(row))
        self._buffer.clear()

    def save(self) -> Path:
        """Persist the workbook to disk."""

        self.flush()
        self._workbook.save(self._excel_path)
        return self._excel_path
