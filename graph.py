"""Microsoft Graph API access helpers."""
from __future__ import annotations

from dataclasses import dataclass
from typing import Any, Callable, Iterator

import time

import requests


@dataclass(slots=True)
class MailboxProfile:
    """Basic mailbox identity information."""

    id: str
    display_name: str
    user_principal_name: str


@dataclass(slots=True)
class GraphFolder:
    """Graph mail folder model."""

    id: str
    display_name: str
    parent_folder_id: str | None
    child_folder_count: int
    total_item_count: int
    well_known_name: str | None = None


class GraphClient:
    """Small Graph client with retry and pagination support."""

    def __init__(
        self,
        token_provider: Callable[[], str],
        timeout: int = 60,
        max_retries: int = 6,
    ) -> None:
        self._token_provider = token_provider
        self._timeout = timeout
        self._max_retries = max_retries
        self._session = requests.Session()
        self._base_url = "https://graph.microsoft.com/v1.0"

    def _headers(self) -> dict[str, str]:
        return {
            "Authorization": f"Bearer {self._token_provider()}",
            "Accept": "application/json",
        }

    def request(
        self,
        method: str,
        url: str,
        params: dict[str, Any] | None = None,
        stream: bool = False,
        extra_headers: dict[str, str] | None = None,
    ) -> requests.Response:
        """Execute a Graph request with exponential backoff retries."""

        full_url = url if url.startswith("http") else f"{self._base_url}{url}"
        retryable_statuses = {401, 429, 500, 502, 503, 504}
        last_error: Exception | None = None

        for attempt in range(self._max_retries):
            try:
                headers = self._headers()
                if extra_headers:
                    headers.update(extra_headers)
                response = self._session.request(
                    method=method,
                    url=full_url,
                    params=params,
                    headers=headers,
                    timeout=self._timeout,
                    stream=stream,
                )
                if response.status_code not in retryable_statuses:
                    response.raise_for_status()
                    return response

                retry_after = response.headers.get("Retry-After")
                wait_seconds = float(retry_after) if retry_after else 2 ** attempt
                time.sleep(min(wait_seconds, 60.0))
                continue
            except requests.RequestException as exc:
                last_error = exc
                if attempt >= self._max_retries - 1:
                    break
                time.sleep(min(2 ** attempt, 60.0))
        if last_error:
            raise last_error
        raise RuntimeError("Falha ao executar requisição Graph.")

    def get_json(
        self,
        url: str,
        params: dict[str, Any] | None = None,
        extra_headers: dict[str, str] | None = None,
    ) -> dict[str, Any]:
        """Fetch a JSON payload from Graph."""

        return self.request("GET", url, params=params, extra_headers=extra_headers).json()

    def iter_collection(
        self,
        url: str,
        params: dict[str, Any] | None = None,
        extra_headers: dict[str, str] | None = None,
    ) -> Iterator[dict[str, Any]]:
        """Yield every item from a Graph collection following @odata.nextLink."""

        next_url = url
        next_params = params
        while next_url:
            payload = self.get_json(next_url, params=next_params, extra_headers=extra_headers)
            for item in payload.get("value", []):
                yield item
            next_url = payload.get("@odata.nextLink")
            next_params = None

    def get_mailbox_profile(self) -> MailboxProfile:
        """Return the authenticated mailbox identity."""

        payload = self.get_json("/me", params={"$select": "id,displayName,userPrincipalName"})
        return MailboxProfile(
            id=str(payload.get("id", "")),
            display_name=str(payload.get("displayName", "")),
            user_principal_name=str(payload.get("userPrincipalName", "")),
        )

    def list_top_folders(self) -> list[GraphFolder]:
        """Return the top-level folders of the signed-in mailbox."""

        params = {
            "$top": 100,
            "$select": "id,displayName,parentFolderId,childFolderCount,totalItemCount,wellKnownName",
        }
        folders: list[GraphFolder] = []
        for item in self.iter_collection("/me/mailFolders", params=params):
            folders.append(self._folder_from_payload(item))
        return folders

    def list_child_folders(self, folder_id: str) -> list[GraphFolder]:
        """Return the child folders for a given folder."""

        params = {
            "$top": 100,
            "$select": "id,displayName,parentFolderId,childFolderCount,totalItemCount,wellKnownName",
        }
        folders: list[GraphFolder] = []
        for item in self.iter_collection(f"/me/mailFolders/{folder_id}/childFolders", params=params):
            folders.append(self._folder_from_payload(item))
        return folders

    def get_folder(self, folder_id: str) -> GraphFolder:
        """Load a single mail folder."""

        payload = self.get_json(
            f"/me/mailFolders/{folder_id}",
            params={
                "$select": "id,displayName,parentFolderId,childFolderCount,totalItemCount,wellKnownName",
            },
        )
        return self._folder_from_payload(payload)

    def count_messages_in_folder(self, folder_id: str) -> int | None:
        """Try to read the Graph count for a folder."""

        payload = self.get_json(
            f"/me/mailFolders/{folder_id}/messages",
            params={"$top": 1, "$count": "true", "$select": "id"},
            extra_headers={"ConsistencyLevel": "eventual"},
        )
        count = payload.get("@odata.count")
        return int(count) if count is not None else None

    def iter_folder_messages(
        self,
        folder_id: str,
        page_size: int,
    ) -> Iterator[dict[str, Any]]:
        """Yield all messages in a folder."""

        params = {
            "$top": page_size,
            "$select": (
                "id,conversationId,subject,from,toRecipients,ccRecipients,bccRecipients,"
                "sentDateTime,receivedDateTime,importance,categories,isRead,flag,hasAttachments,"
                "body,bodyPreview,internetMessageId,webLink,size"
            ),
        }
        yield from self.iter_collection(f"/me/mailFolders/{folder_id}/messages", params=params)

    def iter_message_attachments(self, message_id: str) -> Iterator[dict[str, Any]]:
        """Yield attachment metadata for a message."""

        params = {"$top": 100}
        yield from self.iter_collection(f"/me/messages/{message_id}/attachments", params=params)

    def download_attachment_value(self, message_id: str, attachment_id: str) -> bytes:
        """Download attachment content from Graph."""

        response = self.request(
            "GET",
            f"/me/messages/{message_id}/attachments/{attachment_id}/$value",
            stream=True,
        )
        return response.content

    def _folder_from_payload(self, payload: dict[str, Any]) -> GraphFolder:
        return GraphFolder(
            id=str(payload.get("id", "")),
            display_name=str(payload.get("displayName", "")),
            parent_folder_id=payload.get("parentFolderId"),
            child_folder_count=int(payload.get("childFolderCount", 0) or 0),
            total_item_count=int(payload.get("totalItemCount", 0) or 0),
            well_known_name=payload.get("wellKnownName"),
        )
