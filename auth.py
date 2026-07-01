"""MSAL authentication for a Windows desktop public client."""
from __future__ import annotations

from pathlib import Path
from typing import Any

import msal


class AuthenticationManager:
    """Handle token acquisition and cache persistence with MSAL."""

    def __init__(
        self,
        client_id: str,
        tenant_id: str,
        cache_path: Path,
        scopes: list[str],
    ) -> None:
        self._client_id = client_id
        self._tenant_id = tenant_id
        self._cache_path = cache_path
        self._scopes = scopes
        self._cache = msal.SerializableTokenCache()
        self._load_cache()
        self._app = msal.PublicClientApplication(
            client_id=self._client_id,
            authority=f"https://login.microsoftonline.com/{self._tenant_id}",
            token_cache=self._cache,
        )

    def _load_cache(self) -> None:
        if self._cache_path.exists():
            self._cache.deserialize(self._cache_path.read_text(encoding="utf-8"))

    def _save_cache(self) -> None:
        if self._cache.has_state_changed:
            self._cache_path.parent.mkdir(parents=True, exist_ok=True)
            self._cache_path.write_text(self._cache.serialize(), encoding="utf-8")

    def get_access_token(self) -> str:
        """Return a valid access token, refreshing it when needed."""

        accounts = self._app.get_accounts()
        result: dict[str, Any] | None = None
        if accounts:
            for account in accounts:
                result = self._app.acquire_token_silent(self._scopes, account=account)
                if result and "access_token" in result:
                    break
        if not result or "access_token" not in result:
            result = self._app.acquire_token_interactive(
                scopes=self._scopes,
                prompt="select_account",
            )
        self._save_cache()
        if not result or "access_token" not in result:
            error = result.get("error_description") if result else "unknown error"
            raise RuntimeError(f"Falha na autenticação Microsoft: {error}")
        return str(result["access_token"])
