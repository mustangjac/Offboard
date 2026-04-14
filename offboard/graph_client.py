"""
Thin wrapper around Microsoft Graph API v1.0.

Handles authentication header injection, JSON encoding/decoding,
HTTP error raising, and automatic pagination via @odata.nextLink.
"""

from typing import Any, Optional

import requests

GRAPH_BASE = "https://graph.microsoft.com/v1.0"
GRAPH_BETA = "https://graph.microsoft.com/beta"


class GraphError(Exception):
    """Raised when the Graph API returns a non-2xx response."""

    def __init__(self, status_code: int, message: str, code: str = ""):
        self.status_code = status_code
        self.code = code
        super().__init__(f"[{status_code}] {code}: {message}" if code else f"[{status_code}] {message}")


class GraphClient:
    def __init__(self, token: str):
        self._session = requests.Session()
        self._session.headers.update(
            {
                "Authorization": f"Bearer {token}",
                "Content-Type": "application/json",
                "Accept": "application/json",
            }
        )

    # ------------------------------------------------------------------
    # Low-level helpers
    # ------------------------------------------------------------------

    def _url(self, path: str) -> str:
        return f"{GRAPH_BASE}{path}"

    def _raise_for_status(self, resp: requests.Response) -> None:
        if resp.ok:
            return
        try:
            body = resp.json()
            err = body.get("error", {})
            message = err.get("message", resp.text)
            code = err.get("code", "")
        except Exception:
            message = resp.text
            code = ""
        raise GraphError(resp.status_code, message, code)

    def _json_or_none(self, resp: requests.Response) -> Optional[dict]:
        if resp.content:
            return resp.json()
        return None

    # ------------------------------------------------------------------
    # HTTP verbs
    # ------------------------------------------------------------------

    def get(self, path: str, params: Optional[dict] = None) -> dict:
        resp = self._session.get(self._url(path), params=params)
        self._raise_for_status(resp)
        return resp.json()

    def patch(self, path: str, data: dict) -> Optional[dict]:
        resp = self._session.patch(self._url(path), json=data)
        self._raise_for_status(resp)
        return self._json_or_none(resp)

    def post(self, path: str, data: Optional[dict] = None) -> Optional[dict]:
        resp = self._session.post(self._url(path), json=data if data is not None else {})
        self._raise_for_status(resp)
        return self._json_or_none(resp)

    def delete(self, path: str) -> None:
        resp = self._session.delete(self._url(path))
        self._raise_for_status(resp)

    def post_beta(self, path: str, data: Optional[dict] = None) -> Optional[dict]:
        """POST to the Graph API **beta** endpoint (used for preview features)."""
        resp = self._session.post(
            f"{GRAPH_BETA}{path}", json=data if data is not None else {}
        )
        self._raise_for_status(resp)
        return self._json_or_none(resp)

    # ------------------------------------------------------------------
    # Pagination helper
    # ------------------------------------------------------------------

    def get_all_pages(self, path: str, params: Optional[dict] = None) -> list[dict]:
        """Collect all items from a potentially paginated Graph collection."""
        results: list[dict] = []
        url: Optional[str] = self._url(path)

        while url:
            if url.startswith(GRAPH_BASE):
                resp = self._session.get(url, params=params)
            else:
                # nextLink already contains full URL (possibly with query params)
                resp = self._session.get(url)
            self._raise_for_status(resp)
            body = resp.json()
            results.extend(body.get("value", []))
            url = body.get("@odata.nextLink")
            params = None  # params are already baked into nextLink

        return results
