"""The small part of the Open WebUI file API that this server needs.

Every call carries the token of the user who is chatting, so Open WebUI itself decides which files are visible.
"""

from __future__ import annotations

import hashlib
import hmac
import json
import re
import time
from collections.abc import Mapping
from dataclasses import dataclass
from urllib.parse import unquote

import httpx2

from .config import Config
from .errors import DocumentError

UUID_RE = re.compile(r"[0-9a-fA-F]{8}(?:-[0-9a-fA-F]{4}){3}-[0-9a-fA-F]{12}")
_VERIFY_SECONDS = 60
_OFFICE_NAME = re.compile(r"\.(docx|docm|dotx|dotm|xlsx|xlsm|xltx|xltm|pptx|pptm|potx|potm|ppsx)$", re.I)


@dataclass(frozen=True)
class RemoteFile:
    id: str
    name: str
    data: bytes


def file_id_in(reference: str) -> str | None:
    """The file id in a bare id, in /api/v1/files/<id>/content or in a full link to it."""
    reference = reference.strip()
    if UUID_RE.fullmatch(reference):
        return reference
    match = re.search(rf"/files/({UUID_RE.pattern})(?:/|$|\?)", reference)
    return match.group(1) if match else None


class OpenWebUI:
    def __init__(self, config: Config, transport: httpx2.AsyncBaseTransport | None = None):
        self._config = config
        self._transport = transport
        self._verified: dict[str, float] = {}

    def _client(self, token: str) -> httpx2.AsyncClient:
        return httpx2.AsyncClient(
            base_url=self._config.owui_base_url,
            headers={"Authorization": f"Bearer {token}"},
            timeout=httpx2.Timeout(30, read=120),
            transport=self._transport,
        )

    async def authenticate(self, headers: Mapping[str, str] | None) -> str:
        """Return the Open WebUI token to act with, or refuse the call."""
        scheme, _, sent = ((headers or {}).get("authorization") or "").partition(" ")
        sent = sent.strip()
        if scheme.lower() != "bearer" or not sent:
            raise DocumentError(
                "No credentials arrived. An admin must open the connector in Open WebUI (Settings > Integrations > "
                "Connectors) and set Authentication to 'Session'."
            )
        if self._config.uses_service_account:
            if not hmac.compare_digest(sent.encode(), self._config.mcp_api_key.encode()):
                raise DocumentError(
                    "The connector's API key does not match MCP_API_KEY of the documents server."
                )
            return self._config.owui_api_key
        await self._verify(sent)
        return sent

    async def _verify(self, token: str) -> None:
        now = time.monotonic()
        self._verified = {key: until for key, until in self._verified.items() if until > now}
        key = hashlib.sha256(token.encode()).hexdigest()
        if key in self._verified:
            return
        async with self._client(token) as client:
            response = await self._send(client, "GET", "/api/v1/files/user/count")
        self._check(response, "check your session")
        self._verified[key] = now + _VERIFY_SECONDS

    async def _send(self, client: httpx2.AsyncClient, method: str, url: str, **kwargs) -> httpx2.Response:
        try:
            return await client.request(method, url, **kwargs)
        except httpx2.HTTPError as error:
            raise DocumentError(
                f"Open WebUI is not reachable from the documents server ({type(error).__name__}). "
                "An admin should check OWUI_BASE_URL."
            ) from error

    @staticmethod
    def _check(response: httpx2.Response, action: str) -> None:
        if response.is_success:
            return
        if response.status_code == 401:
            raise DocumentError(
                "Open WebUI rejected the session. It may have expired during a long answer: ask the user to send "
                "the message again. If it always fails, an admin should set the connector's Authentication to 'Session'."
            )
        try:
            detail = response.json().get("detail")
        except (ValueError, AttributeError):
            detail = None
        raise DocumentError(f"Open WebUI could not {action}: {detail or f'HTTP {response.status_code}'}")

    async def download(self, token: str, file_id: str) -> RemoteFile:
        limit = self._config.max_file_bytes
        async with self._client(token) as client:
            try:
                async with client.stream("GET", f"/api/v1/files/{file_id}/content") as response:
                    if response.status_code == 404:
                        raise DocumentError(
                            f"No file with id {file_id} is available to this user. Use the id from the "
                            "attached_files block or from an earlier tool result."
                        )
                    if not response.is_success:
                        await response.aread()
                        self._check(response, "load the file")
                    data = bytearray()
                    async for chunk in response.aiter_bytes():
                        data += chunk
                        if len(data) > limit:
                            raise DocumentError(
                                f"The file is larger than the limit of {limit // 1024**2} MB."
                            )
                    name = _name_from(response.headers.get("content-disposition", "")) or file_id
            except httpx2.HTTPError as error:
                raise DocumentError(f"Loading the file failed ({type(error).__name__}).") from error
        return RemoteFile(file_id, name, bytes(data))

    async def find_by_name(self, token: str, name: str) -> str:
        """Resolve a file name among the user's own files. Models sometimes pass the name instead of the id."""
        # The name goes into a wildcard search, so its own wildcards are dropped.
        pattern = f"*{re.sub(r'[*?]', '', name.strip())}*"
        async with self._client(token) as client:
            response = await self._send(
                client, "GET", "/api/v1/files/user/search", params={"filename": pattern, "limit": 50}
            )
        self._check(response, "search your files")
        found = [
            (item["id"], (item.get("meta") or {}).get("name") or item.get("filename") or "")
            for item in response.json()
        ]
        exact = [item for item in found if item[1].casefold() == name.strip().casefold()]
        matches = exact or [item for item in found if _OFFICE_NAME.search(item[1])]
        if len(matches) == 1:
            return matches[0][0]
        if not matches:
            raise DocumentError(
                f"No file named {name!r} found. Pass the file id from the attached_files block or from an "
                "earlier tool result."
            )
        listing = "\n".join(f"- {found_name}: {file_id}" for file_id, found_name in matches[:10])
        raise DocumentError(f"Several files match {name!r}. Pass one of these ids:\n{listing}")

    async def upload(self, token: str, name: str, data: bytes, content_type: str) -> str:
        async with self._client(token) as client:
            response = await self._send(
                client,
                "POST",
                "/api/v1/files/",
                params={"process": str(self._config.process_uploads).lower()},
                files={"file": (name, data, content_type)},
                data={"metadata": json.dumps({"source": "owui-documents-mcp"})},
            )
        self._check(response, "store the new file")
        return response.json()["id"]

    def link(self, file_id: str) -> str:
        return f"{self._config.owui_public_url}/api/v1/files/{file_id}/content"


def _name_from(disposition: str) -> str | None:
    match = re.search(r"filename\*=UTF-8''([^;]+)", disposition, re.I)
    if match:
        return unquote(match.group(1)).strip()
    match = re.search(r'filename="?([^";]+)"?', disposition, re.I)
    return match.group(1).strip() if match else None
