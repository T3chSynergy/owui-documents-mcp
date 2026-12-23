from __future__ import annotations

import io
import json
import re
import shutil
import uuid
from pathlib import Path
from types import SimpleNamespace

import docx
import httpx2
import openpyxl
import pytest

from owui_documents_mcp.config import Config
from owui_documents_mcp.owui import OpenWebUI
from owui_documents_mcp.package import OfficeFile, open_office
from owui_documents_mcp.server import DocumentTools

EXAMPLES = Path(__file__).parent.parent / "templates"
SOFFICE = shutil.which("soffice")
needs_libreoffice = pytest.mark.skipif(not SOFFICE, reason="LibreOffice is not installed")


class FakeOpenWebUI:
    """The file API of Open WebUI 0.14: two users who each see only their own files."""

    users = {"token-a": "a", "token-b": "b", "sk-service": "service"}  # noqa: RUF012

    def __init__(self):
        self.files: dict[str, tuple[str, str, bytes]] = {}
        self.requests: list[httpx2.Request] = []

    def put(self, owner: str, name: str, data: bytes) -> str:
        file_id = str(uuid.uuid4())
        self.files[file_id] = (owner, name, data)
        return file_id

    def __call__(self, request: httpx2.Request) -> httpx2.Response:
        self.requests.append(request)
        user = self.users.get(request.headers.get("authorization", "").removeprefix("Bearer "))
        if not user:
            return httpx2.Response(401, json={"detail": "Invalid token"})
        path = request.url.path
        if path == "/api/v1/files/user/count":
            return httpx2.Response(200, json=1)
        if path == "/api/v1/files/user/search":
            wanted = request.url.params["filename"].strip("*").casefold()
            found = [
                {"id": key, "filename": name, "meta": {"name": name}}
                for key, (owner, name, _) in self.files.items()
                if owner == user and wanted in name.casefold()
            ]
            return httpx2.Response(200, json=found)
        if path == "/api/v1/files/" and request.method == "POST":
            match = re.search(rb'filename="([^"]+)"\r\n.*?\r\n\r\n(.*?)\r\n--', request.content, re.S)
            return httpx2.Response(200, json={"id": self.put(user, match[1].decode(), match[2])})
        match = re.fullmatch(r"/api/v1/files/([^/]+)/content", path)
        if match and self.files.get(match[1], ("",))[0] == user:
            _, name, data = self.files[match[1]]
            quoted = httpx2.QueryParams({"n": name}).__str__()[2:].replace("+", "%20")
            return httpx2.Response(
                200, content=data, headers={"content-disposition": f"attachment; filename*=UTF-8''{quoted}"}
            )
        return httpx2.Response(404, json={"detail": "not found"})


class User:
    """Calls tools as one user of Open WebUI."""

    def __init__(self, tools: DocumentTools, owui: FakeOpenWebUI, token: str | None):
        self.tools, self.owui = tools, owui
        self.ctx = SimpleNamespace(headers={"authorization": f"Bearer {token}"} if token else {})

    async def call(self, name: str, **arguments) -> str:
        return await getattr(self.tools, name)(self.ctx, **arguments)

    async def create(self, name: str, **arguments) -> tuple[dict, OfficeFile]:
        answer = json.loads(await self.call(name, **arguments))
        _, filename, data = self.owui.files[answer["file_id"]]
        return answer, open_office(filename, data)


@pytest.fixture
def config(tmp_path) -> Config:
    return Config("http://owui.test", templates_dir=EXAMPLES, soffice=SOFFICE)


@pytest.fixture
def owui() -> FakeOpenWebUI:
    return FakeOpenWebUI()


@pytest.fixture
def tools(config, owui) -> DocumentTools:
    return DocumentTools(config, OpenWebUI(config, httpx2.MockTransport(owui)))


@pytest.fixture
def user(tools, owui) -> User:
    return User(tools, owui, "token-a")


def workbook(fill) -> bytes:
    book = openpyxl.Workbook()
    fill(book)
    buffer = io.BytesIO()
    book.save(buffer)
    return buffer.getvalue()


def document(fill) -> bytes:
    doc = docx.Document()
    fill(doc)
    buffer = io.BytesIO()
    doc.save(buffer)
    return buffer.getvalue()


def load_book(file: OfficeFile, **options) -> openpyxl.Workbook:
    return openpyxl.load_workbook(io.BytesIO(file.data), **options)
