import shutil

import httpx2
import pytest
from conftest import EXAMPLES, User, document, load_book, workbook
from mcp import Client
from mcp.client.streamable_http import streamable_http_client

from owui_documents_mcp.config import Config
from owui_documents_mcp.errors import DocumentError
from owui_documents_mcp.models import SlideInput
from owui_documents_mcp.owui import OpenWebUI
from owui_documents_mcp.server import DocumentTools, create_app
from owui_documents_mcp.service import output_name


async def test_over_http_like_open_webui(config, owui):
    app = create_app(config, OpenWebUI(config, httpx2.MockTransport(owui)))
    http = httpx2.AsyncClient(
        transport=httpx2.ASGITransport(app=app), headers={"Authorization": "Bearer token-a"}, timeout=30
    )
    async with app.router.lifespan_context(app), http:
        assert (await http.get("http://docs/health")).json()["status"] == "ok"
        async with Client(streamable_http_client("http://docs/mcp", http_client=http)) as client:
            assert "display_file" in client.instructions
            tools = {tool.name: tool for tool in (await client.list_tools()).tools}
            assert len(tools) == 8
            schemas = str([tool.input_schema for tool in tools.values()])
            assert "$ref" not in schemas and "$defs" not in schemas
            assert tools["read_xlsx"].input_schema["required"] == ["file"]
            assert "ctx" not in tools["read_xlsx"].input_schema["properties"]

            result = await client.call_tool(
                "create_xlsx", {"filename": "x", "sheets": [{"name": "S", "rows": [["a"], [1]]}]}
            )
            assert not result.is_error
            result = await client.call_tool("read_docx", {"file": "nope"})
            assert result.is_error
            assert "No file named" in result.content[0].text


async def test_files_of_others_stay_private(tools, owui):
    file_id = owui.put("a", "geheim.xlsx", workbook(lambda book: book.active.append(["geheim"])))
    other = User(tools, owui, "token-b")
    with pytest.raises(DocumentError, match="No file with id"):
        await other.call("read_xlsx", file=file_id)
    with pytest.raises(DocumentError, match="No file named"):
        await other.call("read_xlsx", file="geheim.xlsx")


@pytest.mark.parametrize("token", [None, "expired"])
async def test_every_tool_needs_a_session(tools, owui, token):
    stranger = User(tools, owui, token)
    calls = {
        "list_templates": {},
        "inspect_document": {"file": "angebot"},
        "read_xlsx": {"file": "angebot"},
        "read_docx": {"file": "geschaeftsbrief"},
        "read_pptx": {"file": "praesentation"},
        "create_docx": {"filename": "x", "content": "x"},
        "create_xlsx": {"filename": "x"},
        "create_pptx": {"filename": "x"},
    }
    for name, arguments in calls.items():
        with pytest.raises(DocumentError, match="Session"):
            await stranger.call(name, **arguments)


async def test_service_account_needs_the_shared_key(owui):
    config = Config(
        "http://owui.test", owui_api_key="sk-service", mcp_api_key="shared", templates_dir=EXAMPLES
    )
    tools = DocumentTools(config, OpenWebUI(config, httpx2.MockTransport(owui)))
    assert "Angebot" in await User(tools, owui, "shared").call("list_templates")
    with pytest.raises(DocumentError, match="does not match"):
        await User(tools, owui, "token-a").call("list_templates")


def test_half_configured_service_account_does_not_start(monkeypatch):
    monkeypatch.setenv("OWUI_BASE_URL", "http://x")
    monkeypatch.setenv("OWUI_API_KEY", "sk-1")
    monkeypatch.delenv("MCP_API_KEY", raising=False)
    with pytest.raises(SystemExit, match="belong together"):
        Config.from_env()


async def test_file_can_be_given_in_several_ways(user, owui):
    file_id = owui.put("a", "Über uns.xlsx", workbook(lambda book: book.active.append(["x"])))
    for reference in (
        file_id,
        f"/api/v1/files/{file_id}/content",
        f"https://chat.example/api/v1/files/{file_id}",
        "über uns.xlsx",
    ):
        assert '"x"' in await user.call("read_xlsx", file=reference)
    owui.put("a", "Über uns.xlsx", b"")
    with pytest.raises(DocumentError, match=file_id):
        await user.call("read_xlsx", file="Über uns.xlsx")


async def test_too_large_files_are_refused(user, owui, tools):
    object.__setattr__(tools.config, "max_file_bytes", 100)
    with pytest.raises(DocumentError, match="larger than"):
        await user.call("read_xlsx", file=owui.put("a", "x.xlsx", b"x" * 101))


async def test_example_templates(user):
    listing = await user.call("list_templates")
    for title in ("Angebot", "Geschäftsbrief", "Präsentation"):
        assert title in listing
    answer, file = await user.create(
        "create_xlsx",
        filename="A",
        template="Angebot",
        values={
            "angebot": {"nummer": "1", "datum": "2026-12-23", "gueltig_bis": "2027-01-31"},
            "kunde": {"name": "K", "ort": "O"},
            "positionen": [
                {"leistung": "a", "menge": 2, "einheit": "Tage", "einzelpreis": 100},
                {"leistung": "b", "menge": 1, "einheit": "Tag", "einzelpreis": 50},
            ],
            "hinweis": "",
        },
    )
    assert set(answer) == {"file_id", "filename", "link", "next_step"} | (set(answer) & {"notes"})
    assert load_book(file).active["F10"].value == "=SUM(F7:F8)"
    _, letter = await user.create("create_docx", filename="B", template="Geschäftsbrief", content="Text")
    assert letter.kind == "docx"
    answer, _ = await user.create(
        "create_pptx", filename="C", template="praesentation", slides=[SlideInput(title="Neu")]
    )
    assert "were left out" in answer["notes"][0]


def test_template_folder(tmp_path):
    from owui_documents_mcp.templates import TemplateStore

    (tmp_path / "a").mkdir()
    (tmp_path / "b").mkdir()
    for folder in ("a", "b"):
        (tmp_path / folder / "brief.docx").write_bytes(document(lambda doc: None))
    (tmp_path / "~$brief.docx").write_bytes(b"")
    (tmp_path / "a" / "brief.yaml").write_text("title: Brief A\nkeep_content: false\n")
    (tmp_path / "b" / "brief.yaml").write_text("title: [kaputt\n")
    outside = tmp_path.parent / f"{tmp_path.name}-outside.docx"
    outside.write_bytes(b"x")
    (tmp_path / "link.docx").symlink_to(outside)
    store = TemplateStore(tmp_path)
    assert [t.name for t in store.all()] == ["a/brief.docx", "b/brief.docx"]
    assert store.find("brief a").keep_content is False
    assert store.find("B/Brief").name == "b/brief.docx"
    assert store.find("../outside") is None
    with pytest.raises(DocumentError, match="Several templates"):
        store.find("brief")
    shutil.rmtree(tmp_path / "a")
    assert store.find("brief").name == "b/brief.docx"  # changes apply without a restart
    assert TemplateStore(tmp_path / "missing").all() == []


@pytest.mark.parametrize(
    ("given", "name"),
    [
        ("Angebot", "Angebot.xlsx"), ("a/b\\c:d.docx", "a b c d.xlsx"), ("../../etc/x.xlsx", "etc x.xlsx"),
        ("", "document.xlsx"), ("v1.2 final", "v1.2 final.xlsx"),
    ],
)  # fmt: skip
def test_output_name(given, name):
    assert output_name(given, "xlsx") == name
