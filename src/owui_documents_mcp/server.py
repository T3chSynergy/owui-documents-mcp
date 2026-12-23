"""The MCP server: tools, their descriptions for the model, and the way to Open WebUI."""

from __future__ import annotations

import asyncio
import json
import logging
from collections.abc import Callable
from functools import partial, wraps
from typing import Annotated, Any, TypeVar

from mcp.server.mcpserver import Context, MCPServer
from mcp.server.mcpserver.exceptions import ToolError
from mcp.server.mcpserver.tools import Tool
from mcp.server.transport_security import TransportSecuritySettings
from mcp.types import ToolAnnotations
from pydantic import Field
from starlette.applications import Starlette
from starlette.requests import Request
from starlette.responses import JSONResponse

from . import __version__, service
from .config import Config
from .docx_write import image_ids
from .errors import DocumentError
from .models import SheetInput, SlideInput
from .owui import OpenWebUI, file_id_in
from .package import MIME, OfficeFile, open_office
from .service import Result, Source
from .templates import TemplateStore

log = logging.getLogger(__name__)
T = TypeVar("T")

INSTRUCTIONS = """\
Tools for real Word (.docx), Excel (.xlsx) and PowerPoint (.pptx) files.

Reading: pass the id from the attached_files block as `file`. Start with inspect_document. It shows what plain \
text hides, such as formulas, styles, layouts, comments and template placeholders. Then read parts with read_xlsx, \
read_docx or read_pptx. Prefer these tools over text search when structure, formulas or formatting matter.

Creating: create_docx, create_xlsx and create_pptx store a new file and return its id. The original is never \
changed. To edit a file, pass its id as `template`.

Templates: `template` takes a name from list_templates or the id of a file from the user. When the user mentions a \
template, house style or a recurring document type, call list_templates first. Inspect a template before filling it, \
and pass every placeholder in `values`. Never invent missing facts, ask the user for them.

Afterwards: check the returned warnings and formula_errors and correct the file if needed. Then show it: call \
display_file with the returned file_id as path if that tool exists, otherwise give the user the returned link.\
"""

FileRef = Annotated[
    str, Field(description="Id of an uploaded or created file, or the name of a template from list_templates")
]
TemplateRef = Annotated[
    str | None,
    Field(description="Template name from list_templates, or the id of a file to fill, extend or edit"),
]
FileName = Annotated[str, Field(description="Name of the new file, e.g. 'Angebot Müller'")]
FillValues = Annotated[
    dict[str, Any] | None,
    Field(
        description="Values for the {{placeholders}} and content controls of the template, e.g. "
        "{'customer': {'name': 'ACME'}, 'items': [{'name': 'A', 'price': 10}]}. A list of objects repeats the "
        "table row that holds {{items.name}}"
    ),
]
Replace = Annotated[
    dict[str, str] | None,
    Field(description="Exact text to replace in the template file, e.g. {'old wording': 'new wording'}"),
]


class DocumentTools:
    def __init__(self, config: Config, owui: OpenWebUI | None = None):
        self.config = config
        self.owui = owui or OpenWebUI(config)
        self.templates = TemplateStore(config.templates_dir)
        self._busy = asyncio.Semaphore(4)

    async def _run(self, work: Callable[..., T], *args: Any) -> T:
        async with self._busy:
            return await asyncio.to_thread(partial(work, *args))

    async def _open(self, token: str, reference: str, prefer_template: bool) -> Source:
        file_id = file_id_in(reference)
        template = None if file_id else await asyncio.to_thread(self.templates.find, reference)
        if template and not prefer_template:
            # A file of the user with exactly this name comes first when reading.
            try:
                file_id = await self.owui.find_by_name(token, reference)
                template = None
            except DocumentError:
                file_id = None
        if template:
            data = await asyncio.to_thread(template.path.read_bytes)
            return Source(await self._check(template.path.name, data), template)
        if not file_id:
            file_id = await self.owui.find_by_name(token, reference)
        remote = await self.owui.download(token, file_id)
        return Source(await self._check(remote.name, remote.data))

    async def _check(self, name: str, data: bytes) -> OfficeFile:
        return await self._run(open_office, name, data, self.config.max_unpacked_bytes)

    async def _images(self, token: str, references: list[str]) -> dict[str, bytes]:
        images = {}
        for reference in dict.fromkeys(references):
            file_id = file_id_in(reference)
            if not file_id:
                raise DocumentError(
                    f"{reference!r} is not the id of an uploaded image. Images from the web cannot be loaded. "
                    "Use the id of an attached or generated image, or leave the image out."
                )
            images[reference] = (await self.owui.download(token, file_id)).data
        return images

    async def _store(self, token: str, filename: str, kind: str, result: Result) -> str:
        name = service.output_name(filename, kind)
        file_id = await self.owui.upload(token, name, result.data, MIME[kind])
        link = f"[{name.replace('[', '(').replace(']', ')')}]({self.owui.link(file_id)})"
        answer = {"file_id": file_id, "filename": name, "link": link, **result.details}
        answer["next_step"] = (
            f"Show the file: display_file(path={file_id!r}) if available, otherwise give the link."
        )
        return json.dumps(answer, ensure_ascii=False)

    async def list_templates(self, ctx: Context) -> str:
        """List the templates that are prepared on the server, with their purpose and the values they need."""
        await self.owui.authenticate(ctx.headers)
        found = await asyncio.to_thread(self.templates.all)
        if not found:
            return (
                "No templates are prepared on the server. A file from the user can serve as template instead."
            )
        lines = [line for template in found for line in service.describe(template)]
        return "\n".join(
            ["Pass the name as `template`. inspect_document shows the details of one.", "", *lines]
        )

    async def inspect_document(self, ctx: Context, file: FileRef) -> str:
        """Show how a Word, Excel or PowerPoint file is built. Always the first step with a file or template.

        Excel: sheets, first rows, all formulas, tables, names, charts, rules, comments, errors.
        Word: outline, styles, headers and footers, page setup, comments, tracked changes, notes.
        PowerPoint: slides, layouts and their placeholders.
        All: {{placeholders}} that can be filled.
        """
        token = await self.owui.authenticate(ctx.headers)
        source = await self._open(token, file, prefer_template=False)
        text = await self._run(service.inspect, source.file, source.template)
        limit = self.config.max_output_chars
        return text if len(text) <= limit else text[:limit] + "\n[Cut. Read the parts with the read tools.]"

    async def read_xlsx(
        self,
        ctx: Context,
        file: FileRef,
        sheet: Annotated[str | None, Field(description="Sheet name. The first sheet if left out")] = None,
        range: Annotated[
            str | None,
            Field(description="Cells such as A1:F50 or columns such as B:D. Everything if left out"),
        ] = None,
        show_formats: Annotated[bool, Field(description="Also show number formats, colors and bold")] = False,
    ) -> str:
        """Read cells of an Excel file with values, formulas and their results, for example 'C2: =A2*B2 → 20'."""
        token = await self.owui.authenticate(ctx.headers)
        source = await self._open(token, file, prefer_template=False)
        limit = self.config.max_output_chars
        return await self._run(service.read_xlsx, source.file, sheet, range, show_formats, limit)

    async def read_docx(
        self,
        ctx: Context,
        file: FileRef,
        start_block: Annotated[int, Field(description="Number of the first block, see the outline")] = 1,
        block_count: Annotated[
            int | None, Field(description="How many blocks. To the end if left out")
        ] = None,
    ) -> str:
        """Read a Word file block by block with styles, lists, tables, links, fields, images, notes, comments and tracked changes."""
        token = await self.owui.authenticate(ctx.headers)
        source = await self._open(token, file, prefer_template=False)
        limit = self.config.max_output_chars
        return await self._run(service.read_docx, source.file, start_block, block_count, limit)

    async def read_pptx(
        self,
        ctx: Context,
        file: FileRef,
        slides: Annotated[str | None, Field(description="Such as '3' or '2-5'. All if left out")] = None,
    ) -> str:
        """Read slides of a PowerPoint file: every shape with position and text, tables, chart data, notes and comments."""
        token = await self.owui.authenticate(ctx.headers)
        source = await self._open(token, file, prefer_template=False)
        return await self._run(service.read_pptx, source.file, slides, self.config.max_output_chars)

    async def create_docx(
        self,
        ctx: Context,
        filename: FileName,
        content: Annotated[
            str | None,
            Field(
                description="The text as Markdown: headings, lists, tables, **bold**, links, quotes, code, images as "
                "![description](file id). [[TOC]] inserts a table of contents, [[PAGEBREAK]] a new page. One '# ' "
                "at the start is the document title"
            ),
        ] = None,
        template: TemplateRef = None,
        values: FillValues = None,
        replace: Replace = None,
        keep_template_content: Annotated[
            bool | None,
            Field(description="Keep the existing text of the template. Decided automatically if left out"),
        ] = None,
        title: Annotated[str | None, Field(description="Title in the file properties")] = None,
    ) -> str:
        """Create a Word file from Markdown, from a template, or as an edited copy of an existing file.

        With a template its styles, headers, footers and page setup are used. `content` goes to {{content}} in the
        template, or to its end.
        """
        token = await self.owui.authenticate(ctx.headers)
        source = await self._open(token, template, prefer_template=True) if template else None
        texts = [content or "", *(v for v in (values or {}).values() if isinstance(v, str) and "\n" in v)]
        images = await self._images(token, [i for text in texts for i in image_ids(text)])
        result = await self._run(
            service.create_docx,
            self.config,
            source,
            content,
            values,
            replace,
            keep_template_content,
            title,
            images,
        )
        return await self._store(token, filename, "docx", result)

    async def create_xlsx(
        self,
        ctx: Context,
        filename: FileName,
        sheets: Annotated[
            list[SheetInput] | None,
            Field(description="Sheets to add, or cells to change in sheets of the template"),
        ] = None,
        template: TemplateRef = None,
        values: FillValues = None,
    ) -> str:
        """Create an Excel file with formulas, tables and charts, from a template, or as an edited copy.

        Use formulas for everything that can be calculated. They are checked and calculated. With a template all
        its formats, charts and formulas stay, new rows below a table extend it, and formulas move along.
        """
        token = await self.owui.authenticate(ctx.headers)
        source = await self._open(token, template, prefer_template=True) if template else None
        result = await self._run(service.create_xlsx, self.config, source, sheets, values)
        return await self._store(token, filename, "xlsx", result)

    async def create_pptx(
        self,
        ctx: Context,
        filename: FileName,
        slides: Annotated[list[SlideInput] | None, Field(description="New slides in order")] = None,
        template: TemplateRef = None,
        values: FillValues = None,
        replace: Replace = None,
        keep_template_slides: Annotated[
            bool | None,
            Field(description="Keep the existing slides of the template. Decided automatically if left out"),
        ] = None,
        title: Annotated[str | None, Field(description="Title in the file properties")] = None,
    ) -> str:
        """Create a PowerPoint file with text, tables, native charts and images, from a template, or as an edited copy.

        The first slide with only title and subtitle becomes the title slide. Use at most two of content,
        content_right, table, chart and image per slide, and about six short points of text.
        """
        token = await self.owui.authenticate(ctx.headers)
        source = await self._open(token, template, prefer_template=True) if template else None
        images = await self._images(token, [slide.image for slide in slides or [] if slide.image])
        result = await self._run(
            service.create_pptx,
            self.config,
            source,
            slides,
            values,
            replace,
            keep_template_slides,
            title,
            images,
        )
        return await self._store(token, filename, "pptx", result)


def simple_schema(schema: dict[str, Any]) -> dict[str, Any]:
    """Resolve references and optional types. Many local model runtimes ignore `$ref` and `anyOf`."""
    definitions = schema.get("$defs", {})

    def simplify(node: Any) -> Any:
        if isinstance(node, list):
            return [simplify(entry) for entry in node]
        if not isinstance(node, dict):
            return node
        if "$ref" in node:
            target = definitions[node["$ref"].rsplit("/", 1)[-1]]
            return simplify({**target, **{k: v for k, v in node.items() if k != "$ref"}})
        node = dict(node)
        options = node.get("anyOf")
        if options and "default" in node and node["default"] is None:
            options = [option for option in options if option.get("type") != "null"]
            del node["default"]
            if len(options) == 1:
                del node["anyOf"]
                node = {**options[0], **node}
                return simplify(node)
            node["anyOf"] = options
        result = {}
        for key, value in node.items():
            if key == "properties":
                result[key] = {name: simplify(entry) for name, entry in value.items()}
            elif key == "$defs" or (key == "title" and isinstance(value, str)):
                continue
            else:
                result[key] = simplify(value)
        return result

    return simplify(schema)


def build(config: Config, owui: OpenWebUI | None = None) -> tuple[MCPServer, DocumentTools]:
    tools = DocumentTools(config, owui)
    offered = []
    for method in (
        tools.list_templates, tools.inspect_document, tools.read_xlsx, tools.read_docx, tools.read_pptx,
        tools.create_docx, tools.create_xlsx, tools.create_pptx,
    ):  # fmt: skip
        creates = method.__name__.startswith("create_")
        tool = Tool.from_function(
            _for_the_model(method),
            annotations=ToolAnnotations(
                read_only_hint=not creates, destructive_hint=False, open_world_hint=False
            ),
            structured_output=False,
        )
        tool.parameters = simple_schema(tool.parameters)
        offered.append(tool)
    server = MCPServer(
        name="owui-documents",
        title="Office documents",
        version=__version__,
        instructions=INSTRUCTIONS,
        tools=offered,
    )

    @server.custom_route("/health", methods=["GET"])
    async def health(_: Request) -> JSONResponse:
        return JSONResponse({"status": "ok", "version": __version__})

    return server, tools


def _for_the_model(method: Callable) -> Callable:
    """Pass expected problems on as text the model can act on. Everything else stays in the server log."""

    @wraps(method)
    async def call(*args: Any, **kwargs: Any) -> str:
        try:
            return await method(*args, **kwargs)
        except DocumentError as error:
            raise ToolError(str(error)) from error

    return call


def create_app(config: Config, owui: OpenWebUI | None = None) -> Starlette:
    server, _ = build(config, owui)
    return server.streamable_http_app(
        stateless_http=True,
        json_response=True,
        # Every tool call needs a bearer token that a foreign website cannot have. The host name under which
        # Open WebUI reaches this server is not known here, so it is not checked.
        transport_security=TransportSecuritySettings(enable_dns_rebinding_protection=False),
    )
