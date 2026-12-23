import io

import docx
import pytest
from conftest import document
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn
from PIL import Image

from owui_documents_mcp.errors import DocumentError


def load(file):
    return docx.Document(io.BytesIO(file.data))


def picture() -> bytes:
    buffer = io.BytesIO()
    Image.new("RGB", (3000, 1000), "navy").save(buffer, "PNG")
    return buffer.getvalue()


MARKDOWN = """# Bericht

[[TOC]]

## Teil eins

Text mit **fett**, *kursiv* und [Link](https://example.com).

- a
  - b
- c

1. eins
2. zwei

Dazwischen.

1. wieder eins

| Name | Zahl |
|---|---:|
| x | 1 |

[[PAGEBREAK]]

### Unterteil
"""


async def test_markdown_becomes_real_word_structure(user):
    _, file = await user.create("create_docx", filename="Bericht", content=MARKDOWN, title="T")
    doc = load(file)
    styles = [(p.style.name, p.text) for p in doc.paragraphs if p.text.strip()]
    assert styles[0] == ("Title", "Bericht")
    assert ("Heading 1", "Teil eins") in styles
    assert ("Heading 2", "Unterteil") in styles
    assert ("List Bullet", "a") in styles
    assert ("List Bullet 2", "b") in styles
    assert doc.core_properties.title == "T"
    table = doc.tables[0]
    assert [[c.text for c in row.cells] for row in table.rows] == [["Name", "Zahl"], ["x", "1"]]
    assert table.rows[0]._tr.trPr.find(qn("w:tblHeader")) is not None
    body = doc.element.body
    assert 'TOC \\o "1-3"' in "".join(n.text for n in body.iter(qn("w:instrText")))
    assert any(n.get(qn("w:type")) == "page" for n in body.iter(qn("w:br")))
    numbers = [p._p.pPr.numPr.numId.val for p in doc.paragraphs if p.style.name == "List Number"]
    assert numbers[0] == numbers[1] != numbers[2]  # the second list starts at 1 again


async def test_images_fit_the_page(user, owui):
    image = owui.put("a", "b.png", picture())
    _, file = await user.create("create_docx", filename="x", content=f"![Logo]({image})")
    shape = load(file).inline_shapes[0]
    assert round(shape.width.cm, 1) == 16.0
    assert round(shape.width / shape.height, 1) == 3.0
    assert shape._inline.docPr.get("descr") == "Logo"
    with pytest.raises(DocumentError, match="web cannot be loaded"):
        await user.call("create_docx", filename="x", content="![x](http://169.254.169.254/latest)")


def template(doc):
    paragraph = doc.add_paragraph()
    paragraph.add_run("Hallo {{ku")
    paragraph.add_run("nde.na").bold = True
    paragraph.add_run("me}}, willkommen.")
    doc.add_paragraph("{{content}}", style="Body Text")
    table = doc.add_table(rows=2, cols=2, style="Table Grid")
    table.cell(0, 0).text, table.cell(0, 1).text = "Pos", "Name"
    table.cell(1, 0).text, table.cell(1, 1).text = "{{items.#}}", "{{items.name}}"
    doc.add_paragraph("{{adresse}} Ende")
    doc.sections[0].header.paragraphs[0].text = "Kopf {{nr}}"
    doc.element.body.insert(
        0,
        parse_xml(
            f"<w:sdt {nsdecls('w')}><w:sdtPr><w:alias w:val='Betreff'/><w:showingPlcHdr/></w:sdtPr>"
            "<w:sdtContent><w:p><w:r><w:t>Klicken Sie hier</w:t></w:r></w:p></w:sdtContent></w:sdt>"
        ),
    )


async def test_template_is_filled(user, owui):
    file_id = owui.put("a", "v.docx", document(template))
    overview = await user.call("inspect_document", file=file_id)
    assert "{{kunde.name}}" in overview
    assert "Content controls (fill them through `values`): Betreff" in overview
    answer, file = await user.create(
        "create_docx",
        filename="x",
        template=file_id,
        content="Erster Absatz\n\n- Punkt",
        values={
            "kunde": {"name": "Müller"},
            "nr": 7,
            "betreff": "Angebot",
            "adresse": "Weg 1\nOrt",
            "items": [{"name": "A"}, {"name": "B"}],
        },
        replace={"willkommen": "guten Tag", "gibt es nicht": "x"},
    )
    assert answer["text_not_found"] == ["gibt es nicht"]
    assert "placeholders_without_value" not in answer and "values_without_placeholder" not in answer
    doc = load(file)
    text = await user.call("read_docx", file=answer["file_id"])
    assert "(content control Betreff)\n[1] (Normal) Angebot" in text
    assert "Hallo Müller, guten Tag." in text
    assert "(Body Text) Erster Absatz" in text  # takes the style of the {{content}} paragraph
    assert "(List Bullet, bullet level 1) Punkt" in text
    assert [[c.text for c in row.cells] for row in doc.tables[0].rows] == [
        ["Pos", "Name"],
        ["1", "A"],
        ["2", "B"],
    ]
    assert "Weg 1\nOrt Ende" in text
    assert doc.sections[0].header.paragraphs[0].text == "Kopf 7"


async def test_uploaded_file_is_extended_and_can_be_emptied(user, owui):
    file_id = owui.put("a", "alt.docx", document(lambda doc: doc.add_paragraph("Bestand")))
    answer, file = await user.create("create_docx", filename="x", template=file_id, content="Neu")
    assert [p.text for p in load(file).paragraphs] == ["Bestand", "Neu"]
    assert "follows after" in answer["notes"][0]
    _, file = await user.create(
        "create_docx", filename="x", template=file_id, content="Neu", keep_template_content=False
    )
    assert [p.text for p in load(file).paragraphs] == ["Neu"]


async def test_reading_marks_what_is_not_plain_text(user, owui):
    def fill(doc):
        paragraph = doc.add_paragraph("Alt ")
        paragraph._p.append(
            parse_xml(f'<w:ins {nsdecls("w")} w:id="1" w:author="x"><w:r><w:t>neu</w:t></w:r></w:ins>')
        )
        paragraph._p.append(
            parse_xml(
                f'<w:del {nsdecls("w")} w:id="2" w:author="x"><w:r><w:delText>weg</w:delText></w:r></w:del>'
            )
        )
        run = doc.add_paragraph().add_run("Kommentiert")
        doc.add_comment(run, text="Stimmt das?", author="Eva")
        doc.add_heading("Kapitel", 1)
        table = doc.add_table(rows=1, cols=3)
        table.cell(0, 0).merge(table.cell(0, 1)).text = "breit"

    file_id = owui.put("a", "x.docx", document(fill))
    text = await user.call("read_docx", file=file_id)
    assert "Alt [+neu+][-weg-]" in text
    assert "⟦comment 0: Kommentiert⟧" in text
    assert "| breit | < |" in text
    overview = await user.call("inspect_document", file=file_id)
    assert "0 by Eva: Stimmt das?" in overview
    assert "[3] Kapitel" in overview
    assert "1 insertions" in overview
    assert "[3] (Heading 1) # Kapitel" in await user.call(
        "read_docx", file=file_id, start_block=3, block_count=1
    )


async def test_mistakes_are_explained(user, owui):
    with pytest.raises(DocumentError, match="need a `template`"):
        await user.call("create_docx", filename="x", values={"a": 1})
    file_id = owui.put("a", "x.docx", document(lambda doc: doc.add_paragraph("{{a}}")))
    with pytest.raises(DocumentError, match="Address its fields"):
        await user.call("create_docx", filename="x", template=file_id, values={"a": {"b": 1}})
    with pytest.raises(DocumentError, match="Use read_docx"):
        await user.call("read_xlsx", file=file_id)
    with pytest.raises(DocumentError, match="Use create_docx"):
        await user.call("create_pptx", filename="x", template=file_id, values={"a": 1})
