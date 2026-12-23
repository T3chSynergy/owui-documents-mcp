import io

import pptx
import pytest
from pptx.util import Inches
from test_docx import picture

from owui_documents_mcp.errors import DocumentError
from owui_documents_mcp.models import SlideInput


def load(file):
    return pptx.Presentation(io.BytesIO(file.data))


def slides(*specs):
    return [SlideInput(**spec) for spec in specs]


def deck(fill) -> bytes:
    pres = pptx.Presentation()
    fill(pres)
    buffer = io.BytesIO()
    pres.save(buffer)
    return buffer.getvalue()


async def test_slides_use_layouts_and_native_objects(user, owui):
    image = owui.put("a", "b.png", picture())
    answer, file = await user.create(
        "create_pptx",
        filename="Deck",
        slides=slides(
            {"title": "Start", "subtitle": "Anlass"},
            {"title": "Punkte", "content": "Satz\n- a\n  - **b**", "notes": "Notiz"},
            {
                "title": "Beides",
                "table": [["A", "B"], ["x", 1.5]],
                "chart": {"type": "bar", "categories": ["Q1", "Q2"], "series": {"2026": [1, None]}},
            },
            {"title": "Bild", "content": "- links", "image": image},
        ),
    )
    assert "warnings" not in answer
    pres = load(file)
    about = pres.core_properties
    assert (about.title, about.author, about.last_modified_by, about.comments) == ("Start", "", "", "")
    assert about.created.year > 2013
    layouts = [slide.slide_layout.name for slide in pres.slides]
    assert layouts == ["Title Slide", "Title and Content", "Two Content", "Two Content"]
    body = pres.slides[1].placeholders[1].text_frame
    assert [(p.text, p.level) for p in body.paragraphs] == [("Satz", 0), ("a", 0), ("b", 1)]
    assert body.paragraphs[2].runs[0].font.bold
    assert pres.slides[1].notes_slide.notes_text_frame.text == "Notiz"
    third = pres.slides[2]
    chart = next(s.chart for s in third.shapes if s.has_chart)
    assert list(chart.plots[0].series[0].values) == [1, None]
    assert next(s.table for s in third.shapes if s.has_table).cell(1, 1).text == "1.5"
    kinds = {s.placeholder_format.type for s in third.placeholders}
    assert len(kinds) == 2  # title and slide number, no empty placeholders remain
    text = await user.call("read_pptx", file=answer["file_id"], slides="3")
    assert "2026: 1, -" in text and "| x | 1.5 |" in text
    ids = [n.get("id") for n in third.shapes._spTree.iter("{*}cNvPr")]
    assert len(ids) == len(set(ids))


def prepared(pres):
    slide = pres.slides.add_slide(pres.slide_layouts[1])
    slide.shapes.title.text = "Projekt {{name}}"
    slide.placeholders[1].text = "{{punkte}}"
    table = slide.shapes.add_table(2, 2, 0, 0, Inches(3), Inches(1)).table
    table.cell(1, 0).text, table.cell(1, 1).text = "{{t.a}}", "{{t.b}}"


async def test_prepared_slides_are_filled(user, owui):
    file_id = owui.put("a", "v.pptx", deck(prepared))
    assert "{{name}} on slide 1" in await user.call("inspect_document", file=file_id)
    answer, file = await user.create(
        "create_pptx",
        filename="x",
        template=file_id,
        values={"name": "Mond", "punkte": "- eins\n  - zwei", "t": [{"a": 1, "b": 2}, {"a": 3, "b": 4}]},
        replace={"Projekt": "Vorhaben"},
        slides=slides({"title": "Neu", "content": "- x"}),
    )
    assert "placeholders_without_value" not in answer
    pres = load(file)
    first = pres.slides[0]
    assert first.shapes.title.text == "Vorhaben Mond"
    assert [(p.text, p.level) for p in first.placeholders[1].text_frame.paragraphs] == [
        ("eins", 0),
        ("zwei", 1),
    ]
    table = next(s.table for s in first.shapes if s.has_table)
    assert [[c.text for c in row.cells] for row in table.rows][1:] == [["1", "2"], ["3", "4"]]
    assert len(pres.slides) == 2


async def test_slides_of_uploads_stay_unless_asked(user, owui):
    def fill(pres):
        pres.slides.add_slide(pres.slide_layouts[0]).shapes.title.text = "Alt"

    file_id = owui.put("a", "v.pptx", deck(fill))
    new = slides({"title": "Neu", "content": "x"})
    _, file = await user.create("create_pptx", filename="x", template=file_id, slides=new)
    assert [s.shapes.title.text for s in load(file).slides] == ["Alt", "Neu"]
    _, file = await user.create(
        "create_pptx", filename="x", template=file_id, slides=new, keep_template_slides=False
    )
    assert [s.shapes.title.text for s in load(file).slides] == ["Neu"]


async def test_long_text_shrinks_and_warns(user):
    answer, _ = await user.create(
        "create_pptx",
        filename="x",
        slides=slides({"title": "T", "content": "- viel Text " * 5 + "\n- x" * 60}),
    )
    assert "too long" in answer["warnings"][0]


@pytest.mark.parametrize(
    ("spec", "hint"),
    [
        ({"title": "x", "content": "a", "content_right": "b", "table": [["c"]]}, "at most two"),
        ({"title": "x", "layout": "Nope"}, "Title Only"),
        ({"title": "x", "placeholders": {"99": "a"}}, "has no placeholder"),
        (
            {"title": "x", "chart": {"type": "pie", "categories": ["a"], "series": {"s": [1, 2]}}},
            "2 values for 1",
        ),
    ],
)
async def test_mistakes_are_explained(user, spec, hint):
    with pytest.raises(DocumentError, match=hint):
        await user.call("create_pptx", filename="x", slides=slides(spec))
