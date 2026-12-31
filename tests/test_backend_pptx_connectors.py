# SPDX-FileCopyrightText: The Docling Contributors
# SPDX-License-Identifier: MIT

from pathlib import Path

import pytest
from docling_core.types.doc import DocItemLabel, DoclingDocument, GroupLabel
from docling_core.types.doc.document import BaseMeta
from pptx import Presentation
from pptx.oxml.ns import qn

from docling.backend.utils.slide_edges import (
    EDGES_META_NAME,
    EDGES_META_NAMESPACE,
    MAX_EDGE_TEXT_LENGTH,
    EdgeDirection,
    EndpointItem,
    SlideEdge,
    SlideEdges,
    read_connector_ends,
    resolve_edges,
)

from .pptx_connector_decks import build_flowchart_deck


def _edge(source: str, target: str, direction: EdgeDirection = "forward") -> SlideEdge:
    return SlideEdge(
        source="#/texts/0",
        target="#/texts/1",
        direction=direction,
        source_text=source,
        target_text=target,
    )


def _slide_document(edges: SlideEdges) -> DoclingDocument:
    """Return a document with one slide that carries the edges."""
    doc = DoclingDocument(name="deck")
    slide = doc.add_group(label=GroupLabel.CHAPTER, name="slide-0")
    doc.add_text(label=DocItemLabel.TEXT, text="Body", parent=slide)
    slide.meta = BaseMeta()
    slide.meta.set_custom_field(EDGES_META_NAMESPACE, EDGES_META_NAME, edges)
    return doc


def test_flowchart_deck_edges(tmp_path: Path) -> None:
    """The deck holds the edges that its docstring promises, on each slide."""
    path = tmp_path / "flowchart.pptx"
    build_flowchart_deck(path)

    printed = []
    skipped = []
    for slide in Presentation(str(path)).slides:
        endpoints = {
            int(shape.find(f".//{qn('p:cNvPr')}").get("id")): EndpointItem(
                ref=f"#/texts/{index}",
                text="".join(shape.itertext(qn("a:t"))),
            )
            for index, shape in enumerate(slide._element.iter(qn("p:sp")))
        }
        connectors = [
            read_connector_ends(element)
            for element in slide._element.iter(qn("p:cxnSp"))
        ]
        edges = resolve_edges(connectors, endpoints)
        printed.append(str(edges).splitlines())
        skipped.append(edges.skipped)

    assert printed == [
        [
            "- Start → Check",
            "- Check → Approve",
            "- Check → Rework",
            "- Rework → Check",
        ],
        ["- Draft → Publish"],
    ]
    assert skipped == [0, 1]


def test_markdown_lists_edges_under_the_slide() -> None:
    edges = SlideEdges(
        edges=[_edge("A", "B"), _edge("B", "C", "both"), _edge("C", "D", "none")],
        skipped=0,
    )

    assert _slide_document(edges).export_to_markdown() == (
        "Body\n\n- A → B\n- B ↔ C\n- C — D"
    )


def test_slide_with_only_skipped_connectors_prints_nothing() -> None:
    doc = _slide_document(SlideEdges(edges=[], skipped=3))

    assert doc.export_to_markdown() == "Body"


@pytest.mark.parametrize(
    ("text", "expected"),
    [
        pytest.param(
            "<img src=x onerror=alert(1)>",
            "&lt;img src=x onerror=alert(1)&gt;",
            id="html",
        ),
        pytest.param("One\n\n# Two", "One # Two", id="line-breaks"),
        pytest.param("x" * 1_000_000, "x" * MAX_EDGE_TEXT_LENGTH + "…", id="long-text"),
    ],
)
def test_edge_text_from_the_slide_is_safe_in_markdown(text: str, expected: str) -> None:
    doc = _slide_document(SlideEdges(edges=[_edge(text, "B")], skipped=0))

    assert doc.export_to_markdown() == f"Body\n\n- {expected} → B"
