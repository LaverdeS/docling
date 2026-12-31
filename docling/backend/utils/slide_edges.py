# SPDX-FileCopyrightText: The Docling Contributors
# SPDX-License-Identifier: MIT

"""Edges between the shapes of a slide, read from PPTX connectors."""

from __future__ import annotations

import html
from dataclasses import dataclass
from typing import Final, Literal, Optional

from lxml import etree
from pydantic import BaseModel

_P_NS: Final = "http://schemas.openxmlformats.org/presentationml/2006/main"
_A_NS: Final = "http://schemas.openxmlformats.org/drawingml/2006/main"

# The meta key of the edges on a slide group: ``docling__edges``.
EDGES_META_NAMESPACE: Final = "docling"
EDGES_META_NAME: Final = "edges"

# A slide can declare any number of connectors. Edges over this limit are
# counted as skipped, not stored.
MAX_EDGES_PER_SLIDE: Final = 1000

# Many edges can repeat the text of one shape, so a long text is cut when printed.
MAX_EDGE_TEXT_LENGTH: Final = 80

EdgeDirection = Literal["none", "forward", "both"]

_ARROWS: Final[dict[EdgeDirection, str]] = {"none": "—", "forward": "→", "both": "↔"}


def _printable(text: str) -> str:
    """Return the text of a shape on one line, cut and safe to put in Markdown.

    docling-core escapes HTML in the text items of a Markdown export, but prints
    a meta field as it is.
    """
    line = " ".join(text[:MAX_EDGE_TEXT_LENGTH].split())
    if len(text) > MAX_EDGE_TEXT_LENGTH:
        line += "…"
    return html.escape(line, quote=False)


class SlideEdge(BaseModel):
    """A connector between two shapes of a slide.

    ``source`` and ``target`` are the references of the first text item of each
    shape. With ``direction="forward"`` the arrow points at ``target``.
    """

    source: str
    target: str
    direction: EdgeDirection
    source_text: str
    target_text: str

    def __str__(self) -> str:
        return (
            f"{_printable(self.source_text)} {_ARROWS[self.direction]} "
            f"{_printable(self.target_text)}"
        )


class SlideEdges(BaseModel):
    """The edges of one slide, and the number of connectors that gave no edge."""

    edges: list[SlideEdge]
    skipped: int

    def __str__(self) -> str:
        """Return the edges as a Markdown list, which the exports print."""
        return "\n".join(f"- {edge}" for edge in self.edges)


@dataclass(frozen=True)
class ConnectorEnds:
    """The shape ids that a connector joins, and its arrowheads.

    ``begin_id`` is the shape at the start of the line (``a:stCxn``) and
    ``end_id`` the shape at its end (``a:endCxn``). In DrawingML, ``a:headEnd``
    decorates the start of the line and ``a:tailEnd`` its end.
    """

    begin_id: Optional[int]
    end_id: Optional[int]
    begin_arrow: bool
    end_arrow: bool

    def oriented(self) -> Optional[tuple[int, int, EdgeDirection]]:
        """Return ``(source, target, direction)``, or None if an end is not joined.

        A connector with an arrowhead only at its start points backwards, so the
        ends are swapped and the edge is ``forward``.
        """
        if self.begin_id is None or self.end_id is None:
            return None
        if self.begin_arrow and self.end_arrow:
            return self.begin_id, self.end_id, "both"
        if self.begin_arrow:
            return self.end_id, self.begin_id, "forward"
        if self.end_arrow:
            return self.begin_id, self.end_id, "forward"
        return self.begin_id, self.end_id, "none"


def _shape_id(element: Optional[etree._Element]) -> Optional[int]:
    if element is None:
        return None
    try:
        return int(element.get("id", ""))
    except ValueError:
        return None


def _has_arrow(element: Optional[etree._Element]) -> bool:
    if element is None:
        return False
    return element.get("type", "none") != "none"


def read_connector_ends(cxn_sp: etree._Element) -> ConnectorEnds:
    """Read the joined shapes and the arrowheads of a ``p:cxnSp`` element."""
    props = cxn_sp.find(f"{{{_P_NS}}}nvCxnSpPr/{{{_P_NS}}}cNvCxnSpPr")
    line = cxn_sp.find(f"{{{_P_NS}}}spPr/{{{_A_NS}}}ln")
    return ConnectorEnds(
        begin_id=_shape_id(None if props is None else props.find(f"{{{_A_NS}}}stCxn")),
        end_id=_shape_id(None if props is None else props.find(f"{{{_A_NS}}}endCxn")),
        begin_arrow=_has_arrow(
            None if line is None else line.find(f"{{{_A_NS}}}headEnd")
        ),
        end_arrow=_has_arrow(
            None if line is None else line.find(f"{{{_A_NS}}}tailEnd")
        ),
    )


@dataclass(frozen=True)
class EndpointItem:
    """The first text item that a shape produced."""

    ref: str
    text: str


def resolve_edges(
    connectors: list[ConnectorEnds], endpoints: dict[int, EndpointItem]
) -> SlideEdges:
    """Turn the connectors of a slide into edges between its items.

    A connector gives no edge, and is counted as skipped, if an end is not
    joined, if a joined shape produced no text item, if both ends are the same
    item, or if the slide already has ``MAX_EDGES_PER_SLIDE`` edges.
    """
    edges: list[SlideEdge] = []
    skipped = 0
    for connector in connectors:
        oriented = connector.oriented()
        if oriented is None:
            skipped += 1
            continue
        source_id, target_id, direction = oriented
        source = endpoints.get(source_id)
        target = endpoints.get(target_id)
        if (
            source is None
            or target is None
            or source.ref == target.ref
            or len(edges) >= MAX_EDGES_PER_SLIDE
        ):
            skipped += 1
            continue
        edges.append(
            SlideEdge(
                source=source.ref,
                target=target.ref,
                direction=direction,
                source_text=source.text,
                target_text=target.text,
            )
        )
    return SlideEdges(edges=edges, skipped=skipped)
