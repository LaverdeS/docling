# SPDX-FileCopyrightText: The Docling Contributors
# SPDX-License-Identifier: MIT

"""Build synthetic PPTX flowcharts whose boxes are joined by connectors."""

from pathlib import Path
from typing import Literal

from pptx import Presentation
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.oxml.ns import qn
from pptx.shapes.autoshape import Shape
from pptx.shapes.connector import Connector
from pptx.shapes.shapetree import GroupShapes, SlideShapes
from pptx.util import Emu, Inches

ArrowEnds = Literal["none", "begin", "end", "both"]

# Connection sites of a rectangle and of a diamond, counterclockwise from the top.
TOP, LEFT, BOTTOM, RIGHT = range(4)

_BLANK_LAYOUT = 6


def add_box(
    shapes: SlideShapes | GroupShapes,
    text: str,
    left: float,
    top: float,
    kind: MSO_SHAPE = MSO_SHAPE.FLOWCHART_PROCESS,
) -> Shape:
    """Add a flowchart box of 2 by 1 inches, at a position in inches."""
    box = shapes.add_shape(kind, Inches(left), Inches(top), Inches(2), Inches(1))
    box.text_frame.text = text
    return box


def add_label(shapes: SlideShapes, text: str, left: float, top: float) -> Shape:
    """Add the text box that labels a connector.

    A ``p:cxnSp`` cannot hold text, so PowerPoint users put a text box next to it.
    """
    label = shapes.add_textbox(Inches(left), Inches(top), Inches(0.6), Inches(0.4))
    label.text_frame.text = text
    return label


def connect(
    shapes: SlideShapes | GroupShapes,
    begin: Shape,
    begin_site: int,
    end: Shape,
    end_site: int,
    *,
    kind: MSO_CONNECTOR = MSO_CONNECTOR.STRAIGHT,
    arrows: ArrowEnds = "end",
) -> Connector:
    """Glue a connector to two shapes and draw the given arrowheads."""
    connector = shapes.add_connector(kind, Emu(0), Emu(0), Emu(0), Emu(0))
    connector.begin_connect(begin, begin_site)
    connector.end_connect(end, end_site)
    set_arrows(connector, arrows)
    return connector


def set_arrows(connector: Connector, arrows: ArrowEnds) -> None:
    """Draw arrowheads: ``a:headEnd`` is where the line begins, ``a:tailEnd`` its end."""
    line = connector.line._get_or_add_ln()
    if arrows in ("begin", "both"):
        line.append(line.makeelement(qn("a:headEnd"), {"type": "triangle"}))
    if arrows in ("end", "both"):
        line.append(line.makeelement(qn("a:tailEnd"), {"type": "triangle"}))


def build_flowchart_deck(path: Path) -> None:
    """Write a deck with a decision flow, a grouped flow and a loose line.

    Slide 1: Start -> Check -> Approve (Yes) or Rework (No), and Rework -> Check,
    which is drawn backwards: the line begins at Check, where its arrowhead is.
    Slide 2: a group with Draft -> Publish, and a line that joins nothing.
    """
    presentation = Presentation()
    layout = presentation.slide_layouts[_BLANK_LAYOUT]

    shapes = presentation.slides.add_slide(layout).shapes
    start = add_box(shapes, "Start", 0.5, 1)
    check = add_box(shapes, "Check", 3.75, 1, MSO_SHAPE.FLOWCHART_DECISION)
    approve = add_box(shapes, "Approve", 7, 1)
    rework = add_box(shapes, "Rework", 3.75, 4)
    connect(shapes, start, RIGHT, check, LEFT)
    connect(shapes, check, RIGHT, approve, LEFT)
    add_label(shapes, "Yes", 6.05, 1)
    connect(shapes, check, BOTTOM, rework, TOP)
    add_label(shapes, "No", 4.85, 2.8)
    connect(shapes, check, LEFT, rework, LEFT, kind=MSO_CONNECTOR.ELBOW, arrows="begin")

    shapes = presentation.slides.add_slide(layout).shapes
    group = shapes.add_group_shape().shapes
    draft = add_box(group, "Draft", 1, 1)
    publish = add_box(group, "Publish", 5, 1)
    connect(group, draft, RIGHT, publish, LEFT)
    shapes.add_connector(
        MSO_CONNECTOR.STRAIGHT, Inches(1), Inches(4), Inches(7), Inches(4)
    )

    presentation.save(str(path))
