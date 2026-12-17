"""Rebuild reviewed content with python-docx. No OCR, image fallback, or file writes.

Call write(paragraph, "Text ", Math(r"x_i")), equation(doc, tex), or
table(doc, rows, ...). The parent for a new paragraph/table is a Document or cell.
MathML needs a trusted local Office MML2OMML.XSL stylesheet.
LaTeX input (Math) additionally needs latex2mathml.
"""
from dataclasses import dataclass
from functools import lru_cache
from math import isfinite
import os
from pathlib import Path
import re

from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Twips
from lxml import etree as ET


@dataclass(frozen=True)
class Math:
    tex: str  # bare LaTeX expression, without dollar signs


@dataclass(frozen=True)
class MathML:
    xml: str  # standalone math element with the MathML namespace


def _stylesheet(xsl):
    path = xsl or os.getenv("MML2OMML_XSL")
    if path:
        return Path(path).expanduser().resolve(strict=True)
    for key in ("ProgramW6432", "ProgramFiles", "ProgramFiles(x86)"):
        if not os.getenv(key):
            continue
        base = Path(os.environ[key]) / "Microsoft Office"
        for folder in ("root/Office16", "Office16", "Office15", "Office14"):
            candidate = base / folder / "MML2OMML.XSL"
            if candidate.is_file():
                return candidate
    raise FileNotFoundError("Supply xsl=path to Office MML2OMML.XSL or set MML2OMML_XSL")


@lru_cache(maxsize=4)
def _transform(path):
    parser = ET.XMLParser(resolve_entities=False, no_network=True)
    return ET.XSLT(ET.parse(str(path), parser), access_control=ET.XSLTAccessControl.DENY_ALL)


def _math(tex, xsl):
    if isinstance(tex, MathML):
        source_xml = tex.xml
    else:
        if not isinstance(tex, str) or not tex.strip():
            raise ValueError("Math requires non-empty LaTeX")
        try:
            from latex2mathml.converter import convert
        except ImportError as exc:
            raise ImportError("Use MathML or install latex2mathml for LaTeX input") from exc
        source_xml = convert(tex)
    transform = _transform(_stylesheet(xsl))
    try:
        source = ET.fromstring(source_xml.encode("utf-8"), ET.XMLParser(resolve_entities=False, no_network=True))
        if source.getroottree().docinfo.doctype or source.tag != "{http://www.w3.org/1998/Math/MathML}math":
            raise ValueError("Expected standalone MathML without a DTD")
        for node in source.iter():
            if node.text and re.search(r"\\[a-zA-Z]+", node.text):
                raise ValueError(f"Unconverted command {node.text!r}")
        # Office's stylesheet drops MathML mspace. Preserve explicit formula gaps.
        for node in source.findall(".//{*}mspace"):
            width = node.get("width")
            if width in ("1em", "2em"):
                node.tag = "{http://www.w3.org/1998/Math/MathML}mtext"
                node.attrib.clear()
                node.text = "\u2003" * int(width[0])
        result = transform(source).getroot()
        if result is None or result.tag != qn("m:oMath") or not len(result):
            raise ValueError("No Office Math result")
        return result
    except Exception as exc:
        raise ValueError(f"Cannot convert formula {tex!r}: {exc}") from exc


def _parts(value, xsl):
    for item in value if isinstance(value, (list, tuple)) else (value,):
        if isinstance(item, Math):
            yield _math(item.tex, xsl)
        elif isinstance(item, MathML):
            yield _math(item, xsl)
        elif isinstance(item, (str, int, float)):
            yield str(item)
        elif item is not None:
            raise TypeError("Expected text, number, Math, MathML, or None")


def _append(p, parts):
    for item in parts:
        if isinstance(item, str):
            p.add_run(item)
        else:
            p._p.append(item)
    return p


def write(p, *parts, xsl=None):
    """Append text, numbers and Math objects in order. Return the paragraph."""
    return _append(p, list(_parts(parts, xsl)))


def equation(parent, tex, *, style=None, xsl=None):
    """Append a centered display equation and return its paragraph."""
    block = OxmlElement("m:oMathPara")
    block.append(_math(tex, xsl))
    p = parent.add_paragraph(style=style)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p._p.append(block)
    return p


def table(parent, rows, *, widths=None, merges=(), header_rows=1,
          allow_split=False, width=None, style=None, paragraph_style=None, xsl=None):
    """Append a fixed-layout native table. Each cell is one part or a list of parts.

    widths are positive relative weights, width is a docx length such as Cm(15).
    Merges are zero-based inclusive (top, left, bottom, right) rectangles.
    Keep covered cells empty. First header_rows repeat across pages. allow_split
    permits body rows to break across pages. Use it for taller-than-page rows.
    """
    rows = list(rows)
    if not rows or any(not isinstance(r, (list, tuple)) or not r for r in rows):
        raise ValueError("Expected non-empty rows of cells")
    n, m = len(rows), len(rows[0])
    for i,row in enumerate(rows):
        for j,cell in enumerate(row):
            if any(isinstance(x,float) for x in (cell if isinstance(cell,(list,tuple)) else [cell])):
                raise ValueError(f'Row {i+1}, column {j+1}: use the exact decimal string, including trailing zeros and units')
    if m > 63 or any(len(r) != m for r in rows):
        raise ValueError("Word needs a rectangular table with at most 63 columns")
    if type(header_rows) is not int or not 0 <= header_rows <= n:
        raise ValueError("Invalid header_rows")
    merges = list(merges)
    occupied, covered = set(), set()
    for box in merges:
        if len(box) != 4 or any(type(v) is not int for v in box):
            raise ValueError(f"Invalid merge {box!r}")
        a, b, c, d = box
        if not (0 <= a <= c < n and 0 <= b <= d < m) or (a, b) == (c, d):
            raise ValueError(f"Degenerate or out-of-range merge {box}")
        if a < header_rows <= c:
            raise ValueError(f"Merge crosses repeating header {box}")
        cells = {(i, j) for i in range(a, c+1) for j in range(b, d+1)}
        if occupied & cells:
            raise ValueError(f"Overlapping merge {box}")
        occupied.update(cells)
        covered.update(cells - {(a, b)})
    for i, j in covered:
        if rows[i][j] not in (None, "", [], ()):
            raise ValueError(f"Merge would hide content at ({i}, {j})")

    weights = [1] * m if widths is None else [float(w) for w in widths]
    if len(weights) != m or not isfinite(sum(weights)) or any(w <= 0 for w in weights):
        raise ValueError("Supply one finite positive weight per column")
    if width is None:
        if hasattr(parent, "sections"):
            s = parent.sections[-1]
            width = s.page_width - s.left_margin - s.right_margin
        else:
            width = parent.width
    if width is None:
        raise ValueError("Specify width with a python-docx length")
    total = round(width / 635)  # EMU to twips
    sizes = [round(total * (w / sum(weights))) for w in weights]
    sizes[-1] += total - sum(sizes)
    if min(sizes) < 1:
        raise ValueError("Columns too narrow. Pass width as a docx length, e.g. Cm(15)")
    content = {(i, j): list(_parts(v, xsl)) for i, row in enumerate(rows)
               for j, v in enumerate(row) if (i, j) not in covered}
    t = parent.add_table(rows=n, cols=m)
    if style is not None:
        t.style = style
    t.autofit = False
    for col, size in zip(t.columns, sizes):
        col.width = Twips(size)
    grid = []
    for i, row in enumerate(t.rows):
        props = row._tr.get_or_add_trPr()
        if not allow_split or i < header_rows:
            props.append(OxmlElement("w:cantSplit"))
        if i < header_rows:
            props.append(OxmlElement("w:tblHeader"))
        grid.append(row.cells)
        for cell, size in zip(grid[-1], sizes):
            cell.width = Twips(size)
    for a, b, c, d in merges:
        grid[a][b].merge(grid[c][d])
    for (i, j), parts in content.items():
        p = grid[i][j].paragraphs[0]
        if paragraph_style is not None:
            p.style = paragraph_style
        _append(p, parts)
    return t
