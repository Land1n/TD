"""Dump a Word document's paragraphs and tables as text (for source reading)."""
import sys

from docx import Document
from docx.table import Table
from docx.text.paragraph import Paragraph


def iter_block_items(parent):
    from docx.oxml.ns import qn

    body = parent.element.body
    for child in body.iterchildren():
        if child.tag == qn("w:p"):
            yield Paragraph(child, parent)
        elif child.tag == qn("w:tbl"):
            yield Table(child, parent)


path = sys.argv[1]
doc = Document(path)
n_p = 0
for block in iter_block_items(doc):
    if isinstance(block, Paragraph):
        text = block.text.strip()
        if text:
            print(f"P{n_p:03d} [{block.style.name}] {text}")
        n_p += 1
    else:
        print(f"TABLE {len(block.rows)}x{len(block.columns)}")
        for row in block.rows:
            cells = [c.text.strip().replace("\n", " ") for c in row.cells]
            print("  | " + " | ".join(cells))
