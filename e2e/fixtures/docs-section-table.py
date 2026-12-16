"""Isolate the first cross-page table and place a section boundary before it."""

from pathlib import Path
import sys
from xml.dom import minidom
from zipfile import ZipFile

fixture = Path(__file__).resolve().parents[2] / "benchmarks/docs/fixture-v1.docx"
with ZipFile(fixture) as original, ZipFile(sys.stdout.buffer, "w") as result:
    document = minidom.parseString(original.read("word/document.xml"))
    body, = document.getElementsByTagName("w:body")
    blocks = [node for node in body.childNodes if node.nodeType == node.ELEMENT_NODE]
    table = next(node for node in blocks if node.tagName == "w:tbl")
    section, = [node for node in blocks if node.tagName == "w:sectPr"]
    boundary = document.getElementsByTagName("w:sectPr")[0].parentNode.parentNode
    assert boundary.tagName == "w:p" and not boundary.getElementsByTagName("w:t")
    body.insertBefore(boundary.cloneNode(deep=True), blocks[1])
    for node in blocks[blocks.index(table) + 1:]:
        if node is not section:
            body.removeChild(node)
    assert b"FVP1-RESIZE-CELL" in table.toxml(encoding="UTF-8")
    for entry in original.infolist():
        content = (
            document.toxml(encoding="UTF-8")
            if entry.filename == "word/document.xml"
            else original.read(entry)
        )
        result.writestr(entry, content)
