"""Emit a byte-pinned fictional workload derived from the frozen Docs fixture."""

from hashlib import sha256
from io import BytesIO
import json
from pathlib import Path
import sys
from xml.dom import minidom
from zipfile import ZipFile

HERE = Path(__file__).resolve().parent
SPEC = json.loads((HERE / "resize-scale-v1.json").read_text())["fixtures"]
MARKER = "FVP1-RESIZE-CELL"
FICTION = (
    "虚构巡航纪要。绒月艇沿着星盐海的倒影绕航，雾纸塔把晨光折成七片薄页。"
    "澄晶谷的无影钟每隔六拍变换一种颜色，守塔人记录这些颜色以整理云朵的虚构档案。"
    "紫蒲港的纸船按方位依次穿过蓝环，羽蜡库保存了每只纸船的空白刻度与星屑编号。"
)


def children(parent, name):
    return [node for node in parent.childNodes if node.nodeName == name]


def fixture(variant):
    source = (HERE / "fixture-v1.docx").read_bytes()
    assert sha256(source).hexdigest() == SPEC["base"]["sha256"]
    if variant == "base":
        return source
    result = BytesIO()
    with ZipFile(BytesIO(source)) as original, ZipFile(result, "w") as updated:
        doc = minidom.parseString(original.read("word/document.xml"))
        body, = doc.getElementsByTagName("w:body")
        table = next(t for t in children(body, "w:tbl") if MARKER in t.toxml())
        rows = children(table, "w:tr")
        assert len(rows) == SPEC["base"]["targetRows"]
        if variant in ("long", "late", "single-section"):
            section, = children(body, "w:sectPr")
            before = section
            if variant in ("late", "single-section"):
                before = children(body, "w:p")[1]
                breaks = [node for node in doc.getElementsByTagName("w:sectPr") if node is not section]
                if variant == "late":
                    # Keep the original cover and table in the same paper geometry.
                    boundary = breaks[0].parentNode.parentNode.cloneNode(deep=True)
                    assert not boundary.getElementsByTagName("w:t")
                    body.insertBefore(boundary, before)
                    before = boundary
                else:
                    # Apply the cover paper throughout, preserving every body paragraph.
                    body.replaceChild(breaks[0].cloneNode(deep=True), section)
                    for node in breaks:
                        node.parentNode.removeChild(node)
            for i in range(SPEC[variant]["addedBodyParagraphs"]):
                paragraph = doc.createElement("w:p")
                run = doc.createElement("w:r")
                text = doc.createElement("w:t")
                text.appendChild(doc.createTextNode(f"星盐档案 {i + 1:05d}。{FICTION}"))
                run.appendChild(text)
                paragraph.appendChild(run)
                body.insertBefore(paragraph, before)
        else:
            template = rows[-1]
            assert not any(
                template.getElementsByTagName(tag)
                for tag in ("w:vMerge", "w:bookmarkStart", "w:ins", "w:del", "w:drawing")
            )
            for i in range(SPEC[variant]["targetRows"] - len(rows)):
                row = template.cloneNode(deep=True)
                for j, text in enumerate(row.getElementsByTagName("w:t")):
                    if text.firstChild:
                        text.firstChild.data = f"琥环格 {i+1:03d}-{j:02d}，折光纸舟沿雾轨运送蓝色虚构货物。"
                table.appendChild(row)
        assert len(children(table, "w:tr")) == SPEC[variant]["targetRows"]
        xml = doc.toxml(encoding="UTF-8")
        assert xml.count(MARKER.encode()) == 1
        for item in original.infolist():
            updated.writestr(item, xml if item.filename == "word/document.xml" else original.read(item))
    return result.getvalue()


if __name__ == "__main__":
    variant, = sys.argv[1:]
    spec = SPEC[variant]
    data = fixture(variant)
    assert sha256(data).hexdigest() == spec["sha256"]
    sys.stdout.buffer.write(data)
