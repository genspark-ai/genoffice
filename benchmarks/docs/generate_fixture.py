#!/usr/bin/env python3
"""Create the frozen DOCX from literals and generated pixels, with no source files."""

import argparse
from hashlib import sha256
from io import BytesIO
import json
from pathlib import Path
import struct
from xml.etree import ElementTree as ET
from xml.sax.saxutils import escape
from zipfile import ZIP_STORED, ZipFile, ZipInfo
from zlib import adler32, crc32


W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
PKG = 'http://schemas.openxmlformats.org/package/2006'
A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'
PIC = 'http://schemas.openxmlformats.org/drawingml/2006/picture'
NS = f'xmlns:w="{W}" xmlns:r="{R}" xmlns:a="{A}" xmlns:wp="{WP}" xmlns:pic="{PIC}"'
DOCX_TYPE = 'application/vnd.openxmlformats-officedocument.wordprocessingml'
XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
TABLE_COUNT = 170
ANCHORS = (
    'FVP1-FIRST', 'FVP1-EDIT-START', 'FVP1-TABLE-TOP', 'FVP1-CELL-A', 'FVP1-CELL-B',
    'FVP1-RESIZE-CELL', 'FVP1-EDIT-MIDDLE', 'FVP1-MEDIA', 'FVP1-BREAK-BEFORE',
    'FVP1-BREAK-AFTER', 'FVP1-EDIT-TAIL', 'FVP1-FINAL',
)
FABLES = (
    ('云屿的纸环只沿雾格行走', 'A paper-ring skims the imaginary ash lanes'),
    ('绒砂塔把光点封进虚构方箱', 'A spool-tower stores pretend amber dots'),
    ('泡影轨道每周折叠一片薄翼', 'A bubble track folds one invented feather'),
    ('蓝磁雀在云壳碑列间递送空签', 'The fictional blue pinbird carries blank tags'),
    ('织风机把幻光编成无主编号', 'A wind loom braids mock lights into keys'),
    ('纸月渡站仅接受圆角的影子', 'The paper moon ferry accepts pretend shadows'),
)


def paragraph(text, *, heading=False, page_break=False, bookmark=None):
    props = ('<w:pStyle w:val="Heading1"/>' if heading else '') + (
        '<w:pageBreakBefore/>' if page_break else ''
    )
    start, end = '', ''
    if bookmark:
        index, name = bookmark
        start = f'<w:bookmarkStart w:id="{index}" w:name="{name}"/>'
        end = f'<w:bookmarkEnd w:id="{index}"/>'
    return (
        '<w:p>' + (f'<w:pPr>{props}</w:pPr>' if props else '') + start
        + f'<w:r><w:t xml:space="preserve">{escape(text)}</w:t></w:r>' + end + '</w:p>'
    )


def section(index, *, end=False):
    width, height = [(11906, 16838), (16838, 11906), (12240, 15840)][index % 3]
    orient = ' w:orient="landscape"' if width > height else ''
    left, right = [(1440, 1440), (1660, 1260), (1300, 1480)][index % 3]
    header = 'rIdHeader2' if index % 2 else 'rIdHeader1'
    xml = (
        f'<w:sectPr><w:headerReference w:type="default" r:id="{header}"/>'
        '<w:footerReference w:type="default" r:id="rIdFooter1"/>'
        '<w:type w:val="nextPage"/>'
        f'<w:pgSz w:w="{width}" w:h="{height}"{orient}/>'
        f'<w:pgMar w:top="1260" w:right="{right}" w:bottom="1320" w:left="{left}"'
        ' w:header="600" w:footer="660" w:gutter="0"/>'
        '<w:cols w:num="1" w:space="0"/></w:sectPr>'
    )
    return xml if end else f'<w:p><w:pPr>{xml}</w:pPr></w:p>'


def cell(group, row, col, *, stress):
    lead = f'云壳格 {group:03d}-{row:02d}-{col}，'
    if stress:
        lead = {(1, 0): 'FVP1-CELL-A ', (4, 1): 'FVP1-RESIZE-CELL ',
                (24, 4): 'FVP1-CELL-B '}.get((row, col), lead)
    horizontal = stress and row == 4 and col == 3
    vertical = stress and row in (4, 5, 6) and col == 0
    continuation = vertical and row != 4
    props = f'<w:tcW w:w="{3400 if horizontal else 1700}" w:type="dxa"/>'
    if horizontal:
        props += '<w:gridSpan w:val="2"/>'
    if vertical:
        props += '<w:vMerge/>' if continuation else '<w:vMerge w:val="restart"/>'
    zh, en = FABLES[(group + row + col) % len(FABLES)]
    contents = paragraph('' if continuation else f'{lead}{zh}。 Prism-{row:02d}/{col} 模拟稿。')
    if stress and row == 8 and col in (1, 2, 3):
        contents += ''.join(
            paragraph(f'长格虚构片段 {n:02d}，{zh}，{en}.') for n in range(12)
        )
    return f'<w:tc><w:tcPr>{props}</w:tcPr>{contents}</w:tc>'


def table(group, *, stress=False):
    rows = []
    for row in range(25 if stress else 17):
        properties = '<w:tblHeader/>' if row == 0 else ''
        cells = ''.join(
            cell(group, row, col, stress=stress) for col in range(5)
            if not (stress and row == 4 and col == 4)
        )
        rows.append(
            '<w:tr>' + (f'<w:trPr>{properties}</w:trPr>' if properties else '') + cells + '</w:tr>'
        )
    borders = ''.join(
        f'<w:{edge} w:val="single" w:sz="4" w:color="B3C5D0"/>'
        for edge in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV')
    )
    return (
        '<w:tbl><w:tblPr><w:tblW w:w="8500" w:type="dxa"/>'
        f'<w:tblBorders>{borders}</w:tblBorders><w:tblLayout w:type="fixed"/></w:tblPr>'
        '<w:tblGrid>' + '<w:gridCol w:w="1700"/>' * 5 + '</w:tblGrid>'
        + ''.join(rows) + '</w:tbl>'
    )


def image_paragraph(index, drawing):
    cx, cy = 1828800, 685800
    label = f'虚构色带 {index:02d}'
    return (
        '<w:p><w:r><w:drawing><wp:inline>'
        f'<wp:extent cx="{cx}" cy="{cy}"/><wp:docPr id="{drawing}" name="{label}"/>'
        f'<a:graphic><a:graphicData uri="{PIC}"><pic:pic>'
        f'<pic:nvPicPr><pic:cNvPr id="{drawing}" name="{label}"/><pic:cNvPicPr/></pic:nvPicPr>'
        f'<pic:blipFill><a:blip r:embed="rIdImage{index}"/><a:stretch><a:fillRect/></a:stretch>'
        '</pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/>'
        f'<a:ext cx="{cx}" cy="{cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/>'
        '</a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic>'
        '</wp:inline></w:drawing></w:r></w:p>'
    )


def generated_png(seed):
    width, height = 192, 72
    raw = bytearray()
    for y in range(height):
        raw.append(0)
        for x in range(width):
            band = (x // 12 + 3 * (y // 9) + seed) % 17
            raw.extend((29 + band * 11, 45 + (band * 7 + seed * 9) % 172, 75 + (x + y + seed * 7) % 160))

    def chunk(kind, payload):
        return (
            struct.pack('>I', len(payload)) + kind + payload
            + struct.pack('>I', crc32(kind + payload) & 0xFFFFFFFF)
        )

    # One uncompressed DEFLATE block inside a zlib stream. Avoid differences
    # between compressor versions in a byte-frozen fixture.
    assert len(raw) < 65536
    stream = (
        b'\x78\x01\x01' + struct.pack('<HH', len(raw), len(raw) ^ 0xFFFF) + raw
        + struct.pack('>I', adler32(raw) & 0xFFFFFFFF)
    )
    return (
        b'\x89PNG\r\n\x1a\n' + chunk(b'IHDR', struct.pack('>IIBBBBB', width, height, 8, 2, 0, 0, 0))
        + chunk(b'IDAT', stream) + chunk(b'IEND', b'')
    )


def relationship(identifier, kind, target):
    return f'<Relationship Id="{identifier}" Type="{R}/{kind}" Target="{target}"/>'


def field(instruction):
    return (
        '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
        f'<w:r><w:instrText xml:space="preserve"> {instruction} </w:instrText></w:r>'
        '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
        '<w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>'
    )


def xml_parts():
    body = [
        paragraph('FVP1-FIRST 云壳纸环演习册 · Invented Puddleplane Ledger',
                  heading=True, bookmark=(1, 'FVP1_HOME')),
        paragraph('FVP1-EDIT-START 虚构起笔。Tint-lantern entry one.'),
    ]
    for i in range(24):
        zh, en = FABLES[i % len(FABLES)]
        body.append(paragraph(f'演习序段 {i:02d}。{zh}。 {en}. {en} again in a mock orbit.'))
    section_index = 0
    drawing = 0
    for group in range(TABLE_COUNT):
        if group == 0:
            body.append(paragraph('FVP1-TABLE-TOP 虚构跨页格网', heading=True))
        if group == TABLE_COUNT // 2:
            body.append(paragraph('FVP1-EDIT-MIDDLE 模拟中点。Spool-ribbon entry two.',
                                  heading=True, bookmark=(2, 'FVP1_MIDDLE')))
        if group == TABLE_COUNT - 8:
            body.extend((
                paragraph('FVP1-BREAK-BEFORE 模拟纸缝上方。'),
                paragraph('FVP1-BREAK-AFTER 模拟纸缝下方。', page_break=True),
            ))
        for row in range(13):
            zh, en = FABLES[(group + row) % len(FABLES)]
            body.append(paragraph(
                f'虚构轮转簿 {group:03d}-{row:02d}。「{zh}」……'
                f' {en}. The mock ledger assigns token {group:03d}.{row:02d} to a paper dial.'
            ))
        body.append(table(group, stress=group == 0))
        if group % 2 == 0:
            if group == 0:
                body.append(paragraph('FVP1-MEDIA 合成色带与重复资源区。'))
            drawing += 1
            image_index = (group // 2) % 8 + 1 if group % 10 == 0 else 0
            body.append(image_paragraph(image_index, drawing))
        if group % 6 == 5 and group != TABLE_COUNT - 1:
            body.append(section(section_index))
            section_index += 1
    body.extend((
        paragraph('FVP1-EDIT-TAIL 虚构回执。Echo-spindle entry three.',
                  heading=True, bookmark=(3, 'FVP1_TAIL')),
        paragraph('FVP1-FINAL'),
        section(section_index, end=True),
    ))
    parts = {
        'word/document.xml': f'<w:document {NS}><w:body>{"".join(body)}</w:body></w:document>',
        'word/styles.xml': (
            f'<w:styles xmlns:w="{W}"><w:docDefaults><w:rPrDefault><w:rPr>'
            '<w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:eastAsia="SimSun"/><w:sz w:val="20"/>'
            '<w:lang w:val="en-US" w:eastAsia="zh-CN"/></w:rPr></w:rPrDefault></w:docDefaults>'
            '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/>'
            '<w:pPr><w:spacing w:after="80" w:line="240" w:lineRule="auto"/></w:pPr></w:style>'
            '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/>'
            '<w:basedOn w:val="Normal"/><w:pPr><w:keepNext/><w:outlineLvl w:val="0"/></w:pPr>'
            '<w:rPr><w:b/><w:sz w:val="28"/></w:rPr></w:style></w:styles>'
        ),
        'word/header1.xml': f'<w:hdr {NS}>{paragraph("虚构纸环 · 竖向记号")}</w:hdr>',
        'word/header2.xml': f'<w:hdr {NS}>{paragraph("虚构纸环 · 横向记号")}</w:hdr>',
        'word/footer1.xml': (
            f'<w:ftr {NS}><w:p><w:r><w:t xml:space="preserve">模拟页 </w:t></w:r>'
            + field('PAGE') + '<w:r><w:t> / </w:t></w:r>' + field('NUMPAGES') + '</w:p></w:ftr>'
        ),
    }
    types = (
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Default Extension="png" ContentType="image/png"/>'
        + ''.join(
            f'<Override PartName="/{name}" ContentType="{DOCX_TYPE}.{kind}+xml"/>'
            for name, kind in (
                ('word/document.xml', 'document.main'), ('word/styles.xml', 'styles'),
                ('word/header1.xml', 'header'), ('word/header2.xml', 'header'),
                ('word/footer1.xml', 'footer'),
            )
        )
    )
    parts['[Content_Types].xml'] = f'<Types xmlns="{PKG}/content-types">{types}</Types>'
    root_link = relationship('rIdDocument', 'officeDocument', 'word/document.xml')
    parts['_rels/.rels'] = f'<Relationships xmlns="{PKG}/relationships">{root_link}</Relationships>'
    links = (
        relationship('rIdStyles', 'styles', 'styles.xml')
        + relationship('rIdHeader1', 'header', 'header1.xml')
        + relationship('rIdHeader2', 'header', 'header2.xml')
        + relationship('rIdFooter1', 'footer', 'footer1.xml')
        + ''.join(relationship(f'rIdImage{i}', 'image', f'media/synthetic-{i:02d}.png') for i in range(9))
    )
    parts['word/_rels/document.xml.rels'] = f'<Relationships xmlns="{PKG}/relationships">{links}</Relationships>'
    return parts


def generate():
    xml = xml_parts()
    parts = {name: (XML + content).encode('utf-8') for name, content in xml.items()}
    parts.update({f'word/media/synthetic-{i:02d}.png': generated_png(i) for i in range(9)})
    archive = BytesIO()
    with ZipFile(archive, 'w', compression=ZIP_STORED) as doc:
        for path, data in sorted(parts.items()):
            entry = ZipInfo(path, (2000, 1, 1, 0, 0, 0))
            entry.create_system = 3
            entry.external_attr = 0o100644 << 16
            doc.writestr(entry, data)
    payload = archive.getvalue()
    root = ET.fromstring(parts['word/document.xml'])
    body_text = ''.join(node.text or '' for node in root.iter(f'{{{W}}}t'))
    manifest = {
        'fixtureVersion': 1,
        'file': 'fixture-v1.docx',
        'provenance': 'Fully fictional text and procedural PNGs generated without reading source documents or assets.',
        'sha256': sha256(payload).hexdigest(),
        'bytes': len(payload),
        'bodyTextSha256': sha256(body_text.encode('utf-8')).hexdigest(),
        'bodyTextCharacters': len(body_text),
        'anchors': list(ANCHORS),
        'structure': {
            label: sum(1 for _ in root.iter(f'{{{W}}}{tag}'))
            for label, tag in (
                ('paragraphs', 'p'), ('tables', 'tbl'), ('cells', 'tc'),
                ('sectionDefinitions', 'sectPr'), ('drawingPlacements', 'drawing'),
            )
        },
        'mediaSha256': {
            path: sha256(parts[path]).hexdigest() for path in sorted(parts) if path.startswith('word/media/')
        },
    }
    encoded = (json.dumps(manifest, ensure_ascii=False, indent=2) + '\n').encode('utf-8')
    return {'fixture-v1.docx': payload, 'fixture-v1.manifest.json': encoded}


def main():
    cli = argparse.ArgumentParser(description=__doc__)
    cli.add_argument('--out', type=Path, default=Path(__file__).resolve().parent)
    cli.add_argument('--check', action='store_true', help='Verify the checked-in artifacts without writing them.')
    args = cli.parse_args()
    outputs = generate()
    if args.check:
        for name, expected in outputs.items():
            path = args.out / name
            if not path.is_file() or path.read_bytes() != expected:
                cli.exit(1, f'{path}: different from the deterministic fixture\n')
    else:
        args.out.mkdir(parents=True, exist_ok=True)
        for name, content in outputs.items():
            (args.out / name).write_bytes(content)
    print(f'fixture-v1.docx  sha256={sha256(outputs["fixture-v1.docx"]).hexdigest()}')


if __name__ == '__main__':
    main()
