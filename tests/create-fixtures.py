from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile
import binascii
import struct
import zlib


OUT_DIR = Path("/tmp/tri_differ_smoke")


def chunk(kind, data):
    return (
        struct.pack(">I", len(data))
        + kind
        + data
        + struct.pack(">I", binascii.crc32(kind + data) & 0xFFFFFFFF)
    )


def make_png(seed):
    width, height = 40, 30
    rows = []
    for y in range(height):
        row = bytearray()
        for x in range(width):
            row.extend(
                [
                    (x * 6 + seed * 17) % 256,
                    (y * 8 + seed * 31) % 256,
                    ((x + y) * 4 + seed * 11) % 256,
                ]
            )
        rows.append(b"\x00" + bytes(row))

    return (
        b"\x89PNG\r\n\x1a\n"
        + chunk(b"IHDR", struct.pack(">IIBBBBB", width, height, 8, 2, 0, 0, 0))
        + chunk(b"IDAT", zlib.compress(b"".join(rows)))
        + chunk(b"IEND", b"")
    )


CONTENT_TYPES = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>"""

ROOT_RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>"""

DOC_RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdImg1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png"/>
</Relationships>"""


def document_xml(paragraphs):
    body = []
    for text in paragraphs:
        body.append(f"<w:p><w:r><w:t>{text}</w:t></w:r></w:p>")
    body.append(
        '<w:p><w:r><w:drawing><wp:inline><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:blipFill><a:blip r:embed="rIdImg1"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>'
    )
    body.append(
        '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr>'
    )
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
        'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">'
        "<w:body>"
        + "".join(body)
        + "</w:body></w:document>"
    )


def write_docx(name, paragraphs, image):
    path = OUT_DIR / name
    with ZipFile(path, "w", ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", CONTENT_TYPES)
        zf.writestr("_rels/.rels", ROOT_RELS)
        zf.writestr("word/document.xml", document_xml(paragraphs))
        zf.writestr("word/_rels/document.xml.rels", DOC_RELS)
        zf.writestr("word/media/image1.png", image)
    return path


def main():
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    image_same = make_png(1)
    image_other = make_png(8)
    flood_paragraphs = [f"公共投标格式条款{i:04d}。" for i in range(1205)]
    late_pair_text = "目标窗口专属雷同字段。"
    paths = [
        write_docx(
            "doc1.docx",
            ["项目预算需要在五月底前完成审批。共享条款保持一致。甲方保留验收记录。"],
            image_same,
        ),
        write_docx(
            "doc2.docx",
            ["项目预算需要在五月底前完成审批。共享条款保持一致，但需要补充附件。乙方提交验收记录。"],
            image_same,
        ),
        write_docx(
            "doc3.docx",
            ["项目预算需在五月底前完成审批。其他章节使用不同表述。"],
            image_other,
        ),
        write_docx(
            "doc4.docx",
            ["第四份文档用于验证多文档加载。共享条款保持一致。"],
            image_other,
        ),
        write_docx(
            "doc5.docx",
            flood_paragraphs + [late_pair_text],
            image_other,
        ),
        write_docx(
            "doc6.docx",
            flood_paragraphs,
            image_other,
        ),
        write_docx(
            "doc7.docx",
            [late_pair_text],
            image_same,
        ),
    ]
    for path in paths:
        print(path)


if __name__ == "__main__":
    main()
