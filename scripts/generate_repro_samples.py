#!/usr/bin/env python3
"""Generate synthetic, copyright-free minimal .docx samples reproducing both bugs.

Produces three minimal OOXML files using only the Python standard library:
  1. sample_wps_bad_crc.docx
     Valid JPEG embedded with ZIP STORED (comp=0) and CRC-32 forced to 0x00000000,
     reproducing the WPS Office ZIP metadata bug.
  2. sample_zero_text_image_only.docx
     100% valid ZIP/CRC-32 OOXML document containing 0 words and 1 embedded JPEG,
     reproducing the 0-text .docx + ContentLayers=["page_text"] HTTP 400 bug.
  3. sample_minimal_text.docx
     100% valid minimal OOXML document containing 1 line of text (control group).
"""

from __future__ import annotations

import argparse
import os
import struct
import zipfile

# Minimal valid 1x1 red RGB baseline JPEG (160 bytes, SOI FF D8 ... EOI FF D9)
MINIMAL_1X1_JPEG = bytes.fromhex(
    "ffd8ffe000104a46494600010101004800480000"
    "ffdb004300030202030202030303030403030405"
    "0805050404050a070706080c0a0c0c0b0a0b0b0d"
    "0e12100d0e110e0b0b1016101113141515150c0f"
    "171816141812141514ffc0000b08000100010101"
    "1100ffc400140001000000000000000000000000"
    "00000009ffc40014100100000000000000000000"
    "000000000000ffda0008010100003f00d2cf20ff"
    "d9"
)

CONTENT_TYPES_TEXT = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
    '<Default Extension="xml" ContentType="application/xml"/>'
    '<Override PartName="/word/document.xml" '
    'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
    "</Types>"
)

CONTENT_TYPES_IMAGE = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
    '<Default Extension="xml" ContentType="application/xml"/>'
    '<Default Extension="jpeg" ContentType="image/jpeg"/>'
    '<Override PartName="/word/document.xml" '
    'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
    "</Types>"
)

ROOT_RELS = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" '
    'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
    'Target="word/document.xml"/>'
    "</Relationships>"
)

DOC_RELS_IMAGE = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId2" '
    'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" '
    'Target="media/image1.jpeg"/>'
    "</Relationships>"
)

DOCUMENT_XML_TEXT = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
    "<w:body><w:p><w:r><w:t>Hello minimal DOCX control sample.</w:t></w:r></w:p></w:body>"
    "</w:document>"
)

DOCUMENT_XML_IMAGE_ONLY = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
    'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">'
    "<w:body><w:p><w:r><w:drawing>"
    '<wp:inline distT="0" distB="0" distL="0" distR="0">'
    '<wp:extent cx="914400" cy="914400"/>'
    '<wp:docPr id="1" name="SampleImage"/>'
    '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
    '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
    '<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">'
    '<pic:nvPicPr><pic:cNvPr id="0" name="image1.jpeg"/><pic:cNvPicPr/></pic:nvPicPr>'
    '<pic:blipFill><a:blip r:embed="rId2"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>'
    '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm>'
    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>'
    "</pic:pic></a:graphicData></a:graphic>"
    "</wp:inline></w:drawing></w:r></w:p></w:body></w:document>"
)


def _zero_out_zip_crc(zip_path: str, target_member: str) -> None:
    """Patch CRC-32 to 0x00000000 in both local & central headers for target_member."""
    with open(zip_path, "rb") as f:
        buf = bytearray(f.read())

    target_bytes = target_member.encode("utf-8")

    # 1. Patch local file header(s): signature PK\x03\x04, CRC-32 at +14 (4 bytes)
    pos = 0
    while True:
        idx = buf.find(b"PK\x03\x04", pos)
        if idx == -1:
            break
        name_len = struct.unpack_from("<H", buf, idx + 26)[0]
        name = bytes(buf[idx + 30 : idx + 30 + name_len])
        if name == target_bytes:
            struct.pack_into("<I", buf, idx + 14, 0)
        pos = idx + 4

    # 2. Patch central directory header(s): signature PK\x01\x02, CRC-32 at +16 (4 bytes)
    pos = 0
    while True:
        idx = buf.find(b"PK\x01\x02", pos)
        if idx == -1:
            break
        name_len = struct.unpack_from("<H", buf, idx + 28)[0]
        name = bytes(buf[idx + 46 : idx + 46 + name_len])
        if name == target_bytes:
            struct.pack_into("<I", buf, idx + 16, 0)
        pos = idx + 4

    with open(zip_path, "wb") as f:
        f.write(buf)


def build_samples(out_dir: str) -> dict[str, str]:
    os.makedirs(out_dir, exist_ok=True)
    paths = {
        "minimal_text": os.path.join(out_dir, "sample_minimal_text.docx"),
        "zero_text_image_only": os.path.join(out_dir, "sample_zero_text_image_only.docx"),
        "wps_bad_crc": os.path.join(out_dir, "sample_wps_bad_crc.docx"),
    }

    # 1. Control: minimal text .docx
    with zipfile.ZipFile(paths["minimal_text"], "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", CONTENT_TYPES_TEXT)
        z.writestr("_rels/.rels", ROOT_RELS)
        z.writestr("word/document.xml", DOCUMENT_XML_TEXT)

    # 2. Valid 0-text image-only .docx (triggers Case 2 with ContentLayers=["page_text"])
    with zipfile.ZipFile(paths["zero_text_image_only"], "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", CONTENT_TYPES_IMAGE)
        z.writestr("_rels/.rels", ROOT_RELS)
        z.writestr("word/_rels/document.xml.rels", DOC_RELS_IMAGE)
        z.writestr("word/document.xml", DOCUMENT_XML_IMAGE_ONLY)
        img_info = zipfile.ZipInfo("word/media/image1.jpeg")
        img_info.compress_type = zipfile.ZIP_STORED
        z.writestr(img_info, MINIMAL_1X1_JPEG)

    # 3. WPS-style bad CRC-32 .docx (triggers Case 1)
    with zipfile.ZipFile(paths["wps_bad_crc"], "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", CONTENT_TYPES_IMAGE)
        z.writestr("_rels/.rels", ROOT_RELS)
        z.writestr("word/_rels/document.xml.rels", DOC_RELS_IMAGE)
        z.writestr("word/document.xml", DOCUMENT_XML_IMAGE_ONLY)
        img_info = zipfile.ZipInfo("word/media/image1.jpeg")
        img_info.compress_type = zipfile.ZIP_STORED
        z.writestr(img_info, MINIMAL_1X1_JPEG)
    _zero_out_zip_crc(paths["wps_bad_crc"], "word/media/image1.jpeg")

    return paths


def main() -> None:
    parser = argparse.ArgumentParser(description="Generate minimal synthetic .docx repro samples.")
    parser.add_argument(
        "-o", "--output-dir", default="samples", help="Directory where sample .docx files will be written."
    )
    args = parser.parse_args()
    paths = build_samples(args.output_dir)
    for label, path in paths.items():
        print(f"Created {label:22s}: {path} ({os.path.getsize(path)} bytes)")


if __name__ == "__main__":
    main()
