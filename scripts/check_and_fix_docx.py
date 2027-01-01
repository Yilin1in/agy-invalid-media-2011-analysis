#!/usr/bin/env python3
"""Scan and repair Office/PDF documents for common AI-reader compatibility bugs.

Detects:
  - DOCX ZIP CRC-32 errors (e.g., WPS Office writing CRC-32 = 0x00000000 on STORED images)
  - DOCX 0-text / image-only documents (which crash Antigravity read_file in page_text mode)
  - Legacy OLE2 .ppt structural health (header, FAT chain, PowerPoint Document stream, encryption)
  - PDF basic structural health (%PDF header, %%EOF trailer, /Encrypt flag)

Repairs (pure Python standard library, zero external dependencies):
  - --fix-crc : Losslessly repacks broken-CRC .docx files with recalculated CRC-32 checksums
  - --to-pdf  : Losslessly converts image-only JPEG .docx files into a multi-page PDF 1.4
"""

from __future__ import annotations

import argparse
import os
import re
import shutil
import struct
import sys
import xml.etree.ElementTree as ET
import zipfile
import zlib
from dataclasses import dataclass, field


@dataclass
class DocxReport:
    path: str
    size: int
    entries: int = 0
    bad_crc_entries: list[tuple[str, str, str]] = field(default_factory=list)
    xml_errors: list[str] = field(default_factory=list)
    application: str = ""
    text_chars: int = 0
    image_count: int = 0

    @property
    def is_zero_text_image_only(self) -> bool:
        return self.text_chars == 0 and self.image_count > 0

    @property
    def ok(self) -> bool:
        return not self.bad_crc_entries and not self.xml_errors and not self.is_zero_text_image_only


def inspect_docx(path: str) -> DocxReport:
    rep = DocxReport(path=path, size=os.path.getsize(path))
    with zipfile.ZipFile(path, "r") as z:
        infos = z.infolist()
        rep.entries = len(infos)
        for info in infos:
            with z.open(info, "r") as fp:
                fp._expected_crc = None  # Allow reading payload even when stored CRC is 0
                raw = fp.read()
            real_crc = zlib.crc32(raw) & 0xFFFFFFFF
            if info.CRC != real_crc:
                rep.bad_crc_entries.append((info.filename, f"{info.CRC:08x}", f"{real_crc:08x}"))

            if info.filename.startswith("word/media/"):
                rep.image_count += 1
            elif info.filename.endswith((".xml", ".rels")):
                try:
                    root = ET.fromstring(raw)
                except ET.ParseError as exc:
                    rep.xml_errors.append(f"{info.filename}: {exc}")
                    continue
                if info.filename == "docProps/app.xml":
                    for elem in root.iter():
                        if elem.tag.endswith("Application") and elem.text:
                            rep.application = elem.text.strip()
                elif info.filename == "word/document.xml":
                    texts = [
                        elem.text
                        for elem in root.iter()
                        if elem.tag.endswith("}t") and elem.text and elem.text.strip()
                    ]
                    rep.text_chars = sum(len(t.strip()) for t in texts)
    return rep


def repair_docx_crc(path: str, keep_backup: bool = True) -> list[tuple[str, str, str]]:
    """Losslessly repack a .docx archive so every ZIP entry has a valid CRC-32."""
    fixed: list[tuple[str, str, str]] = []
    if keep_backup:
        bak = path + ".orig"
        if not os.path.exists(bak):
            shutil.copy2(path, bak)

    tmp_path = path + ".repaired.tmp"
    with zipfile.ZipFile(path, "r") as zin, zipfile.ZipFile(tmp_path, "w") as zout:
        for info in zin.infolist():
            with zin.open(info, "r") as fp:
                fp._expected_crc = None
                raw = fp.read()
            real_crc = zlib.crc32(raw) & 0xFFFFFFFF
            new_info = zipfile.ZipInfo(filename=info.filename, date_time=info.date_time)
            new_info.compress_type = info.compress_type
            new_info.external_attr = info.external_attr
            zout.writestr(new_info, raw)
            if info.CRC != real_crc:
                fixed.append((info.filename, f"{info.CRC:08x}", f"{real_crc:08x}"))

    with zipfile.ZipFile(tmp_path, "r") as zchk:
        bad = zchk.testzip()
        if bad is not None:
            os.remove(tmp_path)
            raise RuntimeError(f"Repaired DOCX failed testzip() on {bad}")

    os.replace(tmp_path, path)
    return fixed


def convert_jpeg_docx_to_pdf(docx_path: str, pdf_path: str) -> int:
    """Losslessly embed JPEG images from a .docx (in document order) into a valid PDF 1.4."""
    imgs: list[tuple[str, bytes, int, int]] = []
    with zipfile.ZipFile(docx_path, "r") as z:
        with z.open("word/_rels/document.xml.rels") as fp:
            fp._expected_crc = None
            rels_xml = fp.read().decode("utf-8")
        with z.open("word/document.xml") as fp:
            fp._expected_crc = None
            doc_xml = fp.read().decode("utf-8")

        rid_to_target = dict(re.findall(r'Id="(rId\d+)"[^>]*Target="([^"]+)"', rels_xml))
        rids = re.findall(r'r:embed="(rId\d+)"', doc_xml)

        for rid in rids:
            target = "word/" + rid_to_target[rid].lstrip("/")
            with z.open(target) as fp:
                fp._expected_crc = None
                data = fp.read()
            if not (data[:2] == b"\xff\xd8" and data[-2:] == b"\xff\xd9"):
                raise ValueError(f"Only JPEG images are supported for lossless DCTDecode PDF export: {target}")
            w, h = _parse_jpeg_size(data)
            imgs.append((target, data, w, h))

    if not imgs:
        raise ValueError("No embedded JPEG images found in document.xml")

    objs: list[bytes] = []

    def add_obj(content: bytes) -> int:
        objs.append(content)
        return len(objs)

    catalog_id = add_obj(b"")
    pages_id = add_obj(b"")
    page_ids: list[int] = []

    for idx, (_target, jdata, w, h) in enumerate(imgs, 1):
        pw = 595.0
        ph = pw * (h / w) if w else 842.0
        img_obj = add_obj(
            (
                f"<< /Type /XObject /Subtype /Image /Width {w} /Height {h} "
                f"/ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /DCTDecode /Length {len(jdata)} >>\nstream\n"
            ).encode()
            + jdata
            + b"\nendstream"
        )
        stream_cmd = f"q {pw:.2f} 0 0 {ph:.2f} 0 0 cm /Im{idx} Do Q".encode()
        content_obj = add_obj(
            f"<< /Length {len(stream_cmd)} >>\nstream\n".encode() + stream_cmd + b"\nendstream"
        )
        page_obj = add_obj(
            (
                f"<< /Type /Page /Parent {pages_id} 0 R /MediaBox [0 0 {pw:.2f} {ph:.2f}] "
                f"/Resources << /XObject << /Im{idx} {img_obj} 0 R >> >> /Contents {content_obj} 0 R >>"
            ).encode()
        )
        page_ids.append(page_obj)

    kids = " ".join(f"{pid} 0 R" for pid in page_ids)
    objs[pages_id - 1] = f"<< /Type /Pages /Kids [{kids}] /Count {len(page_ids)} >>".encode()
    objs[catalog_id - 1] = f"<< /Type /Catalog /Pages {pages_id} 0 R >>".encode()

    out = bytearray(b"%PDF-1.4\n%\xe2\xe3\xcf\xd3\n")
    offsets = [0]
    for idx, body in enumerate(objs, 1):
        offsets.append(len(out))
        out.extend(f"{idx} 0 obj\n".encode())
        out.extend(body)
        out.extend(b"\nendobj\n")

    xref_off = len(out)
    out.extend(f"xref\n0 {len(objs) + 1}\n0000000000 65535 f \n".encode())
    for off in offsets[1:]:
        out.extend(f"{off:010d} 00000 n \n".encode())
    out.extend(
        f"trailer\n<< /Size {len(objs) + 1} /Root {catalog_id} 0 R >>\nstartxref\n{xref_off}\n%%EOF\n".encode()
    )

    with open(pdf_path, "wb") as f:
        f.write(out)
    return len(page_ids)


def _parse_jpeg_size(data: bytes) -> tuple[int, int]:
    i = 2
    while i < len(data) - 9:
        if data[i] != 0xFF:
            break
        marker = data[i + 1]
        if marker in (0xC0, 0xC1, 0xC2):
            h, w = struct.unpack(">HH", data[i + 5 : i + 9])
            return w, h
        seg_len = struct.unpack(">H", data[i + 2 : i + 4])[0]
        i += 2 + seg_len
    return 0, 0


def inspect_ppt(path: str) -> str:
    with open(path, "rb") as f:
        data = f.read()
    if data[:8] != b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":
        return f"[WARN] {path}: non-OLE2 header {data[:8].hex()}"
    sec_shift = struct.unpack_from("<H", data, 0x1E)[0]
    sec_size = 1 << sec_shift
    num_fat = struct.unpack_from("<I", data, 0x2C)[0]
    first_dir = struct.unpack_from("<I", data, 0x30)[0]
    fat_secs = [
        struct.unpack_from("<I", data, 0x4C + i * 4)[0]
        for i in range(min(num_fat, 109))
        if struct.unpack_from("<I", data, 0x4C + i * 4)[0] < 0xFFFFFFFC
    ]
    fat: list[int] = []
    for s in fat_secs:
        off = (s + 1) * sec_size
        if off + sec_size <= len(data):
            fat.extend(struct.unpack_from(f"<{sec_size // 4}I", data, off))
    cur = first_dir
    seen: set[int] = set()
    names: list[str] = []
    loop_err = False
    while cur < 0xFFFFFFFA:
        if cur in seen or cur >= len(fat):
            loop_err = True
            break
        seen.add(cur)
        off = (cur + 1) * sec_size
        for i in range(sec_size // 128):
            eoff = off + i * 128
            if eoff + 128 > len(data):
                break
            nlen = struct.unpack_from("<H", data, eoff + 64)[0]
            otype = data[eoff + 66]
            if otype != 0 and 2 <= nlen <= 64:
                names.append(data[eoff : eoff + nlen - 2].decode("utf-16le", errors="replace"))
        cur = fat[cur]
    has_pp = "PowerPoint Document" in names
    enc = [n for n in names if "Encrypt" in n or "Crypt" in n]
    st = "OK" if (has_pp and not loop_err and not enc and len(data) % sec_size == 0) else "WARN"
    return f"[{st:4s}] {path} (OLE2 .ppt, PowerPointDoc={has_pp}, enc={enc}, loopErr={loop_err})"


def inspect_pdf(path: str) -> str:
    sz = os.path.getsize(path)
    with open(path, "rb") as f:
        head = f.read(1024)
        f.seek(max(0, sz - 4096))
        tail = f.read()
    ok = (b"%PDF-" in head[:32]) and (b"%%EOF" in tail) and (b"/Encrypt" not in tail)
    st = "OK" if ok else "WARN"
    return f"[{st:4s}] {path} ({sz}B, EOF={b'%%EOF' in tail}, Encrypt={b'/Encrypt' in tail})"


def iter_targets(target: str) -> list[str]:
    if os.path.isfile(target):
        return [target]
    found: list[str] = []
    for root, _, files in os.walk(target):
        for fn in sorted(files):
            if os.path.splitext(fn)[1].lower() in (".docx", ".ppt", ".pdf"):
                found.append(os.path.join(root, fn))
    return found


def main() -> int:
    parser = argparse.ArgumentParser(description="Inspect and repair Office/PDF files for AI document readers.")
    parser.add_argument("target", help="File or directory to scan.")
    parser.add_argument("--fix-crc", action="store_true", help="Losslessly recalculate bad CRC-32 entries in .docx.")
    parser.add_argument("--no-backup", action="store_true", help="Do not create .orig backup when fixing CRC-32.")
    parser.add_argument(
        "--to-pdf",
        action="store_true",
        help="Export 0-text JPEG-only .docx files to sibling lossless .pdf files.",
    )
    args = parser.parse_args()

    issues = 0
    for p in iter_targets(args.target):
        ext = os.path.splitext(p)[1].lower()
        if ext == ".docx":
            rep = inspect_docx(p)
            flags: list[str] = []
            if rep.bad_crc_entries:
                flags.append(f"BAD_CRC({len(rep.bad_crc_entries)})")
            if rep.xml_errors:
                flags.append(f"BAD_XML({len(rep.xml_errors)})")
            if rep.is_zero_text_image_only:
                flags.append(f"ZERO_TEXT_IMAGE_ONLY({rep.image_count} imgs)")
            status = "OK" if not flags else "WARN"
            if flags:
                issues += 1
            app_info = f", app={rep.application}" if rep.application else ""
            print(
                f"[{status:4s}] {p} ({rep.size}B, text_chars={rep.text_chars}, images={rep.image_count}{app_info})"
                + (f" -> {', '.join(flags)}" if flags else "")
            )
            if rep.bad_crc_entries and args.fix_crc:
                fixed = repair_docx_crc(p, keep_backup=not args.no_backup)
                print(f"       FIXED CRC-32 for {len(fixed)} entries in {p}")
            if rep.is_zero_text_image_only and args.to_pdf:
                pdf_path = os.path.splitext(p)[0] + ".pdf"
                pages = convert_jpeg_docx_to_pdf(p, pdf_path)
                print(f"       EXPORTED lossless {pages}-page PDF -> {pdf_path}")
        elif ext == ".ppt":
            print(inspect_ppt(p))
        elif ext == ".pdf":
            print(inspect_pdf(p))

    return 1 if (issues and not (args.fix_crc or args.to_pdf)) else 0


if __name__ == "__main__":
    sys.exit(main())
