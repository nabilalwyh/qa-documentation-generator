from __future__ import annotations

import io
import re
import zipfile
import posixpath
import xml.etree.ElementTree as ET
from pathlib import Path, PurePosixPath
from copy import copy, deepcopy
from typing import Dict, List, Tuple

import streamlit as st
from PIL import Image, ImageOps, UnidentifiedImageError
from openpyxl import load_workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.utils import get_column_letter
from docx import Document
from docx.shared import Inches, Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

APP_TITLE = "QA Documentation Generator"
IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".bmp", ".webp", ".tif", ".tiff"}


def normalize_status(value) -> str:
    s = str(value or "").strip().lower()
    return {"pass": "Passed", "passed": "Passed", "fail": "Failed", "failed": "Failed",
            "not executed": "Not Executed", "not-executed": "Not Executed"}.get(s, str(value or "Not Executed").strip() or "Not Executed")


def normalize_test_type(value) -> str:
    s = str(value or "").strip().lower()
    if "negative" in s:
        return "Negative Test"
    if "positive" in s:
        return "Positive Test"
    return str(value or "").strip() or "-"


def get_test_cases(wb, sheet_name: str, header_row: int = 1) -> List[dict]:
    ws = wb[sheet_name]
    headers = {str(ws.cell(header_row, c).value or "").strip().lower(): c for c in range(1, ws.max_column + 1)}
    aliases = {
        "no": ["no", "no."],
        "features": ["features", "feature"],
        "test_case": ["test case", "test script", "scenario"],
        "test_type": ["test type", "jenis test", "jenis tes"],
        "expected_result": ["expected result", "expected"],
        "status": ["test status", "status", "pass / fail / not executed"],
        "test_date": ["tanggal test", "test date", "date"],
        "notes": ["keterangan", "notes", "remarks"],
    }
    cols = {}
    for key, names in aliases.items():
        for name in names:
            if name in headers:
                cols[key] = headers[name]
                break
    missing = [k for k in ("no", "test_case") if k not in cols]
    if missing:
        raise ValueError("Kolom wajib tidak ditemukan: " + ", ".join(missing) + ". Pastikan header No dan Test Case ada di baris yang dipilih.")

    cases = []
    for r in range(header_row + 1, ws.max_row + 1):
        no = ws.cell(r, cols["no"]).value
        title = ws.cell(r, cols["test_case"]).value
        # Abaikan baris section seperti POSITIVE TEST / NEGATIVE TEST.
        if no is None or not str(no).strip().isdigit() or not title or not str(title).strip():
            continue
        cases.append({
            "id": int(float(no)), "row": r, "title": str(title).strip(),
            "features": str(ws.cell(r, cols["features"]).value or "").strip() if "features" in cols else "",
            "test_type": normalize_test_type(ws.cell(r, cols["test_type"]).value) if "test_type" in cols else "-",
            "expected_result": str(ws.cell(r, cols["expected_result"]).value or "").strip() if "expected_result" in cols else "",
            "status": normalize_status(ws.cell(r, cols["status"]).value) if "status" in cols else "Not Executed",
            "test_date": str(ws.cell(r, cols["test_date"]).value or "").strip() if "test_date" in cols else "",
            "notes": str(ws.cell(r, cols["notes"]).value or "").strip() if "notes" in cols else "",
        })
    return cases


def safe_image_from_bytes(data: bytes) -> Image.Image:
    im = Image.open(io.BytesIO(data))
    im = ImageOps.exif_transpose(im)
    if im.mode not in ("RGB", "RGBA"):
        im = im.convert("RGB")
    return im


def read_evidence_zip(zip_bytes: bytes) -> Dict[int, List[Tuple[str, bytes]]]:
    """Map folders named TC-001_Name (or 001_Name / 1_Name) to images."""
    result: Dict[int, List[Tuple[str, bytes]]] = {}
    with zipfile.ZipFile(io.BytesIO(zip_bytes)) as zf:
        for info in zf.infolist():
            if info.is_dir():
                continue
            path = PurePosixPath(info.filename.replace('\\', '/'))
            if path.suffix.lower() not in IMAGE_EXTS:
                continue
            # Prefer the nearest parent folder containing a TC/id prefix.
            folder_parts = list(path.parts[:-1])
            tc_id = None
            for part in reversed(folder_parts):
                m = re.match(r"^(?:TC[-_ ]*)?0*(\d+)(?:\D.*)?$", part, re.IGNORECASE)
                if m:
                    tc_id = int(m.group(1))
                    break
            if tc_id is None:
                continue
            try:
                data = zf.read(info)
                safe_image_from_bytes(data)  # validate image
            except Exception:
                continue
            result.setdefault(tc_id, []).append((path.name, data))
    for tc_id in result:
        result[tc_id].sort(key=lambda x: natural_key(x[0]))
    return result


def natural_key(s: str):
    return [int(t) if t.isdigit() else t.lower() for t in re.split(r"(\d+)", s)]


def prepare_excel_evidence_image(data: bytes, width_px: int = 189) -> Tuple[bytes, int]:
    """Return one independently embeddable JPEG and its proportional height.

    5 cm at 96 DPI is approximately 189 px. Each evidence is stored as its own
    Excel drawing object (not a contact sheet), so it can be resized/moved alone.
    """
    image = safe_image_from_bytes(data).convert("RGB")
    height_px = max(1, round(image.height * width_px / image.width))
    image = image.resize((width_px, height_px), Image.Resampling.LANCZOS)
    out = io.BytesIO()
    image.save(out, format="JPEG", quality=92, optimize=True)
    return out.getvalue(), height_px


def _relationship_target(base_part: str, target: str) -> str:
    if target.startswith("/"):
        return target.lstrip("/")
    return posixpath.normpath(posixpath.join(posixpath.dirname(base_part), target))


def _find_sheet_part(zf: zipfile.ZipFile, sheet_name: str) -> str:
    ns_main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    ns_rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ns_pkg = "http://schemas.openxmlformats.org/package/2006/relationships"
    wb_root = ET.fromstring(zf.read("xl/workbook.xml"))
    rel_root = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
    rels = {r.attrib["Id"]: r.attrib["Target"] for r in rel_root.findall(f"{{{ns_pkg}}}Relationship")}
    for sh in wb_root.findall(f".//{{{ns_main}}}sheet"):
        if sh.attrib.get("name") == sheet_name:
            rid = sh.attrib[f"{{{ns_rel}}}id"]
            return _relationship_target("xl/workbook.xml", rels[rid])
    raise ValueError(f"Worksheet '{sheet_name}' tidak ditemukan di workbook.")


def _make_picture_anchor(row: int, col: int, rel_id: str, pic_id: int, width_px: int, height_px: int, col_offset_px: int = 0, row_offset_px: int = 0):
    ns = {
        "xdr": "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing",
        "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
        "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    }
    xdr = f"{{{ns['xdr']}}}"; a = f"{{{ns['a']}}}"; r = f"{{{ns['r']}}}"
    anchor = ET.Element(xdr + "oneCellAnchor")
    frm = ET.SubElement(anchor, xdr + "from")
    for tag, value in (("col", col - 1), ("colOff", int(col_offset_px * 9525)), ("row", row - 1), ("rowOff", int(row_offset_px * 9525))):
        ET.SubElement(frm, xdr + tag).text = str(value)
    ext = ET.SubElement(anchor, xdr + "ext")
    ext.set("cx", str(int(width_px * 9525)))
    ext.set("cy", str(int(height_px * 9525)))
    pic = ET.SubElement(anchor, xdr + "pic")
    nv = ET.SubElement(pic, xdr + "nvPicPr")
    cnp = ET.SubElement(nv, xdr + "cNvPr")
    cnp.set("id", str(pic_id)); cnp.set("name", f"QA Evidence {pic_id}")
    ET.SubElement(nv, xdr + "cNvPicPr")
    fill = ET.SubElement(pic, xdr + "blipFill")
    blip = ET.SubElement(fill, a + "blip"); blip.set(r + "embed", rel_id)
    stretch = ET.SubElement(fill, a + "stretch"); ET.SubElement(stretch, a + "fillRect")
    sppr = ET.SubElement(pic, xdr + "spPr")
    xfrm = ET.SubElement(sppr, a + "xfrm")
    ET.SubElement(xfrm, a + "off", {"x": "0", "y": "0"})
    ET.SubElement(xfrm, a + "ext", {"cx": str(int(width_px * 9525)), "cy": str(int(height_px * 9525))})
    geom = ET.SubElement(sppr, a + "prstGeom", {"prst": "rect"}); ET.SubElement(geom, a + "avLst")
    ET.SubElement(anchor, xdr + "clientData")
    return anchor


def generate_excel(excel_bytes: bytes, sheet_name: str, cases: List[dict], evidence: Dict[int, list],
                   capture_col: int = 8, image_width_px: int = 189, gap_px: int = 8) -> bytes:
    """Patch OOXML directly so existing Excel drawings/images remain intact."""
    ns_main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    ns_rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ns_pkg = "http://schemas.openxmlformats.org/package/2006/relationships"
    ns_ct = "http://schemas.openxmlformats.org/package/2006/content-types"
    ns_xdr = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
    ET.register_namespace("", ns_xdr)
    ET.register_namespace("xdr", ns_xdr)
    ET.register_namespace("a", "http://schemas.openxmlformats.org/drawingml/2006/main")
    ET.register_namespace("r", ns_rel)

    source = zipfile.ZipFile(io.BytesIO(excel_bytes), "r")
    sheet_part = _find_sheet_part(source, sheet_name)
    sheet_xml = ET.fromstring(source.read(sheet_part))
    sheet_rels_path = posixpath.join(posixpath.dirname(sheet_part), "_rels", posixpath.basename(sheet_part) + ".rels")
    if sheet_rels_path not in source.namelist():
        raise ValueError("Worksheet tidak memiliki drawing relationship. Template ini belum didukung oleh MVP.")
    sheet_rels = ET.fromstring(source.read(sheet_rels_path))
    drawing_rel = None
    for rel in sheet_rels.findall(f"{{{ns_pkg}}}Relationship"):
        if rel.attrib.get("Type", "").endswith("/drawing"):
            drawing_rel = rel
            break
    if drawing_rel is None:
        raise ValueError("Drawing Excel tidak ditemukan pada worksheet terpilih.")
    drawing_part = _relationship_target(sheet_part, drawing_rel.attrib["Target"])
    drawing_rels_path = posixpath.join(posixpath.dirname(drawing_part), "_rels", posixpath.basename(drawing_part) + ".rels")
    drawing_xml = ET.fromstring(source.read(drawing_part))
    drawing_rels = ET.fromstring(source.read(drawing_rels_path)) if drawing_rels_path in source.namelist() else ET.Element(f"{{{ns_pkg}}}Relationships")

    # Remove old evidence pictures anchored in Capture Test (H) or adjacent Keterangan (I).
    for anchor in list(drawing_xml):
        frm = anchor.find(f"{{{ns_xdr}}}from")
        if frm is None:
            continue
        col_node = frm.find(f"{{{ns_xdr}}}col")
        if col_node is not None and col_node.text and int(col_node.text) in (capture_col - 1, capture_col):
            drawing_xml.remove(anchor)

    existing_ids = []
    for rel in drawing_rels.findall(f"{{{ns_pkg}}}Relationship"):
        m = re.match(r"rId(\d+)$", rel.attrib.get("Id", ""))
        if m: existing_ids.append(int(m.group(1)))
    next_rel = max(existing_ids or [0]) + 1
    media_nums = []
    for name in source.namelist():
        m = re.match(r"xl/media/image(\d+)\.", name)
        if m: media_nums.append(int(m.group(1)))
    next_media = max(media_nums or [0]) + 1
    pic_id = 1
    for node in drawing_xml.findall(f".//{{{ns_xdr}}}cNvPr"):
        try: pic_id = max(pic_id, int(node.attrib.get("id", "0")) + 1)
        except ValueError: pass

    additions = {}
    sheet_data = sheet_xml.find(f"{{{ns_main}}}sheetData")
    row_nodes = {int(node.attrib["r"]): node for node in sheet_data.findall(f"{{{ns_main}}}row")} if sheet_data is not None else {}

    # Determine the available width of Capture Test, so images never spill into Keterangan.
    capture_width_px = 600
    cols_node = sheet_xml.find(f"{{{ns_main}}}cols")
    if cols_node is not None:
        for col_node in cols_node.findall(f"{{{ns_main}}}col"):
            if int(col_node.attrib.get("min", "0")) <= capture_col <= int(col_node.attrib.get("max", "0")):
                try:
                    capture_width_px = max(120, int(float(col_node.attrib["width"]) * 7 + 5))
                except (KeyError, ValueError):
                    pass
                break

    gap_px = max(4, min(gap_px, 10))
    images_per_line = 3
    image_width_px = min(image_width_px, max(60, (capture_width_px - gap_px * (images_per_line - 1)) // images_per_line))

    for case in cases:
        items = evidence.get(case["id"], [])
        if not items:
            continue

        prepared = []
        for _filename, data in items:
            image_bytes, height = prepare_excel_evidence_image(data, image_width_px)
            prepared.append((image_bytes, height))

        line_heights = [
            max(h for _, h in prepared[i:i + images_per_line])
            for i in range(0, len(prepared), images_per_line)
        ]

        vertical_offset = 0
        for line_idx, start_idx in enumerate(range(0, len(prepared), images_per_line)):
            line_items = prepared[start_idx:start_idx + images_per_line]
            for col_idx, (image_bytes, height) in enumerate(line_items):
                media_name = f"xl/media/image{next_media}.jpg"
                rel_id = f"rId{next_rel}"
                additions[media_name] = image_bytes
                rel = ET.SubElement(drawing_rels, f"{{{ns_pkg}}}Relationship")
                rel.set("Id", rel_id)
                rel.set("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image")
                rel.set("Target", f"../media/image{next_media}.jpg")
                x_offset = col_idx * (image_width_px + gap_px)
                drawing_xml.append(_make_picture_anchor(
                    case["row"], capture_col, rel_id, pic_id,
                    image_width_px, height, x_offset, vertical_offset,
                ))
                next_media += 1
                next_rel += 1
                pic_id += 1
            vertical_offset += line_heights[line_idx] + gap_px

        # Set row height to the total wrapped evidence grid, not just one image.
        row_node = row_nodes.get(case["row"])
        if row_node is not None:
            total_height_px = max(1, vertical_offset - gap_px + 4)
            row_node.set("ht", f"{total_height_px * 0.75:.2f}")
            row_node.set("customHeight", "1")

    # Ensure JPEG content type is declared.
    ct_root = ET.fromstring(source.read("[Content_Types].xml"))
    if not any(el.attrib.get("Extension", "").lower() == "jpg" for el in ct_root.findall(f"{{{ns_ct}}}Default")):
        default = ET.SubElement(ct_root, f"{{{ns_ct}}}Default")
        default.set("Extension", "jpg"); default.set("ContentType", "image/jpeg")

    # Write a new package; every untouched OOXML part is copied byte-for-byte.
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as target:
        replacements = {
            sheet_rels_path: ET.tostring(sheet_rels, encoding="utf-8", xml_declaration=True),
            drawing_part: ET.tostring(drawing_xml, encoding="utf-8", xml_declaration=True),
            drawing_rels_path: ET.tostring(drawing_rels, encoding="utf-8", xml_declaration=True),
            "[Content_Types].xml": ET.tostring(ct_root, encoding="utf-8", xml_declaration=True),
        }
        for item in source.infolist():
            if item.filename in replacements:
                target.writestr(item, replacements.pop(item.filename))
            else:
                target.writestr(item, source.read(item.filename))
        for name, data in additions.items():
            target.writestr(name, data)
        for name, data in replacements.items():
            target.writestr(name, data)
    source.close()
    return out.getvalue()

def set_cell_shading(cell, fill: str):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = tcPr.find(qn('w:shd'))
    if shd is None:
        shd = OxmlElement('w:shd')
        tcPr.append(shd)
    shd.set(qn('w:fill'), fill)


def set_cell_border(cell, **kwargs):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    borders = tcPr.first_child_found_in("w:tcBorders")
    if borders is None:
        borders = OxmlElement('w:tcBorders')
        tcPr.append(borders)
    for edge in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
        if edge in kwargs:
            tag = 'w:{}'.format(edge)
            element = borders.find(qn(tag))
            if element is None:
                element = OxmlElement(tag)
                borders.append(element)
            for key in ['val', 'sz', 'space', 'color']:
                if key in kwargs[edge]:
                    element.set(qn('w:' + key), str(kwargs[edge][key]))


def set_repeat_table_header(row):
    trPr = row._tr.get_or_add_trPr()
    tblHeader = OxmlElement('w:tblHeader')
    tblHeader.set(qn('w:val'), 'true')
    trPr.append(tblHeader)


def clear_document_appendix(doc: Document):
    # Keep all existing content through the second table (metadata + Test Script).
    body = doc._element.body
    tables = doc.tables
    if len(tables) < 2:
        raise ValueError("Template Word minimal harus memiliki tabel informasi dan tabel Test Script.")
    keep = {tables[0]._tbl, tables[1]._tbl}
    seen_test_script = False
    for child in list(body):
        if child.tag == qn('w:tbl'):
            if child is tables[1]._tbl:
                seen_test_script = True
                continue
            if child in keep:
                continue
            if seen_test_script:
                body.remove(child)
        elif seen_test_script and child.tag == qn('w:p'):
            # Drop paragraphs after Test Script (old appendix/page breaks); section properties remain.
            body.remove(child)


def add_image_grid(cell, items: List[Tuple[str, bytes]], image_width_cm=5.0, gap_cm=0.2):
    """Insert independent evidence pictures; no label, filenames, or captions."""
    if not items:
        return

    # Keep the Status paragraph already written in this cell; put evidence below it.
    for index in range(0, len(items), 3):
        para = cell.add_paragraph()
        para.alignment = WD_ALIGN_PARAGRAPH.LEFT
        para.paragraph_format.space_before = Pt(0)
        para.paragraph_format.space_after = Cm(gap_cm)
        para.paragraph_format.line_spacing = 1.0
        for offset, (_filename, data) in enumerate(items[index:index + 3]):
            try:
                run = para.add_run()
                run.add_picture(io.BytesIO(data), width=Cm(image_width_cm))
            except Exception:
                para.add_run("[Evidence tidak dapat dimuat]")
            if offset < min(2, len(items[index:index + 3]) - 1):
                spacer = para.add_run("   ")
                spacer.font.size = Pt(5.67)


def add_case_table(doc: Document, case: dict, items: List[Tuple[str, bytes]]):
    # Exactly three content rows: test case title, test type, status + evidence.
    table = doc.add_table(rows=3, cols=1)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    table.columns[0].width = Inches(7.0)

    title_cell = table.cell(0, 0)
    title_cell.text = f"{case['id']}.  {case['title']}"
    for run in title_cell.paragraphs[0].runs:
        run.bold = True
        run.font.size = Pt(10)

    type_cell = table.cell(1, 0)
    type_cell.text = f"Jenis Test:  {case['test_type']}"
    for run in type_cell.paragraphs[0].runs:
        run.font.size = Pt(9)

    evidence_cell = table.cell(2, 0)
    evidence_cell.text = f"Status:  {case['status']}"
    for run in evidence_cell.paragraphs[0].runs:
        run.font.size = Pt(9)
    add_image_grid(evidence_cell, items)

    for row in table.rows:
        for cell in row.cells:
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.TOP
            set_cell_border(cell, top={'val':'single','sz':'6','color':'000000'},
                            bottom={'val':'single','sz':'6','color':'000000'},
                            left={'val':'single','sz':'6','color':'000000'},
                            right={'val':'single','sz':'6','color':'000000'})
    doc.add_paragraph()


def _norm_header(value: str) -> str:
    return re.sub(r"[^a-z0-9]+", " ", str(value or "").strip().lower()).strip()


def _case_group(test_type: str) -> str:
    value = str(test_type or "").lower()
    if "negative" in value:
        return "Negative Test"
    if "positive" in value:
        return "Positive Test"
    return str(test_type or "Other Test")


def populate_word_test_script(doc: Document, old_table, cases: List[dict]):
    """Rebuild the Word Test Script table with Features and Excel Test Case mapping."""
    # Keep the template's table style/properties, but use an explicit six-column layout.
    old_tbl = old_table._tbl
    style = old_table.style
    tbl_pr = deepcopy(old_tbl.tblPr) if old_tbl.tblPr is not None else None
    widths = [Cm(1.0), Cm(2.6), Cm(5.2), Cm(4.0), Cm(1.8), Cm(1.8)]
    new_table = doc.add_table(rows=1, cols=6)
    new_table.style = style
    if tbl_pr is not None:
        current_pr = new_table._tbl.tblPr
        if current_pr is not None:
            new_table._tbl.remove(current_pr)
        new_table._tbl.insert(0, tbl_pr)
    new_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    new_table.autofit = False
    headers = ["No", "Features", "Test Script", "Expected Result", "Pass / Fail / Not Executed", "Noted"]
    for idx, (cell, label) in enumerate(zip(new_table.rows[0].cells, headers)):
        cell.text = label
        cell.width = widths[idx]
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        for paragraph in cell.paragraphs:
            for run in paragraph.runs:
                run.bold = True
                run.font.size = Pt(8)

    # Group cases so the Positive/Negative boundary is explicit in the table.
    grouped = []
    for group in ("Positive Test", "Negative Test"):
        subset = [case for case in cases if _case_group(case.get("test_type")) == group]
        if subset:
            grouped.append((group, subset))
    other = [case for case in cases if _case_group(case.get("test_type")) not in ("Positive Test", "Negative Test")]
    if other:
        grouped.append(("Other Test", other))

    for group, subset in grouped:
        section = new_table.add_row()
        merged = section.cells[0].merge(section.cells[-1])
        merged.text = "Positive Case" if group == "Positive Test" else ("Negative Case" if group == "Negative Test" else group)
        set_cell_shading(merged, "D9EAF7")
        for run in merged.paragraphs[0].runs:
            run.bold = True
            run.font.size = Pt(8)
        for case in subset:
            row = new_table.add_row()
            values = [case.get("id", ""), case.get("features", ""), case.get("title", ""),
                      case.get("expected_result", ""), case.get("status", ""), case.get("notes", "")]
            for idx, (cell, value) in enumerate(zip(row.cells, values)):
                cell.text = str(value or "")
                cell.width = widths[idx]
                cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
                for paragraph in cell.paragraphs:
                    for run in paragraph.runs:
                        run.font.size = Pt(8)

    set_repeat_table_header(new_table.rows[0])
    old_tbl.addprevious(new_table._tbl)
    old_tbl.getparent().remove(old_tbl)
    return new_table


def generate_word(word_bytes: bytes, cases: List[dict], evidence: Dict[int, list]) -> bytes:
    doc = Document(io.BytesIO(word_bytes))
    clear_document_appendix(doc)
    if len(doc.tables) < 2:
        raise ValueError("Template Word harus memiliki tabel informasi dan tabel Test Script.")
    populate_word_test_script(doc, doc.tables[1], cases)
    # Add clear Positive/Negative section dividers in the appendix as well.
    grouped_cases = []
    for group in ("Positive Test", "Negative Test"):
        subset = [case for case in cases if _case_group(case.get("test_type")) == group]
        if subset:
            grouped_cases.append((group, subset))
    other = [case for case in cases if _case_group(case.get("test_type")) not in ("Positive Test", "Negative Test")]
    if other:
        grouped_cases.append(("Other Test", other))
    for group, subset in grouped_cases:
        heading = doc.add_paragraph()
        heading.paragraph_format.space_before = Pt(12)
        heading.paragraph_format.space_after = Pt(6)
        run = heading.add_run("POSITIVE TEST CASE" if group == "Positive Test" else ("NEGATIVE TEST CASE" if group == "Negative Test" else group.upper()))
        run.bold = True
        run.font.size = Pt(11)
        for case in subset:
            add_case_table(doc, case, evidence.get(case['id'], []))
    out = io.BytesIO()
    doc.save(out)
    return out.getvalue()


def main():
    st.set_page_config(page_title=APP_TITLE, page_icon="🧪", layout="wide")
    st.title("🧪 QA Documentation Generator")
    st.caption("Upload template Excel, template Word, dan ZIP evidence. Hasil Excel dan Word dibuat dalam satu proses.")

    with st.expander("Format folder evidence", expanded=True):
        st.code(
            "evidence.zip\\n└── evidence/\\n"
            "    ├── TC-001_Validasi_Login/\\n"
            "    │   ├── evidence_001.png\\n"
            "    │   ├── evidence_002.png\\n"
            "    │   └── ...\\n"
            "    ├── TC-002_Validasi_OTP/\\n"
            "    │   ├── evidence_001.png\\n"
            "    │   └── ...\\n"
            "    └── TC-003_Fitur_Lainnya/",
            language="text",
        )
        st.info("Aturan: (1) Nama folder ZIP diawali ID test case, misalnya TC-001, sesuai kolom No di Excel. (2) Urutan gambar mengikuti nama file secara natural (1, 2, 10). (3) Evidence lama pada area Capture Test diganti, bukan ditambahkan. (4) Evidence Excel ditata maksimal 3 gambar per baris di dalam kolom Capture Test; gambar berikutnya turun ke baris visual berikutnya. Tinggi baris otomatis mengikuti total tinggi susunan gambar. (5) Tabel Test Script Word mengambil Features, Test Case, Expected Result, Status, dan Keterangan dari Excel; kolom Test Script di Word berisi nilai kolom Test Case Excel. (6) Positive dan Negative Case dipisahkan dengan heading. (7) Appendix menampilkan judul test case, jenis test, status, lalu evidence tanpa nama file/caption; gambar individual 5 cm, 3 gambar per baris.")

    c1, c2 = st.columns(2)
    with c1:
        excel_file = st.file_uploader("1. Upload Excel template (.xlsx)", type=["xlsx"], key="excel_upload")
    with c2:
        word_file = st.file_uploader("2. Upload Word template (.docx)", type=["docx"], key="word_upload")
    zip_file = st.file_uploader("3. Upload ZIP folder evidence (.zip)", type=["zip"], key="evidence_upload")

    # Keep generated downloads in session state across Streamlit reruns,
    # including reruns triggered by clicking a download button.
    import hashlib
    signature_parts = []
    for uploaded in (excel_file, word_file, zip_file):
        if uploaded is not None:
            signature_parts.append(uploaded.name.encode("utf-8") + uploaded.getvalue())
        else:
            signature_parts.append(b"<missing>")
    source_signature = hashlib.sha256(b"||".join(signature_parts)).hexdigest()
    if st.session_state.get("output_source_signature") not in (None, source_signature):
        for key in ("excel_output", "word_output", "excel_filename", "word_filename"):
            st.session_state.pop(key, None)
    st.session_state["output_source_signature"] = source_signature

    if excel_file:
        try:
            wb = load_workbook(io.BytesIO(excel_file.getvalue()), read_only=False)
            sheet_name = st.selectbox("Worksheet yang berisi test case", wb.sheetnames)
            header_row = st.number_input("Nomor baris header", min_value=1, max_value=30, value=1, step=1)
            cases = get_test_cases(wb, sheet_name, int(header_row))
            st.success(f"Ditemukan {len(cases)} test case pada worksheet **{sheet_name}**.")
            with st.expander("Preview test case", expanded=False):
                st.dataframe(
                    [{"No": c['id'], "Test Case": c['title'], "Test Type": c['test_type'],
                      "Status": c['status'], "Baris Excel": c['row']} for c in cases],
                    use_container_width=True,
                )
        except Exception as e:
            st.error(f"Gagal membaca Excel: {e}")
            cases = []
            wb = None
            sheet_name = None
    else:
        cases, wb, sheet_name, header_row = [], None, None, 1

    if zip_file:
        try:
            evidence = read_evidence_zip(zip_file.getvalue())
            total = sum(len(v) for v in evidence.values())
            st.success(f"Ditemukan {total} gambar dalam {len(evidence)} folder test case.")
            if cases:
                known = {c['id'] for c in cases}
                unmatched = sorted(set(evidence) - known)
                no_evidence = sorted(known - set(evidence))
                a, b = st.columns(2)
                a.metric("Folder tidak cocok", len(unmatched))
                b.metric("Test case tanpa evidence", len(no_evidence))
                if unmatched:
                    st.warning(f"ID folder tidak ditemukan di Excel: {unmatched}")
                if no_evidence:
                    st.caption(f"Test case tanpa evidence (akan dibiarkan kosong): {no_evidence[:30]}{'...' if len(no_evidence)>30 else ''}")
        except Exception as e:
            st.error(f"Gagal membaca ZIP: {e}")
            evidence = {}
    else:
        evidence = {}

    st.divider()
    st.subheader("Pengaturan output")
    col1, col2 = st.columns(2)
    with col1:
        st.selectbox("Perilaku evidence", ["Replace existing evidence"], disabled=True)
        st.caption("Evidence lama di area Capture Test akan diganti. Screenshot Excel ditata maksimal 3 gambar per baris dan tetap berada di dalam kolom Capture Test (tidak melebar ke Keterangan). Jika gambar lebih dari 3, gambar berikutnya turun ke baris visual berikutnya. Tinggi baris otomatis menyesuaikan seluruh susunan gambar.")
    with col2:
        st.selectbox("Layout evidence Word", ["3 gambar per baris · gambar individual"], disabled=True)
        st.caption("Tabel Test Script Word memuat kolom No, Features, Test Script (dari kolom Test Case Excel), Expected Result, Status, dan Noted. Positive dan Negative Case dipisahkan. Evidence tampil di bawah Status, 3 gambar per baris, lebar masing-masing 5 cm, tanpa label/caption/nama file.")

    ready = bool(excel_file and word_file and zip_file and cases and wb and evidence is not None)
    if st.button("Generate Excel + Word", type="primary", disabled=not ready, use_container_width=True):
        try:
            with st.spinner("Sedang membuat dokumen. Proses dapat memerlukan waktu jika evidence sangat banyak..."):
                excel_out = generate_excel(excel_file.getvalue(), sheet_name, cases, evidence, image_width_px=189, gap_px=8)
                word_out = generate_word(word_file.getvalue(), cases, evidence)
            st.session_state["excel_output"] = excel_out
            st.session_state["word_output"] = word_out
            st.session_state["excel_filename"] = f"{Path(excel_file.name).stem}_GENERATED.xlsx"
            st.session_state["word_filename"] = f"{Path(word_file.name).stem}_GENERATED.docx"
            st.session_state["output_source_signature"] = source_signature
            st.success("Dokumentasi berhasil dibuat. File original tidak diubah.")
        except Exception as e:
            st.exception(e)

    # Render outside the Generate button block so download controls remain
    # visible after Streamlit reruns caused by a download click.
    if st.session_state.get("excel_output") and st.session_state.get("word_output"):
        st.subheader("Hasil dokumentasi")
        d1, d2 = st.columns(2)
        with d1:
            st.download_button(
                "⬇️ Download Excel hasil generate",
                data=st.session_state["excel_output"],
                file_name=st.session_state["excel_filename"],
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                key="download_generated_excel",
            )
        with d2:
            st.download_button(
                "⬇️ Download Word hasil generate",
                data=st.session_state["word_output"],
                file_name=st.session_state["word_filename"],
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                use_container_width=True,
                key="download_generated_word",
            )

    st.caption("MVP lokal: file diproses di komputer yang menjalankan aplikasi. Hasil generate tersimpan di sesi browser sampai input diganti atau sesi di-reset.")


if __name__ == "__main__":
    main()
