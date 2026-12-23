import io
import zipfile
from xml.etree import ElementTree as ET
from docx import Document
from docx.text.paragraph import Paragraph
from docx.table import Table
from docx.oxml.ns import qn
from PIL import Image
import pytesseract

HEADING_MAP = {
    "Heading 1": "#",
    "Heading 2": "##",
    "Heading 3": "###",
    "Heading 4": "####",
    "Heading 5": "#####",
    "Heading 6": "######",
}


def _get_docx_images(filepath):
    images = {}
    try:
        with zipfile.ZipFile(filepath, "r") as zf:
            rels_xml = zf.read("word/_rels/document.xml.rels").decode("utf-8", errors="replace")
            rels_root = ET.fromstring(rels_xml)
            rid_to_path = {}
            for rel in rels_root.findall(".//{http://schemas.openxmlformats.org/package/2006/relationships}Relationship"):
                rid = rel.get("Id")
                target = rel.get("Target")
                if target and target.startswith("media/"):
                    rid_to_path[rid] = f"word/{target}"

            for rid, img_path in rid_to_path.items():
                try:
                    data = zf.read(img_path)
                    img_info = {
                        "path": img_path,
                        "size_bytes": len(data),
                        "extension": img_path.rsplit(".", 1)[-1] if "." in img_path else "unknown",
                    }
                    try:
                        img = Image.open(io.BytesIO(data))
                        ocr_text = pytesseract.image_to_string(img).strip()
                        img.close()
                        if ocr_text:
                            img_info["ocr_text"] = ocr_text
                    except Exception:
                        pass
                    images[rid] = img_info
                except (KeyError, zipfile.BadZipFile):
                    pass
    except (zipfile.BadZipFile, KeyError):
        pass
    return images


def _extract_image_from_drawing(drawing_elem, images_map):
    a_blip = "{http://schemas.openxmlformats.org/drawingml/2006/main}blip"
    for blip in drawing_elem.iter(a_blip):
        rid = blip.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed")
        if rid and rid in images_map:
            return images_map[rid]
    return None


def convert_docx(filepath):
    doc = Document(filepath)
    parts = []
    in_list = False
    list_items = []
    images_map = _get_docx_images(filepath)

    def flush_list():
        nonlocal in_list, list_items
        if list_items:
            parts.append("\n".join(list_items) + "\n")
            list_items.clear()
            in_list = False

    def output_text(text, style, para):
        nonlocal in_list
        if style in HEADING_MAP:
            flush_list()
            prefix = HEADING_MAP[style]
            parts.append(f"\n{prefix} {text}\n")
        elif style.startswith("List"):
            in_list = True
            list_items.append(f"- {text}")
        elif text.strip():
            flush_list()
            if para.runs and para.runs[0].bold and not style.startswith("Heading"):
                parts.append(f"\n**{text}**\n")
            else:
                parts.append(f"\n{text}\n")

    for child in doc.element.body:
        tag = child.tag
        if tag == qn('w:p'):
            para = Paragraph(child, doc)
            style = para.style.name
            text_buffer = ""

            for para_child in child:
                if para_child.tag != qn('w:r'):
                    continue
                for elem in para_child.iter(qn('w:t'), qn('w:drawing')):
                    if elem.tag == qn('w:t'):
                        text_buffer += elem.text or ""
                        continue
                    img = _extract_image_from_drawing(elem, images_map)
                    if img:
                        if text_buffer.strip():
                            output_text(text_buffer, style, para)
                        text_buffer = ""
                        flush_list()
                        parts.append(f"\n**Image:** `{img['path']}` ({img['size_bytes']:,} bytes, {img['extension']})\n")
                        if img.get("ocr_text"):
                            parts.append(f"\n**OCR Text:**\n\n{img['ocr_text']}\n")

            if text_buffer.strip():
                output_text(text_buffer, style, para)

        elif tag == qn('w:tbl'):
            flush_list()
            tbl = Table(child, doc)
            rows = []
            for i, row in enumerate(tbl.rows):
                cells = [cell.text.strip().replace("|", "\\|") for cell in row.cells]
                line = "| " + " | ".join(cells) + " |"
                rows.append(line)
                if i == 0:
                    rows.append("| " + " | ".join(["---"] * len(cells)) + " |")
            parts.append("\n" + "\n".join(rows) + "\n")

    flush_list()
    return "\n".join(parts).strip()
