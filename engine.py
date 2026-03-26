"""
Template Engine v3
Strategy: Use the template .docx as the BASE document,
inject user content into it. This preserves all styles, sections,
headers, footers, images, and Thai font configuration perfectly.

v3 changes:
  - Fix image transfer: copy images from user doc with new relationship IDs
  - Support multiple templates (ICHITA, SRYA, etc.)

Thai rendering notes:
  - Thai characters use the Complex Script (cs) font slot
  - szCs controls Thai text size (can differ from sz for Latin)
  - w:cs in rFonts is what Word uses for Thai rendering
  - bidi language must be set to th-TH
"""

import copy
import os
import re
from io import BytesIO

from docx import Document
from docx.shared import Pt, Cm, RGBColor, Twips
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml
from docx.opc.constants import RELATIONSHIP_TYPE as RT

from config import TemplateConfig


DEFAULT_FONT = "TH Aeonik"

# Namespace for drawing/image elements
_a_ns = "http://schemas.openxmlformats.org/drawingml/2006/main"
_r_ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def hex_to_rgb(hex_color: str) -> RGBColor:
    h = hex_color.lstrip("#")
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def apply_template(
    input_bytes: bytes,
    config: TemplateConfig,
    template_path: str,
    report_title: str = "",
    report_subtitle: str = "",
    project_name: str = "",
    task_name: str = "",
    client_name: str = "",
    report_date: str = "",
    project_note: str = "",
) -> bytes:
    """
    Apply template by using the template .docx as base and
    injecting the user's content into it.
    """
    template_doc = Document(template_path)
    user_doc = Document(BytesIO(input_bytes))

    # Step 1: Fill in the cover page fields
    _fill_cover_page(
        template_doc, config,
        report_title, report_subtitle,
        project_name, task_name, client_name,
        report_date, project_note,
    )

    # Step 2: Build image relationship map from user doc
    img_remap = _build_image_remap(user_doc, template_doc)

    # Step 3: Find the [CONTENT] marker and replace with user content
    _inject_user_content(template_doc, user_doc, config, img_remap)

    # Save
    output = BytesIO()
    template_doc.save(output)
    output.seek(0)
    return output.read()


# ── Image Transfer ───────────────────────────────────────────────────────────

def _build_image_remap(user_doc, template_doc):
    """
    Copy all images from user_doc into template_doc and return a mapping
    of old relationship IDs to new relationship IDs.

    This is needed because when we deep-copy XML elements that reference
    images (via rId), those rIds only exist in the source document.
    We need to create new relationships in the target document.
    """
    remap = {}  # old_rId -> new_rId

    # Get the main document part of both docs
    user_part = user_doc.part
    template_part = template_doc.part

    for rel_id, rel in user_part.rels.items():
        # Only copy image relationships
        if "image" in rel.reltype:
            try:
                image_blob = rel.target_part.blob
                content_type = rel.target_part.content_type

                # Add the image to the template document
                # Use the python-docx ImagePart approach
                from docx.opc.part import Part
                from docx.opc.packuri import PackURI

                # Generate a unique image filename
                img_ext = _content_type_to_ext(content_type)
                img_name = f"image_user_{rel_id.replace('rId', '')}{img_ext}"
                partname = PackURI(f"/word/media/{img_name}")

                # Create the image part
                image_part = Part(
                    partname, content_type, image_blob, template_part.package
                )

                # Add relationship from template main part to this image
                new_rId = template_part.relate_to(image_part, rel.reltype)
                remap[rel_id] = new_rId

            except Exception:
                # If we can't copy an image, skip it
                continue

    return remap


def _content_type_to_ext(content_type):
    """Map content type to file extension."""
    mapping = {
        "image/png": ".png",
        "image/jpeg": ".jpg",
        "image/gif": ".gif",
        "image/bmp": ".bmp",
        "image/tiff": ".tiff",
        "image/x-emf": ".emf",
        "image/x-wmf": ".wmf",
        "image/svg+xml": ".svg",
    }
    return mapping.get(content_type, ".png")


def _remap_image_refs(element, remap):
    """
    Walk an XML element tree and replace old image rIds with new ones.
    Images are referenced via r:embed or r:link attributes in a:blip elements.
    """
    if not remap:
        return

    # Find all elements with r:embed or r:link attributes
    for attr_name in (f"{{{_r_ns}}}embed", f"{{{_r_ns}}}link"):
        for elem in element.iter():
            old_id = elem.get(attr_name)
            if old_id and old_id in remap:
                elem.set(attr_name, remap[old_id])

    # Also check v:imagedata (older image format)
    for elem in element.iter():
        r_id = elem.get(f"{{{_r_ns}}}id")
        if r_id and r_id in remap:
            elem.set(f"{{{_r_ns}}}id", remap[r_id])


# ── Cover Page ───────────────────────────────────────────────────────────────

def _fill_cover_page(doc, config, title, subtitle, project_name,
                     task_name, client_name, date_str, project_note):
    """
    Fill in the cover page placeholders:
      P01 (ICHITA-Topic_1): Report title
      P03 (ICHITA-Topic_2): Subtitle
      Table rows: ชื่อโครงการ, ชื่องาน, ลูกค้า, วันที่จัดทำ, หมายเหตุโครงการ
    """
    body = doc.element.body
    cover_table_filled = False

    for i, child in enumerate(body):
        tag = child.tag.split("}")[-1] if "}" in child.tag else child.tag

        if tag == "p":
            pPr = child.find(qn("w:pPr"))
            style_el = pPr.find(qn("w:pStyle")) if pPr is not None else None
            style_name = style_el.get(qn("w:val")) if style_el is not None else ""

            # ICHITA-Topic_1 → Report title
            if style_name == "ICHITA-Topic1" and title:
                _replace_paragraph_text(child, title, config.font_name,
                                        config.topic1_sz, config.topic1_szCs)

            # ICHITA-Topic_2 → Subtitle (only first non-empty one)
            elif style_name == "ICHITA-Topic2" and subtitle:
                texts = [t.text for t in child.findall(f".//{qn('w:t')}") if t.text]
                if "".join(texts).strip():
                    _replace_paragraph_text(child, subtitle, config.font_name,
                                            config.topic2_sz, config.topic2_szCs)
                    subtitle = ""

        elif tag == "tbl" and not cover_table_filled:
            # Fill the first table (cover page metadata)
            _fill_cover_table(child, project_name, task_name,
                              client_name, date_str, project_note, config)
            cover_table_filled = True


def _fill_cover_table(tbl_elem, project_name, task_name, client_name,
                      date_str, project_note, config):
    """Fill the metadata table on the cover page."""
    rows = tbl_elem.findall(f".//{qn('w:tr')}")
    values = [project_name, task_name, client_name, date_str, project_note]

    for row_idx, row in enumerate(rows):
        if row_idx >= len(values):
            break
        value = values[row_idx]
        if not value:
            continue

        cells = row.findall(f".//{qn('w:tc')}")
        if len(cells) < 2:
            continue

        value_cell = cells[1]
        for p in value_cell.findall(f".//{qn('w:p')}"):
            _replace_paragraph_text(p, value, config.font_name,
                                    config.table_sz, config.table_szCs)
            break


# ── Content Injection ────────────────────────────────────────────────────────

def _inject_user_content(template_doc, user_doc, config, img_remap):
    """
    Find the [CONTENT] marker in the template, remove ALL template sample
    content after it (up to the final sectPr), and inject user content
    with ICHITA styles and remapped image references.
    """
    body = template_doc.element.body

    # Find the [CONTENT] paragraph
    content_idx = None
    for i, child in enumerate(body):
        tag = child.tag.split("}")[-1] if "}" in child.tag else child.tag
        if tag == "p":
            texts = [t.text for t in child.findall(f".//{qn('w:t')}") if t.text]
            full_text = "".join(texts).strip()
            if "[CONTENT]" in full_text:
                content_idx = i
                break

    if content_idx is None:
        content_idx = len(body) - 1

    # Remove everything from [CONTENT] up to (but not including) the final sectPr
    elements_to_remove = []
    final_sectPr_idx = len(body) - 1

    for i in range(content_idx, final_sectPr_idx):
        elements_to_remove.append(body[i])

    for elem in elements_to_remove:
        body.remove(elem)

    # Insert user content just before final sectPr
    insert_pos = len(body) - 1

    for element in user_doc.element.body:
        tag = element.tag.split("}")[-1] if "}" in element.tag else element.tag

        if tag == "sectPr":
            continue

        new_elem = copy.deepcopy(element)

        # Remap image references BEFORE styling
        _remap_image_refs(new_elem, img_remap)

        if tag == "p":
            _apply_ichita_paragraph_style(new_elem, template_doc, config)

            # Split paragraphs with multiple images into one-per-paragraph
            extra_paras = _split_multi_image_para(new_elem)
            body.insert(insert_pos, new_elem)
            insert_pos += 1
            for extra in extra_paras:
                _apply_ichita_paragraph_style(extra, template_doc, config)
                body.insert(insert_pos, extra)
                insert_pos += 1
        elif tag == "tbl":
            _apply_ichita_table_style(new_elem, config)
            body.insert(insert_pos, new_elem)
            insert_pos += 1
        else:
            body.insert(insert_pos, new_elem)
            insert_pos += 1


# ── Style Application ────────────────────────────────────────────────────────

def _apply_ichita_paragraph_style(p_elem, template_doc, config):
    """Apply ICHITA styles to a user paragraph."""
    pPr = p_elem.find(qn("w:pPr"))
    style_el = pPr.find(qn("w:pStyle")) if pPr is not None else None
    style_name = style_el.get(qn("w:val")) if style_el is not None else ""

    if pPr is None:
        pPr = parse_xml(f"<w:pPr {nsdecls('w')}/>")
        p_elem.insert(0, pPr)

    # Check if paragraph contains images — skip style override for image-only paras
    has_drawing = p_elem.find(f".//{qn('w:drawing')}") is not None
    has_pict = p_elem.find(f".//{qn('w:pict')}") is not None

    # Map styles
    if style_name in ("Heading1", "Heading 1", "heading 1"):
        _set_pstyle(pPr, "ICHITA-Heading1")
    elif style_name in ("Heading2", "Heading 2", "heading 2"):
        _set_pstyle(pPr, "ICHITA-Heading2")
    elif style_name in ("Heading3", "Heading 3", "heading 3"):
        _set_pstyle(pPr, "ICHITA-Heading2")
    elif not style_name.startswith("TOC") and not style_name.startswith("List"):
        _set_pstyle(pPr, "ICHITA-Normal")

    # Apply font to text runs (skip drawing/picture runs)
    for run in p_elem.findall(f".//{qn('w:r')}"):
        # Only apply font to runs that contain actual text, not just drawings
        has_text = run.find(qn("w:t")) is not None
        has_run_drawing = run.find(qn("w:drawing")) is not None
        has_run_pict = run.find(qn("w:pict")) is not None

        if has_text and not has_run_drawing and not has_run_pict:
            _apply_ichita_run_font(run, style_name, config)
        elif has_text:
            # Run has both text and image — still apply font to text
            _apply_ichita_run_font(run, style_name, config)


def _apply_ichita_run_font(run_elem, para_style, config):
    """Apply TH Aeonik font with correct sz/szCs for Thai to a run."""
    rPr = run_elem.find(qn("w:rPr"))
    if rPr is None:
        rPr = parse_xml(f"<w:rPr {nsdecls('w')}/>")
        run_elem.insert(0, rPr)

    if para_style in ("Heading1", "Heading 1", "heading 1"):
        sz_val = config.h1_sz
        szCs_val = config.h1_szCs
    elif para_style in ("Heading2", "Heading 2", "heading 2",
                        "Heading3", "Heading 3", "heading 3"):
        sz_val = config.h2_sz
        szCs_val = config.h2_szCs
    else:
        sz_val = config.normal_sz
        szCs_val = config.normal_szCs

    _set_rfonts(rPr, config.font_name)
    _set_xml_val(rPr, "w:sz", str(sz_val))
    _set_xml_val(rPr, "w:szCs", str(szCs_val))

    lang = rPr.find(qn("w:lang"))
    if lang is None:
        lang = parse_xml(f'<w:lang {nsdecls("w")} w:bidi="th-TH"/>')
        rPr.append(lang)
    else:
        lang.set(qn("w:bidi"), "th-TH")


def _apply_ichita_table_style(tbl_elem, config):
    """
    Apply ICHITA-Table_1 styling to a table.
    Forces header row: bg #263338, white bold text, 14pt.
    Forces borders: thin #263338 on all sides.
    Forces body: centered, correct font/size.
    """
    HEADER_BG = "263338"
    HEADER_TEXT = "FFFFFF"
    BORDER_COLOR = "263338"

    tblPr = tbl_elem.find(qn("w:tblPr"))
    if tblPr is None:
        tblPr = parse_xml(f"<w:tblPr {nsdecls('w')}/>")
        tbl_elem.insert(0, tblPr)

    # Set table style
    tblStyle = tblPr.find(qn("w:tblStyle"))
    if tblStyle is None:
        tblStyle = parse_xml(f'<w:tblStyle {nsdecls("w")} w:val="ICHITA-Table1"/>')
        tblPr.insert(0, tblStyle)
    else:
        tblStyle.set(qn("w:val"), "ICHITA-Table1")

    # Force table borders
    existing_bdr = tblPr.find(qn("w:tblBorders"))
    if existing_bdr is not None:
        tblPr.remove(existing_bdr)
    tblPr.append(parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="2" w:space="0" w:color="{BORDER_COLOR}"/>'
        f'<w:left w:val="single" w:sz="2" w:space="0" w:color="{BORDER_COLOR}"/>'
        f'<w:bottom w:val="single" w:sz="2" w:space="0" w:color="{BORDER_COLOR}"/>'
        f'<w:right w:val="single" w:sz="2" w:space="0" w:color="{BORDER_COLOR}"/>'
        f'<w:insideH w:val="single" w:sz="2" w:space="0" w:color="{BORDER_COLOR}"/>'
        f'<w:insideV w:val="single" w:sz="2" w:space="0" w:color="{BORDER_COLOR}"/>'
        f'</w:tblBorders>'
    ))

    rows = tbl_elem.findall(f".//{qn('w:tr')}")
    for row_idx, row in enumerate(rows):
        is_header = (row_idx == 0)

        # Force cell-level shading for header row
        if is_header:
            for cell in row.findall(qn("w:tc")):
                tcPr = cell.find(qn("w:tcPr"))
                if tcPr is None:
                    tcPr = parse_xml(f"<w:tcPr {nsdecls('w')}/>")
                    cell.insert(0, tcPr)
                # Remove existing shading
                existing_shd = tcPr.find(qn("w:shd"))
                if existing_shd is not None:
                    tcPr.remove(existing_shd)
                # Set ICHITA header background
                tcPr.append(parse_xml(
                    f'<w:shd {nsdecls("w")} w:val="clear" w:color="auto" w:fill="{HEADER_BG}"/>'
                ))

        # Style runs
        for run in row.findall(f".//{qn('w:r')}"):
            rPr = run.find(qn("w:rPr"))
            if rPr is None:
                rPr = parse_xml(f"<w:rPr {nsdecls('w')}/>")
                run.insert(0, rPr)

            _set_rfonts(rPr, config.font_name)

            if is_header:
                _set_xml_val(rPr, "w:sz", str(config.table_header_sz))
                _set_xml_val(rPr, "w:szCs", str(config.table_header_szCs))
                # Force bold
                if rPr.find(qn("w:b")) is None:
                    rPr.append(parse_xml(f'<w:b {nsdecls("w")}/>'))
                if rPr.find(qn("w:bCs")) is None:
                    rPr.append(parse_xml(f'<w:bCs {nsdecls("w")}/>'))
                # Force white text
                existing_color = rPr.find(qn("w:color"))
                if existing_color is not None:
                    rPr.remove(existing_color)
                rPr.append(parse_xml(f'<w:color {nsdecls("w")} w:val="{HEADER_TEXT}"/>'))
            else:
                _set_xml_val(rPr, "w:sz", str(config.table_sz))
                _set_xml_val(rPr, "w:szCs", str(config.table_szCs))

            lang = rPr.find(qn("w:lang"))
            if lang is None:
                lang = parse_xml(f'<w:lang {nsdecls("w")} w:bidi="th-TH"/>')
                rPr.append(lang)


# ── Image Splitting ──────────────────────────────────────────────────────────

def _split_multi_image_para(p_elem):
    """
    If a paragraph contains multiple images (drawings), split them
    so each image gets its own paragraph. Returns a list of new
    paragraph elements for the extra images.
    """
    from lxml import etree

    # Find all w:r (runs) that contain w:drawing
    image_runs = []
    for run in p_elem.findall(qn("w:r")):
        if run.find(qn("w:drawing")) is not None:
            image_runs.append(run)

    if len(image_runs) <= 1:
        return []  # Nothing to split

    # Keep the first image in the original paragraph, move the rest
    extra_paras = []
    for run in image_runs[1:]:
        # Create a new paragraph for this image
        new_p = parse_xml(f"<w:p {nsdecls('w')}/>")

        # Copy paragraph properties
        pPr = p_elem.find(qn("w:pPr"))
        if pPr is not None:
            new_p.append(copy.deepcopy(pPr))

        # Move the run from original to new paragraph
        p_elem.remove(run)
        new_p.append(run)

        extra_paras.append(new_p)

    return extra_paras


# ── Image Layout ─────────────────────────────────────────────────────────────

_WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"


def _convert_images_top_and_bottom(p_elem):
    """
    Convert all inline images to "Top and Bottom" wrapping.
    Uses in-place tag modification (inline→anchor) to preserve
    all internal structure that Word expects.
    """
    import random
    from lxml import etree

    _WP14_NS = "http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing"

    drawings = p_elem.findall(f".//{qn('w:drawing')}")
    for drawing in drawings:
        # Handle existing anchors — just ensure wrapTopAndBottom
        anchor = drawing.find(f"{{{_WP_NS}}}anchor")
        if anchor is not None:
            # Remove existing wrap, add wrapTopAndBottom
            for wrap_tag in ("wrapSquare", "wrapTight", "wrapThrough",
                             "wrapNone", "wrapTopAndBottom"):
                ex = anchor.find(f"{{{_WP_NS}}}{wrap_tag}")
                if ex is not None:
                    anchor.remove(ex)
            etree.SubElement(anchor, f"{{{_WP_NS}}}wrapTopAndBottom")
            continue

        # Handle inline → convert to anchor in-place
        inline = drawing.find(f"{{{_WP_NS}}}inline")
        if inline is None:
            continue

        # Save all children
        extent = inline.find(f"{{{_WP_NS}}}extent")
        docPr = inline.find(f"{{{_WP_NS}}}docPr")
        cNvGFP = inline.find(f"{{{_WP_NS}}}cNvGraphicFramePr")
        effectExtent = inline.find(f"{{{_WP_NS}}}effectExtent")
        graphic = None
        for child in inline:
            if "graphic" in child.tag.lower():
                graphic = child
                break

        if extent is None or graphic is None:
            continue

        # Change tag from inline to anchor
        inline.tag = f"{{{_WP_NS}}}anchor"

        # Set anchor attributes
        inline.set("distT", "0")
        inline.set("distB", "0")
        inline.set("distL", "114300")
        inline.set("distR", "114300")
        inline.set("simplePos", "0")
        inline.set("relativeHeight", str(251660000 + random.randint(0, 9999)))
        inline.set("behindDoc", "0")
        inline.set("locked", "0")
        inline.set("layoutInCell", "1")
        inline.set("allowOverlap", "1")
        inline.set(f"{{{_WP14_NS}}}anchorId", f"{random.randint(0, 0xFFFFFFFF):08X}")
        inline.set(f"{{{_WP14_NS}}}editId", f"{random.randint(0, 0xFFFFFFFF):08X}")

        # Remove all children — rebuild in Word's required order
        children = list(inline)
        for c in children:
            inline.remove(c)

        # 1. simplePos
        sp = etree.SubElement(inline, f"{{{_WP_NS}}}simplePos")
        sp.set("x", "0")
        sp.set("y", "0")

        # 2. positionH
        posH = etree.SubElement(inline, f"{{{_WP_NS}}}positionH")
        posH.set("relativeFrom", "column")
        al = etree.SubElement(posH, f"{{{_WP_NS}}}align")
        al.text = "center"

        # 3. positionV
        posV = etree.SubElement(inline, f"{{{_WP_NS}}}positionV")
        posV.set("relativeFrom", "paragraph")
        po = etree.SubElement(posV, f"{{{_WP_NS}}}posOffset")
        po.text = "0"

        # 4. extent
        inline.append(extent)

        # 5. effectExtent
        if effectExtent is not None:
            inline.append(effectExtent)
        else:
            ee = etree.SubElement(inline, f"{{{_WP_NS}}}effectExtent")
            ee.set("l", "0"); ee.set("t", "0"); ee.set("r", "0"); ee.set("b", "0")

        # 6. wrapTopAndBottom
        etree.SubElement(inline, f"{{{_WP_NS}}}wrapTopAndBottom")

        # 7. docPr
        if docPr is not None:
            inline.append(docPr)

        # 8. cNvGraphicFramePr
        if cNvGFP is not None:
            inline.append(cNvGFP)

        # 9. graphic
        inline.append(graphic)


# ── Helpers ──────────────────────────────────────────────────────────────────

def _replace_paragraph_text(p_elem, new_text, font_name, sz_val, szCs_val):
    """Replace all text in a paragraph, preserving paragraph style."""
    for r in p_elem.findall(qn("w:r")):
        p_elem.remove(r)

    r = parse_xml(f"<w:r {nsdecls('w')}/>")
    rPr = parse_xml(f"<w:rPr {nsdecls('w')}/>")

    rFonts = parse_xml(
        f'<w:rFonts {nsdecls("w")} '
        f'w:ascii="{font_name}" w:eastAsia="{font_name}" '
        f'w:hAnsi="{font_name}" w:cs="{font_name}"/>'
    )
    rPr.append(rFonts)
    rPr.append(parse_xml(f'<w:sz {nsdecls("w")} w:val="{sz_val}"/>'))
    rPr.append(parse_xml(f'<w:szCs {nsdecls("w")} w:val="{szCs_val}"/>'))
    rPr.append(parse_xml(f'<w:lang {nsdecls("w")} w:bidi="th-TH"/>'))

    r.append(rPr)

    t = parse_xml(f'<w:t {nsdecls("w")}/>')
    t.text = new_text
    t.set(qn("xml:space"), "preserve")
    r.append(t)

    p_elem.append(r)


def _set_rfonts(rPr, font_name):
    """Set all four rFonts slots for Thai support."""
    r_fonts = rPr.find(qn("w:rFonts"))
    if r_fonts is None:
        r_fonts = parse_xml(
            f'<w:rFonts {nsdecls("w")} '
            f'w:ascii="{font_name}" w:eastAsia="{font_name}" '
            f'w:hAnsi="{font_name}" w:cs="{font_name}"/>'
        )
        rPr.append(r_fonts)
    else:
        for attr in ("w:ascii", "w:eastAsia", "w:hAnsi", "w:cs"):
            r_fonts.set(qn(attr), font_name)
        for theme_attr in ("w:asciiTheme", "w:eastAsiaTheme",
                           "w:hAnsiTheme", "w:cstheme"):
            if r_fonts.get(qn(theme_attr)) is not None:
                del r_fonts.attrib[qn(theme_attr)]


def _set_xml_val(parent, tag_name, val):
    """Set or create a simple w:val element."""
    elem = parent.find(qn(tag_name))
    if elem is None:
        local_name = tag_name.split(":")[-1]
        elem = parse_xml(f'<w:{local_name} {nsdecls("w")} w:val="{val}"/>')
        parent.append(elem)
    else:
        elem.set(qn("w:val"), val)


def _set_pstyle(pPr, style_id):
    """Set the paragraph style ID."""
    style_el = pPr.find(qn("w:pStyle"))
    if style_el is None:
        style_el = parse_xml(f'<w:pStyle {nsdecls("w")} w:val="{style_id}"/>')
        pPr.insert(0, style_el)
    else:
        style_el.set(qn("w:val"), style_id)
