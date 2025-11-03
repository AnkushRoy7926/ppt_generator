#!/usr/bin/env python3
# -*- coding: utf-8 -*-

import csv
from copy import deepcopy

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.oxml.ns import qn
from pptx.util import Pt

# Optional: chart deep-copy support
try:
    from pptx.parts.chart import ChartPart
    from pptx.parts.embeddedpackage import EmbeddedXlsxPart
    HAS_CHART_SUPPORT = True
except Exception:
    HAS_CHART_SUPPORT = False

# Optional: resolve font family name from a .ttf
try:
    from fontTools import ttLib
    HAS_FONTTOOLS = True
except Exception:
    HAS_FONTTOOLS = False


# --------------------------
# Helpers: font resolution
# --------------------------
def resolve_font_name(ttf_path: str | None, fallback_name: str | None) -> str | None:
    """
    If a TTF path is given and fontTools is available, extract the family name (nameID=1);
    otherwise use fallback_name.
    """
    if ttf_path and HAS_FONTTOOLS:
        try:
            font = ttLib.TTFont(ttf_path)
            # nameID 1 = Font Family name (commonly what PowerPoint expects for run.font.name)
            name_tbl = font["name"]
            fam = name_tbl.getDebugName(1)
            if fam:
                return fam
            # fallback to Full name (nameID 4) if needed
            full = name_tbl.getDebugName(4)
            if full:
                return full
        except Exception:
            pass
    return fallback_name


# --------------------------
# Helpers: slide duplication (shapes + background + rels)
# --------------------------
def _rid_value(rel_or_rid):
    """Normalize Relationship or rId string to rId string."""
    return getattr(rel_or_rid, "rId", rel_or_rid)

def copy_slide(src_prs, src_idx, dest_prs):
    """
    Duplicate a slide from src_prs[src_idx] into dest_prs, preserving:
      - All shapes (via XML deepcopy)
      - Slide-level background (<p:bg>) with image rel remapping
      - Relationships (images, hyperlinks, media)
      - Charts deep-cloned to avoid cross-linking
    """
    source = src_prs.slides[src_idx]
    dest = dest_prs.slides.add_slide(source.slide_layout)

    # Remove any auto-added shapes on new slide
    for shp in list(dest.shapes):
        el = shp.element
        el.getparent().remove(el)

    # Copy shapes XML
    for shape in source.shapes:
        new_el = deepcopy(shape.element)
        dest.shapes._spTree.insert_element_before(new_el, "p:extLst")

    # Copy slide-level background and fix rel IDs for images
    src_cSld = source._element.cSld
    if src_cSld is not None and src_cSld.bg is not None:
        new_bg = deepcopy(src_cSld.bg)

        # Remap a:blip r:embed / r:link
        for blip in new_bg.iterfind(".//{http://schemas.openxmlformats.org/drawingml/2006/main}blip"):
            old_embed = blip.get(qn("r:embed"))
            old_link = blip.get(qn("r:link"))
            old_rId = old_embed or old_link
            if not old_rId:
                continue

            rel = source.part.rels[old_rId]
            if getattr(rel, "is_external", False):
                new_rel = dest.part.rels.get_or_add_ext_rel(rel.reltype, rel._target)
                new_rId = _rid_value(new_rel)
                if blip.get(qn("r:embed")):
                    blip.attrib.pop(qn("r:embed"), None)
                blip.set(qn("r:link"), new_rId)
            else:
                new_rel = dest.part.rels.get_or_add(rel.reltype, rel._target)
                new_rId = _rid_value(new_rel)
                if blip.get(qn("r:link")):
                    blip.attrib.pop(qn("r:link"), None)
                blip.set(qn("r:embed"), new_rId)

        dest_cSld = dest._element.cSld
        if dest_cSld.bg is not None:
            dest_cSld.remove(dest_cSld.bg)
        dest_cSld.insert(0, new_bg)

    # Re-create other relationships (images in shapes, hyperlinks, media, charts)
    for rel in source.part.rels.values():
        if "notesSlide" in rel.reltype:
            continue
        target = rel._target

        if HAS_CHART_SUPPORT and "chart" in rel.reltype:
            partname = target.package.next_partname(ChartPart.partname_template)
            xlsx_blob = target.chart_workbook.xlsx_part.blob
            target = ChartPart(partname, target.content_type, deepcopy(target._element), package=target.package)
            target.chart_workbook.xlsx_part = EmbeddedXlsxPart.new(xlsx_blob, target.package)

        if getattr(rel, "is_external", False):
            dest.part.rels.get_or_add_ext_rel(rel.reltype, target)
        else:
            dest.part.rels.get_or_add(rel.reltype, target)

    return dest


# --------------------------
# Helpers: text search/update (no placeholders)
# --------------------------
def iter_text_shapes(slide_or_group):
    """Yield all text-capable shapes, recursing into group shapes."""
    shapes = slide_or_group.shapes if hasattr(slide_or_group, "shapes") else slide_or_group
    for shp in shapes:
        if shp.shape_type == MSO_SHAPE_TYPE.GROUP:
            for sub in iter_text_shapes(shp):
                yield sub
        else:
            if getattr(shp, "has_text_frame", False):
                yield shp

def find_label_shape(slide, label):
    """Find a text shape whose text equals or contains the label (case-insensitive)."""
    lbl = label.strip().lower()
    for shp in iter_text_shapes(slide):
        txt = (getattr(shp, "text", "") or "").strip()
        if txt.lower() == lbl or lbl in txt.lower():
            return shp
    return None


# --------------------------
# Helpers: delete slides by indices
# --------------------------
def delete_slides_by_indices(prs: Presentation, indices: list[int]) -> None:
    """
    Delete slides by 0-based indices from the presentation using the
    supported private-API pattern (descending order).
    """
    for i in sorted(indices, reverse=True):
        rId = prs.slides._sldIdLst[i].rId
        prs.part.drop_rel(rId)
        del prs.slides._sldIdLst[i]


# --------------------------
# Main generation
# --------------------------
def build_presentation(
    template_path="template.pptx",
    csv_path="data.csv",
    output_path="final_output.pptx",
    font_ttf_path=None,          # e.g., "MyFont.ttf"
    font_name_fallback="Calibri",     # e.g., "Calibri"
    font_size_pt=32,             # e.g., 32
):
    # Build inside the template to preserve master/layout inheritance paths
    template_prs = Presentation(template_path)
    output_prs = template_prs

    # Resolve font family to set on runs (note: font must be available on the target system)
    resolved_font_name = resolve_font_name(font_ttf_path, font_name_fallback)

    # Template slide map (0-based)
    slide_map = {
        "title1": 0,     # Title Page 1
        "title2": 1,     # Title Page 2
        "rules": 2,      # Rules Page
        "round": 3,      # Round Page
        "question": 4,   # Question Page (textbox contains "Question")
        "safety": 5,     # Safety Page
        "answer": 6,     # Answer Page (textbox contains "Answer")
        "thankyou": 7,   # Thank You Page
    }

    # Start with Title1, Title2, Rules
    for key in ["title1", "title2", "rules"]:
        copy_slide(template_prs, slide_map[key], output_prs)

    # Read CSV and append slides
    with open(csv_path, newline="", encoding="utf-8") as f:
        reader = csv.DictReader(f)
        for row in reader:
            slide_type = (row.get("type") or "").strip().lower()
            text = row.get("text") or ""
            if slide_type not in slide_map:
                continue

            new_slide = copy_slide(template_prs, slide_map[slide_type], output_prs)

            # Respect editing rules
            if slide_type == "round":
                continue
            if slide_type == "safety":
                continue

            # Update text for question/answer and apply font
            label = "Question" if slide_type == "question" else "Answer" if slide_type == "answer" else None
            if label:
                label_shape = find_label_shape(new_slide, label)
                if label_shape is not None and label_shape.has_text_frame:
                    tf = label_shape.text_frame
                    tf.clear()
                    p = tf.paragraphs[0]
                    run = p.add_run()
                    run.text = text
                    # Apply font styling (name + size)
                    if resolved_font_name:
                        run.font.name = resolved_font_name
                    if font_size_pt:
                        run.font.size = Pt(font_size_pt)

    # Append Thank You
    copy_slide(template_prs, slide_map["thankyou"], output_prs)

    # Delete the original 8 template slides (indices 0..7) after building
    delete_slides_by_indices(output_prs, list(range(0, 8)))

    # Save
    output_prs.save(output_path)


if __name__ == "__main__":

    l = ["template", "csv", "output", "font"]
    list_of_paths = []

    for i in l:

        path_var = input(f"Enter the path to {i} file: ")
        list_of_paths.append(path_var)

    font_size = input("Enter font size: ")


    build_presentation(
        template_path=list_of_paths[0] if list_of_paths[0]!="" else "./template.pptx",
        csv_path=list_of_paths[1] if list_of_paths[1]!="" else "./data.csv",
        output_path=list_of_paths[2] if list_of_paths[2]!="" else "./output.pptx",
        font_ttf_path=list_of_paths[3] if list_of_paths[3]!="" else None,       
        font_name_fallback="Calibri",  
        font_size_pt=font_size,                  
    )
