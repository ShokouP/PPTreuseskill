#!/usr/bin/env python3
"""
YN Enterprise PPT Template Reuse Engine
Generate new PPTX by cloning an existing master template and replacing content.
"""
import os
import sys
import json
import copy
import argparse
from pathlib import Path
from typing import List

try:
    from pptx import Presentation
    from pptx.enum.shapes import MSO_SHAPE_TYPE
except ImportError as e:
    print("[error] python-pptx is required. Install: pip install python-pptx", file=sys.stderr)
    raise


def load_mapping(mapping_path: str) -> dict:
    with open(mapping_path, "r", encoding="utf-8") as f:
        return json.load(f)


def find_shape_by_path(slide, path: str):
    """
    Find a shape by slash-separated path, supporting groups.
    e.g. 'Group 5/Group 6/Rectangle 18' or 'Group 14/TextBox 16'
    """
    parts = path.split("/")
    current_shapes = list(slide.shapes)
    current = None

    for i, part in enumerate(parts):
        found = None
        for shape in current_shapes:
            if shape.name == part:
                found = shape
                break
        if found is None:
            return None
        current = found
        if i < len(parts) - 1 and found.shape_type == MSO_SHAPE_TYPE.GROUP:
            current_shapes = list(found.shapes)
        else:
            current_shapes = []

    return current


def replace_text_in_shape(shape, new_text: str, line_index: int = None):
    """
    Replace text in a shape, preserving formatting.
    If line_index is given, it can mean:
      - the N-th non-empty paragraph (multi-line text box)
      - the N-th run in the first paragraph (multi-color single line)
    """
    if not hasattr(shape, "text_frame"):
        return False

    tf = shape.text_frame

    if line_index is not None:
        non_empty_paras = [p for p in tf.paragraphs if p.text.strip()]

        # Case A: multiple non-empty paragraphs -> pick the N-th one
        if len(non_empty_paras) > 1:
            if line_index < len(non_empty_paras):
                target_para = non_empty_paras[line_index]
                if target_para.runs:
                    target_para.runs[0].text = new_text
                    for run in target_para.runs[1:]:
                        run.text = ""
                else:
                    target_para.text = new_text
                return True
            return False

        # Case B: single paragraph with multiple runs -> pick the N-th run
        if tf.paragraphs:
            para = tf.paragraphs[0]
            if line_index < len(para.runs):
                para.runs[line_index].text = new_text
                return True
        return False

    # Replace entire shape text
    if tf.paragraphs and tf.paragraphs[0].runs:
        first_run = tf.paragraphs[0].runs[0]
        first_run.text = new_text
        for run in tf.paragraphs[0].runs[1:]:
            run.text = ""
        for para in tf.paragraphs[1:]:
            for run in para.runs:
                run.text = ""
    elif tf.paragraphs:
        tf.paragraphs[0].text = new_text
    else:
        shape.text = new_text
    return True


def replace_image_in_shape(shape, new_image_path: str):
    """Replace image data of a picture shape while keeping position/size."""
    if shape.shape_type != MSO_SHAPE_TYPE.PICTURE:
        return False

    image_part = shape.part.related_parts.get(shape._element.blip_rId)
    if image_part is None:
        return False

    with open(new_image_path, "rb") as f:
        new_blob = f.read()

    image_part.blob = new_blob
    return True


def clone_slide(source_prs, target_prs, slide_index: int):
    """Clone a slide from source to target presentation, preserving all shapes."""
    source_slide = source_prs.slides[slide_index]
    blank_layout = target_prs.slide_layouts[0]
    new_slide = target_prs.slides.add_slide(blank_layout)

    for shape in source_slide.shapes:
        new_el = copy.deepcopy(shape.element)
        new_slide.shapes._spTree.insert_element_before(new_el, "p:extLst")

    if source_slide.background.fill.type is not None:
        try:
            new_slide.background.fill.solid()
            new_slide.background.fill.fore_color.rgb = source_slide.background.fill.fore_color.rgb
        except Exception:
            pass

    return new_slide


def apply_content_to_slide(slide, slide_content: List[dict], mapping_slots: List[dict], assets_dir: str = ""):
    """Apply content replacements to a cloned slide based on mapping slots."""
    for slot in mapping_slots:
        path = slot["element_path"]
        semantic = slot.get("semantic_label", "")
        shape = find_shape_by_path(slide, path)
        if shape is None:
            print(f"[warn] Shape not found: {path}", file=sys.stderr)
            continue

        value = None
        for item in slide_content:
            if item.get("slot") == semantic:
                value = item.get("value")
                break

        if value is None:
            continue

        if slot["shape_type"] == "PICTURE":
            img_path = os.path.join(assets_dir, value) if assets_dir else value
            if os.path.exists(img_path):
                replace_image_in_shape(shape, img_path)
            else:
                print(f"[warn] Image not found: {img_path}", file=sys.stderr)
        else:
            line_index = slot.get("line_index")
            replace_text_in_shape(shape, str(value), line_index=line_index)


def build_pptx(template_path: str, mapping_path: str, content_path: str, output_path: str, assets_dir: str = ""):
    """Main builder: clone template slides and fill with new content."""
    mapping = load_mapping(mapping_path)
    with open(content_path, "r", encoding="utf-8") as f:
        content_data = json.load(f)

    source_prs = Presentation(template_path)
    new_prs = Presentation()
    new_prs.slide_width = source_prs.slide_width
    new_prs.slide_height = source_prs.slide_height

    pages = content_data.get("pages", [])
    for page in pages:
        source_index = page.get("source_index", 1) - 1
        if source_index < 0 or source_index >= len(source_prs.slides):
            print(f"[warn] Invalid source_index {source_index + 1}, skipping", file=sys.stderr)
            continue

        new_slide = clone_slide(source_prs, new_prs, source_index)
        slots = [s for s in mapping["content_slots"] if s["slide"] == source_index + 1]
        apply_content_to_slide(new_slide, page.get("content", []), slots, assets_dir)

    # Remove the initial blank slide that comes with new Presentation()
    if len(new_prs.slides) > len(pages):
        rId = new_prs.slides._sldIdLst[0].rId
        new_prs.part.drop_rel(rId)
        del new_prs.slides._sldIdLst[0]

    new_prs.save(output_path)
    print(f"[info] Generated: {output_path}")
    return output_path


def analyze_template(template_path: str, output_path: str = "template_analysis.json"):
    """Analyze a PPTX template and output mapping JSON."""
    prs = Presentation(template_path)

    info = {
        "template_info": {
            "slides": len(prs.slides),
            "width_inch": round(prs.slide_width.inches, 2),
            "height_inch": round(prs.slide_height.inches, 2),
            "aspect_ratio": "16:9"
        },
        "slides": []
    }

    for i, slide in enumerate(prs.slides):
        slide_info = {"index": i + 1, "shapes": []}
        for shape in slide.shapes:
            left = shape.left.inches if shape.left else 0
            top = shape.top.inches if shape.top else 0
            w = shape.width.inches if shape.width else 0
            h = shape.height.inches if shape.height else 0
            shape_data = {
                "name": shape.name,
                "type": str(shape.shape_type),
                "left": round(left, 2),
                "top": round(top, 2),
                "width": round(w, 2),
                "height": round(h, 2),
                "text": shape.text.strip().replace("\n", " | ") if hasattr(shape, "text") else ""
            }
            slide_info["shapes"].append(shape_data)
        info["slides"].append(slide_info)

    with open(output_path, "w", encoding="utf-8") as f:
        json.dump(info, f, ensure_ascii=False, indent=2)
    print(f"[info] Analysis saved: {output_path}")


def main():
    parser = argparse.ArgumentParser(description="YN Enterprise PPT Template Reuse")
    sub = parser.add_subparsers(dest="command")

    analyze_cmd = sub.add_parser("analyze", help="Analyze a template")
    analyze_cmd.add_argument("template", help="Template PPTX path")
    analyze_cmd.add_argument("-o", "--output", default="template_analysis.json")

    build_cmd = sub.add_parser("build", help="Build new PPTX from template + content")
    build_cmd.add_argument("template", help="Template PPTX path")
    build_cmd.add_argument("mapping", help="Mapping JSON path")
    build_cmd.add_argument("content", help="Content JSON path")
    build_cmd.add_argument("-o", "--output", default="output.pptx")
    build_cmd.add_argument("--assets", default="", help="Directory containing image assets")

    args = parser.parse_args()

    if args.command == "analyze":
        analyze_template(args.template, args.output)
    elif args.command == "build":
        build_pptx(args.template, args.mapping, args.content, args.output, args.assets)
    else:
        parser.print_help()


if __name__ == "__main__":
    main()
