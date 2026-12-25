"""OOXML Template & Existing-Deck Operations (inspect, duplicate slide, prune/reorder slides).

Fixes python-pptx's lack of native slide duplication and clean template slide removal so you can
extend or restyle an existing corporate .pptx/.potx deck without corrupting relationships.

Usage:
    python scripts/template_ops.py inspect deck.pptx
    python scripts/template_ops.py duplicate deck.pptx 2 -o out.pptx
    python scripts/template_ops.py keep deck.pptx 1,2,4,5 -o out.pptx
"""

from __future__ import annotations

import argparse
import os
import re
import shutil
import tempfile
import zipfile
from typing import List

from lxml import etree
from pptx import Presentation
from pptx.oxml.ns import qn

REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
SLIDE_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide"
SLIDE_CT = "application/vnd.openxmlformats-officedocument.presentationml.slide+xml"


def inspect_deck(pptx_path: str) -> dict:
    """Return and print structural inventory of an existing .pptx/.potx deck."""
    prs = Presentation(pptx_path)
    info = {
        "width_in": round(prs.slide_width.inches, 3),
        "height_in": round(prs.slide_height.inches, 3),
        "layouts": [ly.name for ly in prs.slide_layouts],
        "theme_colors": {},
        "theme_fonts": {},
        "slides": [],
    }
    for rel in prs.slide_masters[0].part.rels.values():
        if rel.reltype.endswith("/theme"):
            theme = etree.fromstring(rel.target_part.blob)
            scheme = theme.find(".//" + qn("a:clrScheme"))
            if scheme is not None:
                for ch in scheme:
                    tag = etree.QName(ch.tag).localname
                    c_el = ch[0] if len(ch) else None
                    if c_el is not None:
                        info["theme_colors"][tag] = c_el.get("lastClr") or c_el.get("val")
            for tag in ("a:majorFont", "a:minorFont"):
                f = theme.find(".//" + qn(tag))
                if f is not None:
                    lat = f.find(qn("a:latin"))
                    cs = f.find(qn("a:cs"))
                    info["theme_fonts"][tag.split(":")[1]] = {
                        "latin": lat.get("typeface") if lat is not None else "",
                        "cs": cs.get("typeface") if cs is not None else "",
                    }
            break

    for idx, sl in enumerate(prs.slides, 1):
        texts = [sp.text_frame.text.strip().replace("\n", " / ")[:90]
                 for sp in sl.shapes if sp.has_text_frame and sp.text_frame.text.strip()]
        info["slides"].append({
            "slide": idx,
            "layout": sl.slide_layout.name,
            "shapes": len(sl.shapes),
            "preview_text": texts[:4],
        })
    return info


def _rezip(folder: str, out_pptx: str):
    os.makedirs(os.path.dirname(os.path.abspath(out_pptx)), exist_ok=True)
    with zipfile.ZipFile(out_pptx, "w", zipfile.ZIP_DEFLATED) as zf:
        for root_dir, _, files in os.walk(folder):
            for fn in sorted(files):
                full = os.path.join(root_dir, fn)
                arc = os.path.relpath(full, folder).replace("\\", "/")
                zf.write(full, arc)


def duplicate_slide(pptx_path: str, slide_num: int, out_pptx: str) -> str:
    """Duplicate 1-based slide_num cleanly at OOXML package level and insert right after it."""
    with tempfile.TemporaryDirectory() as tmp:
        with zipfile.ZipFile(pptx_path, "r") as zf:
            zf.extractall(tmp)

        pres_xml_p = os.path.join(tmp, "ppt", "presentation.xml")
        pres_rels_p = os.path.join(tmp, "ppt", "_rels", "presentation.xml.rels")
        ct_p = os.path.join(tmp, "[Content_Types].xml")

        pres_tree = etree.parse(pres_xml_p)
        rels_tree = etree.parse(pres_rels_p)
        ct_tree = etree.parse(ct_p)

        sld_lst = pres_tree.find(f".//{{{P_NS}}}sldIdLst")
        sld_ids = list(sld_lst)
        if not (1 <= slide_num <= len(sld_ids)):
            raise ValueError(f"slide_num {slide_num} out of range (1..{len(sld_ids)})")

        src_el = sld_ids[slide_num - 1]
        src_rid = src_el.get(f"{{{R_NS}}}id")
        rel_map = {r.get("Id"): r for r in rels_tree.getroot()}
        src_target = rel_map[src_rid].get("Target").lstrip("/")
        if not src_target.startswith("ppt/"):
            src_slide_rel = src_target
            src_slide_abs = os.path.join(tmp, "ppt", src_target.replace("/", os.sep))
        else:
            src_slide_rel = src_target[4:]
            src_slide_abs = os.path.join(tmp, src_target.replace("/", os.sep))

        # Allocate next slide number, rId, and sldId
        slides_dir = os.path.join(tmp, "ppt", "slides")
        existing_nums = [int(m.group(1)) for fn in os.listdir(slides_dir)
                         if (m := re.fullmatch(r"slide(\d+)\.xml", fn))]
        new_num = max(existing_nums, default=0) + 1
        new_slide_name = f"slide{new_num}.xml"
        new_slide_abs = os.path.join(slides_dir, new_slide_name)
        shutil.copy2(src_slide_abs, new_slide_abs)

        # Copy slide relationships (stripping notesSlide to avoid duplicate notes part conflicts!)
        src_rels_abs = os.path.join(slides_dir, "_rels", os.path.basename(src_slide_abs) + ".rels")
        if os.path.exists(src_rels_abs):
            s_rels = etree.parse(src_rels_abs)
            for r in list(s_rels.getroot()):
                if (r.get("Type") or "").endswith("/notesSlide"):
                    s_rels.getroot().remove(r)
            new_rels_abs = os.path.join(slides_dir, "_rels", new_slide_name + ".rels")
            os.makedirs(os.path.dirname(new_rels_abs), exist_ok=True)
            s_rels.write(new_rels_abs, xml_declaration=True, encoding="UTF-8", standalone=True)

        # Add presentation.xml.rels entry
        used_rids = {int(m.group(1)) for r in rels_tree.getroot() if (m := re.fullmatch(r"rId(\d+)", r.get("Id", "")))}
        new_rid = f"rId{max(used_rids, default=0) + 1}"
        etree.SubElement(
            rels_tree.getroot(), f"{{{REL_NS}}}Relationship",
            Id=new_rid, Type=SLIDE_REL_TYPE, Target=f"slides/{new_slide_name}",
        )

        # Insert into <p:sldIdLst> directly after source slide
        used_sids = {int(el.get("id", "256")) for el in sld_ids}
        new_sid = str(max(used_sids, default=255) + 1)
        new_el = etree.Element(f"{{{P_NS}}}sldId", id=new_sid)
        new_el.set(f"{{{R_NS}}}id", new_rid)
        sld_lst.insert(slide_num, new_el)

        # Register in [Content_Types].xml
        etree.SubElement(
            ct_tree.getroot(), f"{{{CT_NS}}}Override",
            PartName=f"/ppt/slides/{new_slide_name}", ContentType=SLIDE_CT,
        )

        pres_tree.write(pres_xml_p, xml_declaration=True, encoding="UTF-8", standalone=True)
        rels_tree.write(pres_rels_p, xml_declaration=True, encoding="UTF-8", standalone=True)
        ct_tree.write(ct_p, xml_declaration=True, encoding="UTF-8", standalone=True)

        _rezip(tmp, out_pptx)
    return out_pptx


def keep_slides(pptx_path: str, keep_nums: List[int], out_pptx: str) -> str:
    """Keep and reorder the specified 1-based slide indices, cleanly removing dropped slides & rels."""
    with tempfile.TemporaryDirectory() as tmp:
        with zipfile.ZipFile(pptx_path, "r") as zf:
            zf.extractall(tmp)

        pres_xml_p = os.path.join(tmp, "ppt", "presentation.xml")
        pres_rels_p = os.path.join(tmp, "ppt", "_rels", "presentation.xml.rels")
        ct_p = os.path.join(tmp, "[Content_Types].xml")

        pres_tree = etree.parse(pres_xml_p)
        rels_tree = etree.parse(pres_rels_p)
        ct_tree = etree.parse(ct_p)

        sld_lst = pres_tree.find(f".//{{{P_NS}}}sldIdLst")
        orig_els = list(sld_lst)
        keep_rids = set()
        new_order = []
        for idx in keep_nums:
            if not (1 <= idx <= len(orig_els)):
                raise ValueError(f"Slide {idx} out of range (1..{len(orig_els)})")
            el = orig_els[idx - 1]
            keep_rids.add(el.get(f"{{{R_NS}}}id"))
            new_order.append(el)

        for el in orig_els:
            sld_lst.remove(el)
        for el in new_order:
            sld_lst.append(el)

        dropped_parts = set()
        for r in list(rels_tree.getroot()):
            if r.get("Type") == SLIDE_REL_TYPE and r.get("Id") not in keep_rids:
                tgt = r.get("Target").lstrip("/")
                part_path = f"/ppt/{tgt}" if not tgt.startswith("ppt/") else f"/{tgt}"
                dropped_parts.add(part_path)
                abs_p = os.path.join(tmp, part_path.lstrip("/").replace("/", os.sep))
                if os.path.exists(abs_p):
                    os.remove(abs_p)
                abs_rel = os.path.join(os.path.dirname(abs_p), "_rels", os.path.basename(abs_p) + ".rels")
                if os.path.exists(abs_rel):
                    os.remove(abs_rel)
                rels_tree.getroot().remove(r)

        for ov in list(ct_tree.getroot()):
            if ov.get("PartName") in dropped_parts:
                ct_tree.getroot().remove(ov)

        pres_tree.write(pres_xml_p, xml_declaration=True, encoding="UTF-8", standalone=True)
        rels_tree.write(pres_rels_p, xml_declaration=True, encoding="UTF-8", standalone=True)
        ct_tree.write(ct_p, xml_declaration=True, encoding="UTF-8", standalone=True)

        _rezip(tmp, out_pptx)
    return out_pptx


def main():
    p = argparse.ArgumentParser(description="Inspect, duplicate, or prune slides in existing PPTX templates.")
    sub = p.add_subparsers(dest="cmd", required=True)

    c_in = sub.add_parser("inspect", help="Print deck structure, layouts, theme colors, and fonts")
    c_in.add_argument("pptx")

    c_dp = sub.add_parser("duplicate", help="Duplicate 1-based slide index")
    c_dp.add_argument("pptx")
    c_dp.add_argument("slide_num", type=int)
    c_dp.add_argument("-o", "--out", required=True)

    c_kp = sub.add_parser("keep", help="Keep & reorder comma-separated 1-based slide numbers (e.g. 1,3,2)")
    c_kp.add_argument("pptx")
    c_kp.add_argument("slides")
    c_kp.add_argument("-o", "--out", required=True)

    args = p.parse_args()
    if args.cmd == "inspect":
        import json
        print(json.dumps(inspect_deck(args.pptx), indent=2, ensure_ascii=False))
    elif args.cmd == "duplicate":
        duplicate_slide(args.pptx, args.slide_num, args.out)
        print("Duplicated slide ->", args.out)
    elif args.cmd == "keep":
        nums = [int(x.strip()) for x in args.slides.split(",") if x.strip()]
        keep_slides(args.pptx, nums, args.out)
        print("Kept slides", nums, "->", args.out)


if __name__ == "__main__":
    import facts
    facts.cli_text()
    main()
