#!/usr/bin/env python
"""JSON nodes/edges -> editable Word canvas, without Office automation.

Coordinates and canvas dimensions are in points. Edges connect named shape sites
(top/left/bottom/right). Optional points route a line around other nodes; label
boxes have their own position. See references/document_delivery.md for examples.
"""
from __future__ import annotations

import argparse
import json
import math
from pathlib import Path

from docx import Document
from docx.shared import Inches
from lxml import etree as ET

NS = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "wp": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "wps": "http://schemas.microsoft.com/office/word/2010/wordprocessingShape",
    "wpc": "http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas",
}
SITES = {"top": 0, "left": 1, "bottom": 2, "right": 3}
GEOMETRY = {"process": "rect", "decision": "diamond", "terminal": "roundRect"}


def el(parent, tag_name, **attrs):
    prefix, local = tag_name.split(":")
    item = ET.SubElement(parent, "{%s}%s" % (NS[prefix], local))
    for key, value in attrs.items():
        if ":" in key:
            prefix, local = key.split(":")
            key = "{%s}%s" % (NS[prefix], local)
        item.set(key, str(value))
    return item


def emu(value):
    return str(round(float(value) * 12700))


def validate_plan(plan):
    errors = []
    width, height = plan.get("width", 400), plan.get("height", 500)
    def number(v):
        return isinstance(v, (int, float)) and not isinstance(v, bool) and math.isfinite(v)
    if not all(number(v) and v > 0 for v in (width, height)):
        return ["Canvas width/height must be positive finite numbers"]
    nodes = plan.get("nodes", [])
    ids = [n.get("id") for n in nodes]
    if not nodes or any(not isinstance(i, str) or not i for i in ids) or len(set(ids)) != len(ids):
        errors.append("Nodes need unique nonempty string ids")
    for n in nodes:
        values = [n.get(k) for k in ("x", "y", "w", "h")]
        if not all(number(v) for v in values):
            errors.append("Node %s needs numeric x/y/w/h" % n.get("id"))
            continue
        x, y, w, h = values
        if min(x, y) < 0 or min(w, h) <= 0 or x + w > width or y + h > height:
            errors.append("Node %s is outside canvas" % n.get("id"))
        if n.get("kind", "process") not in GEOMETRY or not isinstance(n.get("text"), str):
            errors.append("Node %s needs a supported kind and text" % n.get("id"))
    for index, edge in enumerate(plan.get("edges", []), 1):
        if edge.get("source") not in ids or edge.get("target") not in ids:
            errors.append("Edge %s references an unknown node" % index)
        for key, default in (("source_site", "bottom"), ("target_site", "top")):
            if edge.get(key, default) not in SITES:
                errors.append("Edge %s has an unknown connection site" % index)
        if edge.get("label"):
            box = edge.get("label_box")
            if not isinstance(box, list) or len(box) != 4 or not all(number(v) for v in box):
                errors.append("Edge %s needs label_box [x,y,w,h]" % index)
            elif min(box[:2]) < 0 or min(box[2:]) <= 0 or box[0]+box[2] > width or box[1]+box[3] > height:
                errors.append("Edge %s label is outside canvas" % index)
        for point in edge.get("points", []):
            if not isinstance(point, list) or len(point) != 2 or not all(number(v) for v in point):
                errors.append("Edge %s has an invalid route point" % index)
            elif not (0 <= point[0] <= width and 0 <= point[1] <= height):
                errors.append("Edge %s route is outside canvas" % index)
    start = plan.get("start")
    if start is not None:
        if start not in ids:
            errors.append("Start references an unknown node")
        else:
            reached = {start}
            while True:
                extra = {e.get("target") for e in plan.get("edges", []) if e.get("source") in reached}
                if extra <= reached:
                    break
                reached |= extra
            if set(ids) - reached:
                errors.append("Unreachable nodes: " + ", ".join(sorted(set(ids)-reached)))
    return errors


def site(node, side):
    x, y, w, h = (node[k] for k in ("x", "y", "w", "h"))
    return {"top": (x+w/2, y), "bottom": (x+w/2, y+h),
            "left": (x, y+h/2), "right": (x+w, y+h/2)}[side]


def shape(canvas, sid, name, box, text=None, geometry="rect", font_size=10, connector=None):
    wsp = el(canvas, "wps:wsp")
    el(wsp, "wps:cNvPr", id=sid, name=name)
    nv = el(wsp, "wps:cNvCnPr" if connector else "wps:cNvSpPr")
    if connector:
        for tag, endpoint in zip(("a:stCxn", "a:endCxn"), connector):
            if endpoint:
                el(nv, tag, id=endpoint[0], idx=endpoint[1])
    sp = el(wsp, "wps:spPr")
    x, y, w, h = box
    xfrm = el(sp, "a:xfrm")
    if w < 0:
        xfrm.set("flipH", "1")
    if h < 0:
        xfrm.set("flipV", "1")
    el(xfrm, "a:off", x=emu(min(x, x+w)), y=emu(min(y, y+h)))
    el(xfrm, "a:ext", cx=emu(abs(w)), cy=emu(abs(h)))
    geom = el(sp, "a:prstGeom", prst=geometry)
    el(geom, "a:avLst")
    el(sp, "a:noFill") if connector else el(el(sp, "a:solidFill"), "a:srgbClr", val="FFFFFF")
    line = el(sp, "a:ln", w="12700")
    el(el(line, "a:solidFill"), "a:srgbClr", val="000000")
    if connector:
        el(line, "a:tailEnd", type="triangle" if connector[1] else "none")
    elif geometry == "rect" and name.startswith("label:"):
        line.remove(line[0])
        el(line, "a:noFill")
    if text is not None:
        tx = el(el(wsp, "wps:txbx"), "w:txbxContent")
        for line_text in text.split("\n"):
            p = el(tx, "w:p")
            pp = el(p, "w:pPr")
            el(pp, "w:jc", **{"w:val": "center"})
            el(pp, "w:spacing", **{"w:before": "0", "w:after": "0"})
            run = el(p, "w:r")
            rp = el(run, "w:rPr")
            el(rp, "w:rFonts", **{"w:ascii": "Arial", "w:hAnsi": "Arial", "w:eastAsia": "宋体"})
            el(rp, "w:sz", **{"w:val": str(round(font_size * 2))})
            el(rp, "w:color", **{"w:val": "000000"})
            el(run, "w:t").text = line_text
    bp = el(wsp, "wps:bodyPr", anchor="ctr", wrap="square", lIns="25400", rIns="25400", tIns="12700", bIns="12700")
    el(bp, "a:noAutofit")
    return wsp


def add_diagram(doc, plan, drawing_id=None):
    errors = validate_plan(plan)
    if errors:
        raise ValueError("; ".join(errors))
    if drawing_id is None:
        tags = {"{%s}docPr" % NS["wp"], "{%s}cNvPr" % NS["wps"]}
        drawing_id = max([int(n.get("id", "0")) for n in doc._element.iter() if n.tag in tags]+[0])+1
    width, height = plan.get("width", 400), plan.get("height", 500)
    section = doc.sections[-1]
    max_width = (section.page_width-section.left_margin-section.right_margin)/12700
    max_height = (section.page_height-section.top_margin-section.bottom_margin)/12700 - 30
    scale = min(1, max_width/width, max_height/height)
    p = doc.add_paragraph()
    p.paragraph_format.keep_with_next = bool(plan.get("caption"))
    p.paragraph_format.line_spacing = 1
    p.paragraph_format.space_after = 0
    drawing = el(p.add_run()._r, "w:drawing")
    inline = el(drawing, "wp:inline", distT="0", distB="0", distL="0", distR="0")
    el(inline, "wp:extent", cx=emu(width*scale), cy=emu(height*scale))
    el(inline, "wp:docPr", id=drawing_id, name=plan.get("name", "Editable diagram"))
    frame = el(inline, "wp:cNvGraphicFramePr")
    el(frame, "a:graphicFrameLocks", noChangeAspect="1")
    gd = el(el(inline, "a:graphic"), "a:graphicData", uri=NS["wpc"])
    canvas = el(gd, "wpc:wpc")
    el(el(el(canvas, "wpc:bg"), "a:solidFill"), "a:srgbClr", val="FFFFFF")
    el(canvas, "wpc:whole")
    nodes = {n["id"]: n for n in plan["nodes"]}
    ids = {name: drawing_id+index for index, name in enumerate(nodes, 1)}
    sid = drawing_id+len(ids)+1
    # Nodes precede connectors so Word can resolve the connection references.
    for name, n in nodes.items():
        shape(canvas, ids[name], name, [n[k]*scale for k in ("x", "y", "w", "h")],
              n["text"], GEOMETRY[n.get("kind", "process")], plan.get("font_size", 10)*scale)
    for e in plan.get("edges", []):
        ss, ts = e.get("source_site", "bottom"), e.get("target_site", "top")
        points = [site(nodes[e["source"]], ss), *e.get("points", []), site(nodes[e["target"]], ts)]
        for index, (a, b) in enumerate(zip(points, points[1:])):
            begin = (ids[e["source"]], SITES[ss]) if index == 0 else None
            end = (ids[e["target"]], SITES[ts]) if index == len(points)-2 else None
            shape(canvas, sid, "%s -> %s:%s" % (e["source"], e["target"], index),
                  [a[0]*scale, a[1]*scale, (b[0]-a[0])*scale, (b[1]-a[1])*scale],
                  geometry="straightConnector1", connector=(begin, end))
            sid += 1
        if e.get("label"):
            shape(canvas, sid, "label:%s -> %s" % (e["source"], e["target"]),
                  [v*scale for v in e["label_box"]], e["label"], font_size=plan.get("font_size", 10)*scale)
            sid += 1
    if plan.get("caption"):
        doc.add_paragraph(plan["caption"])
    return p


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("-i", "--input", type=Path, required=True)
    parser.add_argument("-o", "--output", type=Path, required=True)
    args = parser.parse_args(argv)
    plan = json.loads(args.input.read_text(encoding="utf-8-sig"))
    doc = Document()
    doc.sections[0].left_margin = doc.sections[0].right_margin = Inches(.8)
    add_diagram(doc, plan)
    args.output.parent.mkdir(parents=True, exist_ok=True)
    doc.save(args.output)
    print("WORD_DIAGRAM: nodes=%s edges=%s output=%s" % (len(plan["nodes"]), len(plan.get("edges", [])), args.output))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
