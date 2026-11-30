#!/usr/bin/env python
"""Fill explicit DOCX paragraph anchors with Markdown or DOCX body fragments.

The template package is retained; only the main document and resources needed
by inserted content are updated. Fixed paragraphs, styles, sections, headers
and footers retain their original XML. See references/document_delivery.md.
"""
from __future__ import annotations

import argparse
import copy
import io
import json
import posixpath
from pathlib import Path
from zipfile import ZipFile

from lxml import etree as ET

from md_to_docx import convert_md_to_docx
from word_native_diagram import NS

W = NS["w"]
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
REL = "http://schemas.openxmlformats.org/package/2006/relationships"
CT = "http://schemas.openxmlformats.org/package/2006/content-types"


def xml(data):
    return ET.fromstring(data, parser=ET.XMLParser(resolve_entities=False, no_network=True))


def dump(root):
    return ET.tostring(root, encoding="UTF-8", xml_declaration=True, standalone=True)


def package(path):
    with ZipFile(path) as z:
        return {i.filename: z.read(i.filename) for i in z.infolist()}


def paragraph_text(p):
    return "".join(p.itertext()) if p.tag != "{%s}p" % W else "".join(p.xpath(".//w:t/text()", namespaces=NS))


def merge_resources(target, source, nodes, prefix):
    """Import only used image/hyperlink relations plus numbering/style dependencies."""
    relpath = "word/_rels/document.xml.rels"
    target_rels = xml(target.get(relpath, ('<Relationships xmlns="%s"/>' % REL).encode()))
    source_rels = xml(source.get(relpath, ('<Relationships xmlns="%s"/>' % REL).encode()))
    rels = {r.get("Id"): r for r in source_rels}
    used_ids = {r.get("Id") for r in target_rels}
    mapping = {}
    changed_rels = False
    types = xml(target["[Content_Types].xml"])
    source_types = xml(source["[Content_Types].xml"])
    changed_types = False
    for node in nodes:
        for item in node.iter():
            for key, value in list(item.attrib.items()):
                if not key.startswith("{%s}" % R):
                    continue
                if value not in mapping:
                    relation = copy.deepcopy(rels[value])
                    new_id = prefix+value
                    while new_id in used_ids:
                        new_id += "x"
                    used_ids.add(new_id)
                    relation.set("Id", new_id)
                    if relation.get("TargetMode") != "External":
                        kind = relation.get("Type", "").rsplit("/", 1)[-1]
                        if kind != "image":
                            raise ValueError("Body fragment resource requires a dedicated importer: " + kind)
                        src = posixpath.normpath(posixpath.join("word", relation.get("Target")))
                        dst = "word/media/"+prefix+posixpath.basename(src)
                        while dst in target:
                            dst = dst.rsplit("/", 1)[0]+"/x"+dst.rsplit("/", 1)[1]
                        target[dst] = source[src]
                        relation.set("Target", posixpath.relpath(dst, "word"))
                        extension = dst.rsplit(".", 1)[-1]
                        override = next((t for t in source_types if t.get("PartName") == "/"+src), None)
                        default = next((t for t in source_types if t.get("Extension") == extension), None)
                        if override is not None:
                            t = copy.deepcopy(override)
                            t.set("PartName", "/"+dst)
                            types.append(t)
                            changed_types = True
                        elif default is not None and not any(t.get("Extension") == extension for t in types):
                            types.append(copy.deepcopy(default))
                            changed_types = True
                    target_rels.append(relation)
                    changed_rels = True
                    mapping[value] = new_id
                item.set(key, mapping[value])
    # Copy list definitions under fresh ids, keeping existing list numbering intact.
    nums = [n for node in nodes for n in node.iter("{%s}numId" % W) if n.get("{%s}val" % W) != "0"]
    if nums:
        npath = "word/numbering.xml"
        target_num = xml(target.get(npath, ('<w:numbering xmlns:w="%s"/>' % W).encode()))
        source_num = xml(source[npath])
        next_num = max([int(n.get("{%s}numId" % W)) for n in target_num.findall("{%s}num" % W)]+[0])+1
        next_abs = max([int(n.get("{%s}abstractNumId" % W)) for n in target_num.findall("{%s}abstractNum" % W)]+[-1])+1
        num_map = {}
        for num in nums:
            old = num.get("{%s}val" % W)
            if old not in num_map:
                definition = copy.deepcopy(source_num.xpath('./w:num[@w:numId="%s"]' % old, namespaces=NS)[0])
                aid = definition.find("{%s}abstractNumId" % W)
                abstract = copy.deepcopy(source_num.xpath('./w:abstractNum[@w:abstractNumId="%s"]' % aid.get("{%s}val" % W), namespaces=NS)[0])
                abstract.set("{%s}abstractNumId" % W, str(next_abs))
                definition.set("{%s}numId" % W, str(next_num))
                aid.set("{%s}val" % W, str(next_abs))
                first_num = target_num.find("{%s}num" % W)
                target_num.insert(list(target_num).index(first_num) if first_num is not None else len(target_num), abstract)
                target_num.append(definition)
                num_map[old] = str(next_num)
                next_num += 1
                next_abs += 1
            num.set("{%s}val" % W, num_map[old])
        target[npath] = dump(target_num)
        if not any(r.get("Type", "").endswith("/numbering") for r in target_rels):
            ET.SubElement(target_rels, "{%s}Relationship" % REL, Id=prefix+"numbering", Type=R+"/numbering", Target="numbering.xml")
            changed_rels = True
        if not any(t.get("PartName") == "/word/numbering.xml" for t in types):
            ET.SubElement(types, "{%s}Override" % CT, PartName="/word/numbering.xml", ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml")
            changed_types = True
    # Existing template styles win. Add only styles absent from the template.
    spath = "word/styles.xml"
    if spath in target and spath in source:
        styles, incoming = xml(target[spath]), xml(source[spath])
        existing = {s.get("{%s}styleId" % W) for s in styles.findall("{%s}style" % W)}
        available = {s.get("{%s}styleId" % W): s for s in incoming.findall("{%s}style" % W)}
        required = {s.get("{%s}val" % W) for node in nodes for s in node.xpath(".//w:pStyle|.//w:rStyle|.//w:tblStyle", namespaces=NS)}
        if nums:
            required |= {s.get("{%s}val" % W) for s in xml(target["word/numbering.xml"]).xpath(".//w:pStyle|.//w:styleLink|.//w:numStyleLink", namespaces=NS)}
        changed_styles = False
        while required-existing:
            sid = (required-existing).pop()
            existing.add(sid)
            if sid in available:
                style = copy.deepcopy(available[sid])
                required |= {s.get("{%s}val" % W) for s in style.xpath("./w:basedOn|./w:next|./w:link", namespaces=NS)}
                styles.append(style)
                changed_styles = True
        if changed_styles:
            target[spath] = dump(styles)
    if changed_rels:
        target[relpath] = dump(target_rels)
    if changed_types:
        target["[Content_Types].xml"] = dump(types)


def fill_template(template, spec, output, base_dir=None):
    base_dir = Path(base_dir or ".")
    target = package(template)
    original = dict(target)
    root = xml(target["word/document.xml"])
    body = root.find("{%s}body" % W)
    # Resolve every anchor against the original template before inserting content.
    paragraphs = list(body.iter("{%s}p" % W))
    slots = spec.get("slots", [])
    resolved, anchor_ids = [], set()
    for slot in slots:
        anchor = slot["anchor"]
        candidates = [p for p in paragraphs if paragraph_text(p) == anchor["text"]]
        occurrence = anchor.get("occurrence")
        if occurrence is None and len(candidates) != 1:
            raise ValueError("Anchor needs one match or explicit occurrence: " + anchor["text"])
        occurrence = 1 if occurrence is None else occurrence
        if not isinstance(occurrence, int) or occurrence < 1 or occurrence > len(candidates):
            raise ValueError("Anchor occurrence is out of range: " + anchor["text"])
        p = candidates[occurrence-1]
        if id(p) in anchor_ids:
            raise ValueError("Combine content for the same anchor into one slot")
        anchor_ids.add(id(p))
        mode = slot.get("position", "after")
        if mode not in {"before", "after", "replace"}:
            raise ValueError("position must be before, after or replace")
        if mode == "replace" and p.find("{%s}pPr/{%s}sectPr" % (W, W)) is not None:
            raise ValueError("Keep the section anchor and insert before/after it")
        resolved.append((slot, p, mode))
    fixed = {id(p): dump(p) for p in paragraphs if all(p is not anchor or mode != "replace" for _, anchor, mode in resolved)}
    drawing_tags = {"{%s}docPr" % NS["wp"], "{%s}cNvPr" % NS["wps"]}
    drawing_id = max([int(n.get("id", "0")) for n in root.iter() if n.tag in drawing_tags]+[0])+1
    for index, (slot, anchor, mode) in enumerate(resolved, 1):
        if "docx_file" in slot:
            source = package(base_dir/slot["docx_file"])
        else:
            md = (base_dir/slot["markdown_file"]).read_text(encoding="utf-8-sig") if "markdown_file" in slot else slot.get("markdown", "")
            md_base = (base_dir/slot["markdown_file"]).parent if "markdown_file" in slot else base_dir
            doc = convert_md_to_docx(md, md_base)
            stream = io.BytesIO()
            doc.save(stream)
            stream.seek(0)
            source = package(stream)
        nodes = [copy.deepcopy(n) for n in xml(source["word/document.xml"]).find("{%s}body" % W) if n.tag != "{%s}sectPr" % W]
        for node in nodes:
            for section in list(node.iter("{%s}sectPr" % W)):
                section.getparent().remove(section)
            for pr in node.iter("{%s}docPr" % NS["wp"]):
                pr.set("id", str(drawing_id))
                drawing_id += 1
            for canvas in node.iter("{%s}wpc" % NS["wpc"]):
                shape_ids = {}
                for pr in canvas.iter("{%s}cNvPr" % NS["wps"]):
                    shape_ids[pr.get("id")] = str(drawing_id)
                    pr.set("id", str(drawing_id))
                    drawing_id += 1
                for tag in ("stCxn", "endCxn"):
                    for connection in canvas.iter("{%s}%s" % (NS["a"], tag)):
                        connection.set("id", shape_ids[connection.get("id")])
        merge_resources(target, source, nodes, "slot%s_" % index)
        parent = anchor.getparent()
        offset = list(parent).index(anchor)+(mode == "after")
        for node in nodes:
            parent.insert(offset, node)
            offset += 1
        if mode == "replace":
            parent.remove(anchor)
        if parent.tag == "{%s}tc" % W and (not len(parent) or parent[-1].tag != "{%s}p" % W):
            ET.SubElement(parent, "{%s}p" % W)
    for p in paragraphs:
        if id(p) in fixed and dump(p) != fixed[id(p)]:
            raise ValueError("Fixed template paragraph changed")
    target["word/document.xml"] = dump(root)
    output = Path(output)
    if output.resolve() == Path(template).resolve():
        raise ValueError("Choose a separate output path for the filled template")
    output.parent.mkdir(parents=True, exist_ok=True)
    with ZipFile(output, "w") as z:
        for name, data in target.items():
            z.writestr(name, data)
    return {"slots_filled": len(slots), "fixed_paragraphs_preserved": len(fixed),
            "changed_parts": sorted(k for k in target if target[k] != original.get(k)),
            "preserved_parts": sum(target[k] == value for k, value in original.items())}


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--template", type=Path, required=True)
    parser.add_argument("--slots", type=Path, required=True)
    parser.add_argument("-o", "--output", type=Path, required=True)
    parser.add_argument("--report", type=Path)
    args = parser.parse_args(argv)
    report = fill_template(args.template, json.loads(args.slots.read_text(encoding="utf-8-sig")), args.output, args.slots.parent)
    if args.report:
        args.report.parent.mkdir(parents=True, exist_ok=True)
        args.report.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    print("TEMPLATE: " + json.dumps(report, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
