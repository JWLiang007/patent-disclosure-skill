#!/usr/bin/env python
"""Inspect mathematical markup and native canvases in the delivered DOCX.

Compare with explicitly delimited math in Markdown; list possible uncovered
symbols for editorial review. Follow this structural check with visual review
and, when requested, edit/save/reopen in Word.
"""
from __future__ import annotations

import argparse
import json
import re
from pathlib import Path
from zipfile import ZipFile

from lxml import etree as ET

from latex_delimiters import _blank_spans, _fence_spans, find_bare_paren_latex
from word_native_diagram import NS

M = "http://schemas.openxmlformats.org/officeDocument/2006/math"


def math_inventory(markdown):
    text = _blank_spans(markdown, _fence_spans(markdown))
    text = re.sub(r"<!--.*?-->", lambda m: " "*len(m[0]), text, flags=re.S)
    text = re.sub(r"\x60[^\x60\n]*\x60|!\[[^\]]*\]\([^)]*\)|\]\([^)]*\)", lambda m: " "*len(m[0]), text)
    inventory = []
    for kind, pattern in (
        ("display", r"(?<!\$)\$\$(.+?)\$\$|\\\[(.+?)\\\]"),
        ("inline", r"(?<![\\$])\$(?!\$)([^\n$]+?)\$(?!\$)|\\\((.+?)\\\)"),
    ):
        spans = []
        for match in re.finditer(pattern, text, re.S if kind == "display" else 0):
            inventory.append({"kind": kind, "line": markdown.count("\n", 0, match.start())+1,
                              "latex": next(g for g in match.groups() if g is not None)})
            spans.append(match.span())
        text = _blank_spans(text, spans)
    return sorted(inventory, key=lambda i: i["line"]), text


def audit(docx_path, markdown=None, symbols=(), expected_math=None, native_diagrams=None):
    with ZipFile(docx_path) as z:
        root = ET.fromstring(z.read("word/document.xml"), parser=ET.XMLParser(resolve_entities=False, no_network=True))
    math_count = len(list(root.iter("{%s}oMath" % M)))
    canvases = len(list(root.iter("{%s}wpc" % NS["wpc"])))
    report = {"omml_equations": math_count, "native_canvases": canvases,
              "pictures": len(root.xpath('.//*[local-name()="blip"]')),
              "errors": [], "review": []}
    if markdown is not None:
        inventory, plain = math_inventory(markdown)
        report["math_inventory"] = inventory
        report["markdown_equations"] = len(inventory)
        if expected_math is None:
            expected_math = len(inventory)
        for hit in find_bare_paren_latex(markdown):
            report["review"].append({"line": hit.line, "text": hit.snippet, "reason": "LaTeX in ordinary parentheses"})
        pattern = r"\\[A-Za-z]+|[≤≥∑∏∇∂∞α-ωΑ-Ω]|(?<![A-Za-z0-9_])[A-Za-z][_^](?:\{[^}\n]+\}|[A-Za-z0-9]+)"
        for symbol in symbols:
            value = symbol.get("symbol", "") if isinstance(symbol, dict) else symbol
            if isinstance(symbol, dict) and not symbol.get("meaning_zh"):
                report["review"].append({"symbol": value, "reason": "Add the symbol meaning"})
            if value:
                pattern += r"|(?<![A-Za-z0-9_])"+re.escape(value)+r"(?![A-Za-z0-9_])"
        for hit in re.finditer(pattern, plain):
            report["review"].append({"line": markdown.count("\n", 0, hit.start())+1,
                                      "text": hit[0], "reason": "Possible mathematical text outside delimiters"})
    if expected_math is not None and math_count != expected_math:
        report["errors"].append("Expected %s editable equations; found %s" % (expected_math, math_count))
    if native_diagrams is not None and canvases != native_diagrams:
        report["errors"].append("Expected %s native canvases; found %s" % (native_diagrams, canvases))
    report["structural_ok"] = not report["errors"]
    return report


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--docx", type=Path, required=True)
    parser.add_argument("--markdown", type=Path)
    parser.add_argument("--formula-plan", type=Path)
    parser.add_argument("--expected-math", type=int)
    parser.add_argument("--native-diagrams", type=int)
    parser.add_argument("--report", type=Path)
    args = parser.parse_args(argv)
    symbols = []
    if args.formula_plan:
        text = args.formula_plan.read_text(encoding="utf-8-sig")
        if args.formula_plan.suffix.lower() == ".json":
            plan = json.loads(text)
        else:
            import yaml
            plan = yaml.safe_load(text)
        symbols = plan.get("symbols", [])
    report = audit(args.docx, args.markdown.read_text(encoding="utf-8-sig") if args.markdown else None,
                   symbols, args.expected_math, args.native_diagrams)
    if args.report:
        args.report.parent.mkdir(parents=True, exist_ok=True)
        args.report.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    print("DOCX_CHECK: " + json.dumps(report, ensure_ascii=False))
    return 0 if report["structural_ok"] else 1


if __name__ == "__main__":
    raise SystemExit(main())
