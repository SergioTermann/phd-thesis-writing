"""Copy selected paragraph and text formatting. Requires python-docx 1.2."""
import argparse
from copy import deepcopy
from pathlib import Path
from zipfile import ZipFile

from docx import Document
from docx.oxml.ns import qn
from lxml import etree

SAMPLE = Path(__file__).resolve().parents[1] / "assets/beihang/thesis-example.docx"
PART = "word/document.xml"


def inspect(doc):
    for i, p in enumerate(doc.paragraphs, 1):
        print(i, p.style.name, p.text[:55].replace("\n", " "), sep="\t")


def ordinary(run):
    return run.text.strip() and not run._r.xpath(
        "./w:rPr/w:rStyle|./w:rPr/w:vertAlign|./w:object|./w:drawing|./w:fldChar|./w:instrText"
    )


def properties(p):
    chain = []
    style = p.style
    while style is not None and style.element not in chain:
        chain.append(style.element)
        style = style.base_style
    chain.reverse()
    para, text = {}, {}
    for node in chain + [p._p]:
        for key in ("spacing", "ind", "jc", "snapToGrid", "outlineLvl"):
            val = node.find("w:pPr/w:" + key, node.nsmap)
            if val is not None:
                para[key] = val
    sample = max((r for r in p.runs if ordinary(r)), key=lambda r: len(r.text.strip()), default=None)
    if sample is None:
        raise ValueError("Choose a sample paragraph with ordinary text")
    for node in chain + [sample._r]:
        for key in ("rFonts", "sz", "szCs", "b", "bCs"):
            val = node.find("w:rPr/w:" + key, node.nsmap)
            if val is None:
                continue
            if key == "rFonts":
                fonts = text.setdefault(key, deepcopy(val))
                for attr, value in val.attrib.items():
                    fonts.set(attr, value)
                for attr in ("ascii", "hAnsi", "eastAsia", "cs"):
                    if fonts.get(qn("w:" + attr)):
                        theme = attr + "Theme" if attr != "cs" else "cstheme"
                        fonts.attrib.pop(qn("w:" + theme), None)
            else:
                text[key] = val
    return para, text


def apply(p, props, heading, appearance_only=False):
    para, text = props
    pp = p._p.get_or_add_pPr()
    for key, source in para.items():
        if key == "outlineLvl":
            if not heading or appearance_only or source.get(qn("w:val")) not in "012345678":
                continue
            old = pp.find(qn("w:outlineLvl"))
            if old is not None:
                pp.replace(old, deepcopy(source))
            else:
                pp.insert_element_before(deepcopy(source), "w:divId", "w:cnfStyle", "w:rPr", "w:sectPr", "w:pPrChange")
            continue
        if key == "ind" and pp.find(qn("w:numPr")) is not None:
            continue
        dest = pp.find(qn("w:" + key))
        if dest is None:
            if key == "snapToGrid":
                pp.insert_element_before(deepcopy(source), "w:spacing", "w:ind", "w:jc",
                                         "w:outlineLvl", "w:rPr", "w:sectPr", "w:pPrChange")
                continue
            dest = getattr(pp, "get_or_add_" + key)()
        pp.replace(dest, deepcopy(source))
    for run in p.runs:
        if not ordinary(run):
            continue
        rp = run._r.get_or_add_rPr()
        for key, source in text.items():
            if key in ("b", "bCs") and not heading:
                continue
            if key == "szCs":
                dest = rp.find(qn("w:szCs"))
                if dest is None:
                    rp.insert_element_before(deepcopy(source), "w:highlight", "w:u", "w:vertAlign",
                                             "w:lang", "w:rPrChange")
                    continue
            else:
                dest = getattr(rp, "get_or_add_" + key)()
            rp.replace(dest, deepcopy(source))


def main():
    cli = argparse.ArgumentParser(description=__doc__)
    cli.add_argument("source", type=Path)
    cli.add_argument("--template", type=Path, default=SAMPLE)
    cli.add_argument("--output", type=Path)
    cli.add_argument("--map", action="append", default=[], metavar="START-END=SAMPLE")
    cli.add_argument("--heading", action="append", default=[], metavar="START-END=SAMPLE")
    cli.add_argument("--appearance-only", action="store_true", help="Keep existing outline levels")
    args = cli.parse_args()
    doc = Document(args.source)
    if not args.output and not (args.map or args.heading):
        inspect(doc)
        return
    if not args.output or not (args.map or args.heading):
        cli.error("Supply --output and at least one --map or --heading")
    template = Document(args.template).paragraphs
    paragraphs = doc.paragraphs
    selected = set()
    for heading, mappings in ((False, args.map), (True, args.heading)):
        for item in mappings:
            span, donor = item.split("=")
            first, last = map(int, span.split("-"))
            if not (1 <= first <= last <= len(paragraphs) and 1 <= int(donor) <= len(template)):
                cli.error("Paragraph outside document: " + item)
            props = properties(template[int(donor)-1])
            if heading and not args.appearance_only and "outlineLvl" not in props[0]:
                print("Warning: sample lacks outline level, check heading manually:", item)
            for i in range(first, last+1):
                if i in selected:
                    cli.error("Overlapping ranges: " + str(i))
                selected.add(i)
                apply(paragraphs[i-1], props, heading, args.appearance_only)
    xml = etree.tostring(doc._element, encoding="UTF-8", xml_declaration=True, standalone=True)
    with ZipFile(args.source) as src, ZipFile(args.output, "x") as dst:
        for entry in src.infolist():
            dst.writestr(entry, xml if entry.filename == PART else src.read(entry))
    print("Processed", len(selected), "paragraphs:", args.output)


if __name__ == "__main__":
    main()
