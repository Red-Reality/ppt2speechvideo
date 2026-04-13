from __future__ import annotations

import argparse
import copy
import json
import posixpath
import shutil
import tempfile
import zipfile
from pathlib import Path
import xml.etree.ElementTree as ET


NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
}

XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"
REL_ID_ATTR = f"{{{NS['r']}}}id"

for prefix, uri in NS.items():
    ET.register_namespace(prefix, uri)


def qn(prefix: str, tag: str) -> str:
    return f"{{{NS[prefix]}}}{tag}"


def read_xml(zf: zipfile.ZipFile, path: str) -> ET.Element:
    return ET.fromstring(zf.read(path))


def looks_like_gibberish(text: str) -> bool:
    stripped = text.strip()
    if not stripped:
        return True
    if len(stripped) > 80 and all(ch.isalnum() for ch in stripped):
        return True
    return False


def collect_slide_texts(slide_root: ET.Element) -> list[str]:
    texts: list[str] = []
    for node in slide_root.findall(".//a:t", NS):
        value = (node.text or "").strip()
        if value:
            texts.append(value)
    return texts


def pick_title(texts: list[str], fallback: str) -> str:
    for candidate in texts:
        if looks_like_gibberish(candidate):
            continue
        return candidate
    return fallback


def resolve_target(base_path: str, target: str) -> str:
    if target.startswith("/"):
        return target.lstrip("/")
    return posixpath.normpath(posixpath.join(posixpath.dirname(base_path), target))


def resolve_rel_target(rels_path: str, target: str) -> str:
    rels_dir = posixpath.dirname(rels_path)
    owner_dir = posixpath.dirname(rels_dir)
    rels_name = posixpath.basename(rels_path)
    owner_name = rels_name[:-5] if rels_name.endswith(".rels") else rels_name
    owner_part_path = posixpath.join(owner_dir, owner_name)
    return resolve_target(owner_part_path, target)


def find_notes_xml_path(zf: zipfile.ZipFile, slide_xml_path: str) -> str | None:
    rels_path = posixpath.join(
        posixpath.dirname(slide_xml_path),
        "_rels",
        f"{posixpath.basename(slide_xml_path)}.rels",
    )
    if rels_path not in zf.namelist():
        return None
    rels_root = read_xml(zf, rels_path)
    for rel in rels_root.findall(".//{*}Relationship"):
        rel_type = rel.get("Type", "")
        if rel_type.endswith("/notesSlide"):
            return resolve_rel_target(rels_path, rel.get("Target", ""))
    return None


def extract_note_text_and_path(zf: zipfile.ZipFile, slide_xml_path: str) -> tuple[str, str | None]:
    notes_xml_path = find_notes_xml_path(zf, slide_xml_path)
    if not notes_xml_path or notes_xml_path not in zf.namelist():
        return "", None
    notes_root = read_xml(zf, notes_xml_path)
    for shape in notes_root.findall(".//p:sp", NS):
        placeholder = shape.find("./p:nvSpPr/p:nvPr/p:ph", NS)
        if placeholder is not None and placeholder.get("type") == "body":
            texts = []
            for node in shape.findall(".//a:t", NS):
                value = (node.text or "").strip()
                if value:
                    texts.append(value)
            return "".join(texts), notes_xml_path
    return "", notes_xml_path


def load_slides(ppt_path: Path) -> list[dict]:
    with zipfile.ZipFile(ppt_path) as zf:
        presentation_root = read_xml(zf, "ppt/presentation.xml")
        rels_root = read_xml(zf, "ppt/_rels/presentation.xml.rels")
        rel_map = {
            rel.get("Id"): resolve_rel_target("ppt/_rels/presentation.xml.rels", rel.get("Target", ""))
            for rel in rels_root.findall(".//{*}Relationship")
        }
        slides: list[dict] = []
        slide_nodes = presentation_root.findall("./p:sldIdLst/p:sldId", NS)
        for index, slide_node in enumerate(slide_nodes, start=1):
            rel_id = slide_node.get(REL_ID_ATTR)
            slide_xml_path = rel_map[rel_id]
            slide_root = read_xml(zf, slide_xml_path)
            slide_texts = collect_slide_texts(slide_root)
            title = pick_title(slide_texts, f"Slide {index}")
            note_text, notes_xml_path = extract_note_text_and_path(zf, slide_xml_path)
            slides.append(
                {
                    "slide_number": index,
                    "title": title,
                    "slide_texts": slide_texts,
                    "note": note_text,
                    "slide_xml_path": slide_xml_path,
                    "notes_xml_path": notes_xml_path,
                }
            )
        return slides


def build_paragraph(text: str, template_paragraph: ET.Element | None) -> ET.Element:
    paragraph = ET.Element(qn("a", "p"))
    if template_paragraph is not None:
        ppr = template_paragraph.find("./a:pPr", NS)
        end_para = template_paragraph.find("./a:endParaRPr", NS)
        run_rpr = template_paragraph.find("./a:r/a:rPr", NS)
        if ppr is not None:
            paragraph.append(copy.deepcopy(ppr))
        run = ET.SubElement(paragraph, qn("a", "r"))
        if run_rpr is not None:
            run.append(copy.deepcopy(run_rpr))
        else:
            ET.SubElement(run, qn("a", "rPr"), {"lang": "zh-CN", "altLang": "zh-CN"})
        text_node = ET.SubElement(run, qn("a", "t"))
        if text[:1].isspace() or text[-1:].isspace():
            text_node.set(XML_SPACE, "preserve")
        text_node.text = text
        if end_para is not None:
            paragraph.append(copy.deepcopy(end_para))
        return paragraph

    ET.SubElement(paragraph, qn("a", "pPr"), {"algn": "l"})
    run = ET.SubElement(paragraph, qn("a", "r"))
    ET.SubElement(run, qn("a", "rPr"), {"lang": "zh-CN", "altLang": "zh-CN"})
    text_node = ET.SubElement(run, qn("a", "t"))
    if text[:1].isspace() or text[-1:].isspace():
        text_node.set(XML_SPACE, "preserve")
    text_node.text = text
    ET.SubElement(paragraph, qn("a", "endParaRPr"), {"lang": "zh-CN", "altLang": "zh-CN"})
    return paragraph


def replace_note_text(xml_bytes: bytes, new_text: str) -> bytes:
    notes_root = ET.fromstring(xml_bytes)
    for shape in notes_root.findall(".//p:sp", NS):
        placeholder = shape.find("./p:nvSpPr/p:nvPr/p:ph", NS)
        if placeholder is None or placeholder.get("type") != "body":
            continue
        text_body = shape.find("./p:txBody", NS)
        if text_body is None:
            text_body = ET.SubElement(shape, qn("p", "txBody"))
        body_pr = copy.deepcopy(text_body.find("./a:bodyPr", NS)) or ET.Element(qn("a", "bodyPr"))
        lst_style = copy.deepcopy(text_body.find("./a:lstStyle", NS)) or ET.Element(qn("a", "lstStyle"))
        template_paragraph = text_body.find("./a:p", NS)
        for child in list(text_body):
            text_body.remove(child)
        text_body.append(body_pr)
        text_body.append(lst_style)
        lines = [line.strip() for line in new_text.replace("\r\n", "\n").split("\n") if line.strip()]
        if not lines:
            lines = [""]
        for line in lines:
            text_body.append(build_paragraph(line, template_paragraph))
        return ET.tostring(notes_root, encoding="utf-8", xml_declaration=True)
    raise RuntimeError("Could not find notes body placeholder in notes slide.")


def write_json(data: object, output_path: Path) -> None:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    output_path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")


def cmd_extract(args: argparse.Namespace) -> int:
    slides = load_slides(Path(args.input))
    write_json(slides, Path(args.output))
    return 0


def load_rewrite_map(rewrites_path: Path) -> dict[int, str]:
    payload = json.loads(rewrites_path.read_text(encoding="utf-8"))
    if not isinstance(payload, list):
        raise ValueError("Polished notes JSON must be a list.")
    rewrite_map: dict[int, str] = {}
    for item in payload:
        slide_number = int(item["slide_number"])
        text = item.get("polished_note") or item.get("note") or ""
        rewrite_map[slide_number] = text
    return rewrite_map


def cmd_apply(args: argparse.Namespace) -> int:
    input_path = Path(args.input)
    output_path = Path(args.output)
    rewrite_map = load_rewrite_map(Path(args.rewrites))
    slides = load_slides(input_path)
    replacements: dict[str, bytes] = {}
    with zipfile.ZipFile(input_path) as zf:
        for slide in slides:
            notes_xml_path = slide["notes_xml_path"]
            if not notes_xml_path:
                continue
            slide_number = slide["slide_number"]
            new_text = rewrite_map.get(slide_number, slide["note"])
            replacements[notes_xml_path] = replace_note_text(zf.read(notes_xml_path), new_text)

        with tempfile.NamedTemporaryFile(delete=False, suffix=".pptx") as tmp_file:
            temp_path = Path(tmp_file.name)

        try:
            with zipfile.ZipFile(input_path) as zin, zipfile.ZipFile(temp_path, "w") as zout:
                for item in zin.infolist():
                    data = replacements.get(item.filename, zin.read(item.filename))
                    zout.writestr(item, data)
            output_path.parent.mkdir(parents=True, exist_ok=True)
            shutil.move(str(temp_path), str(output_path))
        finally:
            if temp_path.exists():
                temp_path.unlink()
    return 0


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="Extract and update PPT speaker notes.")
    subparsers = parser.add_subparsers(dest="command", required=True)

    extract_parser = subparsers.add_parser("extract", help="Extract slide text and notes into JSON.")
    extract_parser.add_argument("--input", required=True, help="Input PPTX path.")
    extract_parser.add_argument("--output", required=True, help="Output JSON path.")
    extract_parser.set_defaults(func=cmd_extract)

    apply_parser = subparsers.add_parser("apply", help="Apply polished notes to a PPTX copy.")
    apply_parser.add_argument("--input", required=True, help="Input PPTX path.")
    apply_parser.add_argument("--rewrites", required=True, help="Polished notes JSON path.")
    apply_parser.add_argument("--output", required=True, help="Output PPTX path.")
    apply_parser.set_defaults(func=cmd_apply)

    return parser


def main() -> int:
    parser = build_parser()
    args = parser.parse_args()
    return args.func(args)


if __name__ == "__main__":
    raise SystemExit(main())
