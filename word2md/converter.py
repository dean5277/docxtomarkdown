from __future__ import annotations

from collections import defaultdict
from pathlib import Path
from typing import Dict, Optional
import re
import xml.etree.ElementTree as ET
import zipfile


NS = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
}


def convert_docx_to_markdown(
    input_path: str | Path,
    output_path: str | Path | None = None,
    media_dir: str | Path | None = None,
) -> Path:
    """Convert a .docx file into markdown and return output markdown path."""
    src = Path(input_path)
    if not src.exists():
        raise FileNotFoundError(f"Input file not found: {src}")
    if src.suffix.lower() != ".docx":
        raise ValueError("Only .docx files are supported.")

    dst = Path(output_path) if output_path else src.with_suffix(".md")
    dst.parent.mkdir(parents=True, exist_ok=True)

    with zipfile.ZipFile(src, "r") as zf:
        document_xml = _read_xml(zf, "word/document.xml")
        rels = _read_relationships(zf)
        numbering = _read_numbering(zf)

        markdown = _document_to_markdown(document_xml, rels, numbering, zf, media_dir)

    dst.write_text(markdown.strip() + "\n", encoding="utf-8")
    return dst


def _read_xml(zf: zipfile.ZipFile, member: str) -> ET.Element:
    try:
        with zf.open(member) as fh:
            return ET.parse(fh).getroot()
    except KeyError as exc:
        raise ValueError(f"Invalid .docx file: missing {member}") from exc


def _read_relationships(zf: zipfile.ZipFile) -> Dict[str, str]:
    rels: Dict[str, str] = {}
    rels_path = "word/_rels/document.xml.rels"
    try:
        with zf.open(rels_path) as fh:
            root = ET.parse(fh).getroot()
    except KeyError:
        return rels

    for rel in root.findall("{http://schemas.openxmlformats.org/package/2006/relationships}Relationship"):
        rid = rel.get("Id")
        target = rel.get("Target")
        if rid and target:
            rels[rid] = target
    return rels


def _read_numbering(zf: zipfile.ZipFile) -> Dict[str, Dict[str, str]]:
    """Return mapping numId -> ilvl -> numFmt."""
    result: Dict[str, Dict[str, str]] = {}
    path = "word/numbering.xml"
    try:
        with zf.open(path) as fh:
            root = ET.parse(fh).getroot()
    except KeyError:
        return result

    abstract_map: Dict[str, Dict[str, str]] = {}
    for abstract in root.findall("w:abstractNum", NS):
        abstract_id = abstract.get(f"{{{NS['w']}}}abstractNumId")
        if not abstract_id:
            continue
        levels: Dict[str, str] = {}
        for lvl in abstract.findall("w:lvl", NS):
            ilvl = lvl.get(f"{{{NS['w']}}}ilvl", "0")
            fmt_node = lvl.find("w:numFmt", NS)
            levels[ilvl] = fmt_node.get(f"{{{NS['w']}}}val", "bullet") if fmt_node is not None else "bullet"
        abstract_map[abstract_id] = levels

    num_to_abstract: Dict[str, str] = {}
    for num in root.findall("w:num", NS):
        num_id = num.get(f"{{{NS['w']}}}numId")
        abstract_ref = num.find("w:abstractNumId", NS)
        if num_id and abstract_ref is not None:
            abstract_id = abstract_ref.get(f"{{{NS['w']}}}val")
            if abstract_id:
                num_to_abstract[num_id] = abstract_id

    for num_id, abstract_id in num_to_abstract.items():
        result[num_id] = abstract_map.get(abstract_id, {"0": "bullet"})

    return result


def _document_to_markdown(
    root: ET.Element,
    rels: Dict[str, str],
    numbering: Dict[str, Dict[str, str]],
    zf: zipfile.ZipFile,
    media_dir: str | Path | None,
) -> str:
    body = root.find("w:body", NS)
    if body is None:
        return ""

    lines: list[str] = []
    counters: defaultdict[tuple[str, str], int] = defaultdict(int)

    for child in body:
        tag = child.tag.split("}")[-1]
        if tag == "p":
            paragraph = _paragraph_to_markdown(child, rels, numbering, counters, zf, media_dir)
            if paragraph:
                lines.extend(paragraph)
        elif tag == "tbl":
            lines.extend(_table_to_markdown(child))

    return _cleanup_markdown("\n".join(lines))


def _paragraph_to_markdown(
    p: ET.Element,
    rels: Dict[str, str],
    numbering: Dict[str, Dict[str, str]],
    counters: defaultdict[tuple[str, str], int],
    zf: zipfile.ZipFile,
    media_dir: str | Path | None,
) -> list[str]:
    text = _extract_text(p, rels, zf, media_dir)
    if not text.strip():
        return [""]

    style = p.find("w:pPr/w:pStyle", NS)
    if style is not None:
        style_val = style.get(f"{{{NS['w']}}}val", "")
        match = re.match(r"Heading([1-6])", style_val)
        if match:
            level = int(match.group(1))
            return [f"{'#' * level} {text.strip()}", ""]

    num_id, ilvl = _list_info(p)
    if num_id is not None:
        fmt = numbering.get(num_id, {}).get(ilvl, "bullet")
        indent = "  " * int(ilvl)
        if fmt in {"decimal", "upperRoman", "lowerRoman", "upperLetter", "lowerLetter"}:
            key = (num_id, ilvl)
            counters[key] += 1
            marker = f"{counters[key]}."
        else:
            marker = "-"
        return [f"{indent}{marker} {text.strip()}"]

    return [text.strip(), ""]


def _list_info(p: ET.Element) -> tuple[Optional[str], str]:
    num_pr = p.find("w:pPr/w:numPr", NS)
    if num_pr is None:
        return None, "0"
    num_id_node = num_pr.find("w:numId", NS)
    ilvl_node = num_pr.find("w:ilvl", NS)

    num_id = num_id_node.get(f"{{{NS['w']}}}val") if num_id_node is not None else None
    ilvl = ilvl_node.get(f"{{{NS['w']}}}val", "0") if ilvl_node is not None else "0"
    return num_id, ilvl


def _extract_text(
    p: ET.Element,
    rels: Dict[str, str],
    zf: zipfile.ZipFile,
    media_dir: str | Path | None,
) -> str:
    parts: list[str] = []

    for child in p:
        local = child.tag.split("}")[-1]
        if local == "r":
            run_text = _extract_run(child, rels, zf, media_dir)
            if run_text:
                parts.append(run_text)
        elif local == "hyperlink":
            rid = child.get(f"{{{NS['r']}}}id")
            link_text = "".join(_extract_run(r, rels, zf, media_dir) for r in child.findall("w:r", NS)).strip()
            if rid and rid in rels and link_text:
                parts.append(f"[{link_text}]({rels[rid]})")
            elif link_text:
                parts.append(link_text)

    return "".join(parts)


def _extract_run(r: ET.Element, rels: Dict[str, str], zf: zipfile.ZipFile, media_dir: str | Path | None) -> str:
    text_nodes = r.findall("w:t", NS)
    text = "".join(node.text or "" for node in text_nodes)

    if r.find("w:tab", NS) is not None:
        text += "\t"
    if r.find("w:br", NS) is not None:
        text += "<br>"

    drawing = r.find("w:drawing", NS)
    if drawing is not None:
        image_md = _extract_image(drawing, rels, zf, media_dir)
        if image_md:
            text += image_md

    if not text:
        return ""

    text = _escape_md(text)
    rpr = r.find("w:rPr", NS)
    if rpr is None:
        return text

    bold = rpr.find("w:b", NS) is not None
    italic = rpr.find("w:i", NS) is not None
    if bold and italic:
        return f"***{text}***"
    if bold:
        return f"**{text}**"
    if italic:
        return f"*{text}*"
    return text


def _extract_image(drawing: ET.Element, rels: Dict[str, str], zf: zipfile.ZipFile, media_dir: str | Path | None) -> str:
    blip = drawing.find(".//a:blip", NS)
    if blip is None:
        return ""
    rid = blip.get(f"{{{NS['r']}}}embed")
    if not rid or rid not in rels:
        return ""

    target = rels[rid].lstrip("/")
    source = f"word/{target}" if not target.startswith("word/") else target
    filename = Path(source).name

    if media_dir:
        media_path = Path(media_dir)
        media_path.mkdir(parents=True, exist_ok=True)
        out_file = media_path / filename
        try:
            with zf.open(source) as src_fh:
                out_file.write_bytes(src_fh.read())
            return f"![{filename}]({out_file.as_posix()})"
        except KeyError:
            return f"![{filename}]()"

    return f"![{filename}]()"


def _table_to_markdown(tbl: ET.Element) -> list[str]:
    rows: list[list[str]] = []
    for tr in tbl.findall("w:tr", NS):
        row: list[str] = []
        for tc in tr.findall("w:tc", NS):
            cell_parts = []
            for p in tc.findall("w:p", NS):
                cell_parts.append(_extract_text(p, {}, None, None).strip())
            row.append(" ".join(part for part in cell_parts if part).strip())
        if any(cell for cell in row):
            rows.append(row)

    if not rows:
        return []

    width = max(len(r) for r in rows)
    normalized = [r + [""] * (width - len(r)) for r in rows]

    lines = [f"| {' | '.join(normalized[0])} |", f"| {' | '.join(['---'] * width)} |"]
    for row in normalized[1:]:
        lines.append(f"| {' | '.join(row)} |")
    lines.append("")
    return lines


def _escape_md(text: str) -> str:
    return text.replace("|", "\\|")


def _cleanup_markdown(content: str) -> str:
    lines = content.splitlines()
    cleaned: list[str] = []
    blank = False
    for line in lines:
        current_blank = not line.strip()
        if current_blank and blank:
            continue
        cleaned.append(line.rstrip())
        blank = current_blank
    return "\n".join(cleaned).strip()

