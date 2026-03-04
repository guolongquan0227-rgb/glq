"""DOCX formatting with only Python standard library."""
from __future__ import annotations

import re
import xml.etree.ElementTree as ET
import zipfile
from dataclasses import dataclass
from pathlib import Path
from tempfile import TemporaryDirectory
from typing import Optional

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NS = {"w": W_NS}


@dataclass
class FormatRules:
    font_name: Optional[str] = None
    font_size_pt: Optional[float] = None
    line_spacing: Optional[float] = None
    first_line_indent_chars: Optional[float] = None
    paragraph_alignment: Optional[str] = None
    margin_top_cm: Optional[float] = None
    margin_bottom_cm: Optional[float] = None
    margin_left_cm: Optional[float] = None
    margin_right_cm: Optional[float] = None


def _extract_float(pattern: str, text: str) -> Optional[float]:
    m = re.search(pattern, text, flags=re.IGNORECASE)
    return float(m.group(1)) if m else None


def _extract_font_name(text: str) -> Optional[str]:
    for pattern in [r"字体[：:]\s*([\u4e00-\u9fa5A-Za-z0-9\- ]+)", r"font\s*name[：:]\s*([A-Za-z0-9\- ]+)"]:
        m = re.search(pattern, text, flags=re.IGNORECASE)
        if m:
            return m.group(1).strip()
    return None


def _extract_alignment(text: str) -> Optional[str]:
    if re.search(r"两端对齐|justif", text, flags=re.IGNORECASE):
        return "both"
    if re.search(r"居中|center", text, flags=re.IGNORECASE):
        return "center"
    if re.search(r"右对齐|right", text, flags=re.IGNORECASE):
        return "right"
    if re.search(r"左对齐|left", text, flags=re.IGNORECASE):
        return "left"
    return None


def _docx_text(docx_path: Path) -> str:
    with zipfile.ZipFile(docx_path, "r") as zf:
        xml = zf.read("word/document.xml")
    root = ET.fromstring(xml)
    texts = [t.text or "" for t in root.findall(".//w:t", NS)]
    return "\n".join(filter(None, (s.strip() for s in texts)))


def parse_rules(requirement_docx: Path) -> FormatRules:
    text = _docx_text(requirement_docx)
    return FormatRules(
        font_name=_extract_font_name(text),
        font_size_pt=(_extract_float(r"(?:字号|font\s*size)[：:]\s*([0-9]+(?:\.[0-9]+)?)\s*(?:磅|pt)?", text)),
        line_spacing=_extract_float(r"(?:行距|line\s*spacing)[：:]\s*([0-9]+(?:\.[0-9]+)?)\s*(?:倍|x)?", text),
        first_line_indent_chars=_extract_float(r"(?:首行缩进|first\s*line\s*indent)[：:]\s*([0-9]+(?:\.[0-9]+)?)\s*(?:字符|char)?", text),
        paragraph_alignment=_extract_alignment(text),
        margin_top_cm=_extract_float(r"(?:上边距|top\s*margin)[：:]\s*([0-9]+(?:\.[0-9]+)?)\s*cm", text),
        margin_bottom_cm=_extract_float(r"(?:下边距|bottom\s*margin)[：:]\s*([0-9]+(?:\.[0-9]+)?)\s*cm", text),
        margin_left_cm=_extract_float(r"(?:左边距|left\s*margin)[：:]\s*([0-9]+(?:\.[0-9]+)?)\s*cm", text),
        margin_right_cm=_extract_float(r"(?:右边距|right\s*margin)[：:]\s*([0-9]+(?:\.[0-9]+)?)\s*cm", text),
    )


def _twips_from_cm(cm: float) -> str:
    return str(int(round(cm * 567)))


def _half_points_from_pt(pt: float) -> str:
    return str(int(round(pt * 2)))


def apply_rules(input_docx: Path, output_docx: Path, rules: FormatRules) -> None:
    ET.register_namespace("w", W_NS)

    with TemporaryDirectory() as td:
        tdp = Path(td)
        with zipfile.ZipFile(input_docx, "r") as zin:
            zin.extractall(tdp)

        doc_xml = tdp / "word" / "document.xml"
        styles_xml = tdp / "word" / "styles.xml"

        doc_root = ET.parse(doc_xml).getroot()

        for p in doc_root.findall(".//w:p", NS):
            pPr = p.find("w:pPr", NS)
            if pPr is None:
                pPr = ET.SubElement(p, f"{{{W_NS}}}pPr")

            if rules.paragraph_alignment:
                jc = pPr.find("w:jc", NS)
                if jc is None:
                    jc = ET.SubElement(pPr, f"{{{W_NS}}}jc")
                jc.set(f"{{{W_NS}}}val", rules.paragraph_alignment)

            if rules.line_spacing is not None:
                spacing = pPr.find("w:spacing", NS)
                if spacing is None:
                    spacing = ET.SubElement(pPr, f"{{{W_NS}}}spacing")
                spacing.set(f"{{{W_NS}}}lineRule", "auto")
                spacing.set(f"{{{W_NS}}}line", str(int(round(rules.line_spacing * 240))))

            if rules.first_line_indent_chars is not None:
                ind = pPr.find("w:ind", NS)
                if ind is None:
                    ind = ET.SubElement(pPr, f"{{{W_NS}}}ind")
                ind.set(f"{{{W_NS}}}firstLineChars", str(int(round(rules.first_line_indent_chars * 100))))

        for sectPr in doc_root.findall(".//w:sectPr", NS):
            pgMar = sectPr.find("w:pgMar", NS)
            if pgMar is None:
                pgMar = ET.SubElement(sectPr, f"{{{W_NS}}}pgMar")
            if rules.margin_top_cm is not None:
                pgMar.set(f"{{{W_NS}}}top", _twips_from_cm(rules.margin_top_cm))
            if rules.margin_bottom_cm is not None:
                pgMar.set(f"{{{W_NS}}}bottom", _twips_from_cm(rules.margin_bottom_cm))
            if rules.margin_left_cm is not None:
                pgMar.set(f"{{{W_NS}}}left", _twips_from_cm(rules.margin_left_cm))
            if rules.margin_right_cm is not None:
                pgMar.set(f"{{{W_NS}}}right", _twips_from_cm(rules.margin_right_cm))

        ET.ElementTree(doc_root).write(doc_xml, encoding="utf-8", xml_declaration=True)

        if styles_xml.exists() and (rules.font_name or rules.font_size_pt is not None):
            styles_root = ET.parse(styles_xml).getroot()
            for rPr in styles_root.findall(".//w:style[@w:styleId='Normal']//w:rPr", NS):
                if rules.font_name:
                    rFonts = rPr.find("w:rFonts", NS)
                    if rFonts is None:
                        rFonts = ET.SubElement(rPr, f"{{{W_NS}}}rFonts")
                    for attr in ["ascii", "hAnsi", "eastAsia", "cs"]:
                        rFonts.set(f"{{{W_NS}}}{attr}", rules.font_name)
                if rules.font_size_pt is not None:
                    sz = rPr.find("w:sz", NS)
                    if sz is None:
                        sz = ET.SubElement(rPr, f"{{{W_NS}}}sz")
                    sz.set(f"{{{W_NS}}}val", _half_points_from_pt(rules.font_size_pt))
            ET.ElementTree(styles_root).write(styles_xml, encoding="utf-8", xml_declaration=True)

        with zipfile.ZipFile(output_docx, "w", zipfile.ZIP_DEFLATED) as zout:
            for path in tdp.rglob("*"):
                if path.is_file():
                    zout.write(path, path.relative_to(tdp))
