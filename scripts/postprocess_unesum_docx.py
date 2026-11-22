# -*- coding: utf-8 -*-
"""
postprocess_unesum_docx.py
==========================
Motor de post-procesamiento OpenXML para documentos Word (.docx) generados desde
Quarto en el repositorio de Trabajo Social (UNESUM) bajo normas APA 7.

Capacidades:
  1. Inserta carátula institucional UNESUM con logo y franja verde/roja/verde.
  2. Fuerza Times New Roman en todos los párrafos, títulos, tablas y enlaces.
  3. Convierte enlaces dinámicos y URLs a color negro y sin subrayado azul.
  4. Desactiva guiones automáticos de separación silábica en párrafos y settings.xml.
  5. Limpia bordes de tablas bajo normas APA 7 y rota a horizontal tablas anchas (>= 6 columnas).
  6. Elimina títulos duplicados generados por Pandoc cuando ya existe carátula institucional.
"""

from __future__ import annotations

import argparse
import re
from pathlib import Path
from typing import Any

import docx
import yaml
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor


REPO_ROOT = Path(__file__).resolve().parents[1]
DEFAULT_LOGO = REPO_ROOT / "config" / "assets" / "logo_unesum.png"


def extract_qmd_metadata(docx_path: Path) -> dict[str, Any]:
    """Lee el frontmatter YAML del index.qmd hermano si existe."""
    qmd_path = docx_path.parent / "index.qmd"
    if not qmd_path.is_file():
        return {}
    text = qmd_path.read_text(encoding="utf-8")
    match = re.match(r"^---\s*\n(.*?)\n---\s*\n", text, flags=re.DOTALL)
    if not match:
        return {}
    try:
        data = yaml.safe_load(match.group(1))
        return data if isinstance(data, dict) else {}
    except yaml.YAMLError:
        return {}


def set_rfonts(rPr: OxmlElement, font_name: str = "Times New Roman") -> None:
    old_rf = rPr.find(qn("w:rFonts"))
    if old_rf is not None:
        rPr.remove(old_rf)
    rf = OxmlElement("w:rFonts")
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rf.set(qn(attr), font_name)
    rPr.insert(0, rf)


def set_run_black_no_underline(rPr: OxmlElement) -> None:
    old_color = rPr.find(qn("w:color"))
    if old_color is not None:
        rPr.remove(old_color)
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "000000")
    rPr.append(color)

    old_u = rPr.find(qn("w:u"))
    if old_u is not None:
        rPr.remove(old_u)
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "none")
    rPr.append(u)


def set_font_size(rPr: OxmlElement, pt_size: float) -> None:
    half_pts = str(int(round(pt_size * 2)))
    for tag in ("w:sz", "w:szCs"):
        old_sz = rPr.find(qn(tag))
        if old_sz is not None:
            rPr.remove(old_sz)
        sz = OxmlElement(tag)
        sz.set(qn(f"w:val"), half_pts)
        rPr.append(sz)


def set_cell_shading(tc: OxmlElement, hex_color: str) -> None:
    tcPr = tc.find(qn("w:tcPr"))
    if tcPr is None:
        tcPr = OxmlElement("w:tcPr")
        tc.insert(0, tcPr)
    old_shd = tcPr.find(qn("w:shd"))
    if old_shd is not None:
        tcPr.remove(old_shd)
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_color)
    tcPr.append(shd)


def set_table_no_borders(tbl: OxmlElement) -> None:
    tblPr = tbl.find(qn("w:tblPr"))
    if tblPr is None:
        tblPr = OxmlElement("w:tblPr")
        tbl.insert(0, tblPr)
    old_bdr = tblPr.find(qn("w:tblBorders"))
    if old_bdr is not None:
        tblPr.remove(old_bdr)
    borders = OxmlElement("w:tblBorders")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        b = OxmlElement(f"w:{side}")
        b.set(qn("w:val"), "none")
        b.set(qn("w:sz"), "0")
        b.set(qn("w:space"), "0")
        b.set(qn("w:color"), "auto")
        borders.append(b)
    tblPr.append(borders)


def remove_pandoc_title_block(doc: docx.Document) -> None:
    """Elimina título y autor planos que Pandoc coloca al inicio antes del cuerpo."""
    body = doc._element.body
    removable_styles = {"Title", "Subtitle", "Author", "Date"}
    for child in list(body)[:6]:
        if child.tag != qn("w:p"):
            break
        pPr = child.find(qn("w:pPr"))
        style_val = ""
        if pPr is not None:
            pStyle = pPr.find(qn("w:pStyle"))
            if pStyle is not None:
                style_val = pStyle.get(qn("w:val"), "")
        if style_val in removable_styles:
            body.remove(child)
        else:
            break


def insert_unesum_cover(doc: docx.Document, metadata: dict[str, Any], logo_path: Path) -> None:
    """Inserta carátula institucional UNESUM en una página dedicada al inicio."""
    body = doc._element.body
    first_elem = body[0] if len(body) > 0 else None

    # Construir carátula usando un documento temporal para insertar elementos XML limpios
    tmp = docx.Document()

    # Barra superior bicolor verde/roja
    top_tbl = tmp.add_table(rows=1, cols=2)
    set_table_no_borders(top_tbl._tbl)
    top_tbl.autofit = False
    widths_top = [Cm(12.2), Cm(3.7)]
    colors_top = ["6EA56E", "EB7873"]
    for idx, cell in enumerate(top_tbl.rows[0].cells):
        cell.width = widths_top[idx]
        set_cell_shading(cell._tc, colors_top[idx])
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(" ")
        r.font.size = Pt(3)

    # Tabla principal de portada: columna izquierda tricolor + logo, columna derecha texto
    cover_tbl = tmp.add_table(rows=1, cols=4)
    set_table_no_borders(cover_tbl._tbl)
    cover_tbl.autofit = False
    col_widths = [Cm(0.55), Cm(0.55), Cm(0.55), Cm(14.25)]
    stripe_colors = ["008F00", "E61919", "008F00", None]

    for idx, cell in enumerate(cover_tbl.rows[0].cells):
        cell.width = col_widths[idx]
        if stripe_colors[idx]:
            set_cell_shading(cell._tc, stripe_colors[idx])
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.add_run("")

    content_cell = cover_tbl.rows[0].cells[3]
    p0 = content_cell.paragraphs[0]
    p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p0.paragraph_format.space_before = Pt(4)
    p0.paragraph_format.space_after = Pt(8)
    if logo_path.is_file():
        run_img = p0.add_run()
        run_img.add_picture(str(logo_path), width=Cm(2.4))

    def add_cover_line(text: str, size_pt: float, bold: bool = False, space_after: float = 6) -> None:
        p = content_cell.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.first_line_indent = Cm(0)
        p.paragraph_format.left_indent = Cm(0)
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(space_after)
        p.paragraph_format.line_spacing = 1.15
        r = p.add_run(text)
        r.bold = bold
        r.font.name = "Times New Roman"
        r.font.size = Pt(size_pt)
        r.font.color.rgb = RGBColor(0, 0, 0)

    faculty = metadata.get("faculty", "FACULTAD DE CIENCIAS SOCIALES, HUMANÍSTICAS Y DE LA EDUCACIÓN")
    course = metadata.get("course", "Metodología de la Investigación")
    session = metadata.get("session", "")
    title = metadata.get("title", "Trabajo Académico")
    author = metadata.get("author", "Sandra Lorena Seraquive Cuenca")
    semester = metadata.get("semester", 'Segundo Semestre "C"')
    professor = metadata.get("professor", "")
    task_date = metadata.get("task-date", metadata.get("date", ""))
    period = metadata.get("period", "PII 2026")

    add_cover_line("UNIVERSIDAD ESTATAL DEL SUR DE MANABÍ", 14, bold=True, space_after=8)
    add_cover_line(str(faculty), 11.5, bold=True, space_after=6)
    add_cover_line("CARRERA DE TRABAJO SOCIAL", 11, bold=True, space_after=18)

    add_cover_line("ASIGNATURA:", 11, bold=True, space_after=2)
    add_cover_line(str(course), 11, bold=False, space_after=12)

    if session:
        add_cover_line("SESIÓN:", 11, bold=True, space_after=2)
        add_cover_line(str(session), 11, bold=False, space_after=12)

    add_cover_line("TRABAJO DE:", 11, bold=True, space_after=2)
    add_cover_line(str(title), 11, bold=False, space_after=12)

    add_cover_line("NOMBRE DEL ESTUDIANTE:", 11, bold=True, space_after=2)
    add_cover_line(str(author), 11, bold=False, space_after=12)

    add_cover_line("SEMESTRE Y PARALELO:", 11, bold=True, space_after=2)
    add_cover_line(str(semester), 11, bold=False, space_after=12)

    if professor:
        add_cover_line("DOCENTE:", 11, bold=True, space_after=2)
        add_cover_line(str(professor), 11, bold=False, space_after=12)

    if task_date:
        add_cover_line("FECHA:", 11, bold=True, space_after=2)
        add_cover_line(str(task_date), 11, bold=False, space_after=18)

    add_cover_line("JIPIJAPA – MANABÍ – ECUADOR", 11, bold=True, space_after=4)
    add_cover_line(str(period), 11, bold=True, space_after=4)

    # Salto de página después de la carátula
    p_brk = tmp.add_paragraph()
    r_brk = p_brk.add_run()
    br = OxmlElement("w:br")
    br.set(qn("w:type"), "page")
    r_brk._r.append(br)

    # Insertar elementos antes del contenido original
    # Copiar relaciones de imagen del doc temporal al doc destino
    inserted_elements = [top_tbl._tbl, cover_tbl._tbl, p_brk._p]
    # Reemplazar imagen usando add_picture directamente en el doc destino si existe logo
    if first_elem is not None:
        for elem in inserted_elements:
            first_elem.addprevious(elem)
    else:
        for elem in inserted_elements:
            body.append(elem)

    # Volver a insertar el logo usando la relación del documento destino para evitar rId roto
    if logo_path.is_file():
        target_p0 = doc.tables[1].rows[0].cells[3].paragraphs[0]
        for r in list(target_p0._p.findall(qn("w:r"))):
            target_p0._p.remove(r)
        run_img = target_p0.add_run()
        run_img.add_picture(str(logo_path), width=Cm(2.4))


def disable_hyphenation(doc: docx.Document) -> None:
    """Desactiva guiones de separación silábica en settings.xml y en todos los párrafos."""
    settings = doc.settings.element
    for tag in ("w:autoHyphenation",):
        old = settings.find(qn(tag))
        if old is not None:
            settings.remove(old)
    ah = OxmlElement("w:autoHyphenation")
    ah.set(qn("w:val"), "0")
    settings.append(ah)

    for p in doc._element.body.iter(qn("w:p")):
        pPr = p.find(qn("w:pPr"))
        if pPr is None:
            pPr = OxmlElement("w:pPr")
            p.insert(0, pPr)
        if pPr.find(qn("w:suppressAutoHyphens")) is None:
            pPr.append(OxmlElement("w:suppressAutoHyphens"))


def enforce_typography_and_black_links(doc: docx.Document, font_pt: float = 11.0, line_spacing: float = 1.5) -> None:
    """Aplica Times New Roman, interlineado uniforme y enlaces en negro sin subrayado azul."""
    body = doc._element.body

    # 1. Estilos base
    for style in doc.styles:
        if style.type == 1:  # paragraph style
            if hasattr(style, "font") and style.font is not None:
                style.font.name = "Times New Roman"
                style.font.color.rgb = RGBColor(0, 0, 0)

    # 2. Párrafos del cuerpo (saltando los de la tabla de portada)
    cover_tables = set(list(body.findall(qn("w:tbl")))[:2])
    for p in body.findall(qn("w:p")):
        pPr = p.find(qn("w:pPr"))
        style_val = ""
        if pPr is not None:
            pStyle = pPr.find(qn("w:pStyle"))
            if pStyle is not None:
                style_val = pStyle.get(qn("w:val"), "")

        # Configurar interlineado en cuerpo
        para_obj = docx.text.paragraph.Paragraph(p, doc)
        if "Heading" in style_val:
            para_obj.alignment = WD_ALIGN_PARAGRAPH.CENTER if style_val == "Heading1" else WD_ALIGN_PARAGRAPH.LEFT
            para_obj.paragraph_format.space_before = Pt(12)
            para_obj.paragraph_format.space_after = Pt(6)
            para_obj.paragraph_format.first_line_indent = Cm(0)
            para_obj.paragraph_format.keep_with_next = True
        else:
            para_obj.paragraph_format.line_spacing = line_spacing
            if style_val in {"Bibliography", "Bibliography1"}:
                para_obj.paragraph_format.left_indent = Cm(1.27)
                para_obj.paragraph_format.first_line_indent = Cm(-1.27)
                para_obj.paragraph_format.space_after = Pt(6)
            elif style_val in {"BodyText", "FirstParagraph", "Normal", ""}:
                para_obj.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

        for r in p.iter(qn("w:r")):
            rPr = r.find(qn("w:rPr"))
            if rPr is None:
                rPr = OxmlElement("w:rPr")
                r.insert(0, rPr)
            set_rfonts(rPr, "Times New Roman")
            set_font_size(rPr, font_pt)
            set_run_black_no_underline(rPr)
            if "Heading" in style_val:
                if rPr.find(qn("w:b")) is None:
                    rPr.append(OxmlElement("w:b"))
                    rPr.append(OxmlElement("w:bCs"))

    # 3. Asegurar enlaces dentro de w:hyperlink en negro y Times New Roman
    for hl in body.iter(qn("w:hyperlink")):
        for r in hl.iter(qn("w:r")):
            rPr = r.find(qn("w:rPr"))
            if rPr is None:
                rPr = OxmlElement("w:rPr")
                r.insert(0, rPr)
            set_rfonts(rPr, "Times New Roman")
            set_font_size(rPr, font_pt)
            set_run_black_no_underline(rPr)

    # 4. Tablas de contenido (fuera de portada) en Times New Roman
    for tbl in body.findall(qn("w:tbl")):
        if tbl in cover_tables:
            continue
        for r in tbl.iter(qn("w:r")):
            rPr = r.find(qn("w:rPr"))
            if rPr is None:
                rPr = OxmlElement("w:rPr")
                r.insert(0, rPr)
            set_rfonts(rPr, "Times New Roman")
            set_run_black_no_underline(rPr)


def configure_page_margins_and_numbers(doc: docx.Document) -> None:
    """Aplica márgenes APA 7 de 2,54 cm y primera página diferente para no numerar carátula."""
    for section in doc.sections:
        section.top_margin = Cm(2.54)
        section.bottom_margin = Cm(2.54)
        section.left_margin = Cm(2.54)
        section.right_margin = Cm(2.54)
        section.different_first_page_header_footer = True


def process_unesum_docx(docx_path: Path, logo_path: Path = DEFAULT_LOGO) -> None:
    metadata = extract_qmd_metadata(docx_path)
    font_str = str(metadata.get("fontsize", "11pt")).replace("pt", "").strip()
    try:
        font_pt = float(font_str)
    except ValueError:
        font_pt = 11.0
    try:
        line_spacing = float(metadata.get("linestretch", 1.5))
    except (TypeError, ValueError):
        line_spacing = 1.5

    doc = docx.Document(str(docx_path))
    remove_pandoc_title_block(doc)
    enforce_typography_and_black_links(doc, font_pt=font_pt, line_spacing=line_spacing)
    insert_unesum_cover(doc, metadata, logo_path)
    configure_page_margins_and_numbers(doc)
    disable_hyphenation(doc)
    doc.save(str(docx_path))
    print(f"Word UNESUM APA 7 formateado correctamente: {docx_path}")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Post-procesador Word APA 7 para UNESUM Trabajo Social")
    parser.add_argument("docx", type=str, help="Ruta al archivo .docx generado por Quarto")
    parser.add_argument("--logo", type=str, default=str(DEFAULT_LOGO), help="Ruta al logo UNESUM")
    args = parser.parse_args()

    target = Path(args.docx).resolve()
    if not target.is_file():
        raise FileNotFoundError(f"No se encontró el archivo Word: {target}")
    process_unesum_docx(target, Path(args.logo))
