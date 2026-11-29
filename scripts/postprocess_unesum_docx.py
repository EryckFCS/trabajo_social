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
from copy import deepcopy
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
    """Elimina todo borde de tabla, desactiva firstRow/bandas en tblLook y anula bordes por celda."""
    tblPr = tbl.find(qn("w:tblPr"))
    if tblPr is None:
        tblPr = OxmlElement("w:tblPr")
        tbl.insert(0, tblPr)

    for tag in ("w:tblBorders", "w:tblLook", "w:tblStyle"):
        old = tblPr.find(qn(tag))
        if old is not None:
            tblPr.remove(old)

    tblLook = OxmlElement("w:tblLook")
    tblLook.set(qn("w:val"), "0000")
    tblLook.set(qn("w:firstRow"), "0")
    tblLook.set(qn("w:lastRow"), "0")
    tblLook.set(qn("w:firstColumn"), "0")
    tblLook.set(qn("w:lastColumn"), "0")
    tblLook.set(qn("w:noHBand"), "1")
    tblLook.set(qn("w:noVBand"), "1")
    tblPr.append(tblLook)

    borders = OxmlElement("w:tblBorders")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        b = OxmlElement(f"w:{side}")
        b.set(qn("w:val"), "none")
        b.set(qn("w:sz"), "0")
        b.set(qn("w:space"), "0")
        b.set(qn("w:color"), "auto")
        borders.append(b)
    tblPr.append(borders)

    for tc in tbl.findall(".//" + qn("w:tc")):
        tcPr = tc.find(qn("w:tcPr"))
        if tcPr is None:
            tcPr = OxmlElement("w:tcPr")
            tc.insert(0, tcPr)
        old_tc_bdr = tcPr.find(qn("w:tcBorders"))
        if old_tc_bdr is not None:
            tcPr.remove(old_tc_bdr)
        tcBorders = OxmlElement("w:tcBorders")
        for side in ("top", "left", "bottom", "right"):
            cb = OxmlElement(f"w:{side}")
            cb.set(qn("w:val"), "none")
            cb.set(qn("w:sz"), "0")
            cb.set(qn("w:space"), "0")
            cb.set(qn("w:color"), "auto")
            tcBorders.append(cb)
        tcPr.append(tcBorders)


def set_cell_margins(tc: OxmlElement, top: int = 0, bottom: int = 0, left: int = 0, right: int = 0) -> None:
    tcPr = tc.find(qn("w:tcPr"))
    if tcPr is None:
        tcPr = OxmlElement("w:tcPr")
        tc.insert(0, tcPr)
    old_mar = tcPr.find(qn("w:tcMar"))
    if old_mar is not None:
        tcPr.remove(old_mar)
    tcMar = OxmlElement("w:tcMar")
    for side, val in (("top", top), ("left", left), ("bottom", bottom), ("right", right)):
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_cell_width_dxa(tc: OxmlElement, width_dxa: int, v_align: str | None = None) -> None:
    tcPr = tc.find(qn("w:tcPr"))
    if tcPr is None:
        tcPr = OxmlElement("w:tcPr")
        tc.insert(0, tcPr)
    old_w = tcPr.find(qn("w:tcW"))
    if old_w is not None:
        tcPr.remove(old_w)
    tcW = OxmlElement("w:tcW")
    tcW.set(qn("w:w"), str(width_dxa))
    tcW.set(qn("w:type"), "dxa")
    tcPr.append(tcW)
    if v_align:
        old_va = tcPr.find(qn("w:vAlign"))
        if old_va is not None:
            tcPr.remove(old_va)
        va = OxmlElement("w:vAlign")
        va.set(qn("w:val"), v_align)
        tcPr.append(va)


def set_fixed_table_layout(tbl: OxmlElement, col_widths_dxa: list[int]) -> None:
    """Fija anchos exactos de tabla y grilla OpenXML para que Word no deforme columnas."""
    total_dxa = sum(col_widths_dxa)
    tblPr = tbl.find(qn("w:tblPr"))
    if tblPr is None:
        tblPr = OxmlElement("w:tblPr")
        tbl.insert(0, tblPr)

    for tag in ("w:tblW", "w:tblLayout", "w:tblInd", "w:tblCellMar"):
        old = tblPr.find(qn(tag))
        if old is not None:
            tblPr.remove(old)

    tblW = OxmlElement("w:tblW")
    tblW.set(qn("w:w"), str(total_dxa))
    tblW.set(qn("w:type"), "dxa")
    tblPr.append(tblW)

    tblInd = OxmlElement("w:tblInd")
    tblInd.set(qn("w:w"), "0")
    tblInd.set(qn("w:type"), "dxa")
    tblPr.append(tblInd)

    tblLayout = OxmlElement("w:tblLayout")
    tblLayout.set(qn("w:type"), "fixed")
    tblPr.append(tblLayout)

    tblCellMar = OxmlElement("w:tblCellMar")
    for side in ("top", "left", "bottom", "right"):
        m = OxmlElement(f"w:{side}")
        m.set(qn("w:w"), "0")
        m.set(qn("w:type"), "dxa")
        tblCellMar.append(m)
    tblPr.append(tblCellMar)

    old_grid = tbl.find(qn("w:tblGrid"))
    if old_grid is not None:
        tbl.remove(old_grid)
    grid = OxmlElement("w:tblGrid")
    for w in col_widths_dxa:
        gc = OxmlElement("w:gridCol")
        gc.set(qn("w:w"), str(w))
        grid.append(gc)
    tblPr.addnext(grid)

    for tr in tbl.findall(qn("w:tr")):
        col_idx = 0
        for tc in tr.findall(qn("w:tc")):
            tcPr = tc.find(qn("w:tcPr"))
            span = 1
            if tcPr is not None:
                gs = tcPr.find(qn("w:gridSpan"))
                if gs is not None and gs.get(qn("w:val")):
                    span = int(gs.get(qn("w:val")))
            cell_w = sum(col_widths_dxa[col_idx : col_idx + span])
            set_cell_width_dxa(tc, cell_w)
            col_idx += span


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

    # Barra superior bicolor verde/roja con ancho fijo exacto (9026 dxa ≈ 15.92 cm)
    top_tbl = tmp.add_table(rows=1, cols=2)
    top_tbl.autofit = False
    top_widths_dxa = [6900, 2126]
    colors_top = ["6EA56E", "EB7873"]
    for idx, cell in enumerate(top_tbl.rows[0].cells):
        set_cell_shading(cell._tc, colors_top[idx])
        set_cell_margins(cell._tc, top=0, bottom=0, left=0, right=0)
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = 1.0
        r = p.add_run(" ")
        r.font.size = Pt(4)
    set_fixed_table_layout(top_tbl._tbl, top_widths_dxa)
    set_table_no_borders(top_tbl._tbl)

    # Pequeño separador bajo barra superior
    p_gap = tmp.add_paragraph()
    p_gap.paragraph_format.space_before = Pt(0)
    p_gap.paragraph_format.space_after = Pt(6)
    p_gap.paragraph_format.line_spacing = 1.0

    # Tabla principal de portada: 3 filas x 4 columnas ([340, 340, 340, 8006] dxa = 9026 dxa)
    # Fila 0: logo arriba izquierda (celdas 0..2 combinadas) + UNIVERSIDAD ESTATAL DEL SUR DE MANABÍ
    # Fila 1: franja vertical tricolor (verde, rojo, verde) + cuerpo de datos de portada
    # Fila 2: logo inferior izquierdo atenuado/pequeño (celdas 0..2 combinadas) + celda derecha vacía
    cover_tbl = tmp.add_table(rows=3, cols=4)
    cover_tbl.autofit = False
    cover_widths_dxa = [340, 340, 340, 8006]

    # Combinar celdas 0..2 en fila 0 para alojar el logo superior
    logo_cell = cover_tbl.cell(0, 0).merge(cover_tbl.cell(0, 2))
    set_cell_margins(logo_cell._tc, top=0, bottom=60, left=0, right=0)
    set_cell_width_dxa(logo_cell._tc, 1020, v_align="center")
    p_logo = logo_cell.paragraphs[0]
    p_logo.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_logo.paragraph_format.first_line_indent = Cm(0)
    p_logo.paragraph_format.space_before = Pt(0)
    p_logo.paragraph_format.space_after = Pt(0)

    # Celda derecha de fila 0: título institucional principal
    title_cell = cover_tbl.cell(0, 3)
    set_cell_margins(title_cell._tc, top=60, bottom=60, left=280, right=0)
    set_cell_width_dxa(title_cell._tc, 8006, v_align="center")
    p_uni = title_cell.paragraphs[0]
    p_uni.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_uni.paragraph_format.first_line_indent = Cm(0)
    p_uni.paragraph_format.space_before = Pt(0)
    p_uni.paragraph_format.space_after = Pt(4)
    p_uni.paragraph_format.line_spacing = 1.15
    r_uni = p_uni.add_run("UNIVERSIDAD ESTATAL DEL\nSUR DE MANABÍ")
    r_uni.bold = True
    r_uni.font.name = "Times New Roman"
    r_uni.font.size = Pt(14)
    r_uni.font.color.rgb = RGBColor(0, 0, 0)

    # Fila 1: franjas verticales verde / rojo / verde
    stripe_colors = ["008F00", "E61919", "008F00"]
    for idx, hex_c in enumerate(stripe_colors):
        cell = cover_tbl.cell(1, idx)
        set_cell_shading(cell._tc, hex_c)
        set_cell_margins(cell._tc, top=0, bottom=0, left=0, right=0)
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.add_run("")

    content_cell = cover_tbl.cell(1, 3)
    set_cell_margins(content_cell._tc, top=120, bottom=40, left=280, right=0)

    # Fila 2: logo inferior izquierdo (celdas 0..2 combinadas) + celda derecha vacía
    bottom_logo_cell = cover_tbl.cell(2, 0).merge(cover_tbl.cell(2, 2))
    set_cell_margins(bottom_logo_cell._tc, top=40, bottom=0, left=0, right=0)
    set_cell_width_dxa(bottom_logo_cell._tc, 1020, v_align="bottom")
    p_bot_logo = bottom_logo_cell.paragraphs[0]
    p_bot_logo.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_bot_logo.paragraph_format.first_line_indent = Cm(0)
    p_bot_logo.paragraph_format.space_before = Pt(0)
    p_bot_logo.paragraph_format.space_after = Pt(0)

    bottom_empty_cell = cover_tbl.cell(2, 3)
    set_cell_margins(bottom_empty_cell._tc, top=0, bottom=0, left=280, right=0)
    p_bot_empty = bottom_empty_cell.paragraphs[0]
    p_bot_empty.paragraph_format.space_before = Pt(0)
    p_bot_empty.paragraph_format.space_after = Pt(0)

    set_fixed_table_layout(cover_tbl._tbl, cover_widths_dxa)
    set_table_no_borders(cover_tbl._tbl)

    # Preparar primer párrafo dentro de content_cell para la primera línea de facultad
    p0 = content_cell.paragraphs[0]
    p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p0.paragraph_format.first_line_indent = Cm(0)
    p0.paragraph_format.left_indent = Cm(0)
    p0.paragraph_format.space_before = Pt(0)
    p0.paragraph_format.space_after = Pt(4)
    p0.paragraph_format.line_spacing = 1.15

    def add_cover_line(text: str, size_pt: float, bold: bool = False, space_after: float = 6, use_first: bool = False) -> None:
        p = p0 if use_first else content_cell.add_paragraph()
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
    group = metadata.get("group", "")
    authors_list = metadata.get("members") or metadata.get("authors")
    has_multi_authors = isinstance(authors_list, list) and len(authors_list) > 1
    author_label = metadata.get(
        "author-label",
        "INTEGRANTES:" if has_multi_authors else "NOMBRE DEL ESTUDIANTE:",
    )
    author = metadata.get("author", "Sandra Lorena Seraquive Cuenca")
    semester = metadata.get("semester", 'Segundo Semestre "C"')
    professor = metadata.get("professor", "")
    task_date = metadata.get("task-date", metadata.get("date", ""))
    period = metadata.get("period", "PII 2026")

    gap_block = 5 if has_multi_authors else 11
    gap_header = 8 if has_multi_authors else 16

    add_cover_line(str(faculty), 11.5, bold=True, space_after=4 if has_multi_authors else 6, use_first=True)
    add_cover_line("CARRERA DE TRABAJO SOCIAL", 11, bold=True, space_after=gap_header)

    add_cover_line("ASIGNATURA:", 11, bold=True, space_after=2)
    add_cover_line(str(course), 11, bold=False, space_after=gap_block)

    if session:
        add_cover_line("SESIÓN:", 11, bold=True, space_after=2)
        add_cover_line(str(session), 11, bold=False, space_after=gap_block)

    add_cover_line("TRABAJO DE:", 11, bold=True, space_after=2)
    add_cover_line(str(title), 11, bold=False, space_after=gap_block)

    if group:
        add_cover_line(str(group), 11, bold=True, space_after=4)

    add_cover_line(str(author_label), 11, bold=True, space_after=2)
    if isinstance(authors_list, list) and len(authors_list) > 0:
        for idx, member in enumerate(authors_list):
            is_last = idx == len(authors_list) - 1
            add_cover_line(str(member), 10.5 if has_multi_authors else 11, bold=False, space_after=gap_block if is_last else 2)
    else:
        add_cover_line(str(author), 11, bold=False, space_after=gap_block)

    add_cover_line("SEMESTRE Y PARALELO:", 11, bold=True, space_after=2)
    add_cover_line(str(semester), 11, bold=False, space_after=gap_block)

    if professor:
        add_cover_line("DOCENTE:", 11, bold=True, space_after=2)
        add_cover_line(str(professor), 11, bold=False, space_after=gap_block)

    if task_date:
        add_cover_line("FECHA:", 11, bold=True, space_after=2)
        add_cover_line(str(task_date), 11, bold=False, space_after=gap_header)

    add_cover_line("JIPIJAPA – MANABÍ – ECUADOR", 11, bold=True, space_after=3)
    add_cover_line(str(period), 11, bold=True, space_after=3)

    # Salto de página después de la carátula
    p_brk = tmp.add_paragraph()
    r_brk = p_brk.add_run()
    br = OxmlElement("w:br")
    br.set(qn("w:type"), "page")
    r_brk._r.append(br)

    inserted_elements = [top_tbl._tbl, p_gap._p, cover_tbl._tbl, p_brk._p]
    if first_elem is not None:
        for elem in inserted_elements:
            first_elem.addprevious(elem)
    else:
        for elem in inserted_elements:
            body.append(elem)

    # Insertar logos UNESUM superior e inferior izquierdo usando las relaciones del doc destino
    if logo_path.is_file():
        target_p_logo = doc.tables[1].rows[0].cells[0].paragraphs[0]
        for r in list(target_p_logo._p.findall(qn("w:r"))):
            target_p_logo._p.remove(r)
        run_img = target_p_logo.add_run()
        run_img.add_picture(str(logo_path), width=Cm(1.75))

        target_p_bot_logo = doc.tables[1].rows[2].cells[0].paragraphs[0]
        for r in list(target_p_bot_logo._p.findall(qn("w:r"))):
            target_p_bot_logo._p.remove(r)
        run_bot_img = target_p_bot_logo.add_run()
        run_bot_img.add_picture(str(logo_path), width=Cm(1.6))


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


def make_caption_para(text: str, style_id: str, bold: bool = False, italic: bool = False, keep_next: bool = True) -> OxmlElement:
    p = OxmlElement("w:p")
    pPr = OxmlElement("w:pPr")
    pStyle = OxmlElement("w:pStyle")
    pStyle.set(qn("w:val"), style_id)
    pPr.append(pStyle)
    if keep_next:
        pPr.append(OxmlElement("w:keepNext"))
    ind = OxmlElement("w:ind")
    ind.set(qn("w:firstLine"), "0")
    ind.set(qn("w:left"), "0")
    pPr.append(ind)
    spacing = OxmlElement("w:spacing")
    spacing.set(qn("w:before"), "120" if bold else "0")
    spacing.set(qn("w:after"), "60")
    pPr.append(spacing)
    p.append(pPr)

    r = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    set_rfonts(rPr, "Times New Roman")
    set_font_size(rPr, 10.0)
    set_run_black_no_underline(rPr)
    if bold:
        rPr.append(OxmlElement("w:b"))
        rPr.append(OxmlElement("w:bCs"))
    if italic:
        rPr.append(OxmlElement("w:i"))
        rPr.append(OxmlElement("w:iCs"))
    r.append(rPr)
    t = OxmlElement("w:t")
    t.text = text
    r.append(t)
    p.append(r)
    return p


def unwrap_quarto_caption_tables(doc: docx.Document) -> None:
    """Desempaqueta tablas contenedor 1x1 de Quarto separando Tabla X y título en formato APA 7."""
    body = doc._element.body
    for tbl in list(body.findall(qn("w:tbl"))):
        rows = tbl.findall(qn("w:tr"))
        if len(rows) != 1:
            continue
        cells = rows[0].findall(qn("w:tc"))
        if len(cells) != 1:
            continue
        tc = cells[0]
        paras = tc.findall(qn("w:p"))
        inner_tbls = tc.findall(qn("w:tbl"))
        if not paras:
            continue
        first_txt = "".join(t.text or "" for t in paras[0].findall(".//" + qn("w:t"))).strip()
        m = re.match(r"^((?:Tabla|Figura)\s+\d+)[:.]\s*(.+)$", first_txt, flags=re.DOTALL)
        if not m:
            continue

        label_num = m.group(1).replace("\xa0", " ")
        title_str = m.group(2).strip()
        is_table = label_num.startswith("Tabla")

        p_num = make_caption_para(label_num, "TableNumber", bold=True, italic=False, keep_next=True)
        p_cap = make_caption_para(
            title_str,
            "TableCaption" if is_table else "ImageCaption",
            bold=False,
            italic=True,
            keep_next=True,
        )
        tbl.addprevious(p_num)
        tbl.addprevious(p_cap)

        if inner_tbls:
            inner_tbl = deepcopy(inner_tbls[0])
            set_apa_content_table(inner_tbl)
            tbl.addprevious(inner_tbl)
        else:
            for fig_p in paras[1:]:
                fig_copy = deepcopy(fig_p)
                tbl.addprevious(fig_copy)

        body.remove(tbl)


def set_apa_content_table(tbl: OxmlElement) -> None:
    """Aplica bordes APA 7 limpios (superior, inferior y bajo cabecera; sin bordes verticales) y 10 pt."""
    tblPr = tbl.find(qn("w:tblPr"))
    if tblPr is None:
        tblPr = OxmlElement("w:tblPr")
        tbl.insert(0, tblPr)
    old_bdr = tblPr.find(qn("w:tblBorders"))
    if old_bdr is not None:
        tblPr.remove(old_bdr)
    borders = OxmlElement("w:tblBorders")
    for side, val, sz in (
        ("top", "single", "8"),
        ("bottom", "single", "8"),
        ("left", "none", "0"),
        ("right", "none", "0"),
        ("insideH", "none", "0"),
        ("insideV", "none", "0"),
    ):
        b = OxmlElement(f"w:{side}")
        b.set(qn("w:val"), val)
        b.set(qn("w:sz"), sz)
        b.set(qn("w:space"), "0")
        b.set(qn("w:color"), "000000" if val == "single" else "auto")
        borders.append(b)
    tblPr.append(borders)

    rows = tbl.findall(qn("w:tr"))
    for r_idx, tr in enumerate(rows):
        is_header = r_idx == 0
        trPr = tr.find(qn("w:trPr"))
        if trPr is None:
            trPr = OxmlElement("w:trPr")
            tr.insert(0, trPr)
        if trPr.find(qn("w:cantSplit")) is None:
            trPr.append(OxmlElement("w:cantSplit"))
        if is_header and trPr.find(qn("w:tblHeader")) is None:
            trPr.append(OxmlElement("w:tblHeader"))

        for tc in tr.findall(qn("w:tc")):
            tcPr = tc.find(qn("w:tcPr"))
            if tcPr is None:
                tcPr = OxmlElement("w:tcPr")
                tc.insert(0, tcPr)
            old_va = tcPr.find(qn("w:vAlign"))
            if old_va is not None:
                tcPr.remove(old_va)
            va = OxmlElement("w:vAlign")
            va.set(qn("w:val"), "center")
            tcPr.append(va)

            old_tc_bdr = tcPr.find(qn("w:tcBorders"))
            if old_tc_bdr is not None:
                tcPr.remove(old_tc_bdr)
            if is_header:
                tc_bdr = OxmlElement("w:tcBorders")
                bot = OxmlElement("w:bottom")
                bot.set(qn("w:val"), "single")
                bot.set(qn("w:sz"), "6")
                bot.set(qn("w:space"), "0")
                bot.set(qn("w:color"), "000000")
                tc_bdr.append(bot)
                tcPr.append(tc_bdr)
            for p in tc.findall(qn("w:p")):
                para = docx.text.paragraph.Paragraph(p, None)
                para.alignment = WD_ALIGN_PARAGRAPH.CENTER if is_header else WD_ALIGN_PARAGRAPH.JUSTIFY
                para.paragraph_format.left_indent = Cm(0)
                para.paragraph_format.first_line_indent = Cm(0)
                para.paragraph_format.space_before = Pt(2)
                para.paragraph_format.space_after = Pt(2)
                para.paragraph_format.line_spacing = 1.15
                for r in p.iter(qn("w:r")):
                    rPr = r.find(qn("w:rPr"))
                    if rPr is None:
                        rPr = OxmlElement("w:rPr")
                        r.insert(0, rPr)
                    set_rfonts(rPr, "Times New Roman")
                    set_font_size(rPr, 9.0)
                    set_run_black_no_underline(rPr)
                    if is_header and rPr.find(qn("w:b")) is None:
                        rPr.append(OxmlElement("w:b"))
                        rPr.append(OxmlElement("w:bCs"))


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
        para_text = "".join(t.text or "" for t in p.findall(".//" + qn("w:t"))).strip()
        is_note = para_text.startswith("Nota.")
        para_obj = docx.text.paragraph.Paragraph(p, doc)
        if "Heading" in style_val:
            para_obj.alignment = WD_ALIGN_PARAGRAPH.CENTER if style_val == "Heading1" else WD_ALIGN_PARAGRAPH.LEFT
            para_obj.paragraph_format.space_before = Pt(12)
            para_obj.paragraph_format.space_after = Pt(6)
            para_obj.paragraph_format.first_line_indent = Cm(0)
            para_obj.paragraph_format.keep_with_next = True
            if style_val == "Heading1" and re.match(r"^(?:\d+(?:\.\d+)*\.?\s+)?referencias(?:\s+bibliográficas)?$", para_text.lower()):
                prev_elem = p.getprevious()
                has_prev_page_break = False
                if prev_elem is not None:
                    for br in prev_elem.findall(".//" + qn("w:br")):
                        if br.get(qn("w:type")) == "page":
                            has_prev_page_break = True
                            break
                if not has_prev_page_break:
                    para_obj.paragraph_format.page_break_before = True
        elif style_val in {"TableNumber", "TableCaption", "ImageCaption"}:
            para_obj.alignment = WD_ALIGN_PARAGRAPH.LEFT
            para_obj.paragraph_format.first_line_indent = Cm(0)
            para_obj.paragraph_format.line_spacing = 1.15
        elif is_note:
            para_obj.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            para_obj.paragraph_format.first_line_indent = Cm(0)
            para_obj.paragraph_format.space_before = Pt(4)
            para_obj.paragraph_format.space_after = Pt(8)
            para_obj.paragraph_format.line_spacing = 1.15
        else:
            para_obj.paragraph_format.line_spacing = line_spacing
            if style_val in {"Bibliography", "Bibliography1"}:
                para_obj.paragraph_format.left_indent = Cm(1.27)
                para_obj.paragraph_format.first_line_indent = Cm(-1.27)
                para_obj.paragraph_format.space_after = Pt(6)
            elif style_val in {"BodyText", "FirstParagraph", "Normal", ""}:
                para_obj.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

        run_pt = 10.0 if (is_note or style_val in {"TableNumber", "TableCaption", "ImageCaption"}) else font_pt
        for r in p.iter(qn("w:r")):
            rPr = r.find(qn("w:rPr"))
            if rPr is None:
                rPr = OxmlElement("w:rPr")
                r.insert(0, rPr)
            set_rfonts(rPr, "Times New Roman")
            set_font_size(rPr, run_pt)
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

    # 4. Tablas de contenido (fuera de portada): bordes APA 7 limpios y 10 pt Times New Roman
    for tbl in body.findall(qn("w:tbl")):
        set_apa_content_table(tbl)


def _clear_header_footer(hf) -> None:
    """Elimina párrafos y tablas heredadas de plantillas externas en header/footer."""
    el = hf._element
    for child in list(el):
        el.remove(child)


def _add_page_number_footer(footer) -> None:
    """Inserta únicamente el número de página alineado a la derecha en Times New Roman 11 pt."""
    _clear_header_footer(footer)
    p = footer.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)

    def _run_xml_field(instr: str | None = None, fld_type: str | None = None) -> OxmlElement:
        r = OxmlElement("w:r")
        rPr = OxmlElement("w:rPr")
        set_rfonts(rPr, "Times New Roman")
        set_font_size(rPr, 11.0)
        set_run_black_no_underline(rPr)
        r.append(rPr)
        if fld_type:
            fc = OxmlElement("w:fldChar")
            fc.set(qn("w:fldCharType"), fld_type)
            r.append(fc)
        if instr:
            it = OxmlElement("w:instrText")
            it.set(qn("xml:space"), "preserve")
            it.text = instr
            r.append(it)
        return r

    p._p.append(_run_xml_field(fld_type="begin"))
    p._p.append(_run_xml_field(instr=" PAGE "))
    p._p.append(_run_xml_field(fld_type="separate"))
    p._p.append(_run_xml_field(fld_type="end"))


def configure_page_margins_and_numbers(doc: docx.Document) -> None:
    """Aplica márgenes APA 7 de 2,54 cm, limpia pies heredados y numera desde pág. 2."""
    for section in doc.sections:
        section.top_margin = Cm(2.54)
        section.bottom_margin = Cm(2.54)
        section.left_margin = Cm(2.54)
        section.right_margin = Cm(2.54)
        section.different_first_page_header_footer = True
        for hdr in (section.header, section.first_page_header, section.even_page_header):
            hdr.is_linked_to_previous = False
            _clear_header_footer(hdr)
        section.first_page_footer.is_linked_to_previous = False
        _clear_header_footer(section.first_page_footer)
        section.footer.is_linked_to_previous = False
        _add_page_number_footer(section.footer)
        section.even_page_footer.is_linked_to_previous = False
        _add_page_number_footer(section.even_page_footer)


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
    unwrap_quarto_caption_tables(doc)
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
