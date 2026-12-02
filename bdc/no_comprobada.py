"""Carta responsiva de autorizaciones no comprobadas (Word y PDF).

Para las consultas que Buró pide y de las que Moffin no tiene la autorización del cliente: en lugar del
layout se manda esta carta (formato que dio Buró, nov-2026). Lista folio, nombre y fecha de consulta,
explica por qué no se entrega la autorización y qué medidas se toman, y la firma el representante legal.
"""
from __future__ import annotations

from dataclasses import dataclass
from datetime import date
from pathlib import Path
from typing import List, Optional, Tuple
from xml.sax.saxutils import escape

from . import carta as carta_mod
from .carta import FIRMA_ALTO_IN, FUENTE, LOGO_ALTO_MAX_IN, LOGO_ANCHO_MAX_IN, TAM, Firmante, _tam_imagen

TEXTO_INICIO = ("Por medio de la presente le informamos que el formato de autorización para la consulta de "
                "Buró de Crédito de las siguientes")
TEXTO_RESPONSABILIDAD = ("Asimismo, les informamos que asumimos cualquier responsabilidad que se pueda derivar "
                         "de lo anterior.")
ENTIDAD_TEXTO = {"PF": "PERSONAS FÍSICAS", "PM": "PERSONAS MORALES"}

Registro = Tuple[str, str, Optional[date]]  # folio, nombre, fecha de consulta


@dataclass
class DatosNoComprobada:
    empresa: str
    ciudad: str
    destinatario: List[str]
    entidad: str
    fecha: date
    registros: List[Registro]
    motivo: str
    medidas: str
    firmante: Firmante
    logo: Optional[Path] = None

    @property
    def linea_fecha(self) -> str:
        f = self.fecha
        return f"{self.ciudad} al {f.day} de {carta_mod.MESES[f.month - 1]} de {f.year}"

    @property
    def linea_periodo(self) -> str:
        fechas = [f for _, _, f in self.registros if f]
        ini, fin = min(fechas), max(fechas)
        cuando = f"el {ini:%d-%m-%Y}" if ini == fin else f"del {ini:%d-%m-%Y} al {fin:%d-%m-%Y}"
        motivo = self.motivo.strip().rstrip(".")
        return f"Realizadas {cuando} ({len(self.registros):,} consultas), no será entregado debido a que {motivo}."


def datos_desde_config(cfg: dict, entidad: str, registros: List[Registro], *, fecha: Optional[date] = None,
                       firmante: Optional[str] = None) -> DatosNoComprobada:
    nc = cfg.get("no_comprobada") or {}
    emp = cfg["empresa"]
    return DatosNoComprobada(
        empresa=emp.get("nombre", ""),
        ciudad=emp.get("ciudad", ""),
        destinatario=list(nc.get(f"destinatario_{entidad.lower()}") or cfg.get("destinatario") or []),
        entidad=entidad,
        fecha=fecha or date.today(),
        registros=sorted(registros, key=lambda r: (r[2] or date.min, r[0])),
        motivo=nc.get("motivo", ""),
        medidas=nc.get("medidas", ""),
        firmante=carta_mod.firmante_de_config(cfg, firmante or nc.get("firmante") or cfg["carta"]["firmante"]),
        logo=carta_mod.resolver_ruta(cfg, emp.get("logo")),
    )


def registros_no_encontradas(conc, producto: str, enviadas, excluir=frozenset()) -> List[Registro]:
    """Consultas NO_ENCONTRADA del producto que no se han mandado (ni van en `excluir`)."""
    from .bitacora import llave_de
    from .cruce import NO_ENCONTRADA

    out, vistos = [], set()
    for lote in conc.lotes:
        if lote.producto != producto:
            continue
        for r in lote.resultados:
            k = llave_de(r.requerida)
            if r.estado == NO_ENCONTRADA and k not in enviadas and k not in excluir and k not in vistos:
                vistos.add(k)
                q = r.requerida
                out.append((q.folio, q.nombre, q.fecha))
    return out


def _fecha_txt(f: Optional[date]) -> str:
    return f.strftime("%d/%m/%Y") if f else ""


def generar_docx(d: DatosNoComprobada, salida: Path) -> Path:
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn
    from docx.shared import Inches, Pt

    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Inches(8.5), Inches(11)
    for lado in ("left_margin", "right_margin", "top_margin", "bottom_margin"):
        setattr(sec, lado, Inches(1))
    estilo = doc.styles["Normal"]
    estilo.font.name = FUENTE
    estilo.font.size = Pt(TAM)
    estilo.element.rPr.rFonts.set(qn("w:eastAsia"), FUENTE)
    estilo.paragraph_format.space_after = Pt(0)
    if d.logo:
        w, h = _tam_imagen(d.logo, LOGO_ANCHO_MAX_IN, LOGO_ALTO_MAX_IN)
        sec.header.paragraphs[0].add_run().add_picture(str(d.logo), width=Inches(w), height=Inches(h))

    def parrafo(texto="", alinear=WD_ALIGN_PARAGRAPH.JUSTIFY, negritas=False):
        p = doc.add_paragraph()
        p.alignment = alinear
        p.add_run(texto).bold = negritas
        return p

    parrafo(d.linea_fecha, WD_ALIGN_PARAGRAPH.RIGHT)
    parrafo()
    for linea in d.destinatario:
        parrafo(linea, WD_ALIGN_PARAGRAPH.LEFT)
    parrafo()
    parrafo(TEXTO_INICIO)
    parrafo()
    parrafo(ENTIDAD_TEXTO.get(d.entidad, d.entidad), WD_ALIGN_PARAGRAPH.CENTER, negritas=True)
    parrafo()
    tabla = doc.add_table(rows=1, cols=3)
    tabla.style = "Table Grid"
    for celda, t in zip(tabla.rows[0].cells, ("Folio", "Nombre", "Fecha Consulta")):
        celda.paragraphs[0].add_run(t).bold = True
    for folio, nombre, f in d.registros:
        fila = tabla.add_row().cells
        fila[0].text, fila[1].text, fila[2].text = folio, nombre, _fecha_txt(f)
    parrafo()
    parrafo(d.linea_periodo)
    parrafo()
    parrafo(d.medidas)
    parrafo()
    parrafo(TEXTO_RESPONSABILIDAD)
    parrafo()
    parrafo("Atentamente,", WD_ALIGN_PARAGRAPH.LEFT)
    p = doc.add_paragraph()
    if d.firmante.firma:
        w, h = _tam_imagen(d.firmante.firma, 2.2, FIRMA_ALTO_IN)
        p.add_run().add_picture(str(d.firmante.firma), width=Inches(w), height=Inches(h))
    else:
        p.paragraph_format.space_before = Pt(36)
    for linea in (d.firmante.nombre, d.firmante.puesto, "Representante legal", d.empresa):
        if linea:
            parrafo(linea, WD_ALIGN_PARAGRAPH.LEFT)
    salida.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(salida))
    return salida


def generar_pdf(d: DatosNoComprobada, salida: Path) -> Path:
    from reportlab.lib import colors
    from reportlab.lib.enums import TA_CENTER, TA_JUSTIFY, TA_LEFT, TA_RIGHT
    from reportlab.lib.pagesizes import letter
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.lib.units import inch
    from reportlab.platypus import Image, KeepTogether, LongTable, Paragraph, SimpleDocTemplate, Spacer, TableStyle

    fuente = carta_mod._registrar_fuentes()
    base = ParagraphStyle("base", fontName=fuente, fontSize=TAM, leading=TAM * 1.25, alignment=TA_JUSTIFY)
    izq = ParagraphStyle("izq", parent=base, alignment=TA_LEFT)
    der = ParagraphStyle("der", parent=base, alignment=TA_RIGHT)
    centro = ParagraphStyle("centro", parent=base, alignment=TA_CENTER, fontName=fuente + ("-Bold" if fuente == "ArialNarrow" else ""))
    celda = ParagraphStyle("celda", parent=izq, fontSize=TAM - 1, leading=(TAM - 1) * 1.2)
    P = lambda t, s=base: Paragraph(escape(t), s)  # noqa: E731
    hueco = Spacer(1, base.leading)

    logo = (str(d.logo), *_tam_imagen(d.logo, LOGO_ANCHO_MAX_IN, LOGO_ALTO_MAX_IN)) if d.logo else None

    def membrete(canvas, _doc):
        if logo:
            ruta, w, h = logo
            canvas.drawImage(ruta, inch + 6, letter[1] - 0.5 * inch - h * inch, w * inch, h * inch, mask="auto")

    flujo = [P(d.linea_fecha, der), hueco, *[P(l, izq) for l in d.destinatario], hueco, P(TEXTO_INICIO), hueco,
             P(ENTIDAD_TEXTO.get(d.entidad, d.entidad), centro), hueco]
    filas = [[P("Folio", celda), P("Nombre", celda), P("Fecha Consulta", celda)]]
    filas += [[P(fo, celda), P(n, celda), P(_fecha_txt(f), celda)] for fo, n, f in d.registros]
    tabla = LongTable(filas, colWidths=[1.3 * inch, 3.9 * inch, 1.2 * inch], repeatRows=1)
    tabla.setStyle(TableStyle([
        ("GRID", (0, 0), (-1, -1), 0.4, colors.grey),
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#E8ECF2")),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 2), ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
    ]))
    flujo += [tabla, hueco, P(d.linea_periodo), hueco, P(d.medidas), hueco, P(TEXTO_RESPONSABILIDAD), hueco]
    firma = [P("Atentamente,", izq)]
    if d.firmante.firma:
        w, h = _tam_imagen(d.firmante.firma, 2.2, FIRMA_ALTO_IN)
        img = Image(str(d.firmante.firma), w * inch, h * inch)
        img.hAlign = "LEFT"
        firma.append(img)
    else:
        firma.append(Spacer(1, 0.6 * inch))
    firma += [P(l, izq) for l in (d.firmante.nombre, d.firmante.puesto, "Representante legal", d.empresa) if l]
    flujo.append(KeepTogether(firma))

    salida.parent.mkdir(parents=True, exist_ok=True)
    top = 1.0 * inch if not logo else max(1.0 * inch, (0.5 + logo[2] + 0.3) * inch)
    SimpleDocTemplate(str(salida), pagesize=letter, leftMargin=inch, rightMargin=inch, topMargin=top, bottomMargin=inch,
                      title="Responsiva de autorizaciones no comprobadas", author=d.empresa
                      ).build(flujo, onFirstPage=membrete, onLaterPages=membrete)
    return salida
