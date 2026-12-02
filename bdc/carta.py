"""Carta NIP membretada en Word y PDF.

Reproduce el texto de plantillas/CARTA NIP.docx con todos los datos del emisor
editables (empresa, logo, ciudad, destinatario, persona facultada y Vo.Bo.).
"""
from __future__ import annotations

import calendar
import zipfile
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path
from typing import List, Optional
from xml.sax.saxutils import escape

from .config import RAIZ, resolver_ruta

MESES = [
    "enero", "febrero", "marzo", "abril", "mayo", "junio",
    "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre",
]

TEXTO_PROTESTA = (
    "Por medio de la presente le informo bajo protesta de decir verdad, que la información "
    "en grabación o en layout que se anexa, se obtuvo directamente del cliente y fue utilizada "
    "para el proceso de autenticación a través del producto NIP."
)
TEXTO_LISTA = "A continuación se listan los registros:"
TEXTO_ANEXO = "De los cuales se anexan grabaciones o layout."
TEXTO_CIERRE = "Quedo a tus órdenes para cualquier duda o comentario al respecto."

FUENTE = "Arial Narrow"
TAM = 10
LOGO_ANCHO_MAX_IN = 1.6
LOGO_ALTO_MAX_IN = 0.6
FIRMA_ALTO_IN = 0.6


@dataclass
class Firmante:
    nombre: str
    puesto: str
    firma: Optional[Path] = None


@dataclass
class DatosCarta:
    empresa: str
    ciudad: str
    destinatario: List[str]
    fecha: date
    total: int
    periodo_inicio: date
    periodo_fin: date
    registros: List[str]
    firmante: Firmante
    vobo: Firmante
    logo: Optional[Path] = None
    separador: str = ", "
    extra: dict = field(default_factory=dict)

    @property
    def linea_fecha(self) -> str:
        f = self.fecha
        return f"{self.ciudad} al {f.day} de {MESES[f.month - 1]} de {f.year}"

    @property
    def linea_total(self) -> str:
        fmt = "%d-%m-%Y"
        return (
            f"Total de consultas son ({self.total}) del periodo "
            f"{self.periodo_inicio.strftime(fmt)} al {self.periodo_fin.strftime(fmt)}"
        )

    @property
    def texto_registros(self) -> str:
        return self.separador.join(self.registros)


def periodo_de_mes(mes: str):
    a, m = (int(x) for x in mes.split("-"))
    return date(a, m, 1), date(a, m, calendar.monthrange(a, m)[1])


def firmante_de_config(cfg: dict, clave: str) -> Firmante:
    f = cfg["firmantes"].get(clave)
    if not f:
        raise KeyError(f"No existe el perfil de firmante '{clave}' en la configuración.")
    return Firmante(f.get("nombre", ""), f.get("puesto", ""), resolver_ruta(cfg, f.get("firma")))


def datos_desde_config(
    cfg: dict,
    *,
    total: int,
    periodo_inicio: date,
    periodo_fin: date,
    registros: List[str],
    fecha: Optional[date] = None,
    firmante: Optional[str] = None,
    vobo: Optional[str] = None,
) -> DatosCarta:
    emp, carta = cfg["empresa"], cfg["carta"]
    return DatosCarta(
        empresa=emp.get("nombre", ""),
        ciudad=emp.get("ciudad", ""),
        destinatario=list(cfg.get("destinatario") or []),
        fecha=fecha or date.today(),
        total=total,
        periodo_inicio=periodo_inicio,
        periodo_fin=periodo_fin,
        registros=registros,
        firmante=firmante_de_config(cfg, firmante or carta["firmante"]),
        vobo=firmante_de_config(cfg, vobo or carta["vobo"]),
        logo=resolver_ruta(cfg, emp.get("logo")),
        separador=carta.get("separador", ", "),
    )


def _tam_imagen(ruta: Path, ancho_max: float, alto_max: float):
    from reportlab.lib.utils import ImageReader

    w, h = ImageReader(str(ruta)).getSize()
    escala = min(ancho_max / w, alto_max / h)
    return w * escala, h * escala  # pulgadas


# ---------------------------------------------------------------- Word

def generar_docx(d: DatosCarta, salida: Path) -> Path:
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
    estilo.paragraph_format.space_before = Pt(0)

    if d.logo:
        w, h = _tam_imagen(d.logo, LOGO_ANCHO_MAX_IN, LOGO_ALTO_MAX_IN)
        p = sec.header.paragraphs[0]
        p.add_run().add_picture(str(d.logo), width=Inches(w), height=Inches(h))

    def parrafo(texto="", alinear=WD_ALIGN_PARAGRAPH.JUSTIFY):
        p = doc.add_paragraph(texto)
        p.alignment = alinear
        return p

    parrafo(d.linea_fecha, WD_ALIGN_PARAGRAPH.RIGHT)
    parrafo()
    for linea in d.destinatario:
        parrafo(linea, WD_ALIGN_PARAGRAPH.LEFT)
    parrafo()
    parrafo(TEXTO_PROTESTA)
    parrafo()
    parrafo(d.linea_total)
    parrafo()
    parrafo(TEXTO_LISTA)
    parrafo()
    parrafo(d.texto_registros)
    parrafo()
    parrafo(TEXTO_ANEXO)
    parrafo()
    parrafo(TEXTO_CIERRE)
    parrafo()
    parrafo()

    tabla = doc.add_table(rows=1, cols=2)
    for celda, encabezado, f in zip(tabla.rows[0].cells, ("Atentamente,", "Vo.Bo."), (d.firmante, d.vobo)):
        celda.paragraphs[0].text = encabezado
        p = celda.add_paragraph()
        if f.firma:
            w, h = _tam_imagen(f.firma, 2.2, FIRMA_ALTO_IN)
            p.add_run().add_picture(str(f.firma), width=Inches(w), height=Inches(h))
        else:
            p.paragraph_format.space_before = Pt(36)
        celda.add_paragraph(f.nombre)
        celda.add_paragraph(f.puesto)
        if d.empresa:
            celda.add_paragraph(d.empresa)

    salida.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(salida))
    return salida


# ---------------------------------------------------------------- PDF

_FUENTES_PDF = None


def _registrar_fuentes():
    """Usa Arial Narrow embebida en la plantilla; si no está, Helvetica."""
    global _FUENTES_PDF
    if _FUENTES_PDF:
        return _FUENTES_PDF
    from reportlab.lib.fonts import addMapping
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont

    plantilla = RAIZ / "plantillas" / "CARTA NIP.docx"
    cache = RAIZ / ".cache" / "fuentes"
    try:
        if plantilla.exists():
            cache.mkdir(parents=True, exist_ok=True)
            with zipfile.ZipFile(plantilla) as z:
                for n in ("regular", "bold", "italic", "boldItalic"):
                    destino = cache / f"ArialNarrow-{n}.ttf"
                    if not destino.exists():
                        destino.write_bytes(z.read(f"word/fonts/ArialNarrow-{n}.ttf"))
            pdfmetrics.registerFont(TTFont("ArialNarrow", str(cache / "ArialNarrow-regular.ttf")))
            pdfmetrics.registerFont(TTFont("ArialNarrow-Bold", str(cache / "ArialNarrow-bold.ttf")))
            addMapping("ArialNarrow", 0, 0, "ArialNarrow")
            addMapping("ArialNarrow", 1, 0, "ArialNarrow-Bold")
            _FUENTES_PDF = "ArialNarrow"
            return _FUENTES_PDF
    except Exception:  # noqa: BLE001 — sin fuente embebida seguimos con Helvetica
        pass
    _FUENTES_PDF = "Helvetica"
    return _FUENTES_PDF


def generar_pdf(d: DatosCarta, salida: Path) -> Path:
    from reportlab.lib.enums import TA_JUSTIFY, TA_LEFT, TA_RIGHT
    from reportlab.lib.pagesizes import letter
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.lib.units import inch
    from reportlab.platypus import Image, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

    fuente = _registrar_fuentes()
    base = ParagraphStyle("base", fontName=fuente, fontSize=TAM, leading=TAM * 1.25, alignment=TA_JUSTIFY)
    izq = ParagraphStyle("izq", parent=base, alignment=TA_LEFT)
    der = ParagraphStyle("der", parent=base, alignment=TA_RIGHT)
    linea = base.leading

    logo = None
    if d.logo:
        logo = (str(d.logo), *_tam_imagen(d.logo, LOGO_ANCHO_MAX_IN, LOGO_ALTO_MAX_IN))

    def membrete(canvas, _doc):
        if logo:
            ruta, w, h = logo
            canvas.drawImage(ruta, inch + 6, letter[1] - 0.5 * inch - h * inch, w * inch, h * inch, mask="auto")

    P = lambda t, s=base: Paragraph(escape(t), s)  # noqa: E731
    hueco = Spacer(1, linea)
    flujo = [P(d.linea_fecha, der), hueco]
    flujo += [P(l, izq) for l in d.destinatario]
    flujo += [hueco, P(TEXTO_PROTESTA), hueco, P(d.linea_total), hueco, P(TEXTO_LISTA), hueco]
    flujo += [P(d.texto_registros), hueco, P(TEXTO_ANEXO), hueco, P(TEXTO_CIERRE), hueco, hueco]

    def bloque(encabezado: str, f: Firmante):
        celdas = [P(encabezado, izq)]
        if f.firma:
            w, h = _tam_imagen(f.firma, 2.2, FIRMA_ALTO_IN)
            img = Image(str(f.firma), w * inch, h * inch)
            img.hAlign = "LEFT"
            celdas.append(img)
        else:
            celdas.append(Spacer(1, 0.6 * inch))
        celdas += [P(f.nombre, izq), P(f.puesto, izq)]
        if d.empresa:
            celdas.append(P(d.empresa, izq))
        return celdas

    tabla = Table([[bloque("Atentamente,", d.firmante), bloque("Vo.Bo.", d.vobo)]], colWidths=[3.25 * inch] * 2)
    # El frame de reportlab tiene 6 pt de padding; las celdas usan el mismo para alinear con el texto.
    tabla.setStyle(TableStyle([("VALIGN", (0, 0), (-1, -1), "TOP"), ("LEFTPADDING", (0, 0), (-1, -1), 0)]))
    tabla.hAlign = "LEFT"
    flujo.append(tabla)

    salida.parent.mkdir(parents=True, exist_ok=True)
    top = 1.0 * inch if not logo else max(1.0 * inch, (0.5 + logo[2] + 0.3) * inch)
    doc = SimpleDocTemplate(
        str(salida), pagesize=letter, leftMargin=inch, rightMargin=inch, topMargin=top, bottomMargin=inch,
        title="Carta NIP", author=d.empresa,
    )
    doc.build(flujo, onFirstPage=membrete, onLaterPages=membrete)
    return salida
