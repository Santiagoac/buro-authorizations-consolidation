"""Genera los paquetes por lote: layout filtrado + carta NIP (docx/pdf) + excepciones."""
from __future__ import annotations

import csv
import io
import zipfile
from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path
from typing import Iterable, List, Optional

import openpyxl

from . import carta as carta_mod
from .cruce import (
    ESTADOS,
    LOTE_LISTO,
    LOTE_PARCIAL,
    NO_ENCONTRADA,
    PROBABLE,
    SIN_LAYOUT,
    Conciliacion,
    Lote,
    nombre_fila,
)
from .lectores import COL_FECHA, PRODUCTOS, Insumos, _fecha

COLUMNAS_EXCEPCION = [
    "Estado", "Entidad", "Clave", "Mes", "Folio", "Referencia / Id Consulta", "RFC", "Nombre",
    "Fecha Consulta", "Dias", "Usuario", "Nota", "Transacción sugerida", "Layout sugerido",
]


@dataclass
class Paquete:
    lote: Lote
    carpeta: Path
    filas: int
    archivos: List[Path]


def _fila_excepcion(lote: Lote, r) -> list:
    q = r.requerida
    return [
        r.estado, q.entidad, q.clave, lote.mes, q.folio, q.llave, q.rfc, q.nombre,
        q.fecha.isoformat() if q.fecha else "", q.dias, q.usuario, r.nota,
        r.fila[1] if r.fila else "", r.layout.nombre_archivo if r.layout else "",
    ]


def escribir_excepciones(lotes: Iterable[Lote], ruta: Path, estados=(PROBABLE, NO_ENCONTRADA, SIN_LAYOUT)) -> int:
    wb = openpyxl.Workbook(write_only=True)
    ws = wb.create_sheet("Excepciones")
    ws.append(COLUMNAS_EXCEPCION)
    n = 0
    for lote in lotes:
        for r in lote.resultados:
            if r.estado in estados:
                ws.append(_fila_excepcion(lote, r))
                n += 1
    ruta.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(ruta))
    return n


def escribir_cobertura(conc: Conciliacion, ruta: Path) -> None:
    wb = openpyxl.Workbook(write_only=True)
    ws = wb.create_sheet("Cobertura")
    ws.append(["Mes", "Entidad", "Clave", "Producto", "Estado lote", "Requeridas", *ESTADOS])
    for l in conc.lotes:
        c = l.conteo()
        ws.append([l.mes, l.entidad, l.clave, l.producto or "?", l.estado, len(l.resultados), *(c[e] for e in ESTADOS)])
    ws2 = wb.create_sheet("Layouts faltantes")
    ws2.append(["Producto", "Mes", "Requeridas sin layout"])
    for p, m, n in conc.faltantes:
        ws2.append([p, m, n])
    ruta.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(ruta))


def escribir_layout(filas, ruta: Path) -> None:
    """Escribe las filas con el mismo formato del layout original de Moffin."""
    primero = filas[0][0]
    buf = io.StringIO()
    w = csv.writer(buf, lineterminator=primero.salto_linea)
    w.writerow(primero.encabezado)
    for _, f in filas:
        w.writerow(f)
    datos = buf.getvalue().encode("utf-8")
    if primero.con_bom:
        datos = b"\xef\xbb\xbf" + datos
    ruta.parent.mkdir(parents=True, exist_ok=True)
    ruta.write_bytes(datos)


def registros_carta(filas) -> List[str]:
    vistos, salida = set(), []
    for _, f in filas:
        n = nombre_fila(f)
        if n and n not in vistos:
            vistos.add(n)
            salida.append(n)
    return salida


def periodo_lote(lote: Lote, filas, modo: str):
    if modo == "real":
        fechas = [x for x in (_fecha(f[COL_FECHA]) for _, f in filas) if x]
        if fechas:
            return min(fechas), max(fechas)
    return carta_mod.periodo_de_mes(lote.mes)


def generar_paquete(
    lote: Lote,
    cfg: dict,
    salida: Path,
    *,
    incluir_probables: bool = False,
    pdf: bool = True,
    fecha_carta: Optional[date] = None,
    firmante: Optional[str] = None,
    vobo: Optional[str] = None,
) -> Optional[Paquete]:
    filas = lote.filas_paquete(incluir_probables)
    if not filas:
        return None
    carpeta = salida / lote.id
    archivos: List[Path] = []

    p = carpeta / f"layout_{lote.id}.csv"
    escribir_layout(filas, p)
    archivos.append(p)

    ini, fin = periodo_lote(lote, filas, cfg["carta"].get("periodo", "mes"))
    datos = carta_mod.datos_desde_config(
        cfg, total=len(filas), periodo_inicio=ini, periodo_fin=fin,
        registros=registros_carta(filas), fecha=fecha_carta, firmante=firmante, vobo=vobo,
    )
    archivos.append(carta_mod.generar_docx(datos, carpeta / f"carta_nip_{lote.id}.docx"))
    if pdf:
        archivos.append(carta_mod.generar_pdf(datos, carpeta / f"carta_nip_{lote.id}.pdf"))

    c = lote.conteo()
    if c[PROBABLE] + c[NO_ENCONTRADA] + c[SIN_LAYOUT]:
        p = carpeta / f"excepciones_{lote.id}.xlsx"
        escribir_excepciones([lote], p)
        archivos.append(p)

    resumen = carpeta / "resumen.txt"
    layouts = sorted({(l.nombre_archivo, l.sha256) for l, _ in filas})
    lineas = [
        f"Lote: {lote.id}",
        f"Entidad: {lote.entidad} · Clave: {lote.clave} · Producto: {PRODUCTOS.get(lote.producto, ('', lote.producto or '?'))[1]}",
        f"Estado del lote: {lote.estado}",
        f"Generado: {datetime.now():%Y-%m-%d %H:%M}",
        "",
        f"Requeridas por Buró: {len(lote.resultados)}",
        *(f"  {e}: {c[e]}" for e in ESTADOS),
        f"Filas en el layout enviado: {len(filas)} (probables incluidas: {'sí' if incluir_probables else 'no'})",
        f"Nombres en la carta: {len(datos.registros)}",
        f"Periodo de la carta: {ini:%d-%m-%Y} al {fin:%d-%m-%Y}",
        f"Firma: {datos.firmante.nombre} ({datos.firmante.puesto}) · Vo.Bo.: {datos.vobo.nombre} ({datos.vobo.puesto})",
        "",
        "Layouts de origen (SHA-256):",
        *(f"  {n}  {h}" for n, h in layouts),
    ]
    if lote.estado == LOTE_PARCIAL:
        lineas.insert(3, f"ATENCIÓN: {c[SIN_LAYOUT]} requeridas de este lote no tienen layout cargado.")
    resumen.write_text("\n".join(lineas) + "\n", encoding="utf-8")
    archivos.append(resumen)
    return Paquete(lote, carpeta, len(filas), archivos)


def generar_todo(
    conc: Conciliacion,
    insumos: Insumos,
    cfg: dict,
    salida: Path,
    *,
    incluir_parciales: bool = False,
    incluir_probables: bool = False,
    pdf: bool = True,
    fecha_carta: Optional[date] = None,
    firmante: Optional[str] = None,
    vobo: Optional[str] = None,
    lotes: Optional[List[str]] = None,
    progreso=None,
) -> List[Paquete]:
    salida.mkdir(parents=True, exist_ok=True)
    estados_ok = {LOTE_LISTO, LOTE_PARCIAL} if incluir_parciales else {LOTE_LISTO}
    elegidos = [l for l in conc.lotes if l.estado in estados_ok and (lotes is None or l.id in lotes)]
    paquetes = []
    for i, lote in enumerate(elegidos):
        if progreso:
            progreso(i, len(elegidos), lote.id)
        pq = generar_paquete(
            lote, cfg, salida, incluir_probables=incluir_probables, pdf=pdf,
            fecha_carta=fecha_carta, firmante=firmante, vobo=vobo,
        )
        if pq:
            paquetes.append(pq)

    escribir_cobertura(conc, salida / "cobertura.xlsx")
    escribir_excepciones(conc.lotes, salida / "excepciones_todas.xlsx", estados=(PROBABLE, NO_ENCONTRADA))
    no_enc = [r.requerida for l in conc.lotes for r in l.resultados if r.estado == NO_ENCONTRADA]
    (salida / "no_encontradas_para_metabase.txt").write_text(
        "# Referencias (PF) / Id Consulta (PM) que Buró pide y no están en ningún layout cargado.\n"
        "# Úsalas en un WHERE ... IN (...) en Metabase.\n"
        + "\n".join(f"{q.entidad}\t{q.clave}\t{q.llave}\t{q.rfc}\t{q.fecha or ''}" for q in no_enc)
        + "\n",
        encoding="utf-8",
    )
    entradas = [f"Reporte {r.entidad}: {r.nombre_archivo}  {r.sha256}" for r in insumos.reportes]
    entradas += [f"Layout {l.producto} {l.mes}: {l.nombre_archivo}  {l.sha256}" for l in insumos.layouts]
    t = conc.totales()
    (salida / "resumen_general.txt").write_text(
        "\n".join(
            [f"Generado: {datetime.now():%Y-%m-%d %H:%M}", f"Paquetes generados: {len(paquetes)}", ""]
            + [f"{e}: {t[e]}" for e in ESTADOS]
            + ["", "Insumos (SHA-256):"] + [f"  {x}" for x in entradas]
        ) + "\n",
        encoding="utf-8",
    )
    return paquetes


def paquete_en_memoria(lote: Lote, cfg: dict, **kwargs) -> dict:
    """Genera el paquete de un lote y lo regresa como {nombre_archivo: bytes} (para descargas en la UI)."""
    import tempfile

    with tempfile.TemporaryDirectory() as tmp:
        pq = generar_paquete(lote, cfg, Path(tmp), **kwargs)
        if not pq:
            return {}
        return {p.name: p.read_bytes() for p in pq.archivos}


def zip_archivos(archivos: dict) -> bytes:
    """{ruta_en_zip: bytes} → zip."""
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        for nombre, datos in archivos.items():
            z.writestr(nombre, datos)
    return buf.getvalue()


def zip_carpeta(carpeta: Path) -> bytes:
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        for p in sorted(carpeta.rglob("*")):
            if p.is_file():
                z.write(p, p.relative_to(carpeta))
    return buf.getvalue()
