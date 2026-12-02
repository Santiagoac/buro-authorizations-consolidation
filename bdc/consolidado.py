"""Consolidado: un solo layout y una sola carta por producto con todo lo pendiente.

Es lo que Buró pide desde oct-2026 (analistas de PM y de PF), en lugar de un paquete por mes:
- Solo entran las consultas que todavía no están en la bitácora de envíos.
- La carta lista **folios** de Buró, no nombres.
- PF: va el `Folio` de Buró; si el layout trae vacío "No. folio de consulta BC" (prospector), se llena con él.
- PM: el folio es el Id Consulta a 10 dígitos. En los cruces probables (el ID del layout no coincide) se
  usa el folio de Buró en "No. transacción" y en "No. folio de consulta BC", como pidió Buró PM.
- PF: en los probables (mismo ID con otra fecha, o misma persona con otro ID) se mandan los datos de la
  consulta de Buró —Referencia, fecha de consulta y Folio— y el resto (nombre, RFC, dirección) sale del
  registro de Moffin. Así lo indicó Buró PF en nov-2026. Cada ajuste queda en el control.xlsx.
- "S" se normaliza a "Si" en las columnas de NIP y leyenda (layouts viejos de prospector).
- El layout se manda en .zip y se parte si pesa más del límite, porque el servidor de Buró rebota ~11 MB.
"""
from __future__ import annotations

import csv
import io
import zipfile
from collections import defaultdict
from dataclasses import dataclass, field
from datetime import date
from typing import Dict, List, Optional, Set, Tuple

import openpyxl

from . import carta as carta_mod
from .bitacora import Llave, llave_de
from .cruce import CRUZADA, PROBABLE, Conciliacion, Lote
from .lectores import COL_FECHA, COL_TRANSACCION, PRODUCTOS, Layout, _fecha

COL_NIP = 11
COL_LEYENDA = 12
COL_FOLIO_BC = 14

NOMBRE = {"informe_pf": "PF_InformeBuro", "prospector_pf": "PF_Prospector", "pm": "PM"}
MAX_ZIP_POR_DEFECTO = 4_000_000  # bytes de layout por correo; con el PDF queda < ~6 MB codificado


@dataclass
class Consolidado:
    producto: str
    filas: List[List[str]] = field(default_factory=list)
    folios: List[str] = field(default_factory=list)
    layout_base: Optional[Layout] = None
    llaves_por_lote: Dict[str, Tuple[Lote, List[Llave]]] = field(default_factory=dict)
    ajustes: List[list] = field(default_factory=list)  # PM: filas donde se usó el folio de Buró
    fuera: List[list] = field(default_factory=list)  # pendientes que no entran (probables PF, no encontradas, sin layout)
    ya_enviadas: int = 0

    @property
    def entidad(self) -> str:
        return PRODUCTOS[self.producto][0]

    @property
    def nombre(self) -> str:
        return NOMBRE[self.producto]

    @property
    def total(self) -> int:
        return len(self.filas)

    @property
    def periodo(self) -> Tuple[Optional[date], Optional[date]]:
        fechas = [x for x in (_fecha(f[COL_FECHA]) for f in self.filas) if x]
        return (min(fechas), max(fechas)) if fechas else (None, None)

    @property
    def meses(self) -> List[str]:
        return sorted({l.mes for l, _ in self.llaves_por_lote.values()})

    def llaves(self) -> List[Llave]:
        return [k for _, ks in self.llaves_por_lote.values() for k in ks]


def _normalizar_si(f: List[str]) -> None:
    for i in (COL_NIP, COL_LEYENDA):
        if i < len(f) and f[i].strip().upper() == "S":
            f[i] = "Si"


def armar(conc: Conciliacion, producto: str, enviadas: Set[Llave], incluir_probables_pf: bool = False) -> Consolidado:
    """Junta en un solo paquete todo lo pendiente de `producto` que no se ha enviado."""
    cons = Consolidado(producto)
    pm = producto == "pm"
    estados = {CRUZADA, PROBABLE} if (pm or incluir_probables_pf) else {CRUZADA}
    vistos = set()
    filas_usadas = set()  # (layout, transacción): una fila del layout no se manda dos veces
    ordenables = []
    for lote in conc.lotes:
        if lote.producto != producto:
            continue
        for r in lote.resultados:
            q = r.requerida
            k = llave_de(q)
            if k in vistos:
                continue
            vistos.add(k)
            if k in enviadas:
                cons.ya_enviadas += 1
                continue
            if r.fila is None or r.estado not in estados:
                cons.fuera.append([r.estado, q.folio, q.llave, q.clave, q.rfc, q.nombre, str(q.fecha or ""), r.nota])
                continue
            # Los probables llevan los IDs de Buró, así que pueden reutilizar la fila de Moffin de esa persona.
            fila_k = (r.layout.sha256, r.fila[COL_TRANSACCION])
            if r.estado == CRUZADA:
                if fila_k in filas_usadas:
                    cons.fuera.append([r.estado, q.folio, q.llave, q.clave, q.rfc, q.nombre, str(q.fecha or ""),
                                       "La fila del layout ya va en el consolidado por otra consulta"])
                    continue
                filas_usadas.add(fila_k)
            f = list(r.fila)
            _normalizar_si(f)
            if pm:
                folio = q.llave.zfill(10)
                if r.estado == PROBABLE:
                    cons.ajustes.append([folio, f[COL_TRANSACCION], q.rfc, f[6] if len(f) > 6 else "",
                                         str(q.fecha or ""), f[COL_FECHA], q.nombre, r.nota])
                    f[COL_TRANSACCION] = folio
                    if len(f) > COL_FOLIO_BC:
                        f[COL_FOLIO_BC] = folio
            else:
                folio = q.folio
                if r.estado == PROBABLE:
                    cons.ajustes.append([folio, f[COL_TRANSACCION], q.rfc, f[6] if len(f) > 6 else "",
                                         str(q.fecha or ""), f[COL_FECHA], q.nombre, r.nota])
                    f[COL_TRANSACCION] = q.llave
                    if q.fecha:
                        f[COL_FECHA] = q.fecha.strftime("%d/%m/%Y")
                    if len(f) > COL_FOLIO_BC:
                        f[COL_FOLIO_BC] = folio
                elif len(f) > COL_FOLIO_BC and not f[COL_FOLIO_BC].strip():
                    f[COL_FOLIO_BC] = folio
            ordenables.append((q.fecha or date.min, folio, f, r.layout))
            cons.llaves_por_lote.setdefault(lote.id, (lote, []))[1].append(k)
    ordenables.sort(key=lambda x: (x[0], x[1]))
    cons.filas = [f for _, _, f, _ in ordenables]
    cons.folios = [fo for _, fo, _, _ in ordenables]
    cons.layout_base = ordenables[0][3] if ordenables else None
    return cons


def _csv(cons: Consolidado, filas: List[List[str]]) -> bytes:
    base = cons.layout_base
    buf = io.StringIO()
    w = csv.writer(buf, lineterminator=base.salto_linea)
    w.writerow(base.encabezado)
    w.writerows(filas)
    return (b"\xef\xbb\xbf" if base.con_bom else b"") + buf.getvalue().encode("utf-8")


def _zip(nombre: str, datos: bytes) -> bytes:
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED, compresslevel=9) as z:
        z.writestr(nombre, datos)
    return buf.getvalue()


def layouts_zip(cons: Consolidado, max_bytes: int = MAX_ZIP_POR_DEFECTO) -> Dict[str, bytes]:
    """Layout en .zip; si pesa más de `max_bytes` se parte en N zips de tamaño parecido."""
    base = f"layout_{cons.nombre}_consolidado"
    n = 1
    while True:
        tam = -(-len(cons.filas) // n)
        partes = [cons.filas[i * tam:(i + 1) * tam] for i in range(n)]
        nombres = [f"{base}_parte{i + 1}de{n}" if n > 1 else base for i in range(n)]
        zips = {f"{nm}.zip": _zip(f"{nm}.csv", _csv(cons, p)) for nm, p in zip(nombres, partes)}
        if max(len(z) for z in zips.values()) <= max_bytes or tam <= 1:
            return zips
        n += 1


def destinatario(cfg: dict, entidad: str) -> List[str]:
    if entidad == "PF" and cfg.get("destinatario_pf"):
        return list(cfg["destinatario_pf"])
    return list(cfg.get("destinatario") or [])


def datos_carta(cons: Consolidado, cfg: dict, *, fecha=None, firmante=None, vobo=None) -> carta_mod.DatosCarta:
    ini, fin = cons.periodo
    d = carta_mod.datos_desde_config(
        cfg, total=cons.total, periodo_inicio=ini, periodo_fin=fin, registros=cons.folios,
        fecha=fecha, firmante=firmante, vobo=vobo,
    )
    d.destinatario = destinatario(cfg, cons.entidad)
    return d


def control_xlsx(cons: Consolidado) -> bytes:
    """Solo para revisión interna: ajustes con datos de Buró y pendientes que no entraron."""
    wb = openpyxl.Workbook(write_only=True)
    ws = wb.create_sheet("Ajustes con datos de Buró")
    ws.append(["Folio Buró (usado)", "Transacción original Moffin", "RFC Buró", "RFC layout",
               "Fecha consulta Buró (usada en PF)", "Fecha autorización original Moffin", "Nombre Buró", "Por qué"])
    for a in cons.ajustes:
        ws.append(a)
    ws2 = wb.create_sheet("No incluidas")
    ws2.append(["Estado", "Folio Buró", "Referencia / Id", "Clave", "RFC", "Nombre", "Fecha consulta", "Nota"])
    for x in cons.fuera:
        ws2.append(x)
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def generar(cons: Consolidado, cfg: dict, *, pdf: bool = True, fecha=None, firmante=None, vobo=None) -> Dict[str, bytes]:
    """{nombre_archivo: bytes}: zip(s) del layout, carta PDF/Word y control.xlsx."""
    import tempfile
    from pathlib import Path

    if not cons.filas:
        return {}
    max_mb = (cfg.get("consolidado") or {}).get("max_mb_por_correo", MAX_ZIP_POR_DEFECTO / 1_000_000)
    archivos = layouts_zip(cons, int(float(max_mb) * 1_000_000))
    d = datos_carta(cons, cfg, fecha=fecha, firmante=firmante, vobo=vobo)
    pre = "carta_nip" if cons.entidad == "PM" else "carta_responsiva_nip"
    with tempfile.TemporaryDirectory() as tmp:
        t = Path(tmp)
        if pdf:
            archivos[f"{pre}_{cons.nombre}_consolidado.pdf"] = carta_mod.generar_pdf(d, t / "c.pdf").read_bytes()
        archivos[f"{pre}_{cons.nombre}_consolidado.docx"] = carta_mod.generar_docx(d, t / "c.docx").read_bytes()
    archivos[f"control_{cons.nombre}_consolidado.xlsx"] = control_xlsx(cons)
    return archivos


def correos(archivos: Dict[str, bytes]) -> List[Dict[str, bytes]]:
    """Adjuntos de cada correo: la carta PDF en todos y una parte del layout en cada uno."""
    pdfs = {n: d for n, d in archivos.items() if n.endswith(".pdf")}
    zips = sorted(n for n in archivos if n.endswith(".zip"))
    return [{**pdfs, z: archivos[z]} for z in zips]


def marcar_enviado(bitacora, cons: Consolidado, nota: str = "") -> int:
    """Registra en la bitácora cada consulta del consolidado, en su lote mensual."""
    for lote, ks in cons.llaves_por_lote.values():
        bitacora.marcar_enviado(lote, ks, nota=nota)
    return cons.total
