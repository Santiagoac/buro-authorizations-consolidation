"""Lectura de los insumos: reportes de pendientes de Buró y layouts de Moffin.

Los archivos se detectan por su contenido (encabezados / formato de IDs),
no por su nombre.
"""
from __future__ import annotations

import csv
import hashlib
import io
import re
import zipfile
from collections import Counter
from dataclasses import dataclass, field
from datetime import date, datetime
from pathlib import Path
from typing import BinaryIO, Dict, Iterable, List, Optional, Tuple, Union

import openpyxl

Fuente = Union[str, Path, bytes, BinaryIO]

PRODUCTOS = {
    "informe_pf": ("PF", "Persona Física"),
    "prospector_pf": ("PF", "Prospector"),
    "pm": ("PM", "Persona Moral"),
}

_ENCABEZADO_PF = "Folio"
_ENCABEZADO_PM = "Id Consulta"


class ErrorInsumo(ValueError):
    """Archivo que no tiene el formato esperado."""


@dataclass
class Requerida:
    """Una consulta que Buró tiene en PENDIENTE y pide comprobar."""

    entidad: str  # "PF" | "PM"
    clave: str
    llave: str  # PF: Referencia · PM: Id Consulta
    folio: str
    nombre: str
    rfc: str
    fecha: Optional[date]
    tipo: str
    estatus: str
    dias: str
    usuario: str

    @property
    def mes(self) -> str:
        return self.fecha.strftime("%Y-%m") if self.fecha else "sin-fecha"


@dataclass
class ReportePendientes:
    entidad: str
    nombre_archivo: str
    sha256: str
    fecha_generacion: str
    total_declarado: Optional[int]
    requeridas: List[Requerida]
    avisos: List[str] = field(default_factory=list)
    # "listado": Listado de conciliación (todo lo pendiente, reemplaza al anterior).
    # "consultas": Reporte de Consultas de un periodo; solo reemplaza los meses que trae.
    alcance: str = "listado"

    @property
    def meses(self) -> List[str]:
        return sorted({q.mes for q in self.requeridas if q.fecha})


@dataclass
class Layout:
    """Layout mensual de Moffin para un producto."""

    nombre_archivo: str
    sha256: str
    producto: str
    mes: str
    encabezado: List[str]
    filas: List[List[str]]
    con_bom: bool
    salto_linea: str
    avisos: List[str] = field(default_factory=list)

    @property
    def entidad(self) -> str:
        return PRODUCTOS[self.producto][0]


# Índices de columna del layout (misma estructura en los tres productos)
COL_TRANSACCION = 1
COL_FECHA = 2
COL_NOMBRE = 3
COL_PATERNO = 4
COL_MATERNO = 5
COL_RFC = 6


def _bytes(fuente: Fuente) -> bytes:
    if isinstance(fuente, (str, Path)):
        return Path(fuente).read_bytes()
    if isinstance(fuente, bytes):
        return fuente
    datos = fuente.read()
    return datos if isinstance(datos, bytes) else datos.encode()


def sha256(datos: bytes) -> str:
    return hashlib.sha256(datos).hexdigest()


def _texto(v) -> str:
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))  # BCNET exporta los IDs como 9900000001.0
    return str(v).strip()


def _fecha(v) -> Optional[date]:
    if v is None or v == "":
        return None
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    s = str(v).strip()
    for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y"):
        try:
            return datetime.strptime(s[:10], fmt).date()
        except ValueError:
            continue
    return None


# "Reporte de Consultas" de BCNET (nov-2026): mismas columnas con otros nombres.
_SINONIMOS = {
    "Id Línea": "Clave", "R.F.C.": "RFC", "Status": "Estatus", "Días Trans.": "Dias", "Tipo Producto": "Tipo",
}


def leer_pendientes(fuente: Fuente, nombre_archivo: str = "") -> ReportePendientes:
    """Lee un reporte de pendientes de BCNET (PF o PM).

    Acepta el 'Reporte de Listado / Conciliación' (todo lo pendiente) y el 'Reporte de Consultas'
    (las consultas de un periodo, con encabezados distintos e IDs como número).
    """
    datos = _bytes(fuente)
    if not nombre_archivo and isinstance(fuente, (str, Path)):
        nombre_archivo = Path(fuente).name
    try:
        wb = openpyxl.load_workbook(io.BytesIO(datos), read_only=True, data_only=True)
    except Exception as e:  # noqa: BLE001
        raise ErrorInsumo(f"{nombre_archivo}: no es un Excel válido ({e})") from e
    ws = wb.worksheets[0]
    # El archivo de BCNET reporta mal su rango; sin esto parece vacío.
    ws.reset_dimensions()

    encabezado: Optional[List[str]] = None
    entidad = ""
    alcance = "listado"
    total_encontradas: Optional[int] = None
    fecha_gen = ""
    total: Optional[int] = None
    requeridas: List[Requerida] = []
    avisos: List[str] = []

    for fila in ws.iter_rows(values_only=True):
        if not fila:
            continue
        if encabezado is None:
            primero = _texto(fila[0])
            if primero.startswith("Reporte de Consultas"):
                alcance = "consultas"
            if primero.startswith("Fecha de Generaci"):
                fecha_gen = _texto(fila[1]) if len(fila) > 1 else ""
                for i, v in enumerate(fila):
                    if _texto(v).startswith("Total de resultados") and i + 1 < len(fila):
                        try:
                            total = int(float(_texto(fila[i + 1])))
                        except ValueError:
                            pass
            if primero in (_ENCABEZADO_PF, _ENCABEZADO_PM):
                encabezado = [_SINONIMOS.get(_texto(c), _texto(c)) for c in fila]
                # El reporte de consultas PF también empieza con "Id Consulta"; lo distingue "Referencia".
                entidad = "PF" if primero == _ENCABEZADO_PF or "Referencia" in encabezado else "PM"
            continue
        if not _texto(fila[0]):
            ultimo = _texto(fila[-1])
            if ultimo.startswith("Total de consultas encontradas:"):
                try:
                    total_encontradas = int(float(ultimo.split(":")[1]))
                except ValueError:
                    pass
            continue
        d = dict(zip(encabezado, fila))
        if entidad == "PF":
            llave = _texto(d.get("Referencia"))
            folio = _texto(d.get("Folio") or d.get("Id Consulta"))
        else:
            llave = _texto(d.get("Id Consulta"))
            folio = llave
        requeridas.append(
            Requerida(
                entidad=entidad,
                clave=_texto(d.get("Clave")),
                llave=llave,
                folio=folio,
                nombre=" ".join(_texto(d.get("Nombre")).split()),
                rfc=_texto(d.get("RFC")),
                fecha=_fecha(d.get("Fecha Consulta")),
                tipo=_texto(d.get("Tipo")),
                estatus=_texto(d.get("Estatus")),
                dias=_texto(d.get("Dias")),
                usuario=_texto(d.get("Usuario")),
            )
        )
    wb.close()

    if encabezado is None:
        raise ErrorInsumo(
            f"{nombre_archivo}: no encontré la fila de encabezados "
            "('Folio' para PF o 'Id Consulta' para PM). ¿Es el listado de conciliación de BCNET?"
        )
    if total_encontradas is not None:
        total = total_encontradas  # el encabezado del reporte de consultas cuenta también los subtotales por día
    no_pend = sum(1 for r in requeridas if r.estatus.upper() != "PENDIENTE")
    if no_pend:
        avisos.append(f"{no_pend} filas no están en estatus PENDIENTE; se procesan igual.")
    if total is not None and total != len(requeridas):
        avisos.append(f"El reporte declara {total} resultados pero se leyeron {len(requeridas)}.")
    sin_fecha = sum(1 for r in requeridas if r.fecha is None)
    if sin_fecha:
        avisos.append(f"{sin_fecha} filas sin 'Fecha Consulta' válida.")

    return ReportePendientes(
        entidad=entidad,
        nombre_archivo=nombre_archivo,
        sha256=sha256(datos),
        fecha_generacion=fecha_gen,
        total_declarado=total,
        requeridas=requeridas,
        avisos=avisos,
        alcance=alcance,
    )


def combinar_reportes(reportes: List[ReportePendientes]) -> List[Requerida]:
    """Lo que Buró pide hoy, a partir de los reportes en el orden en que se cargaron.

    Un listado de conciliación reemplaza todo lo anterior de su entidad. Un reporte de consultas solo
    reemplaza lo que caía entre su primera y su última fecha de consulta; lo demás sigue vigente.
    """
    por_entidad: Dict[str, Dict[str, Requerida]] = {}
    for rep in reportes:
        base = por_entidad.setdefault(rep.entidad, {})
        if rep.alcance == "listado":
            base.clear()
        else:
            fechas = [q.fecha for q in rep.requeridas if q.fecha]
            if fechas:
                ini, fin = min(fechas), max(fechas)
                for k in [k for k, q in base.items() if q.fecha and ini <= q.fecha <= fin]:
                    del base[k]
        for q in rep.requeridas:
            base[q.llave] = q
    return [q for base in por_entidad.values() for q in base.values()]


_RE_PROSPECTOR = re.compile(r"^[0-9a-f]{8}-[0-9a-f-]+$", re.I)
_RE_INFORME = re.compile(r"^[0-9a-f]{20,32}$", re.I)
_RE_PM = re.compile(r"^\d{1,12}$")


def producto_de_transaccion(t: str) -> Optional[str]:
    t = t.strip()
    if _RE_PM.match(t):
        return "pm"
    if _RE_PROSPECTOR.match(t):
        return "prospector_pf"
    if _RE_INFORME.match(t):
        return "informe_pf"
    return None


def _es_encabezado_layout(enc: List[str]) -> bool:
    if len(enc) < 7:
        return False
    a = enc[1].lower()
    return enc[0].strip().lower().startswith("no.") and "transacci" in a


def leer_layout(fuente: Fuente, nombre_archivo: str = "") -> Layout:
    datos = _bytes(fuente)
    if not nombre_archivo and isinstance(fuente, (str, Path)):
        nombre_archivo = Path(fuente).name
    con_bom = datos.startswith(b"\xef\xbb\xbf")
    try:
        texto = datos.decode("utf-8-sig")
    except UnicodeDecodeError:
        texto = datos.decode("latin-1")
    salto = "\r\n" if "\r\n" in texto[:5000] else "\n"
    filas = list(csv.reader(io.StringIO(texto, newline="")))
    if filas and filas[0] and filas[0][0].strip().lower() == "reference" and _es_encabezado_layout(filas[0][1:]):
        # Formato viejo de Moffin (2023 y principios de 2024): una columna extra `reference`
        # al inicio con el ID que Buró tiene como Referencia, y `No. transacción` vacío.
        # Se convierte al formato actual moviendo `reference` a `No. transacción`.
        convertidas = [filas[0][1:]]
        for f in filas[1:]:
            if not f:
                continue
            nueva = f[1:]
            if len(nueva) > COL_TRANSACCION and not nueva[COL_TRANSACCION].strip():
                nueva[COL_TRANSACCION] = f[0]
            convertidas.append(nueva)
        filas = convertidas
    if not filas or not _es_encabezado_layout(filas[0]):
        raise ErrorInsumo(f"{nombre_archivo}: no tiene el encabezado de layout de Moffin.")
    encabezado, cuerpo = filas[0], [f for f in filas[1:] if any(c.strip() for c in f)]
    if not cuerpo:
        raise ErrorInsumo(f"{nombre_archivo}: el layout no tiene filas.")
    avisos: List[str] = []

    con_id = [f for f in cuerpo if len(f) > COL_TRANSACCION and f[COL_TRANSACCION].strip()]
    if len(con_id) != len(cuerpo):
        avisos.append(
            f"{len(cuerpo) - len(con_id)} filas sin 'No. transaccion' (consultas sin ID); no se pueden cruzar."
        )
    if not con_id:
        raise ErrorInsumo(f"{nombre_archivo}: ninguna fila tiene 'No. transaccion'.")
    productos = Counter(producto_de_transaccion(f[COL_TRANSACCION]) for f in con_id)
    producto, n = productos.most_common(1)[0]
    if producto is None:
        raise ErrorInsumo(f"{nombre_archivo}: no reconozco el formato de 'No. transaccion'.")
    if n != len(con_id):
        avisos.append(f"{len(con_id) - n} filas con 'No. transaccion' de otro formato.")

    meses = Counter(
        (_fecha(f[COL_FECHA]) or date.min).strftime("%Y-%m") for f in cuerpo if len(f) > COL_FECHA
    )
    mes, n_mes = meses.most_common(1)[0]
    if len(meses) > 1:
        avisos.append(
            "Fechas de varios meses: "
            + ", ".join(f"{m} ({c})" for m, c in sorted(meses.items()))
        )
    return Layout(
        nombre_archivo=nombre_archivo,
        sha256=sha256(datos),
        producto=producto,
        mes=mes,
        encabezado=encabezado,
        filas=cuerpo,
        con_bom=con_bom,
        salto_linea=salto,
        avisos=avisos,
    )


def expandir_rutas(rutas: Iterable[Union[str, Path]]) -> List[Tuple[str, bytes]]:
    """Convierte archivos, carpetas y .zip en una lista (nombre, bytes)."""
    salida: List[Tuple[str, bytes]] = []
    for r in rutas:
        p = Path(r)
        if p.is_dir():
            for h in sorted(p.rglob("*")):
                if h.is_file() and h.suffix.lower() in (".csv", ".xlsx", ".zip"):
                    salida.extend(expandir_rutas([h]))
        elif p.suffix.lower() == ".zip":
            salida.extend(expandir_zip(p.name, p.read_bytes()))
        elif p.is_file():
            salida.append((p.name, p.read_bytes()))
        else:
            raise ErrorInsumo(f"No existe: {p}")
    return salida


def expandir_zip(nombre: str, datos: bytes) -> List[Tuple[str, bytes]]:
    salida = []
    with zipfile.ZipFile(io.BytesIO(datos)) as z:
        for info in z.infolist():
            base = Path(info.filename).name
            if info.is_dir() or base.startswith(("._", "~$")):
                continue
            if base.lower().endswith((".csv", ".xlsx")):
                salida.append((base, z.read(info)))
    return salida


@dataclass
class Insumos:
    reportes: List[ReportePendientes]
    layouts: List[Layout]
    errores: List[str]


def clasificar_archivos(archivos: Iterable[Tuple[str, bytes]]) -> Insumos:
    """Detecta qué es cada archivo y lo lee. Los errores no detienen el resto."""
    reportes: List[ReportePendientes] = []
    layouts: List[Layout] = []
    errores: List[str] = []
    vistos = set()
    for nombre, datos in archivos:
        h = sha256(datos)
        if h in vistos:
            errores.append(f"{nombre}: archivo duplicado, se ignora.")
            continue
        vistos.add(h)
        try:
            if nombre.lower().endswith(".zip"):
                sub = clasificar_archivos(expandir_zip(nombre, datos))
                reportes += sub.reportes
                layouts += sub.layouts
                errores += sub.errores
            elif datos[:2] == b"PK":
                reportes.append(leer_pendientes(datos, nombre))
            else:
                layouts.append(leer_layout(datos, nombre))
        except ErrorInsumo as e:
            errores.append(str(e))
    return Insumos(reportes=reportes, layouts=layouts, errores=errores)
