"""Auditoría de firmas de Círculo de Crédito (CdC): layout NIP-CIEC.

Círculo pide la evidencia del 100% de las consultas que aparecen como *Firmas pendientes de auditar*
en su portal (Autoservicio 360). Para las consultas autorizadas por NIP la evidencia es un layout con
16 columnas fijas, que se sube en *Carga masiva → NIP*.

Insumos:
- **Reporte de pendientes** que se descarga del portal 360 (``<otorgante>_Reporte_Consultas_Firmas_
  Pendientes_De_Auditar.xlsx``). Es la fuente de verdad de folio, nombre, RFC, fecha y hora de consulta.
- **Evidencia** de Moffin con las mismas columnas del layout de Círculo (.csv o .xlsx). Aporta fecha y
  hora de aprobación, domicilio y las confirmaciones de NIP, leyenda y términos. Puede traer una columna
  ``ESTATUS_MOFFIN``; ``NO_ENCONTRADA`` significa que Moffin no tiene la autorización.

Reglas de Círculo (anotaciones del formato, nov-2026):
- Fechas en texto ``AAAA/MM/DD`` y horas en texto de 24 h ``HH:MM:SS``.
- La aprobación (NIP) debe ser anterior o igual a la consulta.
- Nombre, RFC, fecha y hora de consulta tienen que ser los mismos que quedaron registrados en Círculo.
- ``INGRESO_NIP_CIEC``, ``RESPUESTA_LEYENDA_DE_AUTORIZACION`` y ``ACEPTACION_TERMINOS_Y_CONDICIONES``
  solo llevan ``SI``.
- Nombre del archivo: otorgante a 6 dígitos + fecha de envío AAMMDD + PF/PM + número de entrega del día
  a 2 dígitos (p. ej. ``000123261125PF01.xlsx``).

Lo que no tiene evidencia no se inventa: queda en la lista de *sin evidencia* para el equipo técnico o
para una carta aclaratoria.
"""
from __future__ import annotations

import csv
import io
import re
import warnings
from dataclasses import dataclass, field
from datetime import date, datetime
from pathlib import Path
from typing import Dict, Iterable, List, Optional, Sequence

import openpyxl
from openpyxl.styles import Font

from .lectores import ErrorInsumo, Fuente, _bytes, _texto

COLUMNAS = [
    "FOLIO_CDC", "FECHA_APROBACION_DE_CONSULTA", "HORA_APROBACION_DE_CONSULTA", "NOMBRE_CLIENTE", "RFC",
    "CALLE_NUMERO", "COLONIA", "CIUDAD", "Estado", "TIPO_CONSULTA", "USUARIO", "FECHA_CONSULTA", "HORA_CONSULTA",
    "INGRESO_NIP_CIEC", "RESPUESTA_LEYENDA_DE_AUTORIZACION", "ACEPTACION_TERMINOS_Y_CONDICIONES",
]
CONFIRMACIONES = COLUMNAS[13:]
DOMICILIO = ["CALLE_NUMERO", "COLONIA", "CIUDAD", "Estado"]
ESTATUS_SIN_AUTORIZACION = {"NO_ENCONTRADA"}

_RE_FOLIO = re.compile(r"^\d{10}$")
_RE_FECHA = re.compile(r"^\d{4}/\d{2}/\d{2}$")
_RE_HORA = re.compile(r"^\d{2}:\d{2}:\d{2}$")


@dataclass
class PendienteCDC:
    """Una consulta que Círculo tiene en *Pendiente de auditar*."""

    otorgante: str
    folio: str
    nombre: str
    rfc: str
    consulta: Optional[datetime]
    folio_otorgante: str
    usuario: str
    estatus: str
    motivo_rechazo: str = ""

    @property
    def fecha(self) -> str:
        return self.consulta.strftime("%Y/%m/%d") if self.consulta else ""

    @property
    def hora(self) -> str:
        return self.consulta.strftime("%H:%M:%S") if self.consulta else ""


@dataclass
class ReporteCDC:
    nombre_archivo: str
    otorgante: str
    fecha_generacion: str
    pendientes: List[PendienteCDC]


@dataclass
class SinEvidencia:
    pendiente: PendienteCDC
    motivo: str


@dataclass
class EntregaCDC:
    otorgante: str
    tipo: str  # "PF" | "PM"
    filas: List[Dict[str, str]]
    sin_evidencia: List[SinEvidencia]
    excluidas: List[PendienteCDC]
    avisos: List[str] = field(default_factory=list)

    def nombre_archivo(self, fecha_envio: Optional[date] = None, entrega: int = 1, ext: str = "xlsx") -> str:
        return nombre_archivo(self.otorgante, fecha_envio or date.today(), self.tipo, entrega, ext)


def nombre_archivo(otorgante: str, fecha_envio: date, tipo: str = "PF", entrega: int = 1, ext: str = "xlsx") -> str:
    """``OOOOOOAAMMDDPF01.xlsx``: así lo pide Círculo para la carga masiva NIP."""
    o = re.sub(r"\D", "", str(otorgante))
    if not o or len(o) > 6:
        raise ValueError(f"Número de otorgante inválido: {otorgante!r} (deben ser hasta 6 dígitos)")
    if tipo not in ("PF", "PM"):
        raise ValueError("tipo debe ser PF o PM")
    if not 1 <= entrega <= 99:
        raise ValueError("El número de entrega del día va de 1 a 99")
    return f"{o.zfill(6)}{fecha_envio:%y%m%d}{tipo}{entrega:02d}.{ext}"


# --- Lectura -------------------------------------------------------------------------------------

def _filas_tabla(datos: bytes, nombre_archivo: str) -> List[List[str]]:
    """Filas de un .xlsx (primera hoja) o de un .csv, como texto."""
    if datos[:2] == b"PK":
        with warnings.catch_warnings():  # el portal 360 exporta sin estilo por defecto
            warnings.simplefilter("ignore", UserWarning)
            wb = openpyxl.load_workbook(io.BytesIO(datos), data_only=True)
        return [[_texto(c) for c in fila] for fila in wb.worksheets[0].iter_rows(values_only=True)]
    try:
        texto = datos.decode("utf-8-sig")
    except UnicodeDecodeError:
        texto = datos.decode("latin-1")
    return [[c.strip() for c in f] for f in csv.reader(io.StringIO(texto, newline=""))]


def _clave(s: str) -> str:
    return re.sub(r"\s+", " ", s.strip().lower())


def _fecha_hora(v: str) -> Optional[datetime]:
    v = (v or "").strip()
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y/%m/%d %H:%M:%S", "%d-%m-%Y %H:%M:%S", "%d/%m/%Y %H:%M:%S"):
        try:
            return datetime.strptime(v[:19], fmt)
        except ValueError:
            continue
    return None


def leer_pendientes_cdc(fuente: Fuente, nombre_archivo: str = "") -> ReporteCDC:
    """Lee el reporte *Firmas pendientes de auditar* del portal Autoservicio 360."""
    datos = _bytes(fuente)
    if not nombre_archivo and isinstance(fuente, (str, Path)):
        nombre_archivo = Path(fuente).name
    filas = _filas_tabla(datos, nombre_archivo)
    i_enc = next((i for i, f in enumerate(filas) if "folio cdc" in [_clave(c) for c in f]), None)
    if i_enc is None:
        raise ErrorInsumo(f"{nombre_archivo}: no es un reporte de pendientes de Círculo (falta 'Folio cdc').")
    enc = [_clave(c) for c in filas[i_enc]]

    def col(*nombres) -> Optional[int]:
        for n in nombres:
            if n in enc:
                return enc.index(n)
        return None

    c = {k: col(*v) for k, v in {
        "otorgante": ("número otorgante", "numero otorgante"),
        "folio": ("folio cdc",),
        "nombre": ("nombre del cliente",),
        "rfc": ("rfc",),
        "consulta": ("fecha de consulta",),
        "folio_otorgante": ("folio otorgante",),
        "usuario": ("usuario",),
        "estatus": ("estatus",),
        "motivo": ("motivo rechazo",),
    }.items()}
    faltan = [k for k in ("folio", "nombre", "consulta") if c[k] is None]
    if faltan:
        raise ErrorInsumo(f"{nombre_archivo}: faltan columnas {faltan} en el reporte de Círculo.")

    def v(f, k):
        return f[c[k]].strip() if c[k] is not None and c[k] < len(f) else ""

    generacion = ""
    for f in filas[:i_enc]:
        for j, celda in enumerate(f):
            if "fecha creación" in _clave(celda) or "fecha creacion" in _clave(celda):
                generacion = next((x for x in f[j + 1:] if x), "")
    pendientes = []
    for f in filas[i_enc + 1:]:
        folio = v(f, "folio")
        if not folio:
            continue
        motivo = v(f, "motivo")
        pendientes.append(PendienteCDC(
            otorgante=v(f, "otorgante"), folio=folio, nombre=v(f, "nombre"), rfc=v(f, "rfc"),
            consulta=_fecha_hora(v(f, "consulta")), folio_otorgante=v(f, "folio_otorgante"),
            usuario=v(f, "usuario"), estatus=v(f, "estatus"),
            motivo_rechazo="" if motivo.strip(" -") == "" else motivo,
        ))
    otorgantes = {p.otorgante for p in pendientes if p.otorgante}
    if len(otorgantes) > 1:
        raise ErrorInsumo(f"{nombre_archivo}: trae más de un número de otorgante ({sorted(otorgantes)}).")
    return ReporteCDC(nombre_archivo=nombre_archivo, otorgante=next(iter(otorgantes), ""),
                      fecha_generacion=generacion, pendientes=pendientes)


def leer_evidencia_cdc(fuente: Fuente, nombre_archivo: str = "") -> List[Dict[str, str]]:
    """Lee la evidencia de Moffin en el formato del layout de Círculo (.csv o .xlsx).

    Devuelve un dict por fila con las 16 columnas del layout y, si vienen, ``ESTATUS_MOFFIN`` y
    ``FOLIO_OTORGANTE`` (cualquier columna cuyo nombre empiece con "Folio otorgante").
    """
    datos = _bytes(fuente)
    if not nombre_archivo and isinstance(fuente, (str, Path)):
        nombre_archivo = Path(fuente).name
    filas = _filas_tabla(datos, nombre_archivo)
    i_enc = next((i for i, f in enumerate(filas) if "FOLIO_CDC" in [c.strip().upper() for c in f]), None)
    if i_enc is None:
        raise ErrorInsumo(f"{nombre_archivo}: no tiene el encabezado del layout de Círculo (FOLIO_CDC).")
    enc = [c.strip() for c in filas[i_enc]]
    mayus = [c.upper() for c in enc]
    idx = {}
    for col in COLUMNAS:
        if col.upper() in mayus:
            idx[col] = mayus.index(col.upper())
    faltan = [col for col in COLUMNAS if col not in idx]
    if faltan:
        raise ErrorInsumo(f"{nombre_archivo}: faltan columnas del layout de Círculo: {faltan}")
    if "ESTATUS_MOFFIN" in mayus:
        idx["ESTATUS_MOFFIN"] = mayus.index("ESTATUS_MOFFIN")
    i_fo = next((i for i, c in enumerate(enc) if _clave(c).startswith("folio otorgante")), None)
    if i_fo is not None:
        idx["FOLIO_OTORGANTE"] = i_fo
    salida = []
    for f in filas[i_enc + 1:]:
        if not any(x.strip() for x in f):
            continue
        salida.append({k: (f[i].strip() if i < len(f) else "") for k, i in idx.items()})
    return salida


# --- Armado --------------------------------------------------------------------------------------

def armar(
    reporte: ReporteCDC,
    evidencia: Sequence[Dict[str, str]],
    *,
    tipo: str = "PF",
    excluir: Iterable[str] = (),
    completar_confirmaciones: bool = False,
) -> EntregaCDC:
    """Cruza los pendientes de Círculo con la evidencia y arma las filas del layout NIP.

    - Folio, nombre, RFC, usuario, fecha y hora de consulta salen del reporte de Círculo (tienen que
      coincidir con lo que Círculo registró).
    - Fecha/hora de aprobación, domicilio y confirmaciones salen de la evidencia de Moffin.
    - ``excluir``: folios que se reportan por otro medio (p. ej. ya se mandaron con carta aclaratoria).
    - ``completar_confirmaciones``: pone ``SI`` en las confirmaciones vacías de filas que Moffin sí tiene
      autorizadas. Úsalo solo si la empresa confirma que el flujo de Moffin siempre pide NIP, leyenda y
      términos (es una declaración de la empresa, no un dato del archivo).
    """
    excluir = {str(f).strip() for f in excluir}
    por_folio = {e["FOLIO_CDC"]: e for e in evidencia if e.get("FOLIO_CDC")}
    por_folio_otorgante = {e["FOLIO_OTORGANTE"]: e for e in evidencia if e.get("FOLIO_OTORGANTE")}
    filas, sin_ev, excluidas, avisos = [], [], [], []
    completadas = 0
    for p in reporte.pendientes:
        if p.folio in excluir:
            excluidas.append(p)
            continue
        e = por_folio.get(p.folio) or (por_folio_otorgante.get(p.folio_otorgante) if p.folio_otorgante else None)
        if e is None:
            sin_ev.append(SinEvidencia(p, "No está en la evidencia de Moffin"))
            continue
        if e.get("ESTATUS_MOFFIN", "").strip().upper() in ESTATUS_SIN_AUTORIZACION:
            sin_ev.append(SinEvidencia(p, "Moffin no tiene la autorización (NO_ENCONTRADA)"))
            continue
        if not _RE_FOLIO.match(p.folio):
            sin_ev.append(SinEvidencia(p, "El folio de Círculo no tiene 10 dígitos"))
            continue
        if p.consulta is None:
            sin_ev.append(SinEvidencia(p, "El reporte de Círculo no trae fecha y hora de consulta"))
            continue
        f_ap, h_ap = e["FECHA_APROBACION_DE_CONSULTA"], e["HORA_APROBACION_DE_CONSULTA"]
        if not (_RE_FECHA.match(f_ap) and _RE_HORA.match(h_ap)):
            sin_ev.append(SinEvidencia(p, "Sin fecha/hora de aprobación válida (AAAA/MM/DD HH:MM:SS)"))
            continue
        if (f_ap, h_ap) > (p.fecha, p.hora):
            sin_ev.append(SinEvidencia(p, "La aprobación es posterior a la consulta"))
            continue
        conf = {k: e[k].strip().upper() for k in CONFIRMACIONES}
        if any(v not in ("SI", "SÍ") for v in conf.values()):
            if completar_confirmaciones and all(v in ("", "SI", "SÍ") for v in conf.values()):
                completadas += 1
            else:
                sin_ev.append(SinEvidencia(p, "Faltan las confirmaciones de NIP, leyenda o términos"))
                continue
        fila = {
            "FOLIO_CDC": p.folio,
            "FECHA_APROBACION_DE_CONSULTA": f_ap,
            "HORA_APROBACION_DE_CONSULTA": h_ap,
            "NOMBRE_CLIENTE": p.nombre,
            "RFC": p.rfc,
            **{k: e[k] for k in DOMICILIO},
            "TIPO_CONSULTA": tipo,
            "USUARIO": p.usuario or e["USUARIO"],
            "FECHA_CONSULTA": p.fecha,
            "HORA_CONSULTA": p.hora,
            **{k: "SI" for k in CONFIRMACIONES},
        }
        if any(not fila[k] for k in DOMICILIO):
            avisos.append(f"Folio {p.folio}: domicilio incompleto.")
        if e["FECHA_CONSULTA"] and (e["FECHA_CONSULTA"], e["HORA_CONSULTA"]) != (p.fecha, p.hora):
            avisos.append(f"Folio {p.folio}: la evidencia trae otra fecha/hora de consulta; se usa la de Círculo.")
        filas.append(fila)
    if completadas:
        avisos.append(f"{completadas} filas sin confirmaciones se llenaron con SI (completar_confirmaciones).")
    return EntregaCDC(otorgante=reporte.otorgante, tipo=tipo, filas=filas, sin_evidencia=sin_ev,
                      excluidas=excluidas, avisos=avisos)


def validar(filas: Sequence[Dict[str, str]]) -> List[str]:
    """Errores de formato contra las anotaciones de Círculo (vacío = listo para subir)."""
    errores = []
    vistos = set()
    for f in filas:
        folio = f.get("FOLIO_CDC", "")
        if folio in vistos:
            errores.append(f"{folio}: folio duplicado")
        vistos.add(folio)
        if not _RE_FOLIO.match(folio):
            errores.append(f"{folio}: el folio debe tener 10 dígitos")
        for k in ("FECHA_APROBACION_DE_CONSULTA", "FECHA_CONSULTA"):
            if not _RE_FECHA.match(f.get(k, "")):
                errores.append(f"{folio}: {k} debe ser AAAA/MM/DD")
        for k in ("HORA_APROBACION_DE_CONSULTA", "HORA_CONSULTA"):
            if not _RE_HORA.match(f.get(k, "")):
                errores.append(f"{folio}: {k} debe ser HH:MM:SS")
        if (f.get("FECHA_APROBACION_DE_CONSULTA"), f.get("HORA_APROBACION_DE_CONSULTA")) > \
                (f.get("FECHA_CONSULTA"), f.get("HORA_CONSULTA")):
            errores.append(f"{folio}: la aprobación es posterior a la consulta")
        if f.get("TIPO_CONSULTA") not in ("PF", "PM"):
            errores.append(f"{folio}: TIPO_CONSULTA debe ser PF o PM")
        if any(f.get(k) != "SI" for k in CONFIRMACIONES):
            errores.append(f"{folio}: las confirmaciones solo llevan SI")
        if not f.get("NOMBRE_CLIENTE"):
            errores.append(f"{folio}: falta el nombre")
    return errores


# --- Escritura -----------------------------------------------------------------------------------

def layout_xlsx(filas: Sequence[Dict[str, str]]) -> bytes:
    """Layout NIP de Círculo: 16 columnas, todo como texto (fechas y horas incluidas)."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Worksheet"
    ws.append(COLUMNAS)
    for f in filas:
        ws.append([f[k] for k in COLUMNAS])
    for fila in ws.iter_rows():
        for celda in fila:
            celda.number_format = "@"
            celda.data_type = "s"
    for celda in ws[1]:
        celda.font = Font(bold=True)
    b = io.BytesIO()
    wb.save(b)
    return b.getvalue()


def sin_evidencia_xlsx(entrega: EntregaCDC) -> bytes:
    """Lista para el equipo técnico o para la carta aclaratoria: lo que no va en el layout."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sin evidencia"
    ws.append(["Folio CDC", "Folio otorgante", "Fecha consulta", "Hora consulta", "Nombre", "RFC", "Usuario", "Motivo"])
    for s in entrega.sin_evidencia:
        p = s.pendiente
        ws.append([p.folio, p.folio_otorgante, p.fecha, p.hora, p.nombre, p.rfc, p.usuario, s.motivo])
    if entrega.excluidas:
        ws2 = wb.create_sheet("Excluidas")
        ws2.append(["Folio CDC", "Folio otorgante", "Fecha consulta", "Hora consulta", "Nombre", "RFC"])
        for p in entrega.excluidas:
            ws2.append([p.folio, p.folio_otorgante, p.fecha, p.hora, p.nombre, p.rfc])
    for hoja in wb.worksheets:
        for celda in hoja[1]:
            celda.font = Font(bold=True)
    b = io.BytesIO()
    wb.save(b)
    return b.getvalue()


def generar(entrega: EntregaCDC, salida: Path, *, fecha_envio: Optional[date] = None, entrega_dia: int = 1) -> Dict[str, Path]:
    """Escribe el layout (si hay filas) y la lista de sin evidencia (si hay) en ``salida``."""
    errores = validar(entrega.filas)
    if errores:
        raise ValueError("El layout no pasa las reglas de Círculo:\n" + "\n".join(errores))
    salida = Path(salida)
    salida.mkdir(parents=True, exist_ok=True)
    out = {}
    if entrega.filas:
        ruta = salida / entrega.nombre_archivo(fecha_envio, entrega_dia)
        ruta.write_bytes(layout_xlsx(entrega.filas))
        out["layout"] = ruta
    if entrega.sin_evidencia or entrega.excluidas:
        ruta = salida / "sin_evidencia_circulo.xlsx"
        ruta.write_bytes(sin_evidencia_xlsx(entrega))
        out["sin_evidencia"] = ruta
    return out
