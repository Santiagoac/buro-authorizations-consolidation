"""Cruce entre lo que Buró requiere y lo que Moffin tiene en sus layouts.

Llaves:
- PF: Referencia (Buró) == No. transaccion (layout), sin quitar guiones.
- PM: Id Consulta (Buró) == No. transaccion (layout), como número (sin ceros a la izquierda).
"""
from __future__ import annotations

import unicodedata
from collections import defaultdict
from dataclasses import dataclass, field
from datetime import date
from typing import Dict, List, Optional, Tuple

from .lectores import (
    COL_FECHA,
    COL_MATERNO,
    COL_NOMBRE,
    COL_PATERNO,
    COL_RFC,
    COL_TRANSACCION,
    Layout,
    Requerida,
    _fecha,
)

CRUZADA = "CRUZADA"
PROBABLE = "PROBABLE"
SIN_LAYOUT = "SIN_LAYOUT"
NO_ENCONTRADA = "NO_ENCONTRADA"
ESTADOS = (CRUZADA, PROBABLE, SIN_LAYOUT, NO_ENCONTRADA)

# Días de diferencia aceptados con el mismo ID, por entidad (ver `conciliar`).
TOLERANCIA_CRUCE = {"PF": 0, "PM": 1}

LOTE_LISTO = "LISTO"
LOTE_PARCIAL = "PARCIAL"
LOTE_SIN_LAYOUT = "SIN_LAYOUT"
LOTE_SIN_CRUCES = "SIN_CRUCES"


def llave_pf(s: str) -> str:
    return s.strip().lower()


def llave_pm(s: str) -> str:
    s = s.strip()
    return str(int(s)) if s.isdigit() else s.lower()


def llave(entidad: str, s: str) -> str:
    return llave_pf(s) if entidad == "PF" else llave_pm(s)


def _sin_acentos(s: str) -> str:
    return "".join(
        c for c in unicodedata.normalize("NFKD", s.upper()) if not unicodedata.combining(c)
    )


def tokens_nombre(s: str) -> set:
    return {t for t in _sin_acentos(s).replace(".", " ").replace(",", " ").split() if len(t) > 1}


def similitud_nombre(a: str, b: str) -> float:
    ta, tb = tokens_nombre(a), tokens_nombre(b)
    if not ta or not tb:
        return 0.0
    return len(ta & tb) / max(len(ta), len(tb))


def nombre_fila(fila: List[str]) -> str:
    partes = [fila[i] if i < len(fila) else "" for i in (COL_NOMBRE, COL_PATERNO, COL_MATERNO)]
    return " ".join(" ".join(partes).split())


@dataclass
class Resultado:
    requerida: Requerida
    estado: str
    layout: Optional[Layout] = None
    fila: Optional[List[str]] = None
    nota: str = ""


@dataclass
class Lote:
    entidad: str
    clave: str
    mes: str
    producto: Optional[str]
    resultados: List[Resultado] = field(default_factory=list)

    @property
    def id(self) -> str:
        return f"{self.mes}_{self.clave}_{self.producto or 'desconocido'}"

    def conteo(self) -> Dict[str, int]:
        c = {e: 0 for e in ESTADOS}
        for r in self.resultados:
            c[r.estado] += 1
        return c

    @property
    def estado(self) -> str:
        c = self.conteo()
        if c[CRUZADA] == 0:
            return LOTE_SIN_LAYOUT if c[SIN_LAYOUT] else LOTE_SIN_CRUCES
        return LOTE_PARCIAL if c[SIN_LAYOUT] else LOTE_LISTO

    def filas_paquete(self, incluir_probables: bool = False) -> List[Tuple[Layout, List[str]]]:
        """Filas de layout a enviar, sin duplicados, en el orden original del layout."""
        estados = {CRUZADA, PROBABLE} if incluir_probables else {CRUZADA}
        vistos = set()
        filas = []
        for r in self.resultados:
            if r.estado in estados and r.fila is not None:
                k = (r.layout.sha256, r.fila[COL_TRANSACCION])
                if k not in vistos:
                    vistos.add(k)
                    filas.append((r.layout, r.fila))
        orden = {}
        for lay, f in filas:
            if lay.sha256 not in orden:
                orden[lay.sha256] = {id(x): i for i, x in enumerate(lay.filas)}
        filas.sort(key=lambda lf: (lf[0].mes, lf[0].nombre_archivo, orden[lf[0].sha256].get(id(lf[1]), 0)))
        return filas


@dataclass
class Conciliacion:
    lotes: List[Lote]
    faltantes: List[Tuple[str, str, int]]  # (producto, mes, requeridas sin layout)
    claves_desconocidas: List[str]

    def totales(self) -> Dict[str, int]:
        t = {e: 0 for e in ESTADOS}
        for l in self.lotes:
            for e, n in l.conteo().items():
                t[e] += n
        return t


def conciliar(
    requeridas: List[Requerida],
    layouts: List[Layout],
    claves: Dict[str, str],
    tolerancia_dias: int = 1,
    similitud_minima: float = 0.6,
    tolerancia_cruce: Optional[Dict[str, int]] = None,
) -> Conciliacion:
    """Clasifica cada requerida y las agrupa en lotes (clave × mes).

    `claves` mapea Clave de Buró → producto ('prospector_pf', 'informe_pf', 'pm').
    `tolerancia_cruce` son los días de diferencia que se aceptan entre la consulta y la autorización
    cuando el ID sí coincide, por entidad. Buró PF solo acepta la misma fecha (rechaza las de ±1 día);
    Buró PM acepta ±1 día.
    """
    tolerancia_cruce = {**TOLERANCIA_CRUCE, **(tolerancia_cruce or {})}
    indice: Dict[Tuple[str, str], Tuple[Layout, List[str]]] = {}
    por_rfc: Dict[Tuple[str, str], List[Tuple[Layout, List[str]]]] = defaultdict(list)
    cargados = set()  # (producto, mes)
    meses_por_entidad = defaultdict(set)
    for lay in layouts:
        cargados.add((lay.producto, lay.mes))
        meses_por_entidad[lay.entidad].add(lay.mes)
        for f in lay.filas:
            if len(f) <= COL_RFC or not f[COL_TRANSACCION].strip():
                continue
            indice.setdefault((lay.entidad, llave(lay.entidad, f[COL_TRANSACCION])), (lay, f))
            rfc = f[COL_RFC].strip().upper()[:10]
            if rfc:
                por_rfc[(lay.entidad, rfc)].append((lay, f))

    lotes: Dict[Tuple[str, str, str], Lote] = {}
    desconocidas = set()
    faltan = defaultdict(int)

    for req in requeridas:
        producto = claves.get(req.clave)
        if producto is None:
            desconocidas.add(req.clave)
        k = (req.entidad, req.clave, req.mes)
        lote = lotes.get(k)
        if lote is None:
            lote = lotes[k] = Lote(req.entidad, req.clave, req.mes, producto)

        hit = indice.get((req.entidad, llave(req.entidad, req.llave))) if req.llave else None
        if hit:
            fl = _fecha(hit[1][COL_FECHA])
            if req.fecha and fl and abs((fl - req.fecha).days) > tolerancia_cruce.get(req.entidad, tolerancia_dias):
                # Mismo ID pero la autorización es de otra fecha que la consulta: Buró la rechazaría.
                nota = f"Mismo ID, pero Buró consultó el {req.fecha:%d/%m/%Y} y el layout autoriza el {fl:%d/%m/%Y}"
                if req.entidad == "PF":
                    nota += " (en persona física Buró rechaza si la fecha no coincide)"
                lote.resultados.append(Resultado(req, PROBABLE, hit[0], hit[1], nota))
            else:
                lote.resultados.append(Resultado(req, CRUZADA, hit[0], hit[1]))
            continue

        probable = _buscar_probable(req, producto, por_rfc, tolerancia_dias, similitud_minima)
        if probable:
            lay, f, nota = probable
            lote.resultados.append(Resultado(req, PROBABLE, lay, f, nota))
            continue

        if producto:
            hay_layout = (producto, req.mes) in cargados
        else:
            hay_layout = req.mes in meses_por_entidad[req.entidad]
        if hay_layout:
            lote.resultados.append(Resultado(req, NO_ENCONTRADA))
        else:
            faltan[(producto or f"{req.entidad} (clave {req.clave})", req.mes)] += 1
            lote.resultados.append(Resultado(req, SIN_LAYOUT))

    orden = sorted(lotes.values(), key=lambda l: (l.mes, l.entidad, l.clave))
    faltantes = sorted(((p, m, n) for (p, m), n in faltan.items()), key=lambda x: (x[1], x[0]))
    return Conciliacion(orden, faltantes, sorted(desconocidas))


def _buscar_probable(req: Requerida, producto: Optional[str], por_rfc, tolerancia_dias: int, similitud_minima: float):
    rfc = req.rfc.strip().upper()[:10]
    if not rfc or req.fecha is None:
        return None
    mejor = None
    for lay, f in por_rfc.get((req.entidad, rfc), []):
        if producto and lay.producto != producto:
            continue
        fl: Optional[date] = _fecha(f[COL_FECHA])
        if fl is None or abs((fl - req.fecha).days) > tolerancia_dias:
            continue
        sim = similitud_nombre(req.nombre, nombre_fila(f))
        if sim >= similitud_minima and (mejor is None or sim > mejor[0]):
            mejor = (sim, lay, f)
    if mejor:
        sim, lay, f = mejor
        return lay, f, f"Mismo RFC, fecha ±{tolerancia_dias} día(s), nombre {sim:.0%} similar; transacción {f[COL_TRANSACCION]}"
    return None
