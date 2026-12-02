"""Biblioteca local de insumos (insumos/, gitignored).

Los archivos se acumulan entre sesiones: se pueden subir por partes, mes por mes,
y se separan por tipo:

    insumos/buro/PF.xlsx  ·  insumos/buro/PM.xlsx      (el listado de conciliación más reciente)
    insumos/buro/<entidad>_consultas_<hash>.xlsx       (reportes de consultas de un periodo, encima del listado)
    insumos/buro/anteriores/<entidad>_<fecha>.xlsx      (los reemplazados, para comparar)
    insumos/layouts/<producto>/<AAAA-MM>__<hash>.csv
"""
from __future__ import annotations

import shutil
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import List, Optional, Tuple

from .config import RAIZ
from .lectores import (
    PRODUCTOS,
    ErrorInsumo,
    Layout,
    ReportePendientes,
    expandir_zip,
    leer_layout,
    leer_pendientes,
    sha256,
)

CARPETA = RAIZ / "insumos"


@dataclass
class Resultado:
    nombre: str
    ok: bool
    mensaje: str


class Biblioteca:
    def __init__(self, carpeta: Path = CARPETA):
        self.carpeta = Path(carpeta)
        self.buro = self.carpeta / "buro"
        self.layouts = self.carpeta / "layouts"

    # ---------------------------------------------------------- Buró
    def agregar_reporte(self, nombre: str, datos: bytes) -> Tuple[Resultado, Optional[ReportePendientes]]:
        try:
            rep = leer_pendientes(datos, nombre)
        except ErrorInsumo as e:
            return Resultado(nombre, False, str(e)), None
        if rep.alcance == "consultas":
            destino = self.buro / f"{rep.entidad}_consultas_{rep.sha256[:10]}.xlsx"
            if destino.exists():
                return Resultado(nombre, True, f"Reporte de consultas {rep.entidad} ya estaba cargado."), rep
            destino.parent.mkdir(parents=True, exist_ok=True)
            destino.write_bytes(datos)
            destino.with_suffix(".nombre").write_text(nombre, encoding="utf-8")
            ini, fin = min(q.fecha for q in rep.requeridas if q.fecha), max(q.fecha for q in rep.requeridas if q.fecha)
            return Resultado(nombre, True, f"Reporte de consultas {rep.entidad}: {len(rep.requeridas):,} pendientes del "
                                           f"{ini:%d/%m/%Y} al {fin:%d/%m/%Y}; reemplaza solo ese periodo."), rep
        destino = self.buro / f"{rep.entidad}.xlsx"
        # Un listado completo deja sin efecto los reportes de consultas anteriores de esa entidad.
        for p in self.buro.glob(f"{rep.entidad}_consultas_*.xlsx"):
            anterior = self.buro / "anteriores" / p.name
            anterior.parent.mkdir(parents=True, exist_ok=True)
            shutil.move(str(p), anterior)
            p.with_suffix(".nombre").unlink(missing_ok=True)
        if destino.exists():
            if sha256(destino.read_bytes()) == rep.sha256:
                return Resultado(nombre, True, f"Reporte {rep.entidad} ya estaba cargado."), rep
            anterior = self.buro / "anteriores" / f"{rep.entidad}_{datetime.now():%Y%m%d_%H%M%S}.xlsx"
            anterior.parent.mkdir(parents=True, exist_ok=True)
            shutil.move(str(destino), anterior)
        destino.parent.mkdir(parents=True, exist_ok=True)
        destino.write_bytes(datos)
        (self.buro / f"{rep.entidad}.nombre").write_text(nombre, encoding="utf-8")
        return Resultado(nombre, True, f"Reporte {rep.entidad}: {len(rep.requeridas):,} requeridas."), rep

    def reportes(self) -> List[Path]:
        """Reportes vigentes en el orden en que se cargaron (listado primero, luego consultas)."""
        listados = [p for e in ("PF", "PM") if (p := self.buro / f"{e}.xlsx").exists()]
        consultas = sorted(self.buro.glob("*_consultas_*.xlsx"), key=lambda p: p.stat().st_mtime) if self.buro.exists() else []
        return listados + consultas

    def nombre_original(self, ruta: Path) -> str:
        n = ruta.with_suffix(".nombre")
        return n.read_text(encoding="utf-8") if n.exists() else ruta.name

    # ---------------------------------------------------------- Layouts
    def agregar_layout(self, nombre: str, datos: bytes) -> Resultado:
        if nombre.lower().endswith(".zip"):
            res = [self.agregar_layout(n, d) for n, d in expandir_zip(nombre, datos)]
            ok = sum(r.ok for r in res)
            return Resultado(nombre, ok > 0, f"{ok} de {len(res)} layouts del zip cargados.")
        try:
            lay = leer_layout(datos, nombre)
        except ErrorInsumo as e:
            return Resultado(nombre, False, str(e))
        carpeta = self.layouts / lay.producto
        destino = carpeta / f"{lay.mes}__{lay.sha256[:10]}.csv"
        if destino.exists():
            return Resultado(nombre, True, f"Ya estaba cargado ({PRODUCTOS[lay.producto][1]} {lay.mes}).")
        otros = list(carpeta.glob(f"{lay.mes}__*.csv"))
        carpeta.mkdir(parents=True, exist_ok=True)
        destino.write_bytes(datos)
        destino.with_suffix(".nombre").write_text(nombre, encoding="utf-8")
        msg = f"{PRODUCTOS[lay.producto][1]} {lay.mes}: {len(lay.filas):,} filas."
        if otros:
            msg += f" Ojo: ya había {len(otros)} layout(s) de ese mes; se usan todos."
        return Resultado(nombre, True, msg)

    def archivos_layout(self) -> List[Path]:
        return sorted(self.layouts.glob("*/*.csv")) if self.layouts.exists() else []

    def eliminar(self, ruta: Path) -> None:
        ruta = Path(ruta)
        if self.carpeta.resolve() not in ruta.resolve().parents:
            raise ValueError("Solo se pueden borrar archivos de la biblioteca.")
        ruta.unlink(missing_ok=True)
        ruta.with_suffix(".nombre").unlink(missing_ok=True)

    def vaciar_layouts(self) -> None:
        if self.layouts.exists():
            shutil.rmtree(self.layouts)


def leer_layout_guardado(ruta: Path) -> Layout:
    n = ruta.with_suffix(".nombre")
    return leer_layout(ruta.read_bytes(), n.read_text(encoding="utf-8") if n.exists() else ruta.name)


def leer_reporte_guardado(ruta: Path) -> ReportePendientes:
    n = ruta.with_suffix(".nombre")
    return leer_pendientes(ruta.read_bytes(), n.read_text(encoding="utf-8") if n.exists() else ruta.name)
