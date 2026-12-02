"""Resumen por producto × mes para la vista de calendario.

Cada consulta cae en un solo estado:
- reportada:   Buró ya no la pide (estaba en un reporte anterior o la mandamos, y no viene en el vigente).
- en_revision: ya la mandamos y Buró todavía la tiene pendiente.
- lista:       conciliada y va en el próximo consolidado.
- sin_layout:  falta cargar el layout de Moffin de ese mes.
- revisar:     no está en el layout (no encontrada) o es un cruce probable que no se manda.
Las que Buró rechazó (Bitacora.marcar_rechazadas) dejan de contar como enviadas y vuelven a «lista».
"""
from __future__ import annotations

from collections import Counter, defaultdict
from typing import Dict, Set, Tuple

from .bitacora import Llave, llave_de
from .cruce import SIN_LAYOUT, Conciliacion

ESTADOS_RESUMEN = ("reportada", "en_revision", "lista", "sin_layout", "revisar")


def resumen(
    conc: Conciliacion,
    listas: Set[Llave],
    enviadas: Set[Llave],
    reportadas: Dict[Llave, str],
    claves: Dict[str, str],
) -> Dict[Tuple[str, str], Counter]:
    """{(producto, mes): Counter(estado → consultas)}."""
    out: Dict[Tuple[str, str], Counter] = defaultdict(Counter)
    for lote in conc.lotes:
        prod = lote.producto or "?"
        for r in lote.resultados:
            k = llave_de(r.requerida)
            if k in enviadas:
                e = "en_revision"
            elif k in listas:
                e = "lista"
            elif r.estado == SIN_LAYOUT:
                e = "sin_layout"
            else:
                e = "revisar"
            out[(prod, lote.mes)][e] += 1
    for (_, clave, _), mes in reportadas.items():
        out[(claves.get(clave, "?"), mes)]["reportada"] += 1
    return out


def totales(res: Dict[Tuple[str, str], Counter], producto: str = None) -> Counter:
    t = Counter()
    for (p, _), c in res.items():
        if producto is None or p == producto:
            t.update(c)
    return t
