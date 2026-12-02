"""Bitácora de envíos (SQLite local en insumos/, gitignored).

Guarda qué consultas se mandaron a Buró y cuándo. Con eso la app:
- distingue los lotes "por enviar" de los ya enviados, y
- al subir un reporte de pendientes nuevo, cuenta como aceptadas las consultas
  enviadas que ya no aparecen en el reporte.
"""
from __future__ import annotations

import sqlite3
from contextlib import closing
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Dict, Iterable, List, Optional, Set, Tuple

from .config import RAIZ

RUTA = RAIZ / "insumos" / "bitacora.sqlite"

Llave = Tuple[str, str, str]  # (entidad, clave, llave de Buró)

_ESQUEMA = """
CREATE TABLE IF NOT EXISTS envios (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    lote_id TEXT NOT NULL,
    entidad TEXT NOT NULL,
    clave TEXT NOT NULL,
    mes TEXT NOT NULL,
    consultas INTEGER NOT NULL,
    enviado_en TEXT NOT NULL,
    nota TEXT DEFAULT ''
);
CREATE TABLE IF NOT EXISTS envio_llaves (
    envio_id INTEGER NOT NULL REFERENCES envios(id) ON DELETE CASCADE,
    entidad TEXT NOT NULL,
    clave TEXT NOT NULL,
    llave TEXT NOT NULL
);
CREATE INDEX IF NOT EXISTS ix_llaves ON envio_llaves (entidad, clave, llave);
CREATE TABLE IF NOT EXISTS reportes_vistos (
    sha256 TEXT PRIMARY KEY,
    entidad TEXT NOT NULL,
    cargado_en TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS vistas (
    entidad TEXT NOT NULL,
    clave TEXT NOT NULL,
    llave TEXT NOT NULL,
    mes TEXT NOT NULL,
    ultima TEXT NOT NULL,
    PRIMARY KEY (entidad, clave, llave)
);
CREATE TABLE IF NOT EXISTS rechazos (
    entidad TEXT NOT NULL,
    clave TEXT NOT NULL,
    llave TEXT NOT NULL,
    rechazado_en TEXT NOT NULL,
    nota TEXT DEFAULT ''
);
CREATE TABLE IF NOT EXISTS borradores (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    lote_id TEXT NOT NULL,
    draft_id TEXT NOT NULL,
    url TEXT NOT NULL,
    consultas INTEGER NOT NULL,
    creado_en TEXT NOT NULL
);
"""


@dataclass
class Envio:
    id: int
    lote_id: str
    entidad: str
    clave: str
    mes: str
    consultas: int
    enviado_en: datetime
    nota: str


class Bitacora:
    def __init__(self, ruta: Path = RUTA):
        self.ruta = Path(ruta)
        self.ruta.parent.mkdir(parents=True, exist_ok=True)
        with closing(self._con()) as con:
            con.executescript(_ESQUEMA)

    def _con(self) -> sqlite3.Connection:
        con = sqlite3.connect(str(self.ruta))
        con.execute("PRAGMA foreign_keys = ON")
        return con

    def marcar_enviado(self, lote, llaves: Iterable[Llave], nota: str = "",
                       cuando: Optional[datetime] = None) -> int:
        llaves = list(dict.fromkeys(llaves))
        cuando = cuando or datetime.now()
        with closing(self._con()) as con, con:
            cur = con.execute(
                "INSERT INTO envios (lote_id, entidad, clave, mes, consultas, enviado_en, nota) VALUES (?,?,?,?,?,?,?)",
                (lote.id, lote.entidad, lote.clave, lote.mes, len(llaves), cuando.isoformat(timespec="seconds"), nota),
            )
            envio_id = cur.lastrowid
            con.executemany(
                "INSERT INTO envio_llaves (envio_id, entidad, clave, llave) VALUES (?,?,?,?)",
                [(envio_id, *k) for k in llaves],
            )
        return envio_id

    def deshacer(self, envio_id: int) -> None:
        with closing(self._con()) as con, con:
            con.execute("DELETE FROM envios WHERE id = ?", (envio_id,))

    def enviadas(self) -> Dict[Llave, Tuple[int, str]]:
        """{(entidad, clave, llave): (envio_id, fecha)} con el envío más reciente de cada consulta.

        No incluye las que Buró rechazó después de su último envío: esas vuelven a estar por mandar.
        """
        with closing(self._con()) as con:
            filas = con.execute(
                "SELECT l.entidad, l.clave, l.llave, e.id, e.enviado_en FROM envio_llaves l "
                "JOIN envios e ON e.id = l.envio_id ORDER BY e.enviado_en"
            ).fetchall()
            rech = dict(((a, b, c), f) for a, b, c, f in con.execute(
                "SELECT entidad, clave, llave, MAX(rechazado_en) FROM rechazos GROUP BY entidad, clave, llave"))
        out = {(a, b, c): (i, f) for a, b, c, i, f in filas}
        return {k: v for k, v in out.items() if not (k in rech and rech[k] >= v[1])}

    def marcar_rechazadas(self, llaves: Iterable[Llave], nota: str = "", cuando: Optional[datetime] = None) -> int:
        """Buró no las aceptó: salen de «en revisión» y entran de nuevo al consolidado. El envío original queda."""
        f = (cuando or datetime.now()).isoformat(timespec="seconds")
        filas = [(*k, f, nota) for k in dict.fromkeys(llaves)]
        with closing(self._con()) as con, con:
            con.executemany("INSERT INTO rechazos (entidad, clave, llave, rechazado_en, nota) VALUES (?,?,?,?,?)", filas)
        return len(filas)

    def envios(self) -> List[Envio]:
        with closing(self._con()) as con:
            filas = con.execute(
                "SELECT id, lote_id, entidad, clave, mes, consultas, enviado_en, nota FROM envios ORDER BY enviado_en DESC, id DESC"
            ).fetchall()
        return [Envio(i, l, e, c, m, n, datetime.fromisoformat(f), nt or "") for i, l, e, c, m, n, f, nt in filas]

    def registrar_borrador(self, lote_id: str, draft_id: str, url: str, consultas: int) -> None:
        with closing(self._con()) as con, con:
            con.execute(
                "INSERT INTO borradores (lote_id, draft_id, url, consultas, creado_en) VALUES (?,?,?,?,?)",
                (lote_id, draft_id, url, consultas, datetime.now().isoformat(timespec="seconds")),
            )

    def borradores(self) -> Dict[str, Tuple[str, str, int]]:
        """{lote_id: (fecha, url, consultas)} del borrador más reciente de cada lote."""
        with closing(self._con()) as con:
            filas = con.execute("SELECT lote_id, creado_en, url, consultas FROM borradores ORDER BY creado_en").fetchall()
        return {l: (f, u, n) for l, f, u, n in filas}

    def llaves_por_envio(self) -> Dict[int, Set[Llave]]:
        with closing(self._con()) as con:
            filas = con.execute("SELECT envio_id, entidad, clave, llave FROM envio_llaves").fetchall()
        out: Dict[int, Set[Llave]] = {}
        for i, a, b, c in filas:
            out.setdefault(i, set()).add((a, b, c))
        return out


    # ---------------------------------------------------------- historial de reportes de Buró
    def reporte_registrado(self, sha256: str) -> bool:
        with closing(self._con()) as con:
            return con.execute("SELECT 1 FROM reportes_vistos WHERE sha256 = ?", (sha256,)).fetchone() is not None

    def registrar_reporte(self, rep, cuando: datetime) -> bool:
        """Guarda qué consultas pedía Buró en este reporte. Idempotente por SHA-256."""
        f = cuando.isoformat(timespec="seconds")
        with closing(self._con()) as con, con:
            if con.execute("SELECT 1 FROM reportes_vistos WHERE sha256 = ?", (rep.sha256,)).fetchone():
                return False
            con.execute("INSERT INTO reportes_vistos (sha256, entidad, cargado_en) VALUES (?,?,?)", (rep.sha256, rep.entidad, f))
            con.executemany(
                "INSERT INTO vistas (entidad, clave, llave, mes, ultima) VALUES (?,?,?,?,?) "
                "ON CONFLICT(entidad, clave, llave) DO UPDATE SET ultima = MAX(ultima, excluded.ultima)",
                [(q.entidad, q.clave, q.llave, q.mes, f) for q in rep.requeridas],
            )
        return True

    def reportadas(self, entidad: str, vigentes: Set[Llave]) -> Dict[Llave, str]:
        """{llave: mes} de consultas que Buró pedía (o que mandamos) y ya no están en el reporte vigente."""
        with closing(self._con()) as con:
            filas = con.execute("SELECT entidad, clave, llave, mes FROM vistas WHERE entidad = ?", (entidad,)).fetchall()
            filas += con.execute(
                "SELECT l.entidad, l.clave, l.llave, e.mes FROM envio_llaves l JOIN envios e ON e.id = l.envio_id "
                "WHERE l.entidad = ?", (entidad,)
            ).fetchall()
        return {(a, b, c): m for a, b, c, m in filas if (a, b, c) not in vigentes}


def llave_de(requerida) -> Llave:
    return (requerida.entidad, requerida.clave, requerida.llave)


def llaves_del_paquete(lote, incluir_probables: bool = False) -> List[Llave]:
    """Las consultas de Buró que van en el paquete de este lote."""
    from .cruce import CRUZADA, PROBABLE

    estados = {CRUZADA, PROBABLE} if incluir_probables else {CRUZADA}
    return [llave_de(r.requerida) for r in lote.resultados if r.estado in estados and r.fila is not None]

