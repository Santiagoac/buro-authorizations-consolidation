"""Configuración editable: empresa, membrete, firmantes, destinatario y mapeo de claves."""
from __future__ import annotations

import copy
from pathlib import Path
from typing import Any, Dict, Optional

import yaml

RAIZ = Path(__file__).resolve().parent.parent
RUTA_CONFIG = RAIZ / "config.yaml"
RUTA_EJEMPLO = RAIZ / "config.example.yaml"

# Valores neutros: cada empresa pone los suyos en config.yaml (desde la app → Configuración, o con
# Claude siguiendo CLAUDE.md). Nada personal vive aquí: este archivo se comparte en el repositorio.
POR_DEFECTO: Dict[str, Any] = {
    "empresa": {
        "nombre": "",  # razón social o nombre comercial, p. ej. "Mi Empresa SAPI de CV"
        "logo": None,  # ruta a la imagen, p. ej. "assets/logo.png" (no se sube al repo)
        "ciudad": "",  # ciudad de emisión de la carta, p. ej. "Ciudad de México"
    },
    # Destinatario de la carta NIP (persona moral y, si no hay destinatario_pf, también física).
    # Lo indica Buró; suele ser el área de Control y Gestión de Autorizaciones.
    "destinatario": [
        "Control y Gestión de Autorizaciones",
        "Trans Union de México, S.A. S.I.C.",
        "Dun and Bradstreet, S.A. S.I.C.",
    ],
    # Persona Física / Prospector (Trans Union) puede pedir otro destinatario; vacío = usa `destinatario`.
    "destinatario_pf": [],
    # Carta responsiva de autorizaciones no comprobadas (formato de Buró, nov-2026).
    # motivo y medidas son declaraciones de la empresa: revisarlas antes de mandar la carta.
    "no_comprobada": {
        "destinatario_pf": [],
        "destinatario_pm": [],
        "motivo": "no contamos con el registro de la autorización del cliente: la consulta no quedó almacenada "
                  "en nuestra bitácora de autorizaciones",
        "medidas": "Para que esto no vuelva a suceder, toda consulta a Buró de Crédito queda condicionada a que la "
                   "autorización con NIP del cliente se haya guardado previamente en nuestra bitácora, y conciliamos "
                   "cada mes las consultas realizadas contra las autorizaciones almacenadas para detectar cualquier "
                   "diferencia antes del cierre.",
    },
    # {clave_corta: {nombre, puesto, firma}}; firma = ruta a PNG (se dibuja en la app; no se sube al repo).
    "firmantes": {},
    "carta": {
        "firmante": None,  # clave en `firmantes` de quien firma (Atentamente)
        "vobo": None,  # clave en `firmantes` de quien da el Vo.Bo.
        "periodo": "mes",  # "mes" = mes calendario completo · "real" = fechas mín./máx. del lote
        "separador": ", ",
    },
    # {credencial de Buró: producto}. Productos: informe_pf, prospector_pf, pm.
    "claves": {},
    # tolerancia_cruce: días aceptados con el mismo ID. PF exige la misma fecha (Buró rechazó las de ±1 día).
    "cruce": {"tolerancia_dias": 1, "similitud_minima": 0.6, "tolerancia_cruce": {"PF": 0, "PM": 1}},
    # probables_pf: mandar los probables de PF con los datos de la consulta de Buró (indicación de Buró PF, nov-2026).
    "consolidado": {"max_mb_por_correo": 4, "probables_pf": True},
    # Analistas de Buró que atienden a la empresa (te los asigna Buró; cambian por cuenta).
    "correo": {
        "PF": {"para": [], "cc": [], "saludo": ""},
        "PM": {"para": [], "cc": [], "saludo": ""},
        "asunto": "Autorizaciones de BdC {empresa} - {producto} - {mm}-{anio}",
        "cuerpo": (
            "Hola {saludo}, espero que te encuentres muy bien.\n\n"
            "Te comparto el layout y la carta firmada de las autorizaciones de {empresa} para {producto} "
            "del periodo de {mes} del {anio}.\n\nSaludos\n\n{firma}"
        ),
        "asunto_consolidado": "Autorizaciones de BdC {empresa} - {producto} - consolidado{parte}",
        "cuerpo_consolidado": (
            "Hola {saludo}, espero que te encuentres muy bien.\n\n"
            "Te comparto el consolidado ({periodo}) de las autorizaciones pendientes de {empresa} "
            "para {producto}: {consultas} consultas en un solo layout (comprimido en .zip) y una sola carta "
            "firmada que lista los folios.{nota_parte}\n\nQuedo atento a tus comentarios.\n\nSaludos\n\n{firma}"
        ),
        "firma": "",  # nombre con el que firmas los correos
    },
}


def _fusionar(base: Dict[str, Any], extra: Dict[str, Any]) -> Dict[str, Any]:
    out = copy.deepcopy(base)
    for k, v in (extra or {}).items():
        if isinstance(v, dict) and isinstance(out.get(k), dict) and k not in ("firmantes", "claves"):
            out[k] = _fusionar(out[k], v)
        else:
            out[k] = v
    return out


def cargar(ruta: Optional[Path] = None) -> Dict[str, Any]:
    ruta = Path(ruta) if ruta else RUTA_CONFIG
    datos = {}
    if ruta.exists():
        datos = yaml.safe_load(ruta.read_text(encoding="utf-8")) or {}
    cfg = _fusionar(POR_DEFECTO, datos)
    cfg["_base"] = str(ruta.parent)
    return cfg


def guardar(cfg: Dict[str, Any], ruta: Optional[Path] = None) -> None:
    ruta = Path(ruta) if ruta else RUTA_CONFIG
    limpio = {k: v for k, v in cfg.items() if not k.startswith("_")}
    ruta.write_text(
        yaml.safe_dump(limpio, allow_unicode=True, sort_keys=False), encoding="utf-8"
    )


def resolver_ruta(cfg: Dict[str, Any], ruta: Optional[str]) -> Optional[Path]:
    """Rutas relativas (logo, firmas) se resuelven contra la carpeta del config."""
    if not ruta:
        return None
    p = Path(ruta)
    if not p.is_absolute():
        p = Path(cfg.get("_base", RAIZ)) / p
    return p if p.exists() else None
