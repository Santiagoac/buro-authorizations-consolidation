"""Checklist de preparación: ¿está todo para correr una auditoría?

Lo usan la app (aviso en pantalla) y `evals/preflight.py` (lo corre Claude antes de conciliar).
Cada punto dice qué falta y cómo resolverlo, para poder pedírselo a la persona tal cual.
"""
from __future__ import annotations

import importlib.util
import re
import sys
from dataclasses import dataclass
from pathlib import Path
from typing import Dict, List, Optional

from .config import RAIZ, RUTA_CONFIG, resolver_ruta

PRODUCTOS_VALIDOS = ("informe_pf", "prospector_pf", "pm")
_RE_CORREO = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")
DEPENDENCIAS = ("openpyxl", "docx", "reportlab", "streamlit", "yaml", "streamlit_drawable_canvas")


@dataclass
class Punto:
    grupo: str  # entorno | configuracion | insumos
    id: str
    ok: bool
    detalle: str  # qué se encontró o qué falta
    como: str = ""  # qué pedirle a la persona / qué hacer
    obligatorio: bool = True

    @property
    def icono(self) -> str:
        return "✅" if self.ok else ("❌" if self.obligatorio else "⚠️")


def revisar_entorno() -> List[Punto]:
    out = [Punto("entorno", "python", sys.version_info >= (3, 9), f"Python {sys.version.split()[0]}",
                 "Instala Python 3.9 o más reciente.")]
    faltan = [m for m in DEPENDENCIAS if importlib.util.find_spec(m) is None]
    out.append(Punto("entorno", "dependencias", not faltan,
                     "Dependencias instaladas" if not faltan else "Faltan: " + ", ".join(faltan),
                     "Corre: .venv/bin/pip install -r requirements.txt"))
    return out


def revisar_config(cfg: Dict, existe_archivo: Optional[bool] = None) -> List[Punto]:
    existe = RUTA_CONFIG.exists() if existe_archivo is None else existe_archivo
    emp = cfg.get("empresa") or {}
    out = [
        Punto("configuracion", "config_yaml", existe, "config.yaml existe" if existe else "No hay config.yaml",
              "Se crea al guardar en la app (⚙️ Configuración) o copiando config.example.yaml."),
        Punto("configuracion", "empresa", bool(str(emp.get("nombre") or "").strip()),
              f"Empresa: {emp.get('nombre') or '—'}", "Pide la razón social tal como va en la carta."),
        Punto("configuracion", "ciudad", bool(str(emp.get("ciudad") or "").strip()),
              f"Ciudad: {emp.get('ciudad') or '—'}", "Pide la ciudad y estado de emisión (p. ej. Monterrey, Nuevo León)."),
    ]
    logo = resolver_ruta(cfg, emp.get("logo"))
    out.append(Punto("configuracion", "logo", bool(logo), f"Logo: {logo.name if logo else 'sin logo'}",
                     "Pide el logo (PNG/JPG) para la hoja membretada y guárdalo en assets/.", obligatorio=False))

    claves = cfg.get("claves") or {}
    malas = {k: v for k, v in claves.items() if v not in PRODUCTOS_VALIDOS}
    out.append(Punto("configuracion", "claves", bool(claves) and not malas,
                     ("Claves: " + ", ".join(f"{k}→{v}" for k, v in claves.items())) if claves else "Sin claves de Buró",
                     "Pide las claves (credenciales) de Buró y a qué producto corresponde cada una: "
                     "informe_pf (Reporte de Crédito PF), prospector_pf (Prospector) o pm (Buró Empresas)."
                     + (f" Producto inválido en: {', '.join(malas)}." if malas else "")))

    firmantes = cfg.get("firmantes") or {}
    carta = cfg.get("carta") or {}
    for rol, et in (("firmante", "Atentamente"), ("vobo", "Vo.Bo.")):
        k = carta.get(rol)
        f = firmantes.get(k) if k else None
        out.append(Punto("configuracion", f"carta_{rol}", bool(f and f.get("nombre")),
                         f"{et}: {f.get('nombre')} ({f.get('puesto') or 'sin puesto'})" if f else f"{et}: sin asignar",
                         f"Pide nombre y puesto de quien firma como {et} (representante legal o persona facultada)."))
        if f:
            firma = resolver_ruta(cfg, f.get("firma"))
            out.append(Punto("configuracion", f"firma_{rol}", bool(firma),
                             f"Firma de {f.get('nombre')}: {'lista' if firma else 'falta'}",
                             "Que firme en la app: ⚙️ Configuración → ✍️ Firmar aquí (o sube un PNG). "
                             "Sin firma, la carta sale para firmar a mano.", obligatorio=False))

    out.append(Punto("configuracion", "destinatario", bool(cfg.get("destinatario")),
                     "Destinatario carta: " + " / ".join(cfg.get("destinatario") or ["—"]),
                     "Confirma con Buró a quién va dirigida la carta NIP."))
    correo = cfg.get("correo") or {}
    for ent, nombre in (("PF", "persona física (Trans Union)"), ("PM", "persona moral (Buró Empresas)")):
        if not any(v == "pm" if ent == "PM" else v != "pm" for v in claves.values()):
            continue
        para = (correo.get(ent) or {}).get("para") or []
        ok = bool(para) and all(_RE_CORREO.match(x) for x in para)
        out.append(Punto("configuracion", f"correo_{ent}", ok,
                         f"Correo {nombre}: {', '.join(para) or '—'}",
                         f"Pide el correo del analista de Autorizaciones de Buró que atiende {nombre} "
                         "(viene en el correo con que Buró manda los pendientes).", obligatorio=False))
    out.append(Punto("configuracion", "firma_correo", bool(str(correo.get("firma") or "").strip()),
                     f"Firma del correo: {correo.get('firma') or '—'}", "Pide el nombre con que firma los correos.",
                     obligatorio=False))
    return out


def revisar_insumos(carpeta: Optional[Path] = None, cfg: Optional[Dict] = None, conciliar: bool = True) -> List[Punto]:
    """Reportes de Buró y layouts cargados en insumos/; con `conciliar`, qué layouts faltan descargar."""
    from .biblioteca import CARPETA, Biblioteca, leer_layout_guardado, leer_reporte_guardado

    bib = Biblioteca(carpeta or CARPETA)
    reportes, layouts = bib.reportes(), bib.archivos_layout()
    out = [
        Punto("insumos", "reporte_buro", bool(reportes), f"Reportes de Buró cargados: {len(reportes)}",
              "Pide el listado de pendientes que manda Buró (Excel del Listado de conciliación o Reporte de "
              "Consultas de BCNET), de persona física y/o moral. Se cargan con 📥 Cargar solicitud de Buró."),
        Punto("insumos", "layouts", bool(layouts), f"Layouts de Moffin cargados: {len(layouts)}",
              "Pide los layouts de auditoría de Moffin (Configuraciones → Integraciones → ⋯ de cada integración "
              "de Buró → Descargar plantilla de auditoría), uno por producto y mes."),
    ]
    if not (conciliar and reportes and cfg is not None):
        return out
    from .cruce import conciliar as conciliar_fn
    from .lectores import combinar_reportes

    reqs = combinar_reportes([leer_reporte_guardado(r) for r in reportes])
    conc = conciliar_fn(reqs, [leer_layout_guardado(l) for l in layouts], cfg.get("claves") or {}, **(cfg.get("cruce") or {}))
    out.append(Punto("insumos", "claves_conocidas", not conc.claves_desconocidas,
                     "Todas las claves del reporte tienen producto" if not conc.claves_desconocidas
                     else "Claves sin producto: " + ", ".join(conc.claves_desconocidas),
                     "Pregunta a qué producto corresponde cada clave y agrégala en Configuración → Claves. "
                     "Si la empresa decidió no reportar esa credencial, déjalo así y anótalo.", obligatorio=False))
    falt = conc.faltantes
    out.append(Punto("insumos", "layouts_completos", not falt,
                     "No falta ningún layout" if not falt else
                     f"Faltan {len(falt)} layouts: " + ", ".join(f"{p} {m} ({n})" for p, m, n in falt[:24])
                     + (" …" if len(falt) > 24 else ""),
                     "Pide esos layouts de Moffin (producto y mes); el número es cuántas consultas espera Buró.",
                     obligatorio=False))
    return out


def revisar_todo(cfg: Dict) -> List[Punto]:
    return revisar_entorno() + revisar_config(cfg) + revisar_insumos(cfg=cfg)


def bloqueantes(puntos: List[Punto]) -> List[Punto]:
    return [p for p in puntos if p.obligatorio and not p.ok]
