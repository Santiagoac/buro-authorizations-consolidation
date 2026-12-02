"""Borradores de correo en Gmail con el PDF firmado y el layout adjuntos.

Usa la API de Gmail con el permiso mínimo (`gmail.compose`: crear borradores).
Nunca envía: el correo se queda en Borradores para que una persona lo revise y lo mande.

Configuración (una vez):
  1. En Google Cloud (proyecto de tu empresa) habilita la Gmail API y crea un
     "ID de cliente OAuth" tipo *App de escritorio*.
  2. Descarga el JSON y guárdalo como `.secrets/gmail_credentials.json` (gitignored).
  3. La primera vez que crees un borrador se abre el navegador para autorizar;
     el permiso se guarda en `.secrets/gmail_token.json`.
"""
from __future__ import annotations

import base64
from email.message import EmailMessage
from pathlib import Path
from typing import Dict, List, Optional

from .carta import MESES
from .config import RAIZ

SECRETOS = RAIZ / ".secrets"
CREDENCIALES = SECRETOS / "gmail_credentials.json"
TOKEN = SECRETOS / "gmail_token.json"
PERMISOS = ["https://www.googleapis.com/auth/gmail.compose"]

TEXTO_PRODUCTO = {
    "informe_pf": "persona física (Informe Buró)",
    "prospector_pf": "persona física (Prospector)",
    "pm": "persona moral",
}

MIME = {".pdf": "application/pdf", ".csv": "text/csv", ".zip": "application/zip"}


def archivos_para_enviar(archivos: Dict[str, bytes]) -> Dict[str, bytes]:
    """Del paquete completo, solo lo que se manda a Buró: carta PDF y layout CSV."""
    return {n: d for n, d in archivos.items() if n.endswith((".pdf", ".csv"))}


def armar_correo(lote, cfg: dict, adjuntos: Dict[str, bytes], remitente: str = "") -> EmailMessage:
    c = cfg.get("correo", {})
    dest = c.get(lote.entidad, {})
    a, m = (int(x) for x in lote.mes.split("-"))
    campos = {
        "saludo": dest.get("saludo", ""),
        "producto": TEXTO_PRODUCTO.get(lote.producto, lote.producto or ""),
        "mes": MESES[m - 1],
        "anio": a,
        "mm": f"{m:02d}",
        "clave": lote.clave,
        "firma": c.get("firma", ""),
        "empresa": (cfg.get("empresa") or {}).get("nombre", ""),
    }
    msg = EmailMessage()
    if remitente:
        msg["From"] = remitente
    msg["To"] = ", ".join(dest.get("para", []))
    if dest.get("cc"):
        msg["Cc"] = ", ".join(dest["cc"])
    msg["Subject"] = c.get("asunto", "").format(**campos)
    msg.set_content(c.get("cuerpo", "").format(**campos))
    for nombre, datos in adjuntos.items():
        tipo = MIME.get(Path(nombre).suffix.lower(), "application/octet-stream").split("/")
        msg.add_attachment(datos, maintype=tipo[0], subtype=tipo[1], filename=nombre)
    return msg


def _mes_anio(d) -> str:
    return f"{MESES[d.month - 1]} {d.year}"


def armar_correo_consolidado(cons, cfg: dict, adjuntos: Dict[str, bytes], parte: int = 1, partes: int = 1,
                             remitente: str = "") -> EmailMessage:
    """Correo del consolidado; si el layout va partido, uno por parte con la misma carta."""
    c = cfg.get("correo", {})
    dest = c.get(cons.entidad, {})
    ini, fin = cons.periodo
    campos = {
        "saludo": dest.get("saludo", ""),
        "producto": TEXTO_PRODUCTO.get(cons.producto, cons.producto),
        "periodo": ("" if not ini else _mes_anio(ini) if (ini.year, ini.month) == (fin.year, fin.month)
                    else f"{_mes_anio(ini)} a {_mes_anio(fin)}"),
        "consultas": f"{cons.total:,}",
        "parte": f" ({parte} de {partes})" if partes > 1 else "",
        "nota_parte": (f" Por el tamaño, el layout va en {partes} correos; este es el {parte} de {partes}."
                       if partes > 1 else ""),
        "firma": c.get("firma", ""),
        "empresa": (cfg.get("empresa") or {}).get("nombre", ""),
    }
    msg = EmailMessage()
    if remitente:
        msg["From"] = remitente
    msg["To"] = ", ".join(dest.get("para", []))
    if dest.get("cc"):
        msg["Cc"] = ", ".join(dest["cc"])
    msg["Subject"] = c.get("asunto_consolidado", "").format(**campos)
    msg.set_content(c.get("cuerpo_consolidado", "").format(**campos))
    for nombre, datos in adjuntos.items():
        tipo = MIME.get(Path(nombre).suffix.lower(), "application/octet-stream").split("/")
        msg.add_attachment(datos, maintype=tipo[0], subtype=tipo[1], filename=nombre)
    return msg


def configurado() -> bool:
    return CREDENCIALES.exists()


def conectado() -> bool:
    return TOKEN.exists()


def _servicio():
    from google.auth.transport.requests import Request
    from google.oauth2.credentials import Credentials
    from google_auth_oauthlib.flow import InstalledAppFlow
    from googleapiclient.discovery import build

    if not CREDENCIALES.exists():
        raise RuntimeError(
            f"Falta {CREDENCIALES.relative_to(RAIZ)}. Sigue los pasos de configuración de Gmail en el README."
        )
    creds = Credentials.from_authorized_user_file(str(TOKEN), PERMISOS) if TOKEN.exists() else None
    if creds and creds.expired and creds.refresh_token:
        creds.refresh(Request())
    if not creds or not creds.valid:
        flow = InstalledAppFlow.from_client_secrets_file(str(CREDENCIALES), PERMISOS)
        creds = flow.run_local_server(port=0, prompt="consent")
    SECRETOS.mkdir(exist_ok=True)
    TOKEN.write_text(creds.to_json(), encoding="utf-8")
    return build("gmail", "v1", credentials=creds, cache_discovery=False)


def crear_borrador(msg: EmailMessage) -> dict:
    """Crea el borrador en la cuenta autorizada. Regresa {'id', 'url'}."""
    raw = base64.urlsafe_b64encode(msg.as_bytes()).decode()
    d = _servicio().users().drafts().create(userId="me", body={"message": {"raw": raw}}).execute()
    mid = d.get("message", {}).get("id", "")
    return {"id": d["id"], "url": f"https://mail.google.com/mail/#drafts?compose={mid}" if mid else "https://mail.google.com/mail/#drafts"}


def desconectar() -> None:
    TOKEN.unlink(missing_ok=True)
