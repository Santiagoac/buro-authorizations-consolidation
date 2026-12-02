"""Nada personal ni de una empresa en particular puede quedar en lo que se sube al repositorio.

Revisa los archivos que git subiría (los que no están en .gitignore) y falla si encuentra:
- archivos de datos (Excel, CSV, PDF, Word, zip, bitácora) o imágenes fuera del logo ficticio de pruebas;
- config.yaml, firmas o credenciales;
- correos que no sean de ejemplo, teléfonos o RFC fuera de las pruebas.
Si tu empresa necesita bloquear nombres propios, ponlos (uno por renglón) en privado/no_publicar.txt.
"""
from __future__ import annotations

import re
import subprocess
from pathlib import Path

import pytest

RAIZ = Path(__file__).resolve().parent.parent
PERMITIDOS_BINARIOS = {"tests/logo_prueba.png"}
EXT_PROHIBIDAS = {".xlsx", ".xls", ".csv", ".pdf", ".docx", ".doc", ".zip", ".sqlite", ".png", ".jpg", ".jpeg", ".json"}
PERMITIDOS_JSON = {".claude/launch.json"}
CORREO = re.compile(r"[A-Za-z0-9._%+-]+@([A-Za-z0-9-]+\.)+[A-Za-z]{2,}")
DOMINIOS_OK = ("ejemplo.com", "example.com", "burodecredito.com.mx", "buroempresas.com", "anthropic.com")
# Con separadores (55 1234 5678, 55 1234-5678, 333-123-4567): los folios de Buró son 10 dígitos seguidos.
TELEFONO = re.compile(r"(?<![\d-])(?:\+?52[ -])?(?:\d{2}[ -]\d{4}[ -]\d{4}|\d{3}[ -]\d{3}[ -]\d{4})(?![\d-])")
RFC = re.compile(r"\b[A-ZÑ&]{3,4}\d{6}[A-Z0-9]{3}\b")


def _archivos():
    try:
        out = subprocess.run(["git", "ls-files", "--cached", "--others", "--exclude-standard"], cwd=RAIZ,
                             capture_output=True, text=True, check=True).stdout
    except (OSError, subprocess.CalledProcessError):
        pytest.skip("No es un repositorio git")
    return [l for l in out.splitlines() if l and (RAIZ / l).exists()]


def _texto(rel):
    try:
        return (RAIZ / rel).read_text(encoding="utf-8")
    except UnicodeDecodeError:
        return ""


def test_no_hay_archivos_de_datos_ni_secretos():
    malos = [f for f in _archivos()
             if (Path(f).suffix.lower() in EXT_PROHIBIDAS and f not in PERMITIDOS_BINARIOS | PERMITIDOS_JSON)
             or Path(f).name in ("config.yaml", "gmail_token.json", "credentials.json")
             or f.startswith(("insumos/", "salida/", "privado/", ".secrets/", "assets/firmas/"))]
    assert not malos, f"Archivos que no deben subirse: {malos}"


def test_sin_correos_telefonos_ni_rfc_reales():
    hallazgos = []
    for f in _archivos():
        if f.startswith("evals/test_privacidad"):
            continue
        t = _texto(f)
        for m in CORREO.finditer(t):
            if not m.group(0).lower().endswith(DOMINIOS_OK):
                hallazgos.append(f"{f}: correo {m.group(0)}")
        for m in TELEFONO.finditer(t):
            hallazgos.append(f"{f}: teléfono {m.group(0)}")
        if not f.startswith("tests/"):
            hallazgos += [f"{f}: RFC {m.group(0)}" for m in RFC.finditer(t)]
    assert not hallazgos, "\n".join(hallazgos)


def test_sin_nombres_bloqueados():
    lista = RAIZ / "privado" / "no_publicar.txt"
    if not lista.exists():
        pytest.skip("Sin privado/no_publicar.txt")
    nombres = [l.strip() for l in lista.read_text(encoding="utf-8").splitlines() if l.strip() and not l.startswith("#")]
    hallazgos = [f"{f}: {n}" for f in _archivos() for n in nombres
                 if re.search(r"(?<![A-Za-z])" + re.escape(n) + r"(?![a-z])", _texto(f), re.IGNORECASE)]
    assert not hallazgos, "\n".join(hallazgos)
